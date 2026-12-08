using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;

namespace PptKit.Core.OpenXml;

public sealed record WriteGuardOptions(
    bool AllowNewMediaParts = false,
    bool AllowTextColorChanges = false,
    bool AllowCelsiusTextCleanup = true,
    bool AllowBrandSlideStructuralChanges = false);

/// <summary>
/// Default-Deny package-level semantic diff guard.
/// Any mutation outside the explicitly allowed write set (e.g., slideMasters, slideLayouts,
/// themes, existing media bytes, grouped-shape geometry, picture crop/rotation, table XML,
/// or unauthorized run colors) is rejected as a Blocker.
/// </summary>
public static class PackageWriteGuard
{
    public static InvariantCheckResult Verify(string sourcePath, string outputPath, WriteGuardOptions? options = null)
    {
        options ??= new WriteGuardOptions();
        var diffs = new List<InvariantDifference>();

        // 1. Package part-level integrity (Default-Deny on masters, layouts, themes, presentation, existing media)
        // Binary media parts use strict byte SHA-256; XML parts use canonical XNode.DeepEquals to avoid OpenXML SDK re-serialization noise.
        var srcEntries = ExtractPartEntries(sourcePath);
        var dstEntries = ExtractPartEntries(outputPath);

        foreach (var (partPath, srcBytes) in srcEntries)
        {
            if (!IsProtectedImmutablePart(partPath)) continue;

            if (!dstEntries.TryGetValue(partPath, out var dstBytes))
            {
                diffs.Add(new("PackageGuard", $"DeletedProtectedPart:{partPath}", ComputeHex(srcBytes)[..12], "(missing)", "Blocker"));
                continue;
            }

            if (partPath.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || partPath.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                if (!XmlSemanticallyEqual(srcBytes, dstBytes))
                {
                    diffs.Add(new("PackageGuard", $"MutatedProtectedXmlPart:{partPath}", ComputeHex(srcBytes)[..12], ComputeHex(dstBytes)[..12], "Blocker"));
                }
            }
            else if (!srcBytes.AsSpan().SequenceEqual(dstBytes))
            {
                diffs.Add(new("PackageGuard", $"MutatedProtectedBinaryPart:{partPath}", ComputeHex(srcBytes)[..12], ComputeHex(dstBytes)[..12], "Blocker"));
            }
        }

        if (!options.AllowNewMediaParts)
        {
            foreach (var partPath in dstEntries.Keys)
            {
                if (partPath.StartsWith("ppt/media/", StringComparison.OrdinalIgnoreCase) && !srcEntries.ContainsKey(partPath))
                {
                    diffs.Add(new("PackageGuard", $"UnauthorizedNewMedia:{partPath}", "(absent)", ComputeHex(dstEntries[partPath])[..12], "Blocker"));
                }
            }
        }

        // 2. Deep slide-level semantic protection (grouped shapes, picture crop/rot, tables, unauthorized run colors)
        using var srcDoc = PresentationDocument.Open(sourcePath, false);
        using var dstDoc = PresentationDocument.Open(outputPath, false);
        var srcSlides = SlideRoleClassifier.GetSlidePartsInPresentationOrder(srcDoc.PresentationPart);
        var dstSlides = SlideRoleClassifier.GetSlidePartsInPresentationOrder(dstDoc.PresentationPart);

        if (srcSlides.Count != dstSlides.Count)
        {
            diffs.Add(new("PackageGuard", "SlideCount", srcSlides.Count.ToString(), dstSlides.Count.ToString(), "Blocker"));
        }
        else
        {
            for (var i = 0; i < srcSlides.Count; i++)
            {
                var slideNo = i + 1;
                var srcXml = XDocument.Parse(srcSlides[i].Slide.OuterXml, LoadOptions.PreserveWhitespace);
                var dstXml = XDocument.Parse(dstSlides[i].Slide.OuterXml, LoadOptions.PreserveWhitespace);

                // 2a. Grouped shapes must remain completely intact (geometry + text)
                var srcGroups = ExtractGroupFingerprint(srcXml);
                var dstGroups = ExtractGroupFingerprint(dstXml);
                if (!string.Equals(srcGroups, dstGroups, StringComparison.Ordinal))
                {
                    diffs.Add(new($"Slide {slideNo}", "GroupedShapesIntegrity", HashText(srcGroups), HashText(dstGroups), "Blocker"));
                }

                // 2b. Tables must remain completely intact (never auto-rewritten by policy)
                var srcTables = ExtractTableFingerprint(srcXml);
                var dstTables = ExtractTableFingerprint(dstXml);
                if (!string.Equals(srcTables, dstTables, StringComparison.Ordinal))
                {
                    diffs.Add(new($"Slide {slideNo}", "TableIntegrity", HashText(srcTables), HashText(dstTables), "Blocker"));
                }

                // 2c. Picture crop (a:srcRect) and rotation (@rot) must remain intact
                if (!options.AllowBrandSlideStructuralChanges)
                {
                    var srcPicCropRot = ExtractPictureCropAndRotFingerprint(srcXml);
                    var dstPicCropRot = ExtractPictureCropAndRotFingerprint(dstXml);
                    if (!string.Equals(srcPicCropRot, dstPicCropRot, StringComparison.Ordinal))
                    {
                        diffs.Add(new($"Slide {slideNo}", "PictureCropAndRotation", srcPicCropRot, dstPicCropRot, "Blocker"));
                    }
                }

                // 2d. Text run colors must remain intact unless explicitly permitted
                if (!options.AllowTextColorChanges)
                {
                    var srcColors = ExtractRunColorFingerprint(srcXml);
                    var dstColors = ExtractRunColorFingerprint(dstXml);
                    if (!string.Equals(srcColors, dstColors, StringComparison.Ordinal))
                    {
                        diffs.Add(new($"Slide {slideNo}", "UnauthorizedTextColorMutation", HashText(srcColors), HashText(dstColors), "Blocker"));
                    }
                }
            }
        }

        var blockers = diffs.Count(d => d.Severity == "Blocker");
        return new InvariantCheckResult(blockers == 0, blockers, diffs);
    }

    private static bool IsProtectedImmutablePart(string partPath) =>
        partPath.StartsWith("ppt/slideMasters/", StringComparison.OrdinalIgnoreCase)
        || partPath.StartsWith("ppt/slideLayouts/", StringComparison.OrdinalIgnoreCase)
        || partPath.StartsWith("ppt/theme/", StringComparison.OrdinalIgnoreCase)
        || partPath.StartsWith("ppt/media/", StringComparison.OrdinalIgnoreCase)
        || partPath.Equals("ppt/presentation.xml", StringComparison.OrdinalIgnoreCase);

    private static Dictionary<string, byte[]> ExtractPartEntries(string pptxPath)
    {
        var map = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        using var zip = ZipFile.OpenRead(pptxPath);
        foreach (var entry in zip.Entries)
        {
            using var stream = entry.Open();
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            map[entry.FullName] = ms.ToArray();
        }
        return map;
    }

    private static string ComputeHex(byte[] bytes) =>
        Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant();

    private static bool XmlSemanticallyEqual(byte[] a, byte[] b)
    {
        if (a.AsSpan().SequenceEqual(b)) return true;
        try
        {
            using var msA = new MemoryStream(a);
            using var msB = new MemoryStream(b);
            var docA = XDocument.Load(msA);
            var docB = XDocument.Load(msB);
            if (docA.Root is null || docB.Root is null) return false;
            return string.Equals(CanonicalizeElement(docA.Root), CanonicalizeElement(docB.Root), StringComparison.Ordinal);
        }
        catch
        {
            return false;
        }
    }

    private static string ExtractGroupFingerprint(XDocument slideXml) =>
        string.Join("|", slideXml.Descendants(OpenXmlNamespaces.P + "grpSp").Select(CanonicalizeElement));

    private static string ExtractTableFingerprint(XDocument slideXml) =>
        string.Join("|", slideXml.Descendants(OpenXmlNamespaces.A + "tbl").Select(CanonicalizeElement));

    private static string ExtractPictureCropAndRotFingerprint(XDocument slideXml)
    {
        var items = new List<string>();
        foreach (var pic in slideXml.Descendants(OpenXmlNamespaces.P + "pic"))
        {
            var id = pic.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault()?.Attribute("id")?.Value ?? "?";
            var rot = pic.Element(OpenXmlNamespaces.P + "spPr")?.Element(OpenXmlNamespaces.A + "xfrm")?.Attribute("rot")?.Value ?? "0";
            var srcRect = pic.Element(OpenXmlNamespaces.P + "blipFill")?.Element(OpenXmlNamespaces.A + "srcRect");
            items.Add($"{id}:rot={rot}:crop={(srcRect is null ? "" : CanonicalizeElement(srcRect))}");
        }
        return string.Join(";", items);
    }

    private static string ExtractRunColorFingerprint(XDocument slideXml)
    {
        var items = new List<string>();
        foreach (var r in slideXml.Descendants(OpenXmlNamespaces.A + "r"))
        {
            var fill = r.Element(OpenXmlNamespaces.A + "rPr")?.Element(OpenXmlNamespaces.A + "solidFill");
            items.Add(fill is null ? "-" : CanonicalizeElement(fill));
        }
        return string.Join("|", items);
    }

    private static string CanonicalizeElement(XElement el)
    {
        var attrs = el.Attributes()
            .Where(a => !a.IsNamespaceDeclaration)
            .OrderBy(a => a.Name.NamespaceName, StringComparer.Ordinal)
            .ThenBy(a => a.Name.LocalName, StringComparer.Ordinal)
            .Select(a => $"{a.Name.LocalName}={a.Value}");
        var children = el.Elements().Select(CanonicalizeElement);
        var text = el.HasElements ? string.Empty : el.Value;
        return $"{el.Name.LocalName}({string.Join(",", attrs)}){text}[{string.Join(";", children)}]";
    }

    private static string HashText(string text)
    {
        var bytes = System.Text.Encoding.UTF8.GetBytes(text);
        return Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant()[..12];
    }
}
