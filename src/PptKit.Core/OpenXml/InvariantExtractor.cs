using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using System.Xml.Linq;

namespace PptKit.Core.OpenXml;

public sealed record ShapeInvariant(
    string Id,
    string Name,
    string ElementType,
    long? X,
    long? Y,
    long? Cx,
    long? Cy,
    string NormalizedText);

public sealed record SlideInvariant(
    int SlideNumber,
    string Hidden,
    int TopLevelShapeCount,
    IReadOnlyList<string> AnimatedTargetShapeIds,
    IReadOnlyList<string> RelationshipTargets,
    IReadOnlyList<ShapeInvariant> Shapes);

public sealed record DeckInvariantSnapshot(
    int SlideCount,
    long SlideWidthEmu,
    long SlideHeightEmu,
    IReadOnlyList<SlideInvariant> Slides);

public static class InvariantExtractor
{
    public static DeckInvariantSnapshot Extract(string pptxPath)
    {
        using var doc = PresentationDocument.Open(pptxPath, false);
        var presPart = doc.PresentationPart
            ?? throw new InvalidDataException($"PresentationPart missing in {pptxPath}");

        var sldSz = presPart.Presentation?.SlideSize;
        var slideParts = SlideRoleClassifier.GetSlidePartsInPresentationOrder(presPart);
        var slides = new List<SlideInvariant>(slideParts.Count);

        for (var i = 0; i < slideParts.Count; i++)
        {
            var slidePart = slideParts[i];
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
            var hidden = xdoc.Root?.Attribute("show")?.Value ?? "1";

            var animSpids = xdoc.Descendants(OpenXmlNamespaces.P + "timing")
                .Descendants(OpenXmlNamespaces.P + "spTgt")
                .Select(t => t.Attribute("spid")?.Value ?? string.Empty)
                .Where(s => !string.IsNullOrEmpty(s))
                .OrderBy(s => s, StringComparer.Ordinal)
                .ToList();

            var relTargets = slidePart.Parts
                .Select(p => $"{p.RelationshipId}:{p.OpenXmlPart.Uri}")
                .OrderBy(s => s, StringComparer.Ordinal)
                .ToList();

            var spTree = xdoc.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            var shapeInvariants = new List<ShapeInvariant>();
            if (spTree is not null)
            {
                var idx = 0;
                foreach (var child in spTree.Elements())
                {
                    if (child.Name != OpenXmlNamespaces.P + "sp"
                        && child.Name != OpenXmlNamespaces.P + "pic"
                        && child.Name != OpenXmlNamespaces.P + "grpSp"
                        && child.Name != OpenXmlNamespaces.P + "graphicFrame")
                    {
                        continue;
                    }
                    idx++;
                    var (id, name) = SlideRoleClassifier.GetShapeIdentity(child, idx);
                    var xfrm = child.Descendants(OpenXmlNamespaces.A + "xfrm").FirstOrDefault();
                    var off = xfrm?.Element(OpenXmlNamespaces.A + "off");
                    var ext = xfrm?.Element(OpenXmlNamespaces.A + "ext");
                    long? ParseLong(string? s) => long.TryParse(s, out var v) ? v : null;

                    var rawText = string.Concat(child.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value));
                    shapeInvariants.Add(new ShapeInvariant(
                        id,
                        name,
                        child.Name.LocalName,
                        ParseLong(off?.Attribute("x")?.Value),
                        ParseLong(off?.Attribute("y")?.Value),
                        ParseLong(ext?.Attribute("cx")?.Value),
                        ParseLong(ext?.Attribute("cy")?.Value),
                        rawText));
                }
            }

            slides.Add(new SlideInvariant(
                i + 1,
                hidden,
                shapeInvariants.Count,
                animSpids,
                relTargets,
                shapeInvariants));
        }

        return new DeckInvariantSnapshot(
            slides.Count,
            sldSz?.Cx?.Value ?? 0,
            sldSz?.Cy?.Value ?? 0,
            slides);
    }

    public static InvariantCheckResult Compare(DeckInvariantSnapshot before, DeckInvariantSnapshot after, bool allowCelsiusSpaceCleanup = true)
    {
        var diffs = new List<InvariantDifference>();

        if (before.SlideCount != after.SlideCount)
            diffs.Add(new("Presentation", "SlideCount", before.SlideCount.ToString(), after.SlideCount.ToString(), "Blocker"));
        if (before.SlideWidthEmu != after.SlideWidthEmu || before.SlideHeightEmu != after.SlideHeightEmu)
            diffs.Add(new("Presentation", "SlideSize", $"{before.SlideWidthEmu}x{before.SlideHeightEmu}", $"{after.SlideWidthEmu}x{after.SlideHeightEmu}", "Blocker"));

        var minSlides = Math.Min(before.Slides.Count, after.Slides.Count);
        for (var i = 0; i < minSlides; i++)
        {
            var bs = before.Slides[i];
            var @as = after.Slides[i];
            var scope = $"Slide {bs.SlideNumber}";

            if (bs.Hidden != @as.Hidden)
                diffs.Add(new(scope, "Hidden", bs.Hidden, @as.Hidden, "Blocker"));
            if (bs.TopLevelShapeCount != @as.TopLevelShapeCount)
                diffs.Add(new(scope, "TopLevelShapeCount", bs.TopLevelShapeCount.ToString(), @as.TopLevelShapeCount.ToString(), "Blocker"));
            if (!bs.AnimatedTargetShapeIds.SequenceEqual(@as.AnimatedTargetShapeIds, StringComparer.Ordinal))
                diffs.Add(new(scope, "AnimatedTargetShapeIds", string.Join(",", bs.AnimatedTargetShapeIds), string.Join(",", @as.AnimatedTargetShapeIds), "Blocker"));
            if (!bs.RelationshipTargets.SequenceEqual(@as.RelationshipTargets, StringComparer.Ordinal))
                diffs.Add(new(scope, "RelationshipTargets", string.Join(";", bs.RelationshipTargets), string.Join(";", @as.RelationshipTargets), "Blocker"));

            var minShapes = Math.Min(bs.Shapes.Count, @as.Shapes.Count);
            for (var j = 0; j < minShapes; j++)
            {
                var shB = bs.Shapes[j];
                var shA = @as.Shapes[j];
                var shScope = $"{scope} / {shB.Name} (id={shB.Id})";

                if (shB.Id != shA.Id || shB.ElementType != shA.ElementType)
                    diffs.Add(new(shScope, "ShapeIdentity", $"{shB.ElementType}:{shB.Id}", $"{shA.ElementType}:{shA.Id}", "Blocker"));
                if (shB.X != shA.X || shB.Y != shA.Y || shB.Cx != shA.Cx || shB.Cy != shA.Cy)
                    diffs.Add(new(shScope, "Geometry(xfrm)", $"{shB.X},{shB.Y},{shB.Cx},{shB.Cy}", $"{shA.X},{shA.Y},{shA.Cx},{shA.Cy}", "Blocker"));

                var textB = allowCelsiusSpaceCleanup
                    ? System.Text.RegularExpressions.Regex.Replace(shB.NormalizedText, @"°\s+C\b", "°C")
                    : shB.NormalizedText;
                var textA = shA.NormalizedText;
                if (!string.Equals(textB, textA, StringComparison.Ordinal))
                    diffs.Add(new(shScope, "TextContent", shB.NormalizedText, shA.NormalizedText, "Blocker"));
            }
        }

        var blockers = diffs.Count(d => d.Severity == "Blocker");
        return new InvariantCheckResult(blockers == 0, blockers, diffs);
    }
}
