using DocumentFormat.OpenXml.Packaging;
using System.Xml.Linq;

namespace PptKit.Core.OpenXml;

public static class OpenXmlNamespaces
{
    public static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace A14 = "http://schemas.microsoft.com/office/drawing/2010/main";
    public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
}

public enum SlideRole
{
    Content,
    Cover,
    End,
    Resource,
    LinkHub,
    Divider,
    Video,
    Blank
}

public static class SlideRoleClassifier
{
    private static readonly string[] DividerExactPatterns = ["拓展", "例题", "课堂小结", "随堂练习", "课后作业"];
    private static readonly System.Text.RegularExpressions.Regex FooterTextPattern =
        new(@"^(?:\d{1,3}|[-–—]\s*\d{1,3}\s*[-–—]|第\s*\d{1,3}\s*页(?:\s*/\s*共\s*\d{1,3}\s*页)?|P\d{1,3})$",
            System.Text.RegularExpressions.RegexOptions.Compiled | System.Text.RegularExpressions.RegexOptions.IgnoreCase);

    public static IReadOnlyList<SlidePart> GetSlidePartsInPresentationOrder(PresentationPart? presentationPart)
    {
        var result = new List<SlidePart>();
        var slideIdList = presentationPart?.Presentation?.SlideIdList;
        if (presentationPart is null || slideIdList is null) return result;

        foreach (var slideId in slideIdList.Elements<DocumentFormat.OpenXml.Presentation.SlideId>())
        {
            var relId = slideId.RelationshipId?.Value;
            if (string.IsNullOrEmpty(relId)) continue;
            if (presentationPart.GetPartById(relId) is SlidePart part)
                result.Add(part);
        }
        return result;
    }

    public static SlideRole ClassifySlide(
        XDocument slideDoc,
        int slideNumber = 0,
        SlidePart? slidePart = null,
        IReadOnlyDictionary<int, SlideRole>? explicitRoleOverrides = null)
    {
        if (explicitRoleOverrides is not null && explicitRoleOverrides.TryGetValue(slideNumber, out var overridden))
            return overridden;

        // New-deck master layout explicit role declaration (Tier 0 template layouts declare slide role explicitly).
        var layoutName = slidePart?.SlideLayoutPart?.SlideLayout?.CommonSlideData?.Name?.Value;
        if (!string.IsNullOrWhiteSpace(layoutName))
        {
            if (layoutName.Contains("封面", StringComparison.Ordinal)) return SlideRole.Cover;
            if (layoutName.Contains("分隔", StringComparison.Ordinal)) return SlideRole.Divider;
            if (layoutName.Contains("视频", StringComparison.Ordinal)) return SlideRole.Video;
            if (layoutName.Contains("结尾", StringComparison.Ordinal)) return SlideRole.End;
        }

        var spTree = slideDoc.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
        if (spTree is null) return SlideRole.Blank;

        var visualElements = spTree.Elements()
            .Where(e => e.Name == OpenXmlNamespaces.P + "sp"
                     || e.Name == OpenXmlNamespaces.P + "pic"
                     || e.Name == OpenXmlNamespaces.P + "grpSp"
                     || e.Name == OpenXmlNamespaces.P + "graphicFrame")
            .ToList();

        if (visualElements.Count == 0) return SlideRole.Blank;

        var allText = string.Join("\n", slideDoc.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value));
        if (allText.Contains("知乎主页", StringComparison.Ordinal)) return SlideRole.Cover;
        if (allText.Contains("课件下载地址", StringComparison.Ordinal)) return SlideRole.Resource;
        if (allText.Contains("网盘群", StringComparison.Ordinal)) return SlideRole.LinkHub;
        if (System.Text.RegularExpressions.Regex.IsMatch(allText, @"\bEND\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase))
            return SlideRole.End;

        // Generic slide-1 cover detection when author uses standard centered title placeholder.
        if (slideNumber == 1 && visualElements.Any(e => e.Name == OpenXmlNamespaces.P + "sp" && GetPlaceholderType(e) == "ctrTitle"))
            return SlideRole.Cover;

        // Dark-background video/experiment slide detection (explicit #000000 slide background or embedded videoFile).
        var bgHex = slideDoc.Descendants(OpenXmlNamespaces.P + "bg")
            .Descendants(OpenXmlNamespaces.A + "srgbClr")
            .FirstOrDefault()?.Attribute("val")?.Value;
        var hasVideoMedia = slideDoc.Descendants(OpenXmlNamespaces.A + "videoFile").Any();
        if (string.Equals(bgHex, "000000", StringComparison.OrdinalIgnoreCase) || hasVideoMedia)
            return SlideRole.Video;

        var hasDisqualifyingMediaOrObjects = visualElements.Any(e =>
        {
            if (e.Name == OpenXmlNamespaces.P + "pic")
            {
                var picName = e.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault()?.Attribute("name")?.Value ?? string.Empty;
                return !string.Equals(picName, "sciman-brand-icon", StringComparison.OrdinalIgnoreCase);
            }
            return e.Name == OpenXmlNamespaces.P + "grpSp" || e.Name == OpenXmlNamespaces.P + "graphicFrame";
        });

        var nonEmptyTextShapes = visualElements
            .Where(e => e.Name == OpenXmlNamespaces.P + "sp")
            .Select(e => new
            {
                Element = e,
                Text = string.Concat(e.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value)).Trim()
            })
            .Where(x => !string.IsNullOrEmpty(x.Text))
            .ToList();

        if (!hasDisqualifyingMediaOrObjects && nonEmptyTextShapes.Count == 1)
        {
            var shapeInfo = nonEmptyTextShapes[0];
            var single = shapeInfo.Text;
            var paragraphs = shapeInfo.Element.Descendants(OpenXmlNamespaces.A + "p")
                .Where(p => !string.IsNullOrWhiteSpace(string.Concat(p.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value))))
                .ToList();
            var hasBullets = paragraphs.Any(p =>
            {
                var pPr = p.Element(OpenXmlNamespaces.A + "pPr");
                if (pPr is null) return false;
                return pPr.Element(OpenXmlNamespaces.A + "buChar") is not null
                    || pPr.Element(OpenXmlNamespaces.A + "buAutoNum") is not null;
            });

            var hasSentencePunctuation = System.Text.RegularExpressions.Regex.IsMatch(single, @"[，。；！？,;\?!]");
            var hasNumericUnitProse = System.Text.RegularExpressions.Regex.IsMatch(single, @"\d+(?:\.\d+)?\s*(?:kg|g|m|cm|mm|km|s|min|h|N|Pa|kPa|J|kJ|W|kW|V|kV|mV|A|mA|Ω|℃|°C|Hz|kHz|ml|L)\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase);

            if (single.Length <= 20 && paragraphs.Count <= 3 && !hasBullets && !hasSentencePunctuation && !hasNumericUnitProse)
            {
                var cjkCount = single.Count(c => c >= '\u4E00' && c <= '\u9FFF');
                var isCjkHeadline = cjkCount >= 2 && single.Length <= 16;
                var isFormulaDivider = single.Length <= 6
                    && System.Text.RegularExpressions.Regex.IsMatch(single, @"[=·•×]");
                if (isCjkHeadline || isFormulaDivider
                    || System.Text.RegularExpressions.Regex.IsMatch(single, @"^第[一二三四五六七八九十\d０-９]+课时")
                    || DividerExactPatterns.Contains(single, StringComparer.Ordinal))
                {
                    return SlideRole.Divider;
                }
            }
        }

        return SlideRole.Content;
    }

    public static bool IsSpecialExemptSlide(SlideRole role) =>
        role is SlideRole.Cover or SlideRole.End or SlideRole.Resource or SlideRole.LinkHub or SlideRole.Divider or SlideRole.Video or SlideRole.Blank;

    /// <summary>
    /// Non-video brand/special pages that bypass regular content typography/symbol rules.
    /// Video slides are intentionally NOT excluded from symbol/video-text rules.
    /// </summary>
    public static bool IsBrandOrSpecialOnlyExemptSlide(SlideRole role) =>
        role is SlideRole.Cover or SlideRole.End or SlideRole.Resource or SlideRole.LinkHub or SlideRole.Divider or SlideRole.Blank;

    public static string? GetPlaceholderType(XElement shapeElement) =>
        shapeElement.Element(OpenXmlNamespaces.P + "nvSpPr")
            ?.Element(OpenXmlNamespaces.P + "nvPr")
            ?.Element(OpenXmlNamespaces.P + "ph")
            ?.Attribute("type")?.Value;

    public static string? GetPlaceholderIndex(XElement shapeElement) =>
        shapeElement.Element(OpenXmlNamespaces.P + "nvSpPr")
            ?.Element(OpenXmlNamespaces.P + "nvPr")
            ?.Element(OpenXmlNamespaces.P + "ph")
            ?.Attribute("idx")?.Value;

    public static bool IsFooterOrMetadataPlaceholder(XElement shapeElement, long slideHeightEmu = 6858000L)
    {
        var phType = GetPlaceholderType(shapeElement);
        if (phType is "ftr" or "sldNum" or "dt")
            return true;

        // Heuristic protection for manually placed footer/page-number textboxes near the bottom edge (bottom 12% band).
        if (slideHeightEmu <= 0) return false;
        var xfrm = shapeElement.Element(OpenXmlNamespaces.P + "spPr")?.Element(OpenXmlNamespaces.A + "xfrm");
        if (!long.TryParse(xfrm?.Element(OpenXmlNamespaces.A + "off")?.Attribute("y")?.Value, out var yEmu))
            return false;
        if (yEmu < (long)(slideHeightEmu * 0.88))
            return false;

        var combinedText = string.Concat(shapeElement.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value)).Trim();
        if (string.IsNullOrEmpty(combinedText) || combinedText.Length > 24)
            return false;

        return FooterTextPattern.IsMatch(combinedText);
    }

    public static bool IsTitlePlaceholder(XElement shapeElement)
    {
        var phType = GetPlaceholderType(shapeElement);
        return phType is "title" or "ctrTitle" or "subTitle";
    }

    public static (string Id, string Name) GetShapeIdentity(XElement shapeElement, int fallbackIndex)
    {
        var cNvPr = shapeElement.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault();
        var id = cNvPr?.Attribute("id")?.Value ?? fallbackIndex.ToString();
        var name = cNvPr?.Attribute("name")?.Value ?? $"Shape#{fallbackIndex}";
        return (id, name);
    }
}
