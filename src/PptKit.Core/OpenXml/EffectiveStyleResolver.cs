using DocumentFormat.OpenXml.Packaging;
using System.Xml.Linq;

namespace PptKit.Core.OpenXml;

public sealed record EffectiveRunStyle(
    string? LatinFont,
    string? EastAsianFont,
    double? FontSizePt,
    bool? Bold,
    bool? Italic,
    string? ColorHex);

public sealed class EffectiveStyleResolver
{
    private readonly Dictionary<SlidePart, XDocument?> _layoutDocs = new();
    private readonly Dictionary<SlidePart, XDocument?> _masterDocs = new();
    private readonly Dictionary<SlidePart, ThemeFonts> _themeFonts = new();

    private sealed record ThemeFonts(string? MajorLatin, string? MajorEa, string? MinorLatin, string? MinorEa);

    public EffectiveRunStyle Resolve(SlidePart slidePart, XElement shapeElement, XElement paragraphElement, XElement runElement)
    {
        var rPr = runElement.Element(OpenXmlNamespaces.A + "rPr");
        var pPr = paragraphElement.Element(OpenXmlNamespaces.A + "pPr");
        var defRPr = pPr?.Element(OpenXmlNamespaces.A + "defRPr");
        var lvl = int.TryParse(pPr?.Attribute("lvl")?.Value, out var parsedLvl) ? parsedLvl : 0;

        var phType = SlideRoleClassifier.GetPlaceholderType(shapeElement);
        var lstStyleDefRPr = GetListStyleDefRPr(shapeElement, lvl);
        var layoutDefRPr = GetLayoutPlaceholderDefRPr(slidePart, phType, lvl);
        var masterDefRPr = GetMasterStyleDefRPr(slidePart, phType, lvl);

        var rPrChain = new[] { rPr, defRPr, lstStyleDefRPr, layoutDefRPr, masterDefRPr };

        var rawLatin = FirstNonNull(rPrChain, el => el?.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value);
        var rawEa = FirstNonNull(rPrChain, el => el?.Element(OpenXmlNamespaces.A + "ea")?.Attribute("typeface")?.Value);

        var theme = GetThemeFonts(slidePart);
        var latinFont = ResolveThemeFontToken(rawLatin, theme, isEastAsian: false);
        var eaFont = ResolveThemeFontToken(rawEa, theme, isEastAsian: true);

        double? sizePt = null;
        foreach (var el in rPrChain)
        {
            if (el?.Attribute("sz")?.Value is { } szStr && int.TryParse(szStr, out var centiPt) && centiPt > 0)
            {
                sizePt = centiPt / 100.0;
                break;
            }
        }

        bool? bold = null;
        foreach (var el in rPrChain)
        {
            if (ParseBoolAttr(el?.Attribute("b")?.Value) is { } bVal)
            {
                bold = bVal;
                break;
            }
        }

        bool? italic = null;
        foreach (var el in rPrChain)
        {
            if (ParseBoolAttr(el?.Attribute("i")?.Value) is { } iVal)
            {
                italic = iVal;
                break;
            }
        }

        var colorHex = FirstNonNull(rPrChain, el =>
            el?.Element(OpenXmlNamespaces.A + "solidFill")
              ?.Element(OpenXmlNamespaces.A + "srgbClr")
              ?.Attribute("val")?.Value);

        return new EffectiveRunStyle(
            latinFont,
            eaFont,
            sizePt,
            bold,
            italic,
            colorHex is not null ? "#" + colorHex.ToUpperInvariant() : null);
    }

    private static string? FirstNonNull(IEnumerable<XElement?> chain, Func<XElement?, string?> selector)
    {
        foreach (var el in chain)
        {
            var val = selector(el);
            if (!string.IsNullOrWhiteSpace(val)) return val;
        }
        return null;
    }

    private static bool? ParseBoolAttr(string? value) => value switch
    {
        "1" or "true" or "True" => true,
        "0" or "false" or "False" => false,
        _ => null
    };

    private static XElement? GetListStyleDefRPr(XElement shapeElement, int lvl)
    {
        var lvlTag = $"lvl{Math.Clamp(lvl + 1, 1, 9)}pPr";
        return shapeElement.Element(OpenXmlNamespaces.P + "txBody")
            ?.Element(OpenXmlNamespaces.A + "lstStyle")
            ?.Element(OpenXmlNamespaces.A + lvlTag)
            ?.Element(OpenXmlNamespaces.A + "defRPr");
    }

    private XElement? GetLayoutPlaceholderDefRPr(SlidePart slidePart, string? phType, int lvl)
    {
        if (string.IsNullOrEmpty(phType)) return null;
        if (!_layoutDocs.TryGetValue(slidePart, out var doc))
        {
            doc = slidePart.SlideLayoutPart?.SlideLayout is { } layout
                ? XDocument.Parse(layout.OuterXml)
                : null;
            _layoutDocs[slidePart] = doc;
        }
        if (doc is null) return null;

        var matchingShape = doc.Descendants(OpenXmlNamespaces.P + "sp")
            .FirstOrDefault(sp => SlideRoleClassifier.GetPlaceholderType(sp) == phType);
        return matchingShape is not null ? GetListStyleDefRPr(matchingShape, lvl) : null;
    }

    private XElement? GetMasterStyleDefRPr(SlidePart slidePart, string? phType, int lvl)
    {
        if (!_masterDocs.TryGetValue(slidePart, out var doc))
        {
            doc = slidePart.SlideLayoutPart?.SlideMasterPart?.SlideMaster is { } master
                ? XDocument.Parse(master.OuterXml)
                : null;
            _masterDocs[slidePart] = doc;
        }
        if (doc is null) return null;

        var txStyles = doc.Descendants(OpenXmlNamespaces.P + "txStyles").FirstOrDefault();
        if (txStyles is null) return null;

        var styleBucketName = phType switch
        {
            "title" or "ctrTitle" => "titleStyle",
            "body" or "subTitle" or "obj" => "bodyStyle",
            _ => "otherStyle"
        };

        var lvlTag = $"lvl{Math.Clamp(lvl + 1, 1, 9)}pPr";
        return txStyles.Element(OpenXmlNamespaces.P + styleBucketName)
            ?.Element(OpenXmlNamespaces.A + lvlTag)
            ?.Element(OpenXmlNamespaces.A + "defRPr");
    }

    private ThemeFonts GetThemeFonts(SlidePart slidePart)
    {
        if (_themeFonts.TryGetValue(slidePart, out var cached)) return cached;

        var themeXml = slidePart.SlideLayoutPart?.SlideMasterPart?.ThemePart?.Theme?.OuterXml;
        if (string.IsNullOrEmpty(themeXml))
        {
            var empty = new ThemeFonts(null, null, null, null);
            _themeFonts[slidePart] = empty;
            return empty;
        }

        var doc = XDocument.Parse(themeXml);
        var fontScheme = doc.Descendants(OpenXmlNamespaces.A + "fontScheme").FirstOrDefault();
        var major = fontScheme?.Element(OpenXmlNamespaces.A + "majorFont");
        var minor = fontScheme?.Element(OpenXmlNamespaces.A + "minorFont");

        var resolved = new ThemeFonts(
            major?.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value,
            major?.Element(OpenXmlNamespaces.A + "ea")?.Attribute("typeface")?.Value,
            minor?.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value,
            minor?.Element(OpenXmlNamespaces.A + "ea")?.Attribute("typeface")?.Value);

        _themeFonts[slidePart] = resolved;
        return resolved;
    }

    private static string? ResolveThemeFontToken(string? token, ThemeFonts theme, bool isEastAsian)
    {
        if (string.IsNullOrWhiteSpace(token))
            return isEastAsian ? theme.MinorEa : theme.MinorLatin;

        return token switch
        {
            "+mj-lt" => theme.MajorLatin,
            "+mj-ea" => theme.MajorEa,
            "+mn-lt" => theme.MinorLatin,
            "+mn-ea" => theme.MinorEa,
            _ => token
        };
    }
}
