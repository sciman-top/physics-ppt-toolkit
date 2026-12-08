using DocumentFormat.OpenXml.Packaging;
using System.Globalization;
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
    private readonly Dictionary<SlidePart, Dictionary<string, string>> _themeColors = new();
    private readonly Dictionary<SlidePart, Dictionary<string, string>> _masterColorMap = new();
    private XDocument? _presDoc;
    private bool _presDocLoaded;

    private sealed record ThemeFonts(string? MajorLatin, string? MajorEa, string? MinorLatin, string? MinorEa);

    public EffectiveRunStyle Resolve(SlidePart slidePart, XElement shapeElement, XElement paragraphElement, XElement runElement)
    {
        var rPr = runElement.Element(OpenXmlNamespaces.A + "rPr");
        var pPr = paragraphElement.Element(OpenXmlNamespaces.A + "pPr");
        var defRPr = pPr?.Element(OpenXmlNamespaces.A + "defRPr");
        var lvl = int.TryParse(pPr?.Attribute("lvl")?.Value, out var parsedLvl) ? parsedLvl : 0;

        var phType = SlideRoleClassifier.GetPlaceholderType(shapeElement);
        var phIdx = SlideRoleClassifier.GetPlaceholderIndex(shapeElement);

        var lstStyleLvlDefRPr = GetListStyleDefRPr(shapeElement, lvl);
        var lstStyleDefaultDefRPr = GetListStyleDefaultDefRPr(shapeElement);
        var layoutDefRPr = GetLayoutPlaceholderDefRPr(slidePart, phType, phIdx, lvl);
        var masterPhDefRPr = GetMasterPlaceholderDefRPr(slidePart, phType, phIdx, lvl);
        var masterStyleDefRPr = GetMasterStyleDefRPr(slidePart, phType, lvl);
        var presDefaultDefRPr = GetPresentationDefaultDefRPr(slidePart, lvl);

        var rPrChain = new[]
        {
            rPr,
            defRPr,
            lstStyleLvlDefRPr,
            lstStyleDefaultDefRPr,
            layoutDefRPr,
            masterPhDefRPr,
            masterStyleDefRPr,
            presDefaultDefRPr
        };

        var fontRef = shapeElement.Element(OpenXmlNamespaces.P + "style")?.Element(OpenXmlNamespaces.A + "fontRef");
        var fontRefIdx = fontRef?.Attribute("idx")?.Value;

        var rawLatin = FirstNonNull(rPrChain, el => el?.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value);
        var rawEa = FirstNonNull(rPrChain, el => el?.Element(OpenXmlNamespaces.A + "ea")?.Attribute("typeface")?.Value);

        if (string.IsNullOrWhiteSpace(rawLatin) && !string.IsNullOrWhiteSpace(fontRefIdx))
            rawLatin = fontRefIdx == "major" ? "+mj-lt" : "+mn-lt";
        if (string.IsNullOrWhiteSpace(rawEa) && !string.IsNullOrWhiteSpace(fontRefIdx))
            rawEa = fontRefIdx == "major" ? "+mj-ea" : "+mn-ea";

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

        string? colorHex = null;
        foreach (var el in rPrChain)
        {
            var solidFill = el?.Element(OpenXmlNamespaces.A + "solidFill");
            if (solidFill is null) continue;
            var resolved = ResolveColorContainerHex(slidePart, null, solidFill);
            if (!string.IsNullOrWhiteSpace(resolved))
            {
                colorHex = resolved;
                break;
            }
        }
        if (colorHex is null && fontRef is not null)
        {
            colorHex = ResolveColorContainerHex(slidePart, null, fontRef);
        }

        return new EffectiveRunStyle(
            latinFont,
            eaFont,
            sizePt,
            bold,
            italic,
            colorHex is not null ? "#" + colorHex.ToUpperInvariant() : null);
    }

    public string? ResolveShapeFillHex(SlidePart slidePart, XDocument? slideDoc, XElement shapeElement)
    {
        var spPr = shapeElement.Element(OpenXmlNamespaces.P + "spPr");
        var solidFill = spPr?.Element(OpenXmlNamespaces.A + "solidFill");
        if (solidFill is not null)
        {
            return ResolveColorContainerHex(slidePart, slideDoc, solidFill);
        }

        if (spPr?.Element(OpenXmlNamespaces.A + "noFill") is not null)
            return null;

        var fillRef = shapeElement.Element(OpenXmlNamespaces.P + "style")?.Element(OpenXmlNamespaces.A + "fillRef");
        if (fillRef is not null)
        {
            var idx = fillRef.Attribute("idx")?.Value;
            if (idx != "0")
                return ResolveColorContainerHex(slidePart, slideDoc, fillRef);
        }
        return null;
    }

    public string? ResolveLineColorHex(SlidePart slidePart, XDocument? slideDoc, XElement shapeElement)
    {
        var ln = shapeElement.Element(OpenXmlNamespaces.P + "spPr")?.Element(OpenXmlNamespaces.A + "ln");
        var solidFill = ln?.Element(OpenXmlNamespaces.A + "solidFill");
        if (solidFill is not null)
            return ResolveColorContainerHex(slidePart, slideDoc, solidFill);
        return null;
    }

    public string ResolveSlideBackgroundHex(SlidePart slidePart, XDocument slideDoc)
    {
        var bg = slideDoc.Root?.Element(OpenXmlNamespaces.P + "cSld")?.Element(OpenXmlNamespaces.P + "bg");
        if (bg is not null)
        {
            var solidFill = bg.Element(OpenXmlNamespaces.P + "bgPr")?.Element(OpenXmlNamespaces.A + "solidFill");
            if (solidFill is not null)
            {
                var hex = ResolveColorContainerHex(slidePart, slideDoc, solidFill);
                if (!string.IsNullOrWhiteSpace(hex)) return hex;
            }
            var bgRef = bg.Element(OpenXmlNamespaces.P + "bgRef");
            if (bgRef is not null)
            {
                var hex = ResolveColorContainerHex(slidePart, slideDoc, bgRef);
                if (!string.IsNullOrWhiteSpace(hex)) return hex;
            }
        }

        // Check layout background
        var layoutDoc = GetLayoutDoc(slidePart);
        var layoutBg = layoutDoc?.Root?.Element(OpenXmlNamespaces.P + "cSld")?.Element(OpenXmlNamespaces.P + "bg");
        if (layoutBg is not null)
        {
            var solidFill = layoutBg.Element(OpenXmlNamespaces.P + "bgPr")?.Element(OpenXmlNamespaces.A + "solidFill");
            if (solidFill is not null)
            {
                var hex = ResolveColorContainerHex(slidePart, slideDoc, solidFill);
                if (!string.IsNullOrWhiteSpace(hex)) return hex;
            }
        }

        // Check master background
        var masterDoc = GetMasterDoc(slidePart);
        var masterBg = masterDoc?.Root?.Element(OpenXmlNamespaces.P + "cSld")?.Element(OpenXmlNamespaces.P + "bg");
        if (masterBg is not null)
        {
            var solidFill = masterBg.Element(OpenXmlNamespaces.P + "bgPr")?.Element(OpenXmlNamespaces.A + "solidFill");
            if (solidFill is not null)
            {
                var hex = ResolveColorContainerHex(slidePart, slideDoc, solidFill);
                if (!string.IsNullOrWhiteSpace(hex)) return hex;
            }
        }

        return "FFFFFF";
    }

    public string? ResolveColorContainerHex(SlidePart slidePart, XDocument? slideDoc, XElement container)
    {
        var srgb = container.Element(OpenXmlNamespaces.A + "srgbClr");
        if (srgb is not null)
        {
            var val = srgb.Attribute("val")?.Value;
            return ApplyColorTransforms(val, srgb);
        }

        var schemeClr = container.Element(OpenXmlNamespaces.A + "schemeClr");
        if (schemeClr is not null)
        {
            var token = schemeClr.Attribute("val")?.Value;
            if (string.IsNullOrWhiteSpace(token)) return null;
            var baseHex = ResolveSchemeColorToken(slidePart, slideDoc, token);
            return ApplyColorTransforms(baseHex, schemeClr);
        }

        var sysClr = container.Element(OpenXmlNamespaces.A + "sysClr");
        if (sysClr is not null)
        {
            var lastClr = sysClr.Attribute("lastClr")?.Value;
            return ApplyColorTransforms(lastClr, sysClr);
        }

        return null;
    }

    public static double ComputeContrastRatio(string hex1, string hex2)
    {
        if (!TryParseRgb(hex1, out var r1, out var g1, out var b1) ||
            !TryParseRgb(hex2, out var r2, out var g2, out var b2))
            return 21.0;

        var l1 = RelativeLuminance(r1, g1, b1);
        var l2 = RelativeLuminance(r2, g2, b2);
        var lighter = Math.Max(l1, l2);
        var darker = Math.Min(l1, l2);
        return (lighter + 0.05) / (darker + 0.05);
    }

    private static double RelativeLuminance(byte r, byte g, byte b)
    {
        static double Linear(byte channel)
        {
            var s = channel / 255.0;
            return s <= 0.03928 ? s / 12.92 : Math.Pow((s + 0.055) / 1.055, 2.4);
        }
        return 0.2126 * Linear(r) + 0.7152 * Linear(g) + 0.0722 * Linear(b);
    }

    private static string? ApplyColorTransforms(string? baseHex, XElement colorEl)
    {
        if (string.IsNullOrWhiteSpace(baseHex)) return null;
        var clean = baseHex.TrimStart('#');
        if (!TryParseRgb(clean, out var rByte, out var gByte, out var bByte))
            return clean.ToUpperInvariant();

        double r = rByte / 255.0, g = gByte / 255.0, b = bByte / 255.0;

        foreach (var child in colorEl.Elements())
        {
            if (!int.TryParse(child.Attribute("val")?.Value, out var valRaw)) continue;
            var factor = valRaw / 100000.0;
            var local = child.Name.LocalName;

            if (local == "tint")
            {
                r = r * factor + (1.0 - factor);
                g = g * factor + (1.0 - factor);
                b = b * factor + (1.0 - factor);
            }
            else if (local == "shade")
            {
                r *= factor;
                g *= factor;
                b *= factor;
            }
            else if (local == "lumMod" || local == "lumOff")
            {
                RgbToHsl(r, g, b, out var h, out var s, out var l);
                l = local == "lumMod" ? Math.Clamp(l * factor, 0.0, 1.0) : Math.Clamp(l + factor, 0.0, 1.0);
                HslToRgb(h, s, l, out r, out g, out b);
            }
        }

        var rr = (byte)Math.Clamp((int)Math.Round(r * 255.0), 0, 255);
        var gg = (byte)Math.Clamp((int)Math.Round(g * 255.0), 0, 255);
        var bb = (byte)Math.Clamp((int)Math.Round(b * 255.0), 0, 255);
        return $"{rr:X2}{gg:X2}{bb:X2}";
    }

    private static bool TryParseRgb(string hex, out byte r, out byte g, out byte b)
    {
        r = g = b = 0;
        var clean = hex.TrimStart('#');
        if (clean.Length != 6) return false;
        return byte.TryParse(clean[0..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out r)
            && byte.TryParse(clean[2..4], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out g)
            && byte.TryParse(clean[4..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out b);
    }

    private static void RgbToHsl(double r, double g, double b, out double h, out double s, out double l)
    {
        var max = Math.Max(r, Math.Max(g, b));
        var min = Math.Min(r, Math.Min(g, b));
        l = (max + min) / 2.0;
        if (Math.Abs(max - min) < 1e-9)
        {
            h = s = 0;
            return;
        }
        var d = max - min;
        s = l > 0.5 ? d / (2.0 - max - min) : d / (max + min);
        if (max == r) h = (g - b) / d + (g < b ? 6.0 : 0.0);
        else if (max == g) h = (b - r) / d + 2.0;
        else h = (r - g) / d + 4.0;
        h /= 6.0;
    }

    private static void HslToRgb(double h, double s, double l, out double r, out double g, out double b)
    {
        if (s < 1e-9)
        {
            r = g = b = l;
            return;
        }
        var q = l < 0.5 ? l * (1.0 + s) : l + s - l * s;
        var p = 2.0 * l - q;
        static double Hue2Rgb(double pVal, double qVal, double t)
        {
            if (t < 0) t += 1;
            if (t > 1) t -= 1;
            if (t < 1.0 / 6.0) return pVal + (qVal - pVal) * 6.0 * t;
            if (t < 0.5) return qVal;
            if (t < 2.0 / 3.0) return pVal + (qVal - pVal) * (2.0 / 3.0 - t) * 6.0;
            return pVal;
        }
        r = Hue2Rgb(p, q, h + 1.0 / 3.0);
        g = Hue2Rgb(p, q, h);
        b = Hue2Rgb(p, q, h - 1.0 / 3.0);
    }

    private string? ResolveSchemeColorToken(SlidePart slidePart, XDocument? slideDoc, string token)
    {
        var mapped = token;
        // Check slide override color map first
        var overrideMap = slideDoc?.Root?.Element(OpenXmlNamespaces.P + "clrMapOvr")
            ?.Element(OpenXmlNamespaces.A + "overrideClrMapping");
        if (overrideMap?.Attribute(token)?.Value is { } ovVal)
        {
            mapped = ovVal;
        }
        else
        {
            var masterMap = GetMasterColorMap(slidePart);
            if (masterMap.TryGetValue(token, out var mVal))
                mapped = mVal;
        }

        var scheme = GetThemeColors(slidePart);
        if (scheme.TryGetValue(mapped, out var hex)) return hex;
        if (scheme.TryGetValue(token, out var fallbackHex)) return fallbackHex;

        return mapped switch
        {
            "dk1" or "tx1" => "000000",
            "lt1" or "bg1" => "FFFFFF",
            _ => null
        };
    }

    private Dictionary<string, string> GetMasterColorMap(SlidePart slidePart)
    {
        if (_masterColorMap.TryGetValue(slidePart, out var cached)) return cached;
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var masterDoc = GetMasterDoc(slidePart);
        var clrMap = masterDoc?.Root?.Element(OpenXmlNamespaces.P + "clrMap");
        if (clrMap is not null)
        {
            foreach (var attr in clrMap.Attributes())
                map[attr.Name.LocalName] = attr.Value;
        }
        _masterColorMap[slidePart] = map;
        return map;
    }

    private Dictionary<string, string> GetThemeColors(SlidePart slidePart)
    {
        if (_themeColors.TryGetValue(slidePart, out var cached)) return cached;
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var themeXml = slidePart.SlideLayoutPart?.SlideMasterPart?.ThemePart?.Theme?.OuterXml;
        if (!string.IsNullOrEmpty(themeXml))
        {
            var doc = XDocument.Parse(themeXml);
            var clrScheme = doc.Descendants(OpenXmlNamespaces.A + "clrScheme").FirstOrDefault();
            if (clrScheme is not null)
            {
                foreach (var entry in clrScheme.Elements())
                {
                    var srgb = entry.Element(OpenXmlNamespaces.A + "srgbClr")?.Attribute("val")?.Value;
                    var sys = entry.Element(OpenXmlNamespaces.A + "sysClr")?.Attribute("lastClr")?.Value;
                    var val = srgb ?? sys;
                    if (!string.IsNullOrWhiteSpace(val))
                        map[entry.Name.LocalName] = val.ToUpperInvariant();
                }
            }
        }
        _themeColors[slidePart] = map;
        return map;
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

    private static XElement? GetListStyleDefaultDefRPr(XElement shapeElement) =>
        shapeElement.Element(OpenXmlNamespaces.P + "txBody")
            ?.Element(OpenXmlNamespaces.A + "lstStyle")
            ?.Element(OpenXmlNamespaces.A + "defPPr")
            ?.Element(OpenXmlNamespaces.A + "defRPr");

    private XDocument? GetLayoutDoc(SlidePart slidePart)
    {
        if (!_layoutDocs.TryGetValue(slidePart, out var doc))
        {
            doc = slidePart.SlideLayoutPart?.SlideLayout is { } layout
                ? XDocument.Parse(layout.OuterXml)
                : null;
            _layoutDocs[slidePart] = doc;
        }
        return doc;
    }

    private XDocument? GetMasterDoc(SlidePart slidePart)
    {
        if (!_masterDocs.TryGetValue(slidePart, out var doc))
        {
            doc = slidePart.SlideLayoutPart?.SlideMasterPart?.SlideMaster is { } master
                ? XDocument.Parse(master.OuterXml)
                : null;
            _masterDocs[slidePart] = doc;
        }
        return doc;
    }

    private XElement? GetLayoutPlaceholderDefRPr(SlidePart slidePart, string? phType, string? phIdx, int lvl)
    {
        if (string.IsNullOrEmpty(phType) && string.IsNullOrEmpty(phIdx)) return null;
        var doc = GetLayoutDoc(slidePart);
        if (doc is null) return null;

        var matchingShape = FindMatchingPlaceholder(doc, phType, phIdx);
        return matchingShape is not null
            ? GetListStyleDefRPr(matchingShape, lvl) ?? GetListStyleDefaultDefRPr(matchingShape)
            : null;
    }

    private XElement? GetMasterPlaceholderDefRPr(SlidePart slidePart, string? phType, string? phIdx, int lvl)
    {
        if (string.IsNullOrEmpty(phType) && string.IsNullOrEmpty(phIdx)) return null;
        var doc = GetMasterDoc(slidePart);
        if (doc is null) return null;

        var matchingShape = FindMatchingPlaceholder(doc, phType, phIdx);
        return matchingShape is not null
            ? GetListStyleDefRPr(matchingShape, lvl) ?? GetListStyleDefaultDefRPr(matchingShape)
            : null;
    }

    private static XElement? FindMatchingPlaceholder(XDocument doc, string? phType, string? phIdx)
    {
        var shapes = doc.Descendants(OpenXmlNamespaces.P + "sp").ToList();
        if (!string.IsNullOrEmpty(phIdx))
        {
            var byIdx = shapes.FirstOrDefault(sp => SlideRoleClassifier.GetPlaceholderIndex(sp) == phIdx);
            if (byIdx is not null) return byIdx;
        }
        if (!string.IsNullOrEmpty(phType))
        {
            return shapes.FirstOrDefault(sp => SlideRoleClassifier.GetPlaceholderType(sp) == phType);
        }
        return null;
    }

    private XElement? GetMasterStyleDefRPr(SlidePart slidePart, string? phType, int lvl)
    {
        var doc = GetMasterDoc(slidePart);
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

    private XElement? GetPresentationDefaultDefRPr(SlidePart slidePart, int lvl)
    {
        if (!_presDocLoaded)
        {
            _presDocLoaded = true;
            var presXml = (slidePart.OpenXmlPackage as PresentationDocument)?.PresentationPart?.Presentation?.OuterXml;
            _presDoc = !string.IsNullOrEmpty(presXml) ? XDocument.Parse(presXml) : null;
        }
        if (_presDoc is null) return null;

        var defTextStyle = _presDoc.Root?.Element(OpenXmlNamespaces.P + "defaultTextStyle");
        if (defTextStyle is null) return null;

        var lvlTag = $"lvl{Math.Clamp(lvl + 1, 1, 9)}pPr";
        return defTextStyle.Element(OpenXmlNamespaces.A + lvlTag)?.Element(OpenXmlNamespaces.A + "defRPr")
            ?? defTextStyle.Element(OpenXmlNamespaces.A + "defPPr")?.Element(OpenXmlNamespaces.A + "defRPr");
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

        static string? ResolveEastAsianThemeFont(XElement? bucket)
        {
            var ea = bucket?.Element(OpenXmlNamespaces.A + "ea")?.Attribute("typeface")?.Value;
            if (!string.IsNullOrWhiteSpace(ea)) return ea;
            // In Chinese Office themes, <a:ea typeface=""/> is frequently empty while <a:font script="Hans" typeface="..."/> holds the real CJK font.
            return bucket?.Elements(OpenXmlNamespaces.A + "font")
                .FirstOrDefault(f => string.Equals(f.Attribute("script")?.Value, "Hans", StringComparison.OrdinalIgnoreCase))
                ?.Attribute("typeface")?.Value;
        }

        var resolved = new ThemeFonts(
            major?.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value,
            ResolveEastAsianThemeFont(major),
            minor?.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value,
            ResolveEastAsianThemeFont(minor));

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
