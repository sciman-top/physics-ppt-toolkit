using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Engine;
using PptKit.Core.Model;
using PptKit.Core.Spec;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace PptKit.Core.OpenXml;

public sealed record BrandSlideAction(
    int SlideNumber,
    string Role,
    IReadOnlyList<string> Actions);

public sealed record BrandRefreshReport(
    string SourcePath,
    string SourceSha256,
    string OutputPath,
    string OutputSha256,
    DateTimeOffset GeneratedAt,
    int SlideCount,
    int ModifiedSlides,
    bool OpenXmlValid,
    IReadOnlyList<BrandSlideAction> Slides);

public static class BrandRefreshProcessor
{
    private const double EmuPerPoint = 12700.0;
    private const int DividerFontSizePt = 80;
    private const int DividerMinFontSizePt = 56;
    private const int DividerSideMarginPt = 24;
    private const int DefaultIconDiameterPt = 56;

    // Sanctioned special-page palette (matches Apply-PptxBrandVisualRefresh.ps1)
    private const string HexWhite = "FFFFFF";
    private const string HexGold = "FFD966";
    private const string HexSubtitle = "EAF2FB";
    private const string HexSecondary = "D6E4F0";
    private const string HexLink = "9DC3E6";
    private const string HexInfoValue = "F2F7FC";
    private const string HexKeepYellow = "FFD966";

    private static readonly Regex LegacyBrandRegex = new(@"sciman|逸居", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex DividerRedRegex = new(@"^(第[0-9０-９一二三四五六七八九十]+课时|拓展)$", RegexOptions.Compiled);
    private static readonly Regex CoverMetaSkipRegex = new(@"知乎|公众号|Q群|http|群号", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public static BrandRefreshReport Apply(
        PhysicsPptSpecBundle spec,
        string sourcePath,
        string outputPath,
        string? assetsDir = null)
    {
        var fullSource = Path.GetFullPath(sourcePath);
        var fullOutput = Path.GetFullPath(outputPath);
        if (!File.Exists(fullSource))
            throw new FileNotFoundException($"Source PPTX not found: {fullSource}");
        if (string.Equals(fullSource, fullOutput, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("OutputPath must differ from SourcePath; source PPTX is never modified in place.");

        var resolvedAssets = string.IsNullOrWhiteSpace(assetsDir)
            ? Path.Combine(spec.RepoRoot, "assets", "brand")
            : Path.GetFullPath(assetsDir);

        var bgPath = Path.Combine(resolvedAssets, "bg-16x9.jpg");
        var iconShadowPath = Path.Combine(resolvedAssets, "sciman-icon-shadow.png");
        var iconWatermarkPath = Path.Combine(resolvedAssets, "sciman-icon-watermark.png");

        foreach (var req in new[] { bgPath, iconShadowPath, iconWatermarkPath })
        {
            if (!File.Exists(req))
                throw new FileNotFoundException($"Required brand asset not found: {req}");
        }

        var outDir = Path.GetDirectoryName(fullOutput);
        if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
            Directory.CreateDirectory(outDir);

        var sourceSha = PptKitEngine.ComputeSha256Hex(fullSource);
        File.Copy(fullSource, fullOutput, overwrite: true);

        var dividerRedHex = StripHash(spec.Style.Colors.EmphasisRed);
        var dividerBlueHex = StripHash(spec.Style.Colors.SectionTitle);

        var slideActions = new List<BrandSlideAction>();
        var modifiedSlides = 0;
        var slideCount = 0;

        using (var doc = PresentationDocument.Open(fullOutput, true))
        {
            var presPart = doc.PresentationPart
                ?? throw new InvalidDataException($"PresentationPart missing in {fullOutput}");
            var sldSz = presPart.Presentation?.SlideSize;
            var slideW = (sldSz?.Cx?.Value ?? 12192000L) / EmuPerPoint;
            var slideH = (sldSz?.Cy?.Value ?? 6858000L) / EmuPerPoint;

            var slideParts = SlideRoleClassifier.GetSlidePartsInPresentationOrder(presPart);
            slideCount = slideParts.Count;

            for (var i = 0; i < slideParts.Count; i++)
            {
                var slideNo = i + 1;
                var slidePart = slideParts[i];
                var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
                var role = SlideRoleClassifier.ClassifySlide(xdoc, slideNo);
                var actions = new List<string>();
                var changed = false;

                switch (role)
                {
                    case SlideRole.Content:
                    case SlideRole.Video:
                    {
                        var removed = RemoveStaleBrandIcons(xdoc, slideW, onlyNamed: false, actions);
                        if (removed > 0) changed = true;
                        else actions.Add("NoIcon (content/video page, by design)");
                        break;
                    }
                    case SlideRole.Blank:
                    {
                        actions.Add("Unchanged (original blank page)");
                        break;
                    }
                    case SlideRole.Divider:
                    {
                        AddBrandIcon(slidePart, xdoc, slideW, slideH, iconShadowPath, iconWatermarkPath, DefaultIconDiameterPt, actions);
                        StyleDividerSlide(xdoc, slideW, slideH, dividerRedHex, dividerBlueHex, actions);
                        changed = true;
                        break;
                    }
                    case SlideRole.Cover:
                    case SlideRole.End:
                    case SlideRole.Resource:
                    case SlideRole.LinkHub:
                    {
                        SetSlideBackgroundImage(slidePart, xdoc, bgPath, actions);
                        RemoveStaleBrandIcons(xdoc, slideW, onlyNamed: false, actions);
                        StyleSpecialSlideText(xdoc, role, slideW, actions);
                        changed = true;
                        break;
                    }
                }

                if (changed)
                {
                    slidePart.Slide = new DocumentFormat.OpenXml.Presentation.Slide(xdoc.ToString(SaveOptions.DisableFormatting));
                    slidePart.Slide.Save();
                    modifiedSlides++;
                }

                slideActions.Add(new BrandSlideAction(slideNo, role.ToString(), actions));
            }

            doc.Save();
        }

        // Independent post-save reopen validation
        var engine = new PptKitEngine(spec);
        var validCheck = engine.Lint(fullOutput, new HashSet<string>(StringComparer.Ordinal) { "PACKAGE.OPENXML.VALID" });
        var openXmlValid = validCheck.StrictPassed && validCheck.SlideCount == slideCount;
        var outSha = PptKitEngine.ComputeSha256Hex(fullOutput);

        return new BrandRefreshReport(
            fullSource,
            sourceSha,
            fullOutput,
            outSha,
            DateTimeOffset.Now,
            slideCount,
            modifiedSlides,
            openXmlValid,
            slideActions);
    }

    private static int RemoveStaleBrandIcons(XDocument xdoc, double slideW, bool onlyNamed, List<string> actions)
    {
        var spTree = xdoc.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
        if (spTree is null) return 0;

        var toRemove = new List<XElement>();
        foreach (var el in spTree.Elements())
        {
            if (el.Name != OpenXmlNamespaces.P + "pic" && el.Name != OpenXmlNamespaces.P + "sp") continue;
            var cNvPr = el.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault();
            var name = cNvPr?.Attribute("name")?.Value ?? string.Empty;
            var descr = cNvPr?.Attribute("descr")?.Value ?? string.Empty;

            if (string.Equals(name, "sciman-brand-icon", StringComparison.OrdinalIgnoreCase))
            {
                toRemove.Add(el);
                continue;
            }
            if (onlyNamed) continue;

            var text = string.Concat(el.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value));
            var isBrandNamed = LegacyBrandRegex.IsMatch(name) || LegacyBrandRegex.IsMatch(descr) || LegacyBrandRegex.IsMatch(text);
            if (!isBrandNamed) continue;

            var xfrm = el.Descendants(OpenXmlNamespaces.A + "xfrm").FirstOrDefault();
            if (TryGetBoundsPt(xfrm, out var left, out var top, out var width, out var height))
            {
                if (left > slideW - 110 && top < 95 && width < 150 && height < 150)
                {
                    toRemove.Add(el);
                }
            }
            else if (name.Contains("BrandIcon", StringComparison.OrdinalIgnoreCase)
                  || name.Contains("sciman-icon", StringComparison.OrdinalIgnoreCase))
            {
                toRemove.Add(el);
            }
        }

        foreach (var el in toRemove)
        {
            var n = el.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault()?.Attribute("name")?.Value ?? el.Name.LocalName;
            el.Remove();
            actions.Add($"RemovedLegacyIcon '{n}'");
        }

        return toRemove.Count;
    }

    private static void SetSlideBackgroundImage(SlidePart slidePart, XDocument xdoc, string imagePath, List<string> actions)
    {
        var cSld = xdoc.Root?.Element(OpenXmlNamespaces.P + "cSld");
        if (cSld is null) return;

        var imgPart = slidePart.AddImagePart(ImagePartType.Jpeg);
        using (var fs = File.OpenRead(imagePath))
        {
            imgPart.FeedData(fs);
        }
        var relId = slidePart.GetIdOfPart(imgPart);

        cSld.Element(OpenXmlNamespaces.P + "bg")?.Remove();
        var bgEl = new XElement(OpenXmlNamespaces.P + "bg",
            new XElement(OpenXmlNamespaces.P + "bgPr",
                new XElement(OpenXmlNamespaces.A + "blipFill",
                    new XAttribute("dpi", "0"),
                    new XAttribute("rotWithShape", "1"),
                    new XElement(OpenXmlNamespaces.A + "blip",
                        new XAttribute(OpenXmlNamespaces.R + "embed", relId)),
                    new XElement(OpenXmlNamespaces.A + "stretch",
                        new XElement(OpenXmlNamespaces.A + "fillRect"))),
                new XElement(OpenXmlNamespaces.A + "effectLst")));

        cSld.AddFirst(bgEl);
        actions.Add("BackgroundImage(OpenXML)");
    }

    private static void AddBrandIcon(
        SlidePart slidePart,
        XDocument xdoc,
        double slideW,
        double slideH,
        string iconShadowPath,
        string iconWatermarkPath,
        int diameterPt,
        List<string> actions)
    {
        var spTree = xdoc.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
        if (spTree is null) return;

        // Idempotent cleanup of prior generated icon before placement.
        RemoveStaleBrandIcons(xdoc, slideW, onlyNamed: true, actions);

        var pictureSizePt = Math.Round(diameterPt * 1280.0 / 1024.0);
        var edgePaddingPt = Math.Round(pictureSizePt * 0.1);
        var leftPt = Math.Round(slideW - 14.0 - pictureSizePt + edgePaddingPt);
        var topPt = 14.0 - edgePaddingPt;

        var occupied = IsZoneOccupied(spTree, slideW, slideH, leftPt, topPt, slideW, topPt + pictureSizePt);
        var chosenPath = occupied ? iconWatermarkPath : iconShadowPath;

        var imgPart = slidePart.AddImagePart(ImagePartType.Png);
        using (var fs = File.OpenRead(chosenPath))
        {
            imgPart.FeedData(fs);
        }
        var relId = slidePart.GetIdOfPart(imgPart);

        var nextId = GetNextShapeId(spTree);
        var picEl = new XElement(OpenXmlNamespaces.P + "pic",
            new XElement(OpenXmlNamespaces.P + "nvPicPr",
                new XElement(OpenXmlNamespaces.P + "cNvPr",
                    new XAttribute("id", nextId.ToString()),
                    new XAttribute("name", "sciman-brand-icon")),
                new XElement(OpenXmlNamespaces.P + "cNvPicPr",
                    new XElement(OpenXmlNamespaces.A + "picLocks", new XAttribute("noChangeAspect", "1"))),
                new XElement(OpenXmlNamespaces.P + "nvPr")),
            new XElement(OpenXmlNamespaces.P + "blipFill",
                new XElement(OpenXmlNamespaces.A + "blip", new XAttribute(OpenXmlNamespaces.R + "embed", relId)),
                new XElement(OpenXmlNamespaces.A + "stretch", new XElement(OpenXmlNamespaces.A + "fillRect"))),
            new XElement(OpenXmlNamespaces.P + "spPr",
                new XElement(OpenXmlNamespaces.A + "xfrm",
                    new XElement(OpenXmlNamespaces.A + "off",
                        new XAttribute("x", ToEmu(leftPt)),
                        new XAttribute("y", ToEmu(topPt))),
                    new XElement(OpenXmlNamespaces.A + "ext",
                        new XAttribute("cx", ToEmu(pictureSizePt)),
                        new XAttribute("cy", ToEmu(pictureSizePt)))),
                new XElement(OpenXmlNamespaces.A + "prstGeom",
                    new XAttribute("prst", "rect"),
                    new XElement(OpenXmlNamespaces.A + "avLst"))));

        spTree.Add(picEl);
        actions.Add(occupied ? "IconAdded(watermark, zone occupied)" : "IconAdded(OpenXML)");
    }

    private static void StyleDividerSlide(
        XDocument xdoc,
        double slideW,
        double slideH,
        string dividerRedHex,
        string dividerBlueHex,
        List<string> actions)
    {
        var spTree = xdoc.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
        if (spTree is null) return;

        var styledCount = 0;
        foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
        {
            var paragraphs = sp.Descendants(OpenXmlNamespaces.A + "p")
                .Where(p => !string.IsNullOrWhiteSpace(string.Concat(p.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value))))
                .ToList();
            if (paragraphs.Count == 0) continue;

            // Estimate widest line in character width units (CJK ~ 1.0 em, ASCII ~ 0.6 em)
            var maxLineUnits = paragraphs
                .Select(p =>
                {
                    var line = string.Concat(p.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value)).Trim();
                    return line.Sum(c => c > 127 ? 1.0 : 0.62);
                })
                .DefaultIfEmpty(1.0)
                .Max();

            var availableWidth = slideW - 2.0 * DividerSideMarginPt;
            var fontSize = (double)DividerFontSizePt;
            while (fontSize > DividerMinFontSizePt && (maxLineUnits * fontSize + 28.0) > availableWidth)
            {
                fontSize = Math.Max(DividerMinFontSizePt, fontSize - 2.0);
            }
            var szCentiPt = (int)Math.Round(fontSize * 100.0);

            foreach (var p in paragraphs)
            {
                var paraText = string.Concat(p.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value)).Trim();
                var hex = DividerRedRegex.IsMatch(paraText) ? dividerRedHex : dividerBlueHex;
                SetParagraphAlignment(p, "ctr");
                foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                {
                    ApplyRunLook(run, hex, szCentiPt, bold: true, eaFont: "华文行楷", latinFont: "华文行楷");
                }
            }

            // Center the divider text box cleanly within the slide safe area
            var bodyPr = sp.Element(OpenXmlNamespaces.P + "txBody")?.Element(OpenXmlNamespaces.A + "bodyPr");
            if (bodyPr is not null)
            {
                bodyPr.SetAttributeValue("anchor", "ctr");
                bodyPr.SetAttributeValue("wrap", "square");
            }

            var boxWidth = Math.Min(availableWidth, Math.Max(320.0, maxLineUnits * fontSize + 40.0));
            var boxHeight = Math.Min(slideH - 60.0, Math.Max(110.0, paragraphs.Count * fontSize * 1.38 + 24.0));
            var boxLeft = Math.Round((slideW - boxWidth) / 2.0, 1);
            var boxTop = Math.Round((slideH - boxHeight) / 2.0, 1);
            SetShapeBoundsPt(sp, boxLeft, boxTop, boxWidth, boxHeight);

            styledCount++;
        }

        if (styledCount > 0)
            actions.Add($"DividerUnified x{styledCount} (华文行楷 56-80pt 规范色 双居中)");
    }

    private static void StyleSpecialSlideText(XDocument xdoc, SlideRole role, double slideW, List<string> actions)
    {
        var spTree = xdoc.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
        if (spTree is null) return;

        var styled = 0;
        foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
        {
            foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
            {
                var trimmed = string.Concat(p.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value)).Trim();
                if (string.IsNullOrEmpty(trimmed)) continue;

                var runs = p.Elements(OpenXmlNamespaces.A + "r").ToList();
                if (runs.Count == 0) continue;

                switch (role)
                {
                    case SlideRole.Cover:
                    {
                        if (trimmed == "比热容")
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexGold, null, null, null, null);
                        }
                        else if (trimmed == "广州番禺王耀强")
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexSubtitle, null, null, null, null);
                        }
                        else if (trimmed.Length <= 16 && !CoverMetaSkipRegex.IsMatch(trimmed))
                        {
                            var titleSize = Math.Min(68, Math.Max(52, (int)Math.Round(0.36 * slideW / Math.Max(1, trimmed.Length))));
                            foreach (var r in runs) ApplyRunLook(r, HexGold, titleSize * 100, bold: true, eaFont: null, latinFont: null);
                        }
                        else
                        {
                            SetParagraphAlignment(p, "l");
                            // Preserve two-tone split if already split across runs; otherwise use info-value readability on dark bg.
                            var seenSep = false;
                            foreach (var r in runs)
                            {
                                var t = r.Element(OpenXmlNamespaces.A + "t")?.Value ?? string.Empty;
                                if (!seenSep && (t.Contains('：') || t.Contains(':')))
                                {
                                    ApplyRunLook(r, HexGold, 2400, bold: true, eaFont: "华文行楷", latinFont: "Consolas");
                                    seenSep = true;
                                }
                                else
                                {
                                    ApplyRunLook(r, seenSep ? HexInfoValue : HexSecondary, 2400, bold: false, eaFont: "华文行楷", latinFont: "Consolas");
                                }
                            }
                        }
                        styled++;
                        break;
                    }
                    case SlideRole.End:
                    {
                        if (string.Equals(trimmed, "END", StringComparison.OrdinalIgnoreCase))
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexGold, null, bold: true, eaFont: "Georgia", latinFont: "Georgia");
                        }
                        else if (trimmed.StartsWith("http", StringComparison.OrdinalIgnoreCase))
                        {
                            SetParagraphAlignment(p, "l");
                            foreach (var r in runs) ApplyRunLook(r, HexLink, 1800, bold: false, eaFont: "楷体", latinFont: "Consolas");
                        }
                        else
                        {
                            SetParagraphAlignment(p, "l");
                            foreach (var r in runs)
                            {
                                var t = r.Element(OpenXmlNamespaces.A + "t")?.Value ?? string.Empty;
                                var hex = t.Contains("禁止", StringComparison.Ordinal) ? HexKeepYellow : HexWhite;
                                ApplyRunLook(r, hex, 2400, bold: true, eaFont: "楷体", latinFont: null);
                            }
                        }
                        styled++;
                        break;
                    }
                    case SlideRole.Resource:
                    {
                        if (trimmed.StartsWith("课件下载地址", StringComparison.Ordinal))
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexGold, null, bold: true, eaFont: "华文行楷", latinFont: null);
                        }
                        else if (trimmed.StartsWith("百度网盘", StringComparison.Ordinal)
                              || trimmed.StartsWith("阿里云盘", StringComparison.Ordinal)
                              || trimmed.StartsWith("夸克网盘", StringComparison.Ordinal))
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexWhite, 2800, bold: true, eaFont: "华文行楷", latinFont: null);
                        }
                        else if (trimmed.StartsWith("http", StringComparison.OrdinalIgnoreCase))
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexLink, 1800, bold: false, eaFont: null, latinFont: "Consolas");
                        }
                        else if (trimmed.Contains('【') || trimmed.Contains("加群方法", StringComparison.Ordinal) || trimmed.Contains("知乎", StringComparison.Ordinal))
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexSecondary, 2400, bold: false, eaFont: "楷体", latinFont: null);
                        }
                        else
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexWhite, null, bold: false, eaFont: "楷体", latinFont: null);
                        }
                        styled++;
                        break;
                    }
                    case SlideRole.LinkHub:
                    {
                        if (trimmed.StartsWith("网盘群", StringComparison.Ordinal))
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexGold, null, bold: true, eaFont: "华文行楷", latinFont: null);
                        }
                        else if (Regex.IsMatch(trimmed, @"^[0-9０-９]{5,}"))
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexLink, null, bold: false, eaFont: null, latinFont: "Consolas");
                        }
                        else
                        {
                            foreach (var r in runs) ApplyRunLook(r, HexWhite, null, bold: false, eaFont: "楷体", latinFont: null);
                        }
                        styled++;
                        break;
                    }
                }
            }
        }

        if (styled > 0)
            actions.Add($"TextRestyled({role}) x{styled}");
    }

    private static void ApplyRunLook(XElement run, string? colorHex, int? szCentiPt, bool? bold, string? eaFont, string? latinFont)
    {
        var rPr = run.Element(OpenXmlNamespaces.A + "rPr");
        if (rPr is null)
        {
            rPr = new XElement(OpenXmlNamespaces.A + "rPr");
            run.AddFirst(rPr);
        }

        if (szCentiPt is not null) rPr.SetAttributeValue("sz", szCentiPt.Value.ToString());
        if (bold is not null) rPr.SetAttributeValue("b", bold.Value ? "1" : "0");

        if (!string.IsNullOrWhiteSpace(colorHex))
        {
            // Schema order in CT_TextCharacterProperties: ln -> (noFill/solidFill/gradFill/blipFill/pattFill/grpFill) -> effectLst -> ...
            rPr.Elements(OpenXmlNamespaces.A + "noFill").Remove();
            rPr.Elements(OpenXmlNamespaces.A + "solidFill").Remove();
            rPr.Elements(OpenXmlNamespaces.A + "gradFill").Remove();
            var fillEl = new XElement(OpenXmlNamespaces.A + "solidFill",
                new XElement(OpenXmlNamespaces.A + "srgbClr", new XAttribute("val", colorHex)));
            var ln = rPr.Element(OpenXmlNamespaces.A + "ln");
            if (ln is not null) ln.AddAfterSelf(fillEl);
            else rPr.AddFirst(fillEl);
        }

        if (!string.IsNullOrWhiteSpace(latinFont))
            SetRPrFont(rPr, OpenXmlNamespaces.A + "latin", latinFont);
        if (!string.IsNullOrWhiteSpace(eaFont))
            SetRPrFont(rPr, OpenXmlNamespaces.A + "ea", eaFont);
    }

    private static void SetRPrFont(XElement rPr, XName elementName, string typeface)
    {
        var existing = rPr.Element(elementName);
        if (existing is not null)
        {
            existing.SetAttributeValue("typeface", typeface);
            return;
        }
        var newEl = new XElement(elementName, new XAttribute("typeface", typeface));
        if (elementName == OpenXmlNamespaces.A + "latin")
        {
            var anchor = rPr.Element(OpenXmlNamespaces.A + "ea")
                      ?? rPr.Element(OpenXmlNamespaces.A + "cs")
                      ?? rPr.Element(OpenXmlNamespaces.A + "sym")
                      ?? rPr.Element(OpenXmlNamespaces.A + "hlinkClick")
                      ?? rPr.Element(OpenXmlNamespaces.A + "hlinkMouseOver")
                      ?? rPr.Element(OpenXmlNamespaces.A + "rtl")
                      ?? rPr.Element(OpenXmlNamespaces.A + "extLst");
            if (anchor is not null) anchor.AddBeforeSelf(newEl);
            else rPr.Add(newEl);
        }
        else
        {
            var latin = rPr.Element(OpenXmlNamespaces.A + "latin");
            if (latin is not null)
            {
                latin.AddAfterSelf(newEl);
            }
            else
            {
                var anchor = rPr.Element(OpenXmlNamespaces.A + "cs")
                          ?? rPr.Element(OpenXmlNamespaces.A + "sym")
                          ?? rPr.Element(OpenXmlNamespaces.A + "hlinkClick")
                          ?? rPr.Element(OpenXmlNamespaces.A + "hlinkMouseOver")
                          ?? rPr.Element(OpenXmlNamespaces.A + "rtl")
                          ?? rPr.Element(OpenXmlNamespaces.A + "extLst");
                if (anchor is not null) anchor.AddBeforeSelf(newEl);
                else rPr.Add(newEl);
            }
        }
    }

    private static void SetParagraphAlignment(XElement p, string algn)
    {
        var pPr = p.Element(OpenXmlNamespaces.A + "pPr");
        if (pPr is null)
        {
            pPr = new XElement(OpenXmlNamespaces.A + "pPr");
            p.AddFirst(pPr);
        }
        pPr.SetAttributeValue("algn", algn);
    }

    private static void SetShapeBoundsPt(XElement sp, double leftPt, double topPt, double widthPt, double heightPt)
    {
        var spPr = sp.Element(OpenXmlNamespaces.P + "spPr");
        if (spPr is null) return;
        var xfrm = spPr.Element(OpenXmlNamespaces.A + "xfrm");
        if (xfrm is null)
        {
            xfrm = new XElement(OpenXmlNamespaces.A + "xfrm");
            spPr.AddFirst(xfrm);
        }
        var off = xfrm.Element(OpenXmlNamespaces.A + "off");
        if (off is null)
        {
            off = new XElement(OpenXmlNamespaces.A + "off");
            xfrm.AddFirst(off);
        }
        off.SetAttributeValue("x", ToEmu(leftPt));
        off.SetAttributeValue("y", ToEmu(topPt));

        var ext = xfrm.Element(OpenXmlNamespaces.A + "ext");
        if (ext is null)
        {
            ext = new XElement(OpenXmlNamespaces.A + "ext");
            off.AddAfterSelf(ext);
        }
        ext.SetAttributeValue("cx", ToEmu(widthPt));
        ext.SetAttributeValue("cy", ToEmu(heightPt));
    }

    private static bool IsZoneOccupied(XElement spTree, double slideW, double slideH, double zl, double zt, double zr, double zb)
    {
        var slideArea = slideW * slideH;
        foreach (var el in spTree.Elements())
        {
            if (el.Name != OpenXmlNamespaces.P + "sp" && el.Name != OpenXmlNamespaces.P + "pic" && el.Name != OpenXmlNamespaces.P + "grpSp")
                continue;
            var name = el.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault()?.Attribute("name")?.Value ?? string.Empty;
            if (string.Equals(name, "sciman-brand-icon", StringComparison.OrdinalIgnoreCase)) continue;
            if (!TryGetBoundsPt(el.Descendants(OpenXmlNamespaces.A + "xfrm").FirstOrDefault(), out var l, out var t, out var w, out var h))
                continue;
            if ((w * h) > 0.7 * slideArea) continue;
            if (l >= zr || (l + w) <= zl || t >= zb || (t + h) <= zt) continue;
            return true;
        }
        return false;
    }

    private static bool TryGetBoundsPt(XElement? xfrm, out double left, out double top, out double width, out double height)
    {
        left = top = width = height = 0;
        if (xfrm is null) return false;
        var off = xfrm.Element(OpenXmlNamespaces.A + "off");
        var ext = xfrm.Element(OpenXmlNamespaces.A + "ext");
        if (!long.TryParse(off?.Attribute("x")?.Value, out var x)
            || !long.TryParse(off?.Attribute("y")?.Value, out var y)
            || !long.TryParse(ext?.Attribute("cx")?.Value, out var cx)
            || !long.TryParse(ext?.Attribute("cy")?.Value, out var cy))
        {
            return false;
        }
        left = x / EmuPerPoint;
        top = y / EmuPerPoint;
        width = cx / EmuPerPoint;
        height = cy / EmuPerPoint;
        return true;
    }

    private static int GetNextShapeId(XElement spTree)
    {
        var maxId = 1;
        foreach (var cNvPr in spTree.Descendants(OpenXmlNamespaces.P + "cNvPr"))
        {
            if (int.TryParse(cNvPr.Attribute("id")?.Value, out var id) && id > maxId)
                maxId = id;
        }
        return maxId + 1;
    }

    private static string ToEmu(double pt) => ((long)Math.Round(pt * EmuPerPoint)).ToString();
    private static string StripHash(string hex) => hex.Trim().TrimStart('#').ToUpperInvariant();
}
