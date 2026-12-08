using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace PptKit.Core.Rules;

public sealed class VideoSlideTextStyleRule : IPptRule
{
    public string RuleId => "SLIDE.VIDEO.TEXT_STYLE";
    private static readonly Regex CjkRegex = new(@"[\u4E00-\u9FFF]", RegexOptions.Compiled);
    private static readonly Regex LatinDigitRegex = new(@"[A-Za-z0-9]", RegexOptions.Compiled);

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        var allowedChinese = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ctx.Spec.Style.Fonts.Chinese,
            ctx.Spec.Style.Fonts.CompactChinese
        };
        var allowedLatin = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ctx.Spec.Style.Fonts.Latin,
            ctx.Spec.Style.Fonts.Chinese,
            ctx.Spec.Style.Fonts.CompactChinese,
            ctx.Spec.Style.Fonts.Math
        };

        foreach (var slide in ctx.Slides.Where(s => s.Role == SlideRole.Video))
        {
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (SlideRoleClassifier.IsFooterOrMetadataPlaceholder(sp)) { skipped++; continue; }
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);

                foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        discovered++;
                        inspected++;
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, p, run);

                        if (CjkRegex.IsMatch(text) && !string.IsNullOrWhiteSpace(style.EastAsianFont) && !allowedChinese.Contains(style.EastAsianFont))
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                ctx.Spec.Style.Fonts.Chinese, style.EastAsianFont,
                                $"Video slide Chinese text uses non-standard font '{style.EastAsianFont}'."));
                        }
                        if (LatinDigitRegex.IsMatch(text) && !string.IsNullOrWhiteSpace(style.LatinFont) && !allowedLatin.Contains(style.LatinFont))
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                ctx.Spec.Style.Fonts.Latin, style.LatinFont,
                                $"Video slide Latin/numeric text uses non-standard font '{style.LatinFont}'."));
                        }
                        if (style.Bold != true)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                "b=1 (Bold)", style.Bold is false ? "b=0" : "(default=0)",
                                "Video slide teaching text is not bold."));
                        }
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }

    public IReadOnlyList<PlannedChange> PlanFixes(AuditContext ctx, RuleDefinition def)
    {
        var changes = new List<PlannedChange>();
        var targetChinese = ctx.Spec.Style.Fonts.Chinese;
        var targetLatin = ctx.Spec.Style.Fonts.Latin;
        var allowedChinese = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { targetChinese, ctx.Spec.Style.Fonts.CompactChinese };
        var allowedLatin = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { targetLatin, targetChinese, ctx.Spec.Style.Fonts.CompactChinese, ctx.Spec.Style.Fonts.Math };

        foreach (var slide in ctx.Slides.Where(s => s.Role == SlideRole.Video))
        {
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (SlideRoleClassifier.IsFooterOrMetadataPlaceholder(sp)) continue;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);

                var paragraphs = sp.Descendants(OpenXmlNamespaces.A + "p").ToList();
                for (var pIdx = 0; pIdx < paragraphs.Count; pIdx++)
                {
                    var runs = paragraphs[pIdx].Elements(OpenXmlNamespaces.A + "r").ToList();
                    for (var rIdx = 0; rIdx < runs.Count; rIdx++)
                    {
                        var run = runs[rIdx];
                        if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, paragraphs[pIdx], run);
                        if (CjkRegex.IsMatch(text) && !string.IsNullOrWhiteSpace(style.EastAsianFont) && !allowedChinese.Contains(style.EastAsianFont))
                        {
                            changes.Add(new PlannedChange(RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/a:ea", style.EastAsianFont, targetChinese, "Normalize video slide EastAsian font."));
                        }
                        if (LatinDigitRegex.IsMatch(text) && !string.IsNullOrWhiteSpace(style.LatinFont) && !allowedLatin.Contains(style.LatinFont))
                        {
                            changes.Add(new PlannedChange(RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/a:latin", style.LatinFont, targetLatin, "Normalize video slide Latin font."));
                        }
                        if (style.Bold != true)
                        {
                            changes.Add(new PlannedChange(RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/@b", style.Bold is false ? "0" : "(default=0)", "1", "Set bold on video slide teaching text."));
                        }
                    }
                }
            }
        }
        return changes;
    }

    public int ApplyFixes(PresentationDocument doc, IReadOnlyList<PlannedChange> plannedForRule, PhysicsPptSpecBundle spec)
    {
        if (plannedForRule.Count == 0) return 0;
        var bySlide = plannedForRule.GroupBy(c => c.SlideNumber).ToDictionary(g => g.Key, g => g.ToList());
        var slideParts = SlideRoleClassifier.GetSlidePartsInPresentationOrder(doc.PresentationPart);
        var applied = 0;

        for (var i = 0; i < slideParts.Count; i++)
        {
            var slideNo = i + 1;
            if (!bySlide.TryGetValue(slideNo, out var slideChanges)) continue;

            var slidePart = slideParts[i];
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
            var changed = false;

            foreach (var ch in slideChanges)
            {
                var spTree = xdoc.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
                var sp = spTree?.Elements(OpenXmlNamespaces.P + "sp")
                    .FirstOrDefault(s => s.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault()?.Attribute("id")?.Value == ch.ShapeId);
                if (sp is null || ch.ParagraphIndex is null || ch.RunIndex is null) continue;

                var paragraphs = sp.Descendants(OpenXmlNamespaces.A + "p").ToList();
                if (ch.ParagraphIndex >= paragraphs.Count) continue;
                var runs = paragraphs[ch.ParagraphIndex.Value].Elements(OpenXmlNamespaces.A + "r").ToList();
                if (ch.RunIndex >= runs.Count) continue;

                var run = runs[ch.RunIndex.Value];
                var rPr = run.Element(OpenXmlNamespaces.A + "rPr");
                if (rPr is null)
                {
                    rPr = new XElement(OpenXmlNamespaces.A + "rPr");
                    run.AddFirst(rPr);
                }

                if (ch.Property == "a:rPr/@b")
                {
                    rPr.SetAttributeValue("b", "1");
                    paragraphs[ch.ParagraphIndex.Value].Element(OpenXmlNamespaces.A + "endParaRPr")?.SetAttributeValue("b", "1");
                    changed = true;
                    applied++;
                }
                else if (ch.Property == "a:rPr/a:ea")
                {
                    SetFontChild(rPr, OpenXmlNamespaces.A + "ea", ch.After);
                    changed = true;
                    applied++;
                }
                else if (ch.Property == "a:rPr/a:latin")
                {
                    SetFontChild(rPr, OpenXmlNamespaces.A + "latin", ch.After);
                    changed = true;
                    applied++;
                }
            }

            if (changed)
            {
                slidePart.Slide = new DocumentFormat.OpenXml.Presentation.Slide(xdoc.ToString(SaveOptions.DisableFormatting));
                slidePart.Slide.Save();
            }
        }
        return applied;
    }

    internal static void SetFontChild(XElement rPr, XName elementName, string typeface)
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
            if (latin is not null) latin.AddAfterSelf(newEl);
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
}

public sealed class TitleSizeRangeRule : IPptRule
{
    public string RuleId => "TEXT.TITLE.SIZE_RANGE";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;
        var target = ctx.Spec.Style.FontSizes.Title1;
        var minAcceptable = target - 2.0; // 44 pt
        var maxAcceptable = target + 2.0; // 48 pt

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) { skipped++; continue; }
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (SlideRoleClassifier.GetPlaceholderType(sp) != "title") continue;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;
                        discovered++;
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, p, run);
                        if (style.FontSizePt is null) continue;
                        inspected++;
                        var sz = style.FontSizePt.Value;
                        if (sz < minAcceptable - 0.05 || sz > maxAcceptable + 0.05)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                $"{minAcceptable:F0}–{maxAcceptable:F0} pt (target {target:F0} pt)",
                                $"{sz:F1} pt",
                                $"Slide title size {sz:F1} pt is outside acceptable range ({minAcceptable:F0}–{maxAcceptable:F0} pt)."));
                        }
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class ColorContrastRule : IPptRule
{
    public string RuleId => "STYLE.COLOR.CONTRAST";
    private const double MinLargeTextContrast = 3.0;

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) { skipped++; continue; }
            var slideBgHex = ctx.StyleResolver.ResolveSlideBackgroundHex(slide.SlidePart, slide.Document);
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (SlideRoleClassifier.IsFooterOrMetadataPlaceholder(sp)) { skipped++; continue; }
                var shapeBgHex = ctx.StyleResolver.ResolveShapeFillHex(slide.SlidePart, slide.Document, sp) ?? slideBgHex;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);

                foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        discovered++;
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, p, run);
                        var fgHex = style.ColorHex?.TrimStart('#');
                        if (string.IsNullOrWhiteSpace(fgHex)) continue;
                        inspected++;

                        var ratio = EffectiveStyleResolver.ComputeContrastRatio(fgHex, shapeBgHex);
                        if (ratio < MinLargeTextContrast)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                $">= {MinLargeTextContrast:F1}:1 WCAG contrast",
                                $"{ratio:F2}:1 (#{fgHex} on #{shapeBgHex})",
                                $"Low text contrast on '{(text.Trim().Length > 16 ? text.Trim()[..16] + "..." : text.Trim())}'."));
                        }
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class TableReadabilityRule : IPptRule
{
    public string RuleId => "TABLE.READABILITY";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;
        var minPt = ctx.Spec.Style.FontSizes.Minimum;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) { skipped++; continue; }
            var tables = slide.Document.Descendants(OpenXmlNamespaces.A + "tbl").ToList();
            if (tables.Count == 0) continue;

            var tIdx = 0;
            foreach (var tbl in tables)
            {
                tIdx++;
                var frame = tbl.Ancestors(OpenXmlNamespaces.P + "graphicFrame").FirstOrDefault();
                var (shapeId, shapeName) = frame is not null
                    ? SlideRoleClassifier.GetShapeIdentity(frame, tIdx)
                    : ($"tbl:{tIdx}", $"Table#{tIdx}");

                var rows = tbl.Elements(OpenXmlNamespaces.A + "tr").ToList();
                for (var rIdx = 0; rIdx < rows.Count; rIdx++)
                {
                    var isHeader = rIdx == 0;
                    foreach (var tc in rows[rIdx].Elements(OpenXmlNamespaces.A + "tc"))
                    {
                        foreach (var p in tc.Descendants(OpenXmlNamespaces.A + "p"))
                        {
                            foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                            {
                                var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                                if (string.IsNullOrWhiteSpace(text)) continue;

                                discovered++;
                                inspected++;
                                var rPr = run.Element(OpenXmlNamespaces.A + "rPr");
                                if (int.TryParse(rPr?.Attribute("sz")?.Value, out var centiPt) && centiPt > 0)
                                {
                                    var sz = centiPt / 100.0;
                                    if (sz < minPt - 0.05)
                                    {
                                        findings.Add(new RuleFinding(
                                            RuleId, slide.SlideNumber, shapeName, shapeId,
                                            RuleStatus.Violated, FindingSeverity.Warning,
                                            $">= {minPt} pt", $"{sz:F1} pt",
                                            $"Table cell (row {rIdx + 1}) text is smaller than {minPt} pt."));
                                    }
                                }
                                if (isHeader)
                                {
                                    var bAttr = rPr?.Attribute("b")?.Value;
                                    var isBold = bAttr == "1" || string.Equals(bAttr, "true", StringComparison.OrdinalIgnoreCase);
                                    if (!isBold)
                                    {
                                        findings.Add(new RuleFinding(
                                            RuleId, slide.SlideNumber, shapeName, shapeId,
                                            RuleStatus.Violated, FindingSeverity.Warning,
                                            "Header row bold (b=1)", bAttr ?? "(default=0)",
                                            $"Table header cell text '{text.Trim()}' is not bold."));
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class HighlightBoxCountLimitRule : IPptRule
{
    public string RuleId => "BOX.HIGHLIGHT.COUNT_LIMIT";
    private const int MaxBoxesPerSlide = 2;

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) { skipped++; continue; }
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            discovered++;
            inspected++;
            var count = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                if (HighlightBoxUnifiedRule.ClassifyHighlightShape(ctx.StyleResolver, slide.SlidePart, slide.Document, sp) is not null)
                    count++;
            }

            if (count > MaxBoxesPerSlide)
            {
                findings.Add(new RuleFinding(
                    RuleId, slide.SlideNumber, $"Slide {slide.SlideNumber}", null,
                    RuleStatus.Violated, FindingSeverity.Warning,
                    $"<= {MaxBoxesPerSlide} highlight boxes per slide", $"{count} highlight boxes",
                    $"Slide contains {count} highlight boxes (exceeds recommended limit of {MaxBoxesPerSlide})."));
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class SlideBackgroundConsistencyRule : IPptRule
{
    public string RuleId => "SLIDE.BACKGROUND.CONSISTENCY";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        var expectedWhite = ctx.Spec.Style.Colors.White.TrimStart('#');
        var expectedBlack = ctx.Spec.Style.Colors.Black.TrimStart('#');

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) { skipped++; continue; }
            discovered++;
            inspected++;

            var bgHex = ctx.StyleResolver.ResolveSlideBackgroundHex(slide.SlidePart, slide.Document);
            if (slide.Role == SlideRole.Video)
            {
                if (!string.Equals(bgHex, expectedBlack, StringComparison.OrdinalIgnoreCase))
                {
                    findings.Add(new RuleFinding(
                        RuleId, slide.SlideNumber, $"Slide {slide.SlideNumber}", null,
                        RuleStatus.Violated, FindingSeverity.Warning,
                        $"#{expectedBlack} (dark video slide)", $"#{bgHex}",
                        $"Video slide background is #{bgHex} instead of #{expectedBlack}."));
                }
            }
            else
            {
                if (!string.Equals(bgHex, expectedWhite, StringComparison.OrdinalIgnoreCase))
                {
                    findings.Add(new RuleFinding(
                        RuleId, slide.SlideNumber, $"Slide {slide.SlideNumber}", null,
                        RuleStatus.Violated, FindingSeverity.Warning,
                        $"#{expectedWhite} (white content slide)", $"#{bgHex}",
                        $"Content slide background is #{bgHex} instead of #{expectedWhite}."));
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}
