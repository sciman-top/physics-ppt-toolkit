using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace PptKit.Core.Rules;

public sealed class FontFamilyRule : IPptRule
{
    public string RuleId => "TEXT.FONT.FAMILY";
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

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role))
            {
                skipped++;
                continue;
            }

            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var child in spTree.Elements())
            {
                idx++;
                if (child.Name == OpenXmlNamespaces.P + "grpSp")
                {
                    discovered++;
                    skipped++;
                    var (gid, gname) = SlideRoleClassifier.GetShapeIdentity(child, idx);
                    findings.Add(new RuleFinding(
                        RuleId, slide.SlideNumber, gname, gid,
                        RuleStatus.Indeterminate, FindingSeverity.Info,
                        "Non-grouped inspection", "GroupedShape",
                        "Grouped shape skipped by default policy; requires targeted review."));
                    continue;
                }
                if (child.Name != OpenXmlNamespaces.P + "sp") continue;
                if (SlideRoleClassifier.IsFooterOrMetadataPlaceholder(child))
                {
                    skipped++;
                    continue;
                }

                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(child, idx);
                foreach (var p in child.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        discovered++;
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, child, p, run);

                        var hasCjk = CjkRegex.IsMatch(text);
                        var hasLatin = LatinDigitRegex.IsMatch(text);
                        var anyResolved = false;

                        if (hasCjk)
                        {
                            if (string.IsNullOrWhiteSpace(style.EastAsianFont))
                            {
                                findings.Add(new RuleFinding(
                                    RuleId, slide.SlideNumber, shapeName, shapeId,
                                    RuleStatus.Indeterminate, FindingSeverity.Info,
                                    ctx.Spec.Style.Fonts.Chinese, "(unresolved inherited EA font)",
                                    "EastAsian font could not be resolved from run/layout/master/theme."));
                            }
                            else
                            {
                                anyResolved = true;
                                if (!allowedChinese.Contains(style.EastAsianFont))
                                {
                                    findings.Add(new RuleFinding(
                                        RuleId, slide.SlideNumber, shapeName, shapeId,
                                        RuleStatus.Violated, FindingSeverity.Warning,
                                        ctx.Spec.Style.Fonts.Chinese, style.EastAsianFont,
                                        $"Chinese text '{Truncate(text)}' uses non-standard font '{style.EastAsianFont}'."));
                                }
                            }
                        }

                        if (hasLatin)
                        {
                            if (string.IsNullOrWhiteSpace(style.LatinFont))
                            {
                                findings.Add(new RuleFinding(
                                    RuleId, slide.SlideNumber, shapeName, shapeId,
                                    RuleStatus.Indeterminate, FindingSeverity.Info,
                                    ctx.Spec.Style.Fonts.Latin, "(unresolved inherited Latin font)",
                                    "Latin font could not be resolved from run/layout/master/theme."));
                            }
                            else
                            {
                                anyResolved = true;
                                if (!allowedLatin.Contains(style.LatinFont))
                                {
                                    findings.Add(new RuleFinding(
                                        RuleId, slide.SlideNumber, shapeName, shapeId,
                                        RuleStatus.Violated, FindingSeverity.Warning,
                                        ctx.Spec.Style.Fonts.Latin, style.LatinFont,
                                        $"Latin/numeric text '{Truncate(text)}' uses non-standard font '{style.LatinFont}'."));
                                }
                            }
                        }

                        if (anyResolved || (!hasCjk && !hasLatin))
                        {
                            inspected++;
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
        var allowedChinese = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            targetChinese,
            ctx.Spec.Style.Fonts.CompactChinese
        };
        var allowedLatin = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            targetLatin,
            targetChinese,
            ctx.Spec.Style.Fonts.CompactChinese,
            ctx.Spec.Style.Fonts.Math
        };

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) continue;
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
                        var hasCjk = CjkRegex.IsMatch(text);
                        var hasLatin = LatinDigitRegex.IsMatch(text);

                        if (hasCjk && !string.IsNullOrWhiteSpace(style.EastAsianFont) && !allowedChinese.Contains(style.EastAsianFont))
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/a:ea", style.EastAsianFont, targetChinese,
                                $"Normalize EastAsian font on '{Truncate(text)}' to '{targetChinese}'."));
                        }
                        if (hasLatin && !string.IsNullOrWhiteSpace(style.LatinFont) && !allowedLatin.Contains(style.LatinFont))
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/a:latin", style.LatinFont, targetLatin,
                                $"Normalize Latin/numeric font on '{Truncate(text)}' to '{targetLatin}'."));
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

                if (ch.Property == "a:rPr/a:ea")
                {
                    SetRPrFontElement(rPr, OpenXmlNamespaces.A + "ea", ch.After);
                    changed = true;
                    applied++;
                }
                else if (ch.Property == "a:rPr/a:latin")
                {
                    SetRPrFontElement(rPr, OpenXmlNamespaces.A + "latin", ch.After);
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

    private static void SetRPrFontElement(XElement rPr, XName elementName, string typeface)
    {
        var existing = rPr.Element(elementName);
        if (existing is not null)
        {
            existing.SetAttributeValue("typeface", typeface);
            return;
        }

        // DrawingML CT_TextCharacterProperties child order:
        // ln -> fill -> effect -> highlight -> uLnTx -> uLn -> uFillTx -> uFill -> latin -> ea -> cs -> sym -> hlinkClick -> hlinkMouseOver -> rtl -> extLst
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
        else // a:ea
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

    private static string Truncate(string s)
    {
        var t = s.Trim();
        return t.Length <= 18 ? t : t[..18] + "...";
    }
}

public sealed class FontSizeCapRule : IPptRule
{
    public string RuleId => "TEXT.FONT.SIZE_CAP";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;
        var bodyMax = ctx.Spec.Style.FontSizes.BodyMax;
        var displayMin = ctx.Spec.Style.FontSizes.DisplayTitleMin;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) { skipped++; continue; }

            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (SlideRoleClassifier.IsTitlePlaceholder(sp) || SlideRoleClassifier.IsFooterOrMetadataPlaceholder(sp))
                {
                    skipped++;
                    continue;
                }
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
                        if (style.FontSizePt is null)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Indeterminate, FindingSeverity.Info,
                                $"<= {bodyMax} pt", "(unresolved font size)",
                                "Effective font size could not be resolved from inheritance chain."));
                            continue;
                        }
                        inspected++;
                        var sz = style.FontSizePt.Value;
                        if (sz > bodyMax + 0.05 && sz < displayMin - 0.05)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                $"<= {bodyMax} pt", $"{sz:F1} pt",
                                $"Body text exceeds bodyMax ({bodyMax} pt) cap and is below displayTitleMin ({displayMin} pt)."));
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
        var bodyMax = ctx.Spec.Style.FontSizes.BodyMax;
        var displayMin = ctx.Spec.Style.FontSizes.DisplayTitleMin;
        var targetCentiPt = (int)Math.Round(bodyMax * 100.0);

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) continue;
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (SlideRoleClassifier.IsTitlePlaceholder(sp) || SlideRoleClassifier.IsFooterOrMetadataPlaceholder(sp)) continue;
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
                        if (style.FontSizePt is null) continue;
                        var sz = style.FontSizePt.Value;
                        if (sz > bodyMax + 0.05 && sz < displayMin - 0.05)
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/@sz", ((int)Math.Round(sz * 100.0)).ToString(), targetCentiPt.ToString(),
                                $"Cap body font size from {sz:F1} pt to {bodyMax:F1} pt (preserving >= {displayMin:F0} pt display titles)."));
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
                rPr.SetAttributeValue("sz", ch.After);
                changed = true;
                applied++;
            }

            if (changed)
            {
                slidePart.Slide = new DocumentFormat.OpenXml.Presentation.Slide(xdoc.ToString(SaveOptions.DisableFormatting));
                slidePart.Slide.Save();
            }
        }

        return applied;
    }
}

public sealed class FontSizeMinRule : IPptRule
{
    public string RuleId => "TEXT.FONT.SIZE_MIN";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;
        var minPt = ctx.Spec.Style.FontSizes.Minimum;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) { skipped++; continue; }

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
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, p, run);
                        if (style.FontSizePt is null) continue;
                        inspected++;
                        if (style.FontSizePt.Value < minPt - 0.05)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                $">= {minPt} pt", $"{style.FontSizePt.Value:F1} pt",
                                $"Text smaller than classroom visibility minimum ({minPt} pt)."));
                        }
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class BoldVisibilityRule : IPptRule
{
    public string RuleId => "TEXT.BOLD.VISIBILITY";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role))
            {
                skipped++;
                continue;
            }

            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var child in spTree.Elements())
            {
                idx++;
                if (child.Name == OpenXmlNamespaces.P + "grpSp")
                {
                    discovered++;
                    skipped++;
                    var (gid, gname) = SlideRoleClassifier.GetShapeIdentity(child, idx);
                    findings.Add(new RuleFinding(
                        RuleId, slide.SlideNumber, gname, gid,
                        RuleStatus.Indeterminate, FindingSeverity.Info,
                        "Non-grouped inspection", "GroupedShape",
                        "Grouped shape exempted from automatic bold enforcement; requires review."));
                    continue;
                }
                if (child.Name != OpenXmlNamespaces.P + "sp")
                {
                    // Tables (p:graphicFrame/a:tbl) are explicitly exempted by policy.
                    continue;
                }
                if (SlideRoleClassifier.IsFooterOrMetadataPlaceholder(child))
                {
                    skipped++;
                    continue;
                }

                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(child, idx);
                foreach (var p in child.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        discovered++;
                        inspected++;
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, child, p, run);
                        if (style.Bold != true)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                "b=1 (Bold)", style.Bold is false ? "b=0" : "(default=0)",
                                "Content slide non-footer text run is not bold."));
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
        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) continue;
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
                        if (style.Bold != true)
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/@b", style.Bold is false ? "0" : "(default=0)", "1",
                                "Set bold on content slide non-footer text run (preserving footer, special slide, table and group exemptions)."));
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
                rPr.SetAttributeValue("b", "1");
                var endParaRPr = paragraphs[ch.ParagraphIndex.Value].Element(OpenXmlNamespaces.A + "endParaRPr");
                endParaRPr?.SetAttributeValue("b", "1");
                changed = true;
                applied++;
            }

            if (changed)
            {
                slidePart.Slide = new DocumentFormat.OpenXml.Presentation.Slide(xdoc.ToString(SaveOptions.DisableFormatting));
                slidePart.Slide.Save();
            }
        }

        return applied;
    }
}
