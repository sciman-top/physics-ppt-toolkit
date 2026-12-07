using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Xml.Linq;

namespace PptKit.Core.Rules;

public sealed class HighlightBoxUnifiedRule : IPptRule
{
    public string RuleId => "BOX.HIGHLIGHT.UNIFIED";

    private static readonly HashSet<string> LegacyConclusionFills = new(StringComparer.OrdinalIgnoreCase)
    {
        "FFF2CC", "FFFFCC", "FFFF99", "FFFF00"
    };

    private static readonly HashSet<string> LegacyConclusionBordersOnWhite = new(StringComparer.OrdinalIgnoreCase)
    {
        "ED7D31", "FFC000", "C00000", "FF0000"
    };

    private static readonly HashSet<string> MediaTagFills = new(StringComparer.OrdinalIgnoreCase)
    {
        "FFDB93", "FFD966"
    };

    private static string? ClassifyHighlightShape(XElement sp)
    {
        // Only shapes with actual text are eligible highlight boxes (empty color swatches/diagrams stay untouched).
        var text = string.Concat(sp.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value));
        if (string.IsNullOrWhiteSpace(text)) return null;

        var spPr = sp.Element(OpenXmlNamespaces.P + "spPr");
        var fillHex = spPr?.Element(OpenXmlNamespaces.A + "solidFill")
            ?.Element(OpenXmlNamespaces.A + "srgbClr")
            ?.Attribute("val")?.Value;
        if (string.IsNullOrEmpty(fillHex)) return null;

        if (LegacyConclusionFills.Contains(fillHex)) return "Conclusion";
        if (MediaTagFills.Contains(fillHex)) return "MediaTag";
        if (fillHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase))
        {
            var borderHex = spPr?.Element(OpenXmlNamespaces.A + "ln")
                ?.Element(OpenXmlNamespaces.A + "solidFill")
                ?.Element(OpenXmlNamespaces.A + "srgbClr")
                ?.Attribute("val")?.Value;
            if (!string.IsNullOrEmpty(borderHex) && LegacyConclusionBordersOnWhite.Contains(borderHex))
                return "Conclusion";
        }
        return null;
    }

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        var targetFill = StripHash(ctx.Spec.Style.Colors.YellowFill);
        var targetBorder = StripHash(ctx.Spec.Style.Colors.YellowBorder);
        var targetChipFill = StripHash(ctx.Spec.Style.Colors.VideoYellow);
        var targetWidthEmu = (long)Math.Round(ctx.Spec.HighlightBorderWeightPt * 12700.0);
        var targetAdj = (int)Math.Round(ctx.Spec.HighlightCornerRadiusAdj * 100000.0);

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) { skipped++; continue; }
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                var boxClass = ClassifyHighlightShape(sp);
                if (boxClass is null) continue;

                var spPr = sp.Element(OpenXmlNamespaces.P + "spPr");
                var fillHex = spPr?.Element(OpenXmlNamespaces.A + "solidFill")
                    ?.Element(OpenXmlNamespaces.A + "srgbClr")
                    ?.Attribute("val")?.Value ?? string.Empty;
                var isConclusion = boxClass == "Conclusion";

                discovered++;
                inspected++;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                var expectedFill = isConclusion ? targetFill : targetChipFill;

                var issues = new List<string>();
                if (!fillHex.Equals(expectedFill, StringComparison.OrdinalIgnoreCase))
                    issues.Add($"fill=#{fillHex} (expected #{expectedFill})");

                var ln = spPr?.Element(OpenXmlNamespaces.A + "ln");
                var borderHex = ln?.Element(OpenXmlNamespaces.A + "solidFill")
                    ?.Element(OpenXmlNamespaces.A + "srgbClr")
                    ?.Attribute("val")?.Value;
                if (!string.Equals(borderHex, targetBorder, StringComparison.OrdinalIgnoreCase))
                    issues.Add($"border=#{(borderHex ?? "none")} (expected #{targetBorder})");

                var widthStr = ln?.Attribute("w")?.Value;
                if (!long.TryParse(widthStr, out var actualW) || Math.Abs(actualW - targetWidthEmu) > 3175)
                    issues.Add($"borderWeight={widthStr ?? "default"} (expected {targetWidthEmu} EMU)");

                var prstGeom = spPr?.Element(OpenXmlNamespaces.A + "prstGeom");
                var prst = prstGeom?.Attribute("prst")?.Value;
                if (!string.Equals(prst, "roundRect", StringComparison.Ordinal))
                {
                    issues.Add($"prst={prst ?? "none"} (expected roundRect)");
                }
                else
                {
                    var adjVal = prstGeom?.Element(OpenXmlNamespaces.A + "avLst")
                        ?.Elements(OpenXmlNamespaces.A + "gd")
                        .FirstOrDefault(g => g.Attribute("name")?.Value == "adj")
                        ?.Attribute("fmla")?.Value;
                    if (!string.Equals(adjVal, $"val {targetAdj}", StringComparison.Ordinal))
                        issues.Add($"adj={adjVal ?? "default"} (expected val {targetAdj})");
                }

                if (issues.Count > 0)
                {
                    findings.Add(new RuleFinding(
                        RuleId, slide.SlideNumber, shapeName, shapeId,
                        RuleStatus.Violated, FindingSeverity.Warning,
                        $"fill=#{expectedFill}, border=#{targetBorder} {ctx.Spec.HighlightBorderWeightPt}pt, roundRect adj={ctx.Spec.HighlightCornerRadiusAdj}",
                        string.Join("; ", issues),
                        "Highlight box styling diverges from unified specification."));
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }

    public IReadOnlyList<PlannedChange> PlanFixes(AuditContext ctx, RuleDefinition def)
    {
        var changes = new List<PlannedChange>();
        var targetFill = StripHash(ctx.Spec.Style.Colors.YellowFill);
        var targetBorder = StripHash(ctx.Spec.Style.Colors.YellowBorder);
        var targetChipFill = StripHash(ctx.Spec.Style.Colors.VideoYellow);
        var targetWidthEmu = (long)Math.Round(ctx.Spec.HighlightBorderWeightPt * 12700.0);
        var targetAdj = (int)Math.Round(ctx.Spec.HighlightCornerRadiusAdj * 100000.0);

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) continue;
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                var boxClass = ClassifyHighlightShape(sp);
                if (boxClass is null) continue;

                var spPr = sp.Element(OpenXmlNamespaces.P + "spPr");
                var fillHex = spPr?.Element(OpenXmlNamespaces.A + "solidFill")
                    ?.Element(OpenXmlNamespaces.A + "srgbClr")
                    ?.Attribute("val")?.Value ?? string.Empty;
                var isConclusion = boxClass == "Conclusion";

                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                var expectedFill = isConclusion ? targetFill : targetChipFill;

                var ln = spPr?.Element(OpenXmlNamespaces.A + "ln");
                var borderHex = ln?.Element(OpenXmlNamespaces.A + "solidFill")
                    ?.Element(OpenXmlNamespaces.A + "srgbClr")
                    ?.Attribute("val")?.Value;
                var widthOk = long.TryParse(ln?.Attribute("w")?.Value, out var actualW) && Math.Abs(actualW - targetWidthEmu) <= 3175;
                var prstGeom = spPr?.Element(OpenXmlNamespaces.A + "prstGeom");
                var prst = prstGeom?.Attribute("prst")?.Value;
                var adjVal = prstGeom?.Element(OpenXmlNamespaces.A + "avLst")
                    ?.Elements(OpenXmlNamespaces.A + "gd")
                    .FirstOrDefault(g => g.Attribute("name")?.Value == "adj")
                    ?.Attribute("fmla")?.Value;

                var alreadyOk = fillHex.Equals(expectedFill, StringComparison.OrdinalIgnoreCase)
                             && string.Equals(borderHex, targetBorder, StringComparison.OrdinalIgnoreCase)
                             && widthOk
                             && string.Equals(prst, "roundRect", StringComparison.Ordinal)
                             && string.Equals(adjVal, $"val {targetAdj}", StringComparison.Ordinal);

                if (!alreadyOk)
                {
                    changes.Add(new PlannedChange(
                        RuleId, slide.SlideNumber, shapeId, shapeName, null, null,
                        "a:spPr(fill,ln,prstGeom)",
                        $"fill=#{fillHex},border=#{borderHex ?? "none"},prst={prst ?? "none"}",
                        $"fill=#{expectedFill},border=#{targetBorder}@{targetWidthEmu},roundRect(val {targetAdj})",
                        "Unify highlight box fill, border, and corner radius without modifying a:xfrm."));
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

        var targetFill = StripHash(spec.Style.Colors.YellowFill);
        var targetBorder = StripHash(spec.Style.Colors.YellowBorder);
        var targetChipFill = StripHash(spec.Style.Colors.VideoYellow);
        var targetWidthEmu = (long)Math.Round(spec.HighlightBorderWeightPt * 12700.0);
        var targetAdj = (int)Math.Round(spec.HighlightCornerRadiusAdj * 100000.0);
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
                var spPr = sp?.Element(OpenXmlNamespaces.P + "spPr");
                if (spPr is null) continue;

                var oldFillHex = spPr.Element(OpenXmlNamespaces.A + "solidFill")
                    ?.Element(OpenXmlNamespaces.A + "srgbClr")
                    ?.Attribute("val")?.Value ?? string.Empty;
                var expectedFill = MediaTagFills.Contains(oldFillHex) ? targetChipFill : targetFill;

                // Update prstGeom in-place (preserving a:xfrm untouched).
                var prstGeom = spPr.Element(OpenXmlNamespaces.A + "prstGeom");
                if (prstGeom is null)
                {
                    prstGeom = new XElement(OpenXmlNamespaces.A + "prstGeom");
                    var xfrm = spPr.Element(OpenXmlNamespaces.A + "xfrm");
                    if (xfrm is not null) xfrm.AddAfterSelf(prstGeom);
                    else spPr.AddFirst(prstGeom);
                }
                prstGeom.SetAttributeValue("prst", "roundRect");
                prstGeom.RemoveNodes();
                prstGeom.Add(new XElement(OpenXmlNamespaces.A + "avLst",
                    new XElement(OpenXmlNamespaces.A + "gd",
                        new XAttribute("name", "adj"),
                        new XAttribute("fmla", $"val {targetAdj}"))));

                // Update solidFill
                var solidFill = spPr.Element(OpenXmlNamespaces.A + "solidFill");
                if (solidFill is null)
                {
                    solidFill = new XElement(OpenXmlNamespaces.A + "solidFill");
                    prstGeom.AddAfterSelf(solidFill);
                }
                solidFill.RemoveNodes();
                solidFill.Add(new XElement(OpenXmlNamespaces.A + "srgbClr", new XAttribute("val", expectedFill)));

                // Update line border (Schema order: xfrm -> prstGeom -> fill -> ln -> effectLst)
                var ln = spPr.Element(OpenXmlNamespaces.A + "ln");
                if (ln is null)
                {
                    ln = new XElement(OpenXmlNamespaces.A + "ln");
                    solidFill.AddAfterSelf(ln);
                }
                ln.SetAttributeValue("w", targetWidthEmu.ToString());
                ln.Elements(OpenXmlNamespaces.A + "noFill").Remove();
                var lnFill = ln.Element(OpenXmlNamespaces.A + "solidFill");
                if (lnFill is null)
                {
                    lnFill = new XElement(OpenXmlNamespaces.A + "solidFill");
                    ln.AddFirst(lnFill);
                }
                lnFill.RemoveNodes();
                lnFill.Add(new XElement(OpenXmlNamespaces.A + "srgbClr", new XAttribute("val", targetBorder)));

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

    private static string StripHash(string hex) => hex.Trim().TrimStart('#').ToUpperInvariant();
}

public sealed class DecorativeEffectsRule : IPptRule
{
    public string RuleId => "STYLE.DECORATIVE.EFFECTS";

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

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                discovered++;
                inspected++;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                var effectLst = sp.Element(OpenXmlNamespaces.P + "spPr")?.Element(OpenXmlNamespaces.A + "effectLst");
                if (effectLst is not null)
                {
                    var badEffects = effectLst.Elements()
                        .Where(IsForbiddenEffect)
                        .Select(e => e.Name.LocalName)
                        .ToList();

                    if (badEffects.Count > 0)
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            "no decorative shadow/glow/softEdge", string.Join(",", badEffects),
                            "Content text shape carries unnecessary decorative effects."));
                    }
                }

                foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        var runEffectLst = run.Element(OpenXmlNamespaces.A + "rPr")?.Element(OpenXmlNamespaces.A + "effectLst");
                        if (runEffectLst is null) continue;
                        var badRunEffects = runEffectLst.Elements()
                            .Where(IsForbiddenEffect)
                            .Select(e => e.Name.LocalName)
                            .ToList();
                        if (badRunEffects.Count > 0)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                "no decorative text shadow/glow/softEdge", string.Join(",", badRunEffects),
                                "Content text run carries unnecessary decorative text effects."));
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
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                var effectLst = sp.Element(OpenXmlNamespaces.P + "spPr")?.Element(OpenXmlNamespaces.A + "effectLst");
                if (effectLst is not null)
                {
                    var badEffects = effectLst.Elements()
                        .Where(IsForbiddenEffect)
                        .Select(e => e.Name.LocalName)
                        .ToList();

                    if (badEffects.Count > 0)
                    {
                        changes.Add(new PlannedChange(
                            RuleId, slide.SlideNumber, shapeId, shapeName, null, null,
                            "a:spPr/a:effectLst", string.Join(",", badEffects), "(removed)",
                            "Remove unnecessary decorative shadow/glow/softEdge effects from content shape."));
                    }
                }

                var paragraphs = sp.Descendants(OpenXmlNamespaces.A + "p").ToList();
                for (var pIdx = 0; pIdx < paragraphs.Count; pIdx++)
                {
                    var runs = paragraphs[pIdx].Elements(OpenXmlNamespaces.A + "r").ToList();
                    for (var rIdx = 0; rIdx < runs.Count; rIdx++)
                    {
                        var runEffectLst = runs[rIdx].Element(OpenXmlNamespaces.A + "rPr")?.Element(OpenXmlNamespaces.A + "effectLst");
                        if (runEffectLst is null) continue;
                        var badRunEffects = runEffectLst.Elements()
                            .Where(IsForbiddenEffect)
                            .Select(e => e.Name.LocalName)
                            .ToList();
                        if (badRunEffects.Count > 0)
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/a:effectLst", string.Join(",", badRunEffects), "(removed)",
                                "Remove unnecessary decorative text shadow/glow/softEdge effects from content run."));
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
                if (sp is null) continue;

                XElement? effectLst;
                if (ch.Property == "a:rPr/a:effectLst" && ch.ParagraphIndex is not null && ch.RunIndex is not null)
                {
                    var paragraphs = sp.Descendants(OpenXmlNamespaces.A + "p").ToList();
                    if (ch.ParagraphIndex >= paragraphs.Count) continue;
                    var runs = paragraphs[ch.ParagraphIndex.Value].Elements(OpenXmlNamespaces.A + "r").ToList();
                    if (ch.RunIndex >= runs.Count) continue;
                    effectLst = runs[ch.RunIndex.Value].Element(OpenXmlNamespaces.A + "rPr")?.Element(OpenXmlNamespaces.A + "effectLst");
                }
                else
                {
                    effectLst = sp.Element(OpenXmlNamespaces.P + "spPr")?.Element(OpenXmlNamespaces.A + "effectLst");
                }

                if (effectLst is null) continue;

                var toRemove = effectLst.Elements()
                    .Where(IsForbiddenEffect)
                    .ToList();
                if (toRemove.Count == 0) continue;

                foreach (var el in toRemove) el.Remove();
                if (!effectLst.HasElements) effectLst.Remove();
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

    private static bool IsForbiddenEffect(XElement e) =>
        e.Name == OpenXmlNamespaces.A + "outerShdw"
        || e.Name == OpenXmlNamespaces.A + "innerShdw"
        || e.Name == OpenXmlNamespaces.A + "glow"
        || e.Name == OpenXmlNamespaces.A + "softEdge";
}

public sealed class LayoutBoundsRule : IPptRule
{
    public string RuleId => "LAYOUT.BOUNDS.OUT_OF_SLIDE";
    private const double EmuPerPoint = 12700.0;

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var sldSz = ctx.Document.PresentationPart?.Presentation?.SlideSize;
        var slideW = (sldSz?.Cx?.Value ?? 12192000L) / EmuPerPoint;
        var slideH = (sldSz?.Cy?.Value ?? 6858000L) / EmuPerPoint;
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) { skipped++; continue; }
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var child in spTree.Elements())
            {
                if (child.Name != OpenXmlNamespaces.P + "sp" && child.Name != OpenXmlNamespaces.P + "pic") continue;
                idx++;
                discovered++;

                var xfrm = child.Descendants(OpenXmlNamespaces.A + "xfrm").FirstOrDefault();
                var off = xfrm?.Element(OpenXmlNamespaces.A + "off");
                var ext = xfrm?.Element(OpenXmlNamespaces.A + "ext");
                if (!long.TryParse(off?.Attribute("x")?.Value, out var xEmu)
                    || !long.TryParse(off?.Attribute("y")?.Value, out var yEmu)
                    || !long.TryParse(ext?.Attribute("cx")?.Value, out var cxEmu)
                    || !long.TryParse(ext?.Attribute("cy")?.Value, out var cyEmu)
                    || cxEmu <= 0 || cyEmu <= 0)
                {
                    skipped++;
                    continue;
                }

                inspected++;
                var left = xEmu / EmuPerPoint;
                var top = yEmu / EmuPerPoint;
                var right = left + cxEmu / EmuPerPoint;
                var bottom = top + cyEmu / EmuPerPoint;

                if (left < -2.0 || top < -2.0 || right > slideW + 2.0 || bottom > slideH + 2.0)
                {
                    var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(child, idx);
                    findings.Add(new RuleFinding(
                        RuleId, slide.SlideNumber, shapeName, shapeId,
                        RuleStatus.Violated, FindingSeverity.Warning,
                        $"within (0,0,{slideW:F1},{slideH:F1}) pt",
                        $"({left:F1},{top:F1},{right:F1},{bottom:F1}) pt",
                        "Shape bounds extend outside slide canvas."));
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class LayoutPictureOverlapRule : IPptRule
{
    public string RuleId => "LAYOUT.OVERLAP.PICTURE_COVERS_TEXT";
    private const double EmuPerPoint = 12700.0;

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;

        foreach (var slide in ctx.Slides)
        {
            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var animatedIds = slide.Document.Descendants(OpenXmlNamespaces.P + "timing")
                .Descendants(OpenXmlNamespaces.P + "spTgt")
                .Select(t => t.Attribute("spid")?.Value)
                .Where(s => !string.IsNullOrEmpty(s))
                .ToHashSet(StringComparer.Ordinal);

            var pics = new List<(int Z, string Id, string Name, double L, double T, double R, double B)>();
            var texts = new List<(int Z, string Id, string Name, double L, double T, double R, double B)>();
            var z = 0;

            foreach (var child in spTree.Elements())
            {
                z++;
                if (child.Name != OpenXmlNamespaces.P + "sp" && child.Name != OpenXmlNamespaces.P + "pic") continue;
                var xfrm = child.Descendants(OpenXmlNamespaces.A + "xfrm").FirstOrDefault();
                var off = xfrm?.Element(OpenXmlNamespaces.A + "off");
                var ext = xfrm?.Element(OpenXmlNamespaces.A + "ext");
                if (!long.TryParse(off?.Attribute("x")?.Value, out var xEmu)
                    || !long.TryParse(off?.Attribute("y")?.Value, out var yEmu)
                    || !long.TryParse(ext?.Attribute("cx")?.Value, out var cxEmu)
                    || !long.TryParse(ext?.Attribute("cy")?.Value, out var cyEmu)
                    || cxEmu <= 0 || cyEmu <= 0) continue;

                var (id, name) = SlideRoleClassifier.GetShapeIdentity(child, z);
                var l = xEmu / EmuPerPoint;
                var t = yEmu / EmuPerPoint;
                var r = l + cxEmu / EmuPerPoint;
                var b = t + cyEmu / EmuPerPoint;

                if (child.Name == OpenXmlNamespaces.P + "pic")
                    pics.Add((z, id, name, l, t, r, b));
                else if (!string.IsNullOrWhiteSpace(string.Concat(child.Descendants(OpenXmlNamespaces.A + "t").Select(el => el.Value))))
                    texts.Add((z, id, name, l, t, r, b));
            }

            foreach (var pic in pics)
            {
                foreach (var txt in texts)
                {
                    if (pic.Z <= txt.Z) continue;
                    discovered++;
                    inspected++;
                    var ix = Math.Max(0.0, Math.Min(pic.R, txt.R) - Math.Max(pic.L, txt.L));
                    var iy = Math.Max(0.0, Math.Min(pic.B, txt.B) - Math.Max(pic.T, txt.T));
                    var ratio = (ix * iy) / Math.Max(1.0, (txt.R - txt.L) * (txt.B - txt.T));
                    if (ratio >= 0.15)
                    {
                        var animated = animatedIds.Contains(pic.Id) || animatedIds.Contains(txt.Id);
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, pic.Name, pic.Id,
                            animated ? RuleStatus.Indeterminate : RuleStatus.Violated,
                            animated ? FindingSeverity.Info : FindingSeverity.Warning,
                            "< 15% text occlusion", $"{ratio:P0} over '{txt.Name}'",
                            animated
                                ? "Animated picture overlaps underlying text; verify animation step order."
                                : $"Picture '{pic.Name}' (z={pic.Z}) covers {ratio:P0} of text '{txt.Name}' (z={txt.Z})."));
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, 0, 0), findings);
    }
}

public sealed class BrandDividerAndSpecialRule : IPptRule
{
    public string RuleId => "SLIDE.BRAND.DIVIDER_AND_SPECIAL";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (slide.Role != SlideRole.Divider)
            {
                if (slide.Role == SlideRole.Content)
                {
                    var contentTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
                    if (contentTree is not null)
                    {
                        var picIdx = 0;
                        foreach (var pic in contentTree.Elements(OpenXmlNamespaces.P + "pic"))
                        {
                            picIdx++;
                            var cNvPr = pic.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault();
                            var picName = cNvPr?.Attribute("name")?.Value ?? string.Empty;
                            var picDescr = cNvPr?.Attribute("descr")?.Value ?? string.Empty;
                            var isLegacyCornerBadge = picName.Contains("BrandIcon", StringComparison.OrdinalIgnoreCase)
                                                   || picName.Contains("sciman-icon", StringComparison.OrdinalIgnoreCase)
                                                   || picName.Contains("BrandWatermark", StringComparison.OrdinalIgnoreCase)
                                                   || picDescr.Contains("sciman-icon", StringComparison.OrdinalIgnoreCase);
                            if (isLegacyCornerBadge)
                            {
                                discovered++;
                                inspected++;
                                var (pid, pname) = SlideRoleClassifier.GetShapeIdentity(pic, picIdx);
                                findings.Add(new RuleFinding(
                                    RuleId, slide.SlideNumber, pname, pid,
                                    RuleStatus.Violated, FindingSeverity.Warning,
                                    "no legacy brand corner badge on content slides", pname,
                                    $"Content slide retains legacy brand corner badge '{pname}'."));
                            }
                        }
                    }
                    skipped++;
                }
                else if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role))
                {
                    discovered++;
                    inspected++;
                }
                else
                {
                    skipped++;
                }
                continue;
            }

            var spTree = slide.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;

            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        discovered++;
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, p, run);
                        if (style.FontSizePt is null || string.IsNullOrWhiteSpace(style.EastAsianFont))
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Indeterminate, FindingSeverity.Info,
                                "华文行楷 >= 56 pt", $"{style.EastAsianFont ?? "unresolved"} {style.FontSizePt?.ToString("F1") ?? "unresolved"}",
                                "Divider slide title font/size could not be fully resolved."));
                            continue;
                        }

                        inspected++;
                        if (!style.EastAsianFont.Contains("行楷", StringComparison.OrdinalIgnoreCase) || style.FontSizePt.Value < 55.9)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                "华文行楷, >= 56 pt (推荐 80 pt)", $"{style.EastAsianFont}, {style.FontSizePt.Value:F1} pt",
                                $"Divider slide title '{text.Trim()}' has not been brand-styled."));
                        }
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}
