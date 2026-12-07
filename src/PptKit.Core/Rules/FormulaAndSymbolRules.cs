using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace PptKit.Core.Rules;

public sealed class FormulaNoActiveOleRule : IPptRule
{
    public string RuleId => "FORMULA.CARRIER.NO_ACTIVE_OLE";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;

        foreach (var slide in ctx.Slides)
        {
            var seenRelIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (var oleObj in slide.Document.Descendants(OpenXmlNamespaces.P + "oleObj"))
            {
                var progId = oleObj.Attribute("progId")?.Value ?? string.Empty;
                if (!progId.StartsWith("Equation.", StringComparison.OrdinalIgnoreCase))
                    continue;

                discovered++;
                // Fallback copies inside mc:AlternateContent/mc:Fallback are preserved for compatibility, not active render paths.
                if (oleObj.Ancestors(OpenXmlNamespaces.Mc + "Fallback").Any())
                    continue;

                inspected++;
                var rId = oleObj.Attribute(OpenXmlNamespaces.R + "id")?.Value ?? Guid.NewGuid().ToString("N");
                if (!seenRelIds.Add(rId)) continue;

                var frame = oleObj.Ancestors(OpenXmlNamespaces.P + "graphicFrame").FirstOrDefault();
                var (shapeId, shapeName) = frame is not null
                    ? SlideRoleClassifier.GetShapeIdentity(frame, discovered)
                    : (rId, $"OLE({progId})");

                findings.Add(new RuleFinding(
                    RuleId, slide.SlideNumber, shapeName, shapeId,
                    RuleStatus.Violated, FindingSeverity.Error,
                    "0 active Equation.* OLE carriers", progId,
                    $"Active OLE equation carrier ({progId}, rId={rId}) remains unconverted."));
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, discovered - inspected, 0), findings);
    }
}

public sealed class CelsiusSpaceRule : IPptRule
{
    public string RuleId => "SYMBOL.GB3102.CELSIUS_SPACE";
    private static readonly Regex CelsiusSpaceRegex = new(@"°\s+C\b", RegexOptions.Compiled);

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        if (!ctx.Spec.Symbols.FormattingRules.ForbidSpaceInsideCelsius)
            return RuleOutcomeHelper.Build(def, new CoverageStats(0, 0, 0, 0), []);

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

            var shapeIdx = 0;
            foreach (var sp in slide.Document.Descendants(OpenXmlNamespaces.P + "sp"))
            {
                shapeIdx++;
                if (sp.Ancestors(OpenXmlNamespaces.P + "grpSp").Any())
                {
                    skipped++;
                    continue;
                }
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, shapeIdx);
                foreach (var run in sp.Descendants(OpenXmlNamespaces.A + "r"))
                {
                    if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                    var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                    if (string.IsNullOrEmpty(text)) continue;

                    discovered++;
                    inspected++;
                    if (CelsiusSpaceRegex.IsMatch(text))
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            "°C (no inner space)", text.Trim(),
                            "Forbidden whitespace inside Celsius symbol (° C)."));
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }

    public IReadOnlyList<PlannedChange> PlanFixes(AuditContext ctx, RuleDefinition def)
    {
        var changes = new List<PlannedChange>();
        if (!ctx.Spec.Symbols.FormattingRules.ForbidSpaceInsideCelsius) return changes;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) continue;
            var shapeIdx = 0;
            foreach (var sp in slide.Document.Descendants(OpenXmlNamespaces.P + "sp"))
            {
                shapeIdx++;
                if (sp.Ancestors(OpenXmlNamespaces.P + "grpSp").Any()) continue;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, shapeIdx);

                var paragraphs = sp.Descendants(OpenXmlNamespaces.A + "p").ToList();
                for (var pIdx = 0; pIdx < paragraphs.Count; pIdx++)
                {
                    var runs = paragraphs[pIdx].Elements(OpenXmlNamespaces.A + "r").ToList();
                    for (var rIdx = 0; rIdx < runs.Count; rIdx++)
                    {
                        if (runs[rIdx].Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = runs[rIdx].Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrEmpty(text) || !CelsiusSpaceRegex.IsMatch(text)) continue;

                        var fixedText = CelsiusSpaceRegex.Replace(text, "°C");
                        changes.Add(new PlannedChange(
                            RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                            "a:t", text, fixedText,
                            "Remove forbidden whitespace inside Celsius symbol per GB/T 3102."));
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
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml);
            var changed = false;

            foreach (var ch in slideChanges)
            {
                var sp = FindShapeById(xdoc, ch.ShapeId);
                if (sp is null || ch.ParagraphIndex is null || ch.RunIndex is null) continue;
                var paragraphs = sp.Descendants(OpenXmlNamespaces.A + "p").ToList();
                if (ch.ParagraphIndex >= paragraphs.Count) continue;
                var runs = paragraphs[ch.ParagraphIndex.Value].Elements(OpenXmlNamespaces.A + "r").ToList();
                if (ch.RunIndex >= runs.Count) continue;
                var tEl = runs[ch.RunIndex.Value].Element(OpenXmlNamespaces.A + "t");
                if (tEl is null || tEl.Value != ch.Before) continue;

                tEl.Value = ch.After;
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

    private static XElement? FindShapeById(XDocument xdoc, string shapeId) =>
        xdoc.Descendants(OpenXmlNamespaces.P + "sp")
            .FirstOrDefault(sp => sp.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault()?.Attribute("id")?.Value == shapeId);
}

public sealed class UprightUnitsRule : IPptRule
{
    public string RuleId => "SYMBOL.GB3102.UPRIGHT_UNITS";

    private static Regex BuildUnitRegex(PhysicsPptSpecBundle spec)
    {
        var escaped = spec.Symbols.UprightRequired.Units
            .Where(u => !string.IsNullOrWhiteSpace(u))
            .OrderByDescending(u => u.Length)
            .Select(Regex.Escape);
        var alternation = string.Join("|", escaped);
        return new Regex($@"(?<![A-Za-z])(?:\d+(?:\.\d+)?\s*)(?:{alternation})(?![A-Za-z])", RegexOptions.Compiled);
    }

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var unitRegex = BuildUnitRegex(ctx.Spec);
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

            var shapeIdx = 0;
            foreach (var sp in slide.Document.Descendants(OpenXmlNamespaces.P + "sp"))
            {
                shapeIdx++;
                if (sp.Ancestors(OpenXmlNamespaces.P + "grpSp").Any())
                {
                    skipped++;
                    continue;
                }
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, shapeIdx);
                foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        var m = unitRegex.Match(text);
                        if (!m.Success) continue;

                        discovered++;
                        inspected++;
                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, p, run);
                        if (style.Italic == true)
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Error,
                                "upright (i=0) per GB/T 3102", $"italic '{m.Value}'",
                                $"Numeric+unit '{m.Value}' is italicized; units from config/physics-symbols.json must be upright."));
                        }
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }

    public IReadOnlyList<PlannedChange> PlanFixes(AuditContext ctx, RuleDefinition def)
    {
        var unitRegex = BuildUnitRegex(ctx.Spec);
        var changes = new List<PlannedChange>();

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsSpecialExemptSlide(slide.Role)) continue;
            var shapeIdx = 0;
            foreach (var sp in slide.Document.Descendants(OpenXmlNamespaces.P + "sp"))
            {
                shapeIdx++;
                if (sp.Ancestors(OpenXmlNamespaces.P + "grpSp").Any()) continue;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, shapeIdx);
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

                        var m = unitRegex.Match(text);
                        if (!m.Success) continue;

                        var style = ctx.StyleResolver.Resolve(slide.SlidePart, sp, paragraphs[pIdx], run);
                        if (style.Italic == true)
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, pIdx, rIdx,
                                "a:rPr/@i", "1", "0",
                                $"Set upright on numeric+unit '{m.Value}' per GB/T 3102 (config/physics-symbols.json)."));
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
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml);
            var changed = false;

            foreach (var ch in slideChanges)
            {
                var sp = xdoc.Descendants(OpenXmlNamespaces.P + "sp")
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
                rPr.SetAttributeValue("i", "0");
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
