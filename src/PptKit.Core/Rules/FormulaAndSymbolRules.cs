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
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role))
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
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) continue;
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
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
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
        var escapedUnits = spec.Symbols.UprightRequired.Units
            .Where(u => !string.IsNullOrWhiteSpace(u))
            .OrderByDescending(u => u.Length)
            .Select(Regex.Escape);
        var unitAlternation = string.Join("|", escapedUnits);

        // Also consume unambiguous multi-character math functions (sin/cos/tan) and
        // multi-character chemical symbols (H2O, CO2, Fe, Cu, Al, etc.) from physics-symbols.json,
        // intentionally excluding single-letter symbols (H, O, C, N, U) that conflict with physical quantities.
        var unambiguousTokens = spec.Symbols.UprightRequired.MathConstantsAndFunctions
            .Concat(spec.Symbols.UprightRequired.ChemicalSymbols)
            .Where(s => !string.IsNullOrWhiteSpace(s) && s.Length >= 2)
            .Distinct(StringComparer.Ordinal)
            .OrderByDescending(s => s.Length)
            .Select(Regex.Escape)
            .ToList();

        var numericUnitBranch = $@"(?<![A-Za-z])(?:\d+(?:\.\d+)?\s*)(?:{unitAlternation})(?![A-Za-z])";
        if (unambiguousTokens.Count == 0)
            return new Regex(numericUnitBranch, RegexOptions.Compiled);

        var tokenBranch = $@"(?<![A-Za-z])(?:{string.Join("|", unambiguousTokens)})(?![A-Za-z])";
        return new Regex($"(?:{numericUnitBranch})|(?:{tokenBranch})", RegexOptions.Compiled);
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
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role))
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
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) continue;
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
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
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

public sealed class FormulaOmmlStyleRule : IPptRule
{
    public string RuleId => "FORMULA.OMML.STYLE";
    private static readonly Regex CjkRegex = new(@"[\u4E00-\u9FFF]", RegexOptions.Compiled);

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        var expectedMathFont = ctx.Spec.Style.Fonts.Math;
        var expectedMathEaFont = ctx.Spec.Style.Fonts.MathEastAsian;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role))
            {
                skipped++;
                continue;
            }

            var mathBlocks = slide.Document.Descendants(OpenXmlNamespaces.A14 + "m").ToList();
            if (mathBlocks.Count == 0) continue;

            var idx = 0;
            foreach (var mathBlock in mathBlocks)
            {
                idx++;
                var sp = mathBlock.Ancestors(OpenXmlNamespaces.P + "sp").FirstOrDefault();
                var (shapeId, shapeName) = sp is not null
                    ? SlideRoleClassifier.GetShapeIdentity(sp, idx)
                    : ($"omml:{idx}", $"OMML#{idx}");

                foreach (var mRun in mathBlock.Descendants(OpenXmlNamespaces.M + "r"))
                {
                    var text = mRun.Element(OpenXmlNamespaces.M + "t")?.Value;
                    if (string.IsNullOrWhiteSpace(text)) continue;

                    discovered++;
                    inspected++;

                    var mNor = mRun.Element(OpenXmlNamespaces.M + "rPr")?.Element(OpenXmlNamespaces.M + "nor");
                    if (mNor is not null)
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            "(no m:nor)", "m:nor",
                            $"OMML run '{text.Trim()}' carries m:nor (normal text mode), which disables true math italic styling."));
                    }

                    var aRPr = mRun.Element(OpenXmlNamespaces.A + "rPr");
                    if (aRPr is null)
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            "b=1 (classroom bold OMML)", "(no explicit a:rPr)",
                            $"OMML run '{text.Trim()}' has no explicit a:rPr (defaults to non-bold)."));
                        continue;
                    }

                    var boldAttr = aRPr.Attribute("b")?.Value;
                    var isBold = string.Equals(boldAttr, "1", StringComparison.Ordinal)
                              || string.Equals(boldAttr, "true", StringComparison.OrdinalIgnoreCase);
                    if (!isBold)
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            "b=1 (classroom bold OMML)", boldAttr ?? "(default=0)",
                            $"OMML run '{text.Trim()}' is not explicitly bold."));
                    }

                    var hasCjk = CjkRegex.IsMatch(text);
                    if (hasCjk)
                    {
                        var eaFont = aRPr.Element(OpenXmlNamespaces.A + "ea")?.Attribute("typeface")?.Value;
                        if (!string.IsNullOrWhiteSpace(eaFont)
                            && !string.Equals(eaFont, expectedMathEaFont, StringComparison.OrdinalIgnoreCase))
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                expectedMathEaFont, eaFont,
                                $"OMML EastAsian subscript '{text.Trim()}' uses '{eaFont}' instead of '{expectedMathEaFont}'."));
                        }
                    }
                    else
                    {
                        var latinFont = aRPr.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value;
                        if (!string.IsNullOrWhiteSpace(latinFont)
                            && !string.Equals(latinFont, expectedMathFont, StringComparison.OrdinalIgnoreCase))
                        {
                            findings.Add(new RuleFinding(
                                RuleId, slide.SlideNumber, shapeName, shapeId,
                                RuleStatus.Violated, FindingSeverity.Warning,
                                expectedMathFont, latinFont,
                                $"OMML run '{text.Trim()}' uses '{latinFont}' instead of '{expectedMathFont}'."));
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
        var expectedMathFont = ctx.Spec.Style.Fonts.Math;
        var expectedMathEaFont = ctx.Spec.Style.Fonts.MathEastAsian;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) continue;
            var mathBlocks = slide.Document.Descendants(OpenXmlNamespaces.A14 + "m").ToList();
            for (var mIdx = 0; mIdx < mathBlocks.Count; mIdx++)
            {
                var mathBlock = mathBlocks[mIdx];
                var sp = mathBlock.Ancestors(OpenXmlNamespaces.P + "sp").FirstOrDefault();
                var (shapeId, shapeName) = sp is not null
                    ? SlideRoleClassifier.GetShapeIdentity(sp, mIdx + 1)
                    : ($"omml:{mIdx + 1}", $"OMML#{mIdx + 1}");

                var mRuns = mathBlock.Descendants(OpenXmlNamespaces.M + "r").ToList();
                for (var rIdx = 0; rIdx < mRuns.Count; rIdx++)
                {
                    var mRun = mRuns[rIdx];
                    var text = mRun.Element(OpenXmlNamespaces.M + "t")?.Value;
                    if (string.IsNullOrWhiteSpace(text)) continue;

                    var mNor = mRun.Element(OpenXmlNamespaces.M + "rPr")?.Element(OpenXmlNamespaces.M + "nor");
                    if (mNor is not null)
                    {
                        changes.Add(new PlannedChange(
                            RuleId, slide.SlideNumber, shapeId, shapeName, mIdx, rIdx,
                            "m:r/m:rPr/m:nor", "present", "(removed)",
                            $"Remove m:nor from OMML run '{text.Trim()}'."));
                    }

                    var aRPr = mRun.Element(OpenXmlNamespaces.A + "rPr");
                    if (aRPr is null)
                    {
                        changes.Add(new PlannedChange(
                            RuleId, slide.SlideNumber, shapeId, shapeName, mIdx, rIdx,
                            "m:r/a:rPr/@b", "(no a:rPr)", "1",
                            $"Create a:rPr and set bold on OMML run '{text.Trim()}'."));
                        continue;
                    }

                    var boldAttr = aRPr.Attribute("b")?.Value;
                    var isBold = string.Equals(boldAttr, "1", StringComparison.Ordinal)
                              || string.Equals(boldAttr, "true", StringComparison.OrdinalIgnoreCase);
                    if (!isBold)
                    {
                        changes.Add(new PlannedChange(
                            RuleId, slide.SlideNumber, shapeId, shapeName, mIdx, rIdx,
                            "m:r/a:rPr/@b", boldAttr ?? "(default=0)", "1",
                            $"Set bold on OMML run '{text.Trim()}'."));
                    }

                    if (CjkRegex.IsMatch(text))
                    {
                        var eaFont = aRPr.Element(OpenXmlNamespaces.A + "ea")?.Attribute("typeface")?.Value;
                        if (!string.IsNullOrWhiteSpace(eaFont) && !string.Equals(eaFont, expectedMathEaFont, StringComparison.OrdinalIgnoreCase))
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, mIdx, rIdx,
                                "m:r/a:rPr/a:ea", eaFont, expectedMathEaFont,
                                $"Set OMML EastAsian subscript font to '{expectedMathEaFont}'."));
                        }
                    }
                    else
                    {
                        var latinFont = aRPr.Element(OpenXmlNamespaces.A + "latin")?.Attribute("typeface")?.Value;
                        if (!string.IsNullOrWhiteSpace(latinFont) && !string.Equals(latinFont, expectedMathFont, StringComparison.OrdinalIgnoreCase))
                        {
                            changes.Add(new PlannedChange(
                                RuleId, slide.SlideNumber, shapeId, shapeName, mIdx, rIdx,
                                "m:r/a:rPr/a:latin", latinFont, expectedMathFont,
                                $"Set OMML math font to '{expectedMathFont}'."));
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
            var mathBlocks = xdoc.Descendants(OpenXmlNamespaces.A14 + "m").ToList();
            var changed = false;

            foreach (var ch in slideChanges)
            {
                if (ch.ParagraphIndex is null || ch.RunIndex is null) continue;
                if (ch.ParagraphIndex >= mathBlocks.Count) continue;
                var mRuns = mathBlocks[ch.ParagraphIndex.Value].Descendants(OpenXmlNamespaces.M + "r").ToList();
                if (ch.RunIndex >= mRuns.Count) continue;

                var mRun = mRuns[ch.RunIndex.Value];
                if (ch.Property == "m:r/m:rPr/m:nor")
                {
                    var mNor = mRun.Element(OpenXmlNamespaces.M + "rPr")?.Element(OpenXmlNamespaces.M + "nor");
                    if (mNor is not null)
                    {
                        mNor.Remove();
                        changed = true;
                        applied++;
                    }
                    continue;
                }

                var aRPr = mRun.Element(OpenXmlNamespaces.A + "rPr");
                if (aRPr is null && ch.Property == "m:r/a:rPr/@b")
                {
                    aRPr = new XElement(OpenXmlNamespaces.A + "rPr");
                    var mRPr = mRun.Element(OpenXmlNamespaces.M + "rPr");
                    if (mRPr is not null)
                        mRPr.AddAfterSelf(aRPr);
                    else
                        mRun.AddFirst(aRPr);
                }
                if (aRPr is null) continue;

                if (ch.Property == "m:r/a:rPr/@b")
                {
                    aRPr.SetAttributeValue("b", "1");
                    changed = true;
                    applied++;
                }
                else if (ch.Property == "m:r/a:rPr/a:ea")
                {
                    VideoSlideTextStyleRule.SetFontChild(aRPr, OpenXmlNamespaces.A + "ea", ch.After);
                    changed = true;
                    applied++;
                }
                else if (ch.Property == "m:r/a:rPr/a:latin")
                {
                    VideoSlideTextStyleRule.SetFontChild(aRPr, OpenXmlNamespaces.A + "latin", ch.After);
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
}

public sealed class UnitCaseRule : IPptRule
{
    public string RuleId => "SYMBOL.GB3102.UNIT_CASE";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var variantList = ctx.Spec.Symbols.ForbiddenUnitCaseVariants;
        if (variantList is null || variantList.Count == 0)
            return RuleOutcomeHelper.Build(def, new CoverageStats(0, 0, 0, 0), findings);

        var variants = variantList.ToDictionary(v => v.Bad, v => v.Expected, StringComparer.Ordinal);
        var pattern = $@"(?<![A-Za-z])(\d+(?:\.\d+)?\s*)({string.Join("|", variants.Keys.OrderByDescending(k => k.Length).Select(Regex.Escape))})(?![A-Za-z])";
        var regex = new Regex(pattern, RegexOptions.Compiled);

        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) { skipped++; continue; }
            var idx = 0;
            foreach (var sp in slide.Document.Descendants(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (sp.Ancestors(OpenXmlNamespaces.P + "grpSp").Any()) { skipped++; continue; }
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                foreach (var run in sp.Descendants(OpenXmlNamespaces.A + "r"))
                {
                    if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                    var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                    if (string.IsNullOrWhiteSpace(text)) continue;

                    discovered++;
                    inspected++;
                    foreach (Match m in regex.Matches(text))
                    {
                        var badUnit = m.Groups[2].Value;
                        var expected = variants.TryGetValue(badUnit, out var good) ? good : badUnit;
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Error,
                            expected, m.Value,
                            $"Unit '{badUnit}' violates GB/T 3102 case rules; expected '{expected}'."));
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class NumberUnitSpaceRule : IPptRule
{
    public string RuleId => "SYMBOL.GB3102.NUMBER_UNIT_SPACE";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        if (!ctx.Spec.Symbols.FormattingRules.SpaceBetweenNumberAndUnitInProse)
            return RuleOutcomeHelper.Build(def, new CoverageStats(0, 0, 0, 0), findings);

        var noSpace = new HashSet<string>(ctx.Spec.Symbols.UprightRequired.NoSpaceUnits ?? [], StringComparer.Ordinal);
        var multiCharUnits = ctx.Spec.Symbols.UprightRequired.Units
            .Where(u => !string.IsNullOrWhiteSpace(u) && !noSpace.Contains(u) && (u.Length >= 2 || u is "Ω" or "℃"))
            .OrderByDescending(u => u.Length)
            .Select(Regex.Escape);
        var regex = new Regex($@"(?<![A-Za-z0-9])(\d+(?:\.\d+)?)({string.Join("|", multiCharUnits)})(?![A-Za-z])", RegexOptions.Compiled);

        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) { skipped++; continue; }
            var idx = 0;
            foreach (var sp in slide.Document.Descendants(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (sp.Ancestors(OpenXmlNamespaces.P + "grpSp").Any() || SlideRoleClassifier.IsFooterOrMetadataPlaceholder(sp))
                {
                    skipped++;
                    continue;
                }
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                foreach (var run in sp.Descendants(OpenXmlNamespaces.A + "r"))
                {
                    if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                    var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                    if (string.IsNullOrWhiteSpace(text)) continue;

                    discovered++;
                    inspected++;
                    foreach (Match m in regex.Matches(text))
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            $"{m.Groups[1].Value} {m.Groups[2].Value}", m.Value,
                            $"Missing space between number and physics unit '{m.Value}' per GB/T 3101."));
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}

public sealed class SymbolEncodingRule : IPptRule
{
    public string RuleId => "SYMBOL.ENCODING.STANDARD";
    private static readonly Regex BulletUnitDotRegex = new(@"(?:kW|kg|N|W)•(?:h|m|s|℃|°C)", RegexOptions.Compiled);

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var forbiddenOhm = ctx.Spec.Symbols.PreferredEncoding?.ForbiddenOhmSign ?? "\u2126";
        var preferredOhm = ctx.Spec.Symbols.PreferredEncoding?.OhmSign ?? "\u03A9";

        var discovered = 0;
        var inspected = 0;
        var skipped = 0;

        foreach (var slide in ctx.Slides)
        {
            if (SlideRoleClassifier.IsBrandOrSpecialOnlyExemptSlide(slide.Role)) { skipped++; continue; }
            var idx = 0;
            foreach (var sp in slide.Document.Descendants(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                if (sp.Ancestors(OpenXmlNamespaces.P + "grpSp").Any()) { skipped++; continue; }
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                foreach (var tEl in sp.Descendants(OpenXmlNamespaces.A + "t"))
                {
                    var text = tEl.Value;
                    if (string.IsNullOrEmpty(text)) continue;
                    discovered++;
                    inspected++;

                    if (text.Contains(forbiddenOhm, StringComparison.Ordinal))
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            $"{preferredOhm} (U+03A9)", $"{forbiddenOhm} (U+2126)",
                            "Legacy Ohm compatibility character U+2126 found; use Greek capital Omega Ω (U+03A9)."));
                    }
                    if (BulletUnitDotRegex.IsMatch(text))
                    {
                        findings.Add(new RuleFinding(
                            RuleId, slide.SlideNumber, shapeName, shapeId,
                            RuleStatus.Violated, FindingSeverity.Warning,
                            "Middle dot · (U+00B7)", "Bullet • (U+2022)",
                            $"Compound unit uses bullet character '•' instead of middle dot '·' in '{text.Trim()}'."));
                    }
                }
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, skipped, 0), findings);
    }
}
