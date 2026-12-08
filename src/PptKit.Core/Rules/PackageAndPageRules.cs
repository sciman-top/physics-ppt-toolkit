using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Xml.Linq;

namespace PptKit.Core.Rules;

public sealed class PackageOpenXmlValidRule : IPptRule
{
    public string RuleId => "PACKAGE.OPENXML.VALID";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var validator = new OpenXmlValidator();
        var discovered = Math.Max(1, ctx.Slides.Count);
        var inspected = ctx.Slides.Count;

        if (ctx.Slides.Count <= 0)
        {
            findings.Add(new RuleFinding(
                RuleId, 0, "(presentation)", null,
                RuleStatus.Violated, FindingSeverity.Error,
                "SlideCount > 0", "0",
                "Presentation contains zero slides."));
        }

        foreach (var err in validator.Validate(ctx.Document))
        {
            var desc = err.Description ?? string.Empty;
            var xpath = err.Path?.XPath ?? string.Empty;
            // Known benign SDK schema messages on PowerPoint 2010+ math/drawing extensions.
            if (desc.Contains("leaf element", StringComparison.OrdinalIgnoreCase)
                || (desc.Contains("invalid child element", StringComparison.OrdinalIgnoreCase)
                    && xpath.Contains("main:rPr", StringComparison.OrdinalIgnoreCase)))
            {
                continue;
            }

            findings.Add(new RuleFinding(
                RuleId, 0, err.Part?.Uri.ToString() ?? "(package)", null,
                RuleStatus.Violated, FindingSeverity.Error,
                "0 OpenXML schema errors", desc,
                $"XPath: {xpath}"));

            if (findings.Count >= 25) break;
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, 0, findings.Count), findings);
    }
}

public sealed class SlideAspectRatioRule : IPptRule
{
    public string RuleId => "SLIDE.ASPECT_RATIO.16X9";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var sldSz = ctx.Document.PresentationPart?.Presentation?.SlideSize;
        if (sldSz?.Cx?.Value is not > 0 || sldSz.Cy?.Value is not > 0)
        {
            findings.Add(new RuleFinding(
                RuleId, 0, "(presentation)", null,
                RuleStatus.Indeterminate, FindingSeverity.Warning,
                "16:9 (1.778)", "missing p:sldSz",
                "SlideSize missing or non-positive; cannot determine aspect ratio."));
            return RuleOutcomeHelper.Build(def, new CoverageStats(1, 0, 0, 1), findings);
        }

        var ratio = (double)sldSz.Cx.Value / sldSz.Cy.Value;
        const double target = 16.0 / 9.0;
        if (Math.Abs(ratio - target) > 0.03)
        {
            findings.Add(new RuleFinding(
                RuleId, 0, "(presentation)", null,
                RuleStatus.Violated, FindingSeverity.Warning,
                "16:9 (1.778 ± 0.03)", $"{ratio:F3}",
                $"Slide canvas ratio {ratio:F3} deviates from 16:9."));
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(1, 1, 0, 0), findings);
    }
}

public sealed class AdvanceOnClickRule : IPptRule
{
    public string RuleId => "SLIDE.TRANSITION.ADVANCE_ON_CLICK";

    public RuleOutcome Audit(AuditContext ctx, RuleDefinition def)
    {
        var findings = new List<RuleFinding>();
        var discovered = ctx.Slides.Count;
        var inspected = 0;

        if (!ctx.Spec.Style.Rules.DisableAdvanceOnClick)
        {
            return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, 0, discovered, 0),
                [new RuleFinding(RuleId, 0, "(presentation)", null, RuleStatus.ApprovedException, FindingSeverity.Info,
                    "disableAdvanceOnClick=false", "skipped", "Config disables AdvanceOnClick enforcement.")]);
        }

        foreach (var slide in ctx.Slides)
        {
            inspected++;
            var transitions = FindSlideTransitionElements(slide.Document.Root);
            var isDisabled = transitions.Count > 0 && transitions.All(t =>
            {
                var advClick = t.Attribute("advClick")?.Value;
                return string.Equals(advClick, "0", StringComparison.Ordinal)
                    || string.Equals(advClick, "false", StringComparison.OrdinalIgnoreCase);
            });

            if (!isDisabled)
            {
                var firstAttr = transitions.FirstOrDefault()?.Attribute("advClick")?.Value;
                findings.Add(new RuleFinding(
                    RuleId, slide.SlideNumber, $"Slide {slide.SlideNumber}", null,
                    RuleStatus.Violated, FindingSeverity.Error,
                    "advClick=0", firstAttr ?? "(default=1)",
                    "Slide allows click-to-advance; violates anti-misclick classroom invariant."));
            }
        }

        return RuleOutcomeHelper.Build(def, new CoverageStats(discovered, inspected, 0, 0), findings);
    }

    public IReadOnlyList<PlannedChange> PlanFixes(AuditContext ctx, RuleDefinition def)
    {
        var changes = new List<PlannedChange>();
        if (!ctx.Spec.Style.Rules.DisableAdvanceOnClick) return changes;

        foreach (var slide in ctx.Slides)
        {
            var transitions = FindSlideTransitionElements(slide.Document.Root);
            var isDisabled = transitions.Count > 0 && transitions.All(t =>
            {
                var advClick = t.Attribute("advClick")?.Value;
                return string.Equals(advClick, "0", StringComparison.Ordinal)
                    || string.Equals(advClick, "false", StringComparison.OrdinalIgnoreCase);
            });
            if (!isDisabled)
            {
                var firstAttr = transitions.FirstOrDefault()?.Attribute("advClick")?.Value;
                changes.Add(new PlannedChange(
                    RuleId,
                    slide.SlideNumber,
                    $"slide:{slide.SlideNumber}",
                    $"Slide {slide.SlideNumber}",
                    null,
                    null,
                    "p:transition/@advClick",
                    firstAttr ?? "(default=1)",
                    "0",
                    "Disable AdvanceOnClick while preserving existing transition effects and auto-advance timing."));
            }
        }

        return changes;
    }

    public int ApplyFixes(PresentationDocument doc, IReadOnlyList<PlannedChange> plannedForRule, PhysicsPptSpecBundle spec)
    {
        if (plannedForRule.Count == 0) return 0;
        var targetSlides = plannedForRule.Select(c => c.SlideNumber).ToHashSet();
        var slideParts = SlideRoleClassifier.GetSlidePartsInPresentationOrder(doc.PresentationPart);
        var applied = 0;

        for (var i = 0; i < slideParts.Count; i++)
        {
            var slideNo = i + 1;
            if (!targetSlides.Contains(slideNo)) continue;

            var slidePart = slideParts[i];
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
            var root = xdoc.Root;
            if (root is null) continue;

            var transitions = FindSlideTransitionElements(root);
            if (transitions.Count == 0)
            {
                // Explicitly preserve spd="slow" (COM ppTransitionSpeedSlow=1) when creating a new transition
                // element on slides that originally had none; omitting spd defaults to "fast" (3) in PresentationML.
                var transition = new XElement(OpenXmlNamespaces.P + "transition",
                    new XAttribute("spd", "slow"),
                    new XAttribute("advClick", "0"));
                // PresentationML schema order: cSld -> clrMapOvr -> transition -> timing -> extLst
                var timing = root.Element(OpenXmlNamespaces.P + "timing");
                var extLst = root.Element(OpenXmlNamespaces.P + "extLst");
                if (timing is not null)
                    timing.AddBeforeSelf(transition);
                else if (extLst is not null)
                    extLst.AddBeforeSelf(transition);
                else
                    root.Add(transition);
            }
            else
            {
                // Update direct p:transition and/or mc:AlternateContent Choice+Fallback p:transition in place
                // without inserting a duplicate transition element that violates CT_Slide schema.
                foreach (var t in transitions)
                {
                    t.SetAttributeValue("advClick", "0");
                }
            }

            slidePart.Slide = new DocumentFormat.OpenXml.Presentation.Slide(xdoc.ToString(SaveOptions.DisableFormatting));
            slidePart.Slide.Save();
            applied++;
        }

        return applied;
    }

    private static List<XElement> FindSlideTransitionElements(XElement? slideRoot)
    {
        var result = new List<XElement>();
        if (slideRoot is null) return result;

        var direct = slideRoot.Element(OpenXmlNamespaces.P + "transition");
        if (direct is not null) result.Add(direct);

        foreach (var ac in slideRoot.Elements(OpenXmlNamespaces.Mc + "AlternateContent"))
        {
            result.AddRange(ac.Descendants(OpenXmlNamespaces.P + "transition"));
        }
        return result;
    }
}
