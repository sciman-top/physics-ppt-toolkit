using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Xml.Linq;

namespace PptKit.Core.Rules;

public sealed record SlideContext(
    int SlideNumber,
    SlidePart SlidePart,
    XDocument Document,
    SlideRole Role);

public sealed class AuditContext
{
    public required string PptxPath { get; init; }
    public required PresentationDocument Document { get; init; }
    public required PhysicsPptSpecBundle Spec { get; init; }
    public required EffectiveStyleResolver StyleResolver { get; init; }
    public required IReadOnlyList<SlideContext> Slides { get; init; }
}

public interface IPptRule
{
    string RuleId { get; }
    RuleOutcome Audit(AuditContext ctx, RuleDefinition def);
    IReadOnlyList<PlannedChange> PlanFixes(AuditContext ctx, RuleDefinition def) => [];
    int ApplyFixes(PresentationDocument doc, IReadOnlyList<PlannedChange> plannedForRule, PhysicsPptSpecBundle spec) => 0;
}

internal static class RuleOutcomeHelper
{
    public static RuleOutcome Build(
        RuleDefinition def,
        CoverageStats coverage,
        IReadOnlyList<RuleFinding> findings)
    {
        var violationCount = findings.Count(f => f.Status == RuleStatus.Violated);
        var indeterminateCount = findings.Count(f => f.Status == RuleStatus.Indeterminate);
        var exceptionCount = findings.Count(f => f.Status == RuleStatus.ApprovedException);

        RuleStatus status;
        if (violationCount > 0)
            status = RuleStatus.Violated;
        else if (indeterminateCount > 0)
            status = RuleStatus.Indeterminate;
        else if (coverage.Discovered == 0)
            status = RuleStatus.NotApplicable;
        else if (coverage.Inspected == 0 && exceptionCount > 0)
            status = RuleStatus.ApprovedException;
        else
            status = RuleStatus.Compliant;

        return new RuleOutcome(
            def.Id,
            def.Name,
            def.Domain,
            def.AutomationLevel,
            status,
            coverage,
            violationCount,
            indeterminateCount,
            findings);
    }
}
