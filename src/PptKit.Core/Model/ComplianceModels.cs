using System.Text.Json.Serialization;

namespace PptKit.Core.Model;

[JsonConverter(typeof(JsonStringEnumConverter))]
public enum RuleStatus
{
    Compliant,
    Violated,
    NotApplicable,
    Indeterminate,
    ApprovedException
}

[JsonConverter(typeof(JsonStringEnumConverter))]
public enum FindingSeverity
{
    Info,
    Warning,
    Error
}

public sealed record CoverageStats(
    int Discovered,
    int Inspected,
    int Skipped,
    int Failed);

public sealed record RuleFinding(
    string RuleId,
    int SlideNumber,
    string ShapeName,
    string? ShapeId,
    RuleStatus Status,
    FindingSeverity Severity,
    string Expected,
    string Actual,
    string Details);

public sealed record RuleOutcome(
    string RuleId,
    string Name,
    string Domain,
    string AutomationLevel,
    RuleStatus Status,
    CoverageStats Coverage,
    int ViolationCount,
    int IndeterminateCount,
    IReadOnlyList<RuleFinding> Findings);

public sealed record LintReport(
    string PptxPath,
    string PptxSha256,
    int SlideCount,
    DateTimeOffset GeneratedAt,
    bool StrictPassed,
    int CompliantRules,
    int ViolatedRules,
    int NotApplicableRules,
    int IndeterminateRules,
    int ApprovedExceptionRules,
    IReadOnlyList<RuleOutcome> Rules,
    bool MechanicalGatePassed = true,
    int TeacherChecklistRules = 0,
    int BaselineSuppressedFindings = 0);
