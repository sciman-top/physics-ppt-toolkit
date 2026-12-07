namespace PptKit.Core.Model;

public sealed record PlannedChange(
    string RuleId,
    int SlideNumber,
    string ShapeId,
    string ShapeName,
    int? ParagraphIndex,
    int? RunIndex,
    string Property,
    string Before,
    string After,
    string Reason);

public sealed record FixPlan(
    string SourcePath,
    string SourceSha256,
    DateTimeOffset GeneratedAt,
    IReadOnlyList<string> EnabledRules,
    int TotalChanges,
    IReadOnlyList<PlannedChange> Changes,
    IReadOnlyList<string> SkippedNotes);

public sealed record InvariantDifference(
    string Scope,
    string Property,
    string Before,
    string After,
    string Severity);

public sealed record InvariantCheckResult(
    bool Passed,
    int BlockerCount,
    IReadOnlyList<InvariantDifference> Differences);

public sealed record ApplyReport(
    string SourcePath,
    string SourceSha256,
    string OutputPath,
    string OutputSha256,
    DateTimeOffset GeneratedAt,
    int PlannedChangeCount,
    int AppliedChangeCount,
    InvariantCheckResult InvariantCheck,
    LintReport PostApplyLint,
    bool VerificationPassed);
