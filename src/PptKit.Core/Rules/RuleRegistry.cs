using PptKit.Core.Model;
using PptKit.Core.Spec;

namespace PptKit.Core.Rules;

public static class RuleRegistry
{
    public static IReadOnlyList<IPptRule> CreateAll() =>
    [
        new PackageOpenXmlValidRule(),
        new SlideAspectRatioRule(),
        new SlideBackgroundConsistencyRule(),
        new AdvanceOnClickRule(),
        new VideoSlideTextStyleRule(),
        new FormulaNoActiveOleRule(),
        new FormulaOmmlStyleRule(),
        new CelsiusSpaceRule(),
        new UprightUnitsRule(),
        new UnitCaseRule(),
        new NumberUnitSpaceRule(),
        new SymbolEncodingRule(),
        new FontFamilyRule(),
        new TitleSizeRangeRule(),
        new FontSizeCapRule(),
        new FontSizeMinRule(),
        new BoldVisibilityRule(),
        new ColorContrastRule(),
        new TableReadabilityRule(),
        new HighlightBoxUnifiedRule(),
        new HighlightBoxCountLimitRule(),
        new DecorativeEffectsRule(),
        new LayoutBoundsRule(),
        new LayoutPictureOverlapRule(),
        new BrandDividerAndSpecialRule()
    ];

    public static RuleOutcome BuildManualOrUnimplementedOutcome(RuleDefinition def) =>
        new(
            def.Id,
            def.Name,
            def.Domain,
            def.AutomationLevel,
            RuleStatus.Indeterminate,
            new CoverageStats(0, 0, 0, 0),
            0,
            1,
            [
                new RuleFinding(
                    def.Id,
                    0,
                    "(deck)",
                    null,
                    RuleStatus.Indeterminate,
                    FindingSeverity.Info,
                    def.TargetState,
                    def.IsTeacherChecklist ? "TeacherChecklist (manual teaching confirmation)" : "ManualReview / NotDeterministicallyVerified",
                    $"Rule '{def.Id}' belongs to channel '{def.EffectiveChannel}' and requires {def.VerificationMethod}.")
            ]);
}
