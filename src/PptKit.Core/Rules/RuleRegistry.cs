using PptKit.Core.Model;
using PptKit.Core.Spec;

namespace PptKit.Core.Rules;

public static class RuleRegistry
{
    public static IReadOnlyList<IPptRule> CreateAll() =>
    [
        new PackageOpenXmlValidRule(),
        new SlideAspectRatioRule(),
        new AdvanceOnClickRule(),
        new FormulaNoActiveOleRule(),
        new FormulaOmmlStyleRule(),
        new CelsiusSpaceRule(),
        new UprightUnitsRule(),
        new FontFamilyRule(),
        new FontSizeCapRule(),
        new FontSizeMinRule(),
        new BoldVisibilityRule(),
        new HighlightBoxUnifiedRule(),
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
                    "ManualReview / NotDeterministicallyVerified",
                    $"Rule '{def.Id}' requires {def.VerificationMethod}; cannot be silently marked Compliant.")
            ]);
}
