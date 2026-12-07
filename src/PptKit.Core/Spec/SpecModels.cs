using System.Text.Json.Serialization;

namespace PptKit.Core.Spec;

public sealed record RuleRegistryDocument(
    int SchemaVersion,
    string UpdatedAt,
    string Description,
    ConfigSourcePaths ConfigSources,
    IReadOnlyList<RuleDefinition> Rules);

public sealed record ConfigSourcePaths(
    string StyleConfig,
    string SymbolsConfig);

public sealed record RuleDefinition(
    string Id,
    string Name,
    string Domain,
    string RiskLevel,
    string AutomationLevel,
    bool Enabled,
    string Scope,
    string TargetState,
    IReadOnlyList<string> AllowedProperties,
    IReadOnlyList<string> Exemptions,
    IReadOnlyList<string> ConfigBindings,
    string LintImplementation,
    string FixImplementation,
    string VerificationMethod);

public sealed record StyleConfigDocument(
    int SchemaVersion,
    FontSpec Fonts,
    FontSizeSpec FontSizes,
    ColorSpec Colors,
    IReadOnlyList<LegacyStyleRule> StyleRules,
    StyleBehaviorRules Rules);

public sealed record FontSpec(
    string Chinese,
    string CompactChinese,
    string Latin,
    string Math,
    string MathEastAsian);

public sealed record FontSizeSpec(
    double Title1,
    double SectionTitle,
    double Title2,
    double Body,
    double BodyMax,
    double DisplayTitleMin,
    double Auxiliary,
    double Minimum,
    double TableHeader,
    double TableBody,
    double FormulaInline,
    double FormulaStandalone,
    double FormulaCore,
    double Footer);

public sealed record ColorSpec(
    string White,
    string Black,
    string Body,
    string DarkGray,
    string EmphasisRed,
    string SectionTitle,
    string ExtensionTitle,
    string FormulaBlue,
    string ExperimentGreen,
    string YellowFill,
    string YellowBorder,
    string BlueFill,
    string GrayFill,
    string VideoYellow,
    string VideoBlue,
    string VideoRed,
    string VideoGreen);

public sealed record LegacyStyleRule(
    string Id,
    bool Enabled,
    string RiskLevel,
    IReadOnlyList<string> AllowedProperties,
    string Scope,
    double? BorderWeightPt,
    double? CornerRadiusAdj);

public sealed record StyleBehaviorRules(
    bool DoNotMoveShapes,
    bool DoNotResizeShapes,
    bool AllowTextBoxWidthExpansion,
    bool DoNotModifyAnimations,
    bool DoNotModifySlideTransitions,
    bool DisableAdvanceOnClick,
    bool FormulaTextStyleDefault,
    bool FormulaConversionDefault,
    IReadOnlyList<string> VideoSlideKeywords);

public sealed record SymbolsConfigDocument(
    int SchemaVersion,
    string Standard,
    string UpdatedAt,
    ItalicSymbolSpec ItalicRequired,
    UprightSymbolSpec UprightRequired,
    SymbolFormattingRules FormattingRules);

public sealed record ItalicSymbolSpec(
    IReadOnlyList<string> QuantitySymbols,
    IReadOnlyList<string> GeometryAndVariables,
    IReadOnlyList<string> VariableSubscripts);

public sealed record UprightSymbolSpec(
    IReadOnlyList<string> Units,
    IReadOnlyList<string> SiPrefixes,
    IReadOnlyList<string> MathConstantsAndFunctions,
    IReadOnlyList<string> ChemicalSymbols,
    IReadOnlyList<string> DescriptiveSubscripts,
    IReadOnlyList<string> CircuitMeterLabels);

public sealed record SymbolFormattingRules(
    bool ForbidSpaceInsideCelsius,
    bool SpaceBetweenNumberAndUnitInProse,
    string BodyInlineUnitFont,
    string FormulaUnitFont,
    string FormulaEastAsianSubscriptFont,
    string LatexUnitWrapperPattern);

public sealed record PhysicsPptSpecBundle(
    string RepoRoot,
    RuleRegistryDocument Registry,
    StyleConfigDocument Style,
    SymbolsConfigDocument Symbols)
{
    public double HighlightBorderWeightPt =>
        Style.StyleRules.FirstOrDefault(r => r.Id == "STYLE.HIGHLIGHT.BOX_SHAPE")?.BorderWeightPt ?? 2.0;

    public double HighlightCornerRadiusAdj =>
        Style.StyleRules.FirstOrDefault(r => r.Id == "STYLE.HIGHLIGHT.BOX_SHAPE")?.CornerRadiusAdj ?? 0.1;

    public RuleDefinition? FindRule(string ruleId) =>
        Registry.Rules.FirstOrDefault(r => r.Id.Equals(ruleId, StringComparison.Ordinal));
}
