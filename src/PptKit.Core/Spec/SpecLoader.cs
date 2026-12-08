using System.Text;
using System.Text.Json;

namespace PptKit.Core.Spec;

public static class SpecLoader
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true
    };

    public static PhysicsPptSpecBundle LoadFromRepoRoot(string repoRoot)
    {
        var fullRoot = Path.GetFullPath(repoRoot);
        var rulesPath = Path.Combine(fullRoot, "config", "physics-ppt-rules.json");
        if (!File.Exists(rulesPath))
            throw new FileNotFoundException($"Rule registry not found: {rulesPath}");

        var registry = Deserialize<RuleRegistryDocument>(rulesPath);
        if (registry.SchemaVersion != 1)
            throw new InvalidDataException($"Unsupported rules schemaVersion: {registry.SchemaVersion}");

        var stylePath = Path.GetFullPath(Path.Combine(fullRoot, registry.ConfigSources.StyleConfig));
        var symbolsPath = Path.GetFullPath(Path.Combine(fullRoot, registry.ConfigSources.SymbolsConfig));

        if (!File.Exists(stylePath))
            throw new FileNotFoundException($"Style config not found: {stylePath}");
        if (!File.Exists(symbolsPath))
            throw new FileNotFoundException($"Symbols config not found: {symbolsPath}");

        var style = Deserialize<StyleConfigDocument>(stylePath);
        var symbols = Deserialize<SymbolsConfigDocument>(symbolsPath);

        if (style.SchemaVersion != 1)
            throw new InvalidDataException($"Unsupported style schemaVersion: {style.SchemaVersion}");
        if (symbols.SchemaVersion != 1)
            throw new InvalidDataException($"Unsupported symbols schemaVersion: {symbols.SchemaVersion}");

        var duplicateIds = registry.Rules
            .GroupBy(r => r.Id, StringComparer.Ordinal)
            .Where(g => g.Count() > 1)
            .Select(g => g.Key)
            .ToList();
        if (duplicateIds.Count > 0)
            throw new InvalidDataException($"Duplicate rule IDs in registry: {string.Join(", ", duplicateIds)}");

        return new PhysicsPptSpecBundle(fullRoot, registry, style, symbols);
    }

    public static string GenerateRulesIndexMarkdown(PhysicsPptSpecBundle bundle)
    {
        var sb = new StringBuilder();
        sb.AppendLine("# 物理 PPT 规范规则覆盖索引（自动派生）");
        sb.AppendLine();
        sb.AppendLine("> 本文件由 `pptkit export-rules-doc` 从以下唯一机读真源自动生成，请勿手工修改数值，变更请更新配置后重新生成：");
        sb.AppendLine("> - `config/physics-ppt-rules.json`");
        sb.AppendLine("> - `config/physics-ppt-style.config.json`");
        sb.AppendLine("> - `config/physics-symbols.json`");
        sb.AppendLine();
        sb.AppendLine($"真源更新时间：`{bundle.Registry.UpdatedAt}` | 已登记规则数：**{bundle.Registry.Rules.Count}**");
        sb.AppendLine();
        sb.AppendLine("## 1. 关键样式与符号参数快照");
        sb.AppendLine();
        sb.AppendLine("| 参数域 | 当前真源值 |");
        sb.AppendLine("|---|---|");
        sb.AppendLine($"| 字体族 | 中文 `{bundle.Style.Fonts.Chinese}` / 英文数字 `{bundle.Style.Fonts.Latin}` / 公式 `{bundle.Style.Fonts.Math}` / 公式中文角标 `{bundle.Style.Fonts.MathEastAsian}` |");
        sb.AppendLine($"| 字号边界 | 正文 `{bundle.Style.FontSizes.Body} pt` / 封顶 `{bundle.Style.FontSizes.BodyMax} pt` / 最小告警 `{bundle.Style.FontSizes.Minimum} pt` / 展示大字免封顶 `{bundle.Style.FontSizes.DisplayTitleMin} pt` / 页脚 `{bundle.Style.FontSizes.Footer} pt` |");
        sb.AppendLine($"| 强调框规范 | 结论底色 `{bundle.Style.Colors.YellowFill}` / 边框 `{bundle.Style.Colors.YellowBorder}` (`{bundle.HighlightBorderWeightPt} pt`) / 圆角 `adj={bundle.HighlightCornerRadiusAdj}` / 媒体标签 `{bundle.Style.Colors.VideoYellow}` |");
        sb.AppendLine($"| 换片防误触 | `disableAdvanceOnClick = {bundle.Style.Rules.DisableAdvanceOnClick.ToString().ToLowerInvariant()}` |");
        sb.AppendLine($"| GB/T 3102 符号表 | 物理量斜体 `{bundle.Symbols.ItalicRequired.QuantitySymbols.Count}` 项 / 物理单位正体 `{bundle.Symbols.UprightRequired.Units.Count}` 项 / 摄氏度禁空格 `{bundle.Symbols.FormattingRules.ForbidSpaceInsideCelsius.ToString().ToLowerInvariant()}` |");
        sb.AppendLine();
        sb.AppendLine("## 2. 规则覆盖与验证归宿总表");
        sb.AppendLine();
        sb.AppendLine("| 规则编号 | 名称 | 域 | 层级 | 通道 | 风险 | 自动化级别 | Lint 归宿 | Fix 归宿 | 验证方式 |");
        sb.AppendLine("|---|---|---|---|---|---|---|---|---|---|");
        foreach (var r in bundle.Registry.Rules)
        {
            sb.AppendLine($"| `{r.Id}` | {r.Name} | {r.Domain} | `{r.EffectiveTier}` | `{r.EffectiveChannel}` | {r.RiskLevel} | `{r.AutomationLevel}` | `{r.LintImplementation}` | `{r.FixImplementation}` | {r.VerificationMethod} |");
        }
        sb.AppendLine();
        sb.AppendLine("## 3. 逐条规则目标与豁免边界");
        sb.AppendLine();
        foreach (var r in bundle.Registry.Rules)
        {
            sb.AppendLine($"### `{r.Id}` — {r.Name}");
            sb.AppendLine($"- **适用范围**：{r.Scope}");
            sb.AppendLine($"- **目标状态**：{r.TargetState}");
            sb.AppendLine($"- **允许修改属性**：{(r.AllowedProperties.Count == 0 ? "无（只读检查或人工判断）" : string.Join(", ", r.AllowedProperties.Select(p => $"`{p}`")))}");
            sb.AppendLine($"- **参数绑定**：{(r.ConfigBindings.Count == 0 ? "无" : string.Join(", ", r.ConfigBindings.Select(b => $"`{b}`")))}");
            sb.AppendLine($"- **豁免边界**：{(r.Exemptions.Count == 0 ? "无" : string.Join("；", r.Exemptions))}");
            sb.AppendLine();
        }
        return sb.ToString();
    }

    private static T Deserialize<T>(string path)
    {
        var json = File.ReadAllText(path, Encoding.UTF8);
        return JsonSerializer.Deserialize<T>(json, JsonOptions)
            ?? throw new InvalidDataException($"Failed to deserialize JSON file: {path}");
    }
}
