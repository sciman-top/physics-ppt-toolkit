using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Rules;
using PptKit.Core.Spec;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;

namespace PptKit.Core.Engine;

public sealed record LintOptions(
    IReadOnlySet<string>? OnlyRuleIds = null,
    string? Profile = null,
    IReadOnlyDictionary<int, SlideRole>? RoleOverrides = null,
    IReadOnlySet<string>? BaselineFingerprints = null);

public sealed record SlideRoleSnapshotItem(
    int SlideNumber,
    string Role,
    string? LayoutName,
    int ShapeCount,
    string PreviewText);

public sealed record ResolvedRunStyleDump(
    int Slide,
    string ShapeId,
    string ShapeName,
    int RunIndex,
    string Text,
    string? LatinFont,
    string? EastAsianFont,
    double? SizePt,
    bool? Bold,
    bool? Italic);

public sealed class PptKitEngine
{
    private readonly PhysicsPptSpecBundle _spec;
    private readonly Dictionary<string, IPptRule> _rulesById;

    public PptKitEngine(PhysicsPptSpecBundle spec)
    {
        _spec = spec;
        _rulesById = RuleRegistry.CreateAll().ToDictionary(r => r.RuleId, StringComparer.Ordinal);
    }

    public LintReport Lint(string pptxPath, IReadOnlySet<string>? onlyRuleIds = null) =>
        Lint(pptxPath, new LintOptions(OnlyRuleIds: onlyRuleIds));

    public LintReport Lint(string pptxPath, LintOptions options)
    {
        var fullPath = Path.GetFullPath(pptxPath);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException($"PPTX not found: {fullPath}");

        var sha = ComputeSha256Hex(fullPath);
        using var doc = PresentationDocument.Open(fullPath, false);
        var ctx = BuildAuditContext(fullPath, doc, options.RoleOverrides);
        var isStyleOnlyProfile = string.Equals(options.Profile, "style-only", StringComparison.OrdinalIgnoreCase);

        var outcomes = new List<RuleOutcome>();
        var suppressedTotal = 0;

        foreach (var def in _spec.Registry.Rules)
        {
            if (!def.Enabled) continue;
            if (options.OnlyRuleIds is not null && !options.OnlyRuleIds.Contains(def.Id)) continue;

            RuleOutcome rawOutcome;
            if (isStyleOnlyProfile && string.Equals(def.Id, "FORMULA.CARRIER.NO_ACTIVE_OLE", StringComparison.Ordinal))
            {
                rawOutcome = new RuleOutcome(
                    def.Id, def.Name, def.Domain, def.AutomationLevel,
                    RuleStatus.ApprovedException, new CoverageStats(0, 0, 0, 0), 0, 0,
                    [new RuleFinding(def.Id, 0, "(presentation)", null, RuleStatus.ApprovedException, FindingSeverity.Info,
                        "style-only profile", "exempted", "Exempted by explicit --profile style-only.")]);
            }
            else if (_rulesById.TryGetValue(def.Id, out var impl))
            {
                rawOutcome = impl.Audit(ctx, def);
            }
            else
            {
                rawOutcome = RuleRegistry.BuildManualOrUnimplementedOutcome(def);
            }

            if (options.BaselineFingerprints is { Count: > 0 } && rawOutcome.Findings.Count > 0)
            {
                var remaining = new List<RuleFinding>();
                foreach (var f in rawOutcome.Findings)
                {
                    if (f.Status == RuleStatus.Violated && options.BaselineFingerprints.Contains(ComputeFindingFingerprint(f)))
                    {
                        suppressedTotal++;
                    }
                    else
                    {
                        remaining.Add(f);
                    }
                }
                if (remaining.Count != rawOutcome.Findings.Count)
                {
                    rawOutcome = RuleOutcomeHelper.Build(def, rawOutcome.Coverage, remaining);
                }
            }

            outcomes.Add(rawOutcome);
        }

        var violated = outcomes.Count(o => o.Status == RuleStatus.Violated);
        var compliant = outcomes.Count(o => o.Status == RuleStatus.Compliant);
        var notApplicable = outcomes.Count(o => o.Status == RuleStatus.NotApplicable);
        var indeterminate = outcomes.Count(o => o.Status == RuleStatus.Indeterminate);
        var approved = outcomes.Count(o => o.Status == RuleStatus.ApprovedException);

        var checklistRuleIds = _spec.Registry.Rules
            .Where(r => r.IsTeacherChecklist)
            .Select(r => r.Id)
            .ToHashSet(StringComparer.Ordinal);
        var teacherChecklistCount = outcomes.Count(o => checklistRuleIds.Contains(o.RuleId));
        var mechanicalViolated = outcomes.Count(o => !checklistRuleIds.Contains(o.RuleId) && o.Status == RuleStatus.Violated);

        return new LintReport(
            fullPath,
            sha,
            ctx.Slides.Count,
            DateTimeOffset.Now,
            StrictPassed: violated == 0,
            compliant,
            violated,
            notApplicable,
            indeterminate,
            approved,
            outcomes,
            MechanicalGatePassed: mechanicalViolated == 0,
            TeacherChecklistRules: teacherChecklistCount,
            BaselineSuppressedFindings: suppressedTotal);
    }

    public IReadOnlyList<SlideRoleSnapshotItem> ExportSlideRoles(string pptxPath, IReadOnlyDictionary<int, SlideRole>? roleOverrides = null)
    {
        var fullPath = Path.GetFullPath(pptxPath);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException($"PPTX not found: {fullPath}");

        using var doc = PresentationDocument.Open(fullPath, false);
        var ctx = BuildAuditContext(fullPath, doc, roleOverrides);
        var result = new List<SlideRoleSnapshotItem>(ctx.Slides.Count);
        foreach (var s in ctx.Slides)
        {
            var layoutName = s.SlidePart.SlideLayoutPart?.SlideLayout?.CommonSlideData?.Name?.Value;
            var spTree = s.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            var shapeCount = spTree?.Elements().Count(e => e.Name == OpenXmlNamespaces.P + "sp" || e.Name == OpenXmlNamespaces.P + "pic" || e.Name == OpenXmlNamespaces.P + "grpSp" || e.Name == OpenXmlNamespaces.P + "graphicFrame") ?? 0;
            var preview = string.Join(" / ", s.Document.Descendants(OpenXmlNamespaces.A + "t").Select(t => t.Value.Trim()).Where(v => !string.IsNullOrEmpty(v)));
            if (preview.Length > 60) preview = preview[..60] + "...";
            result.Add(new SlideRoleSnapshotItem(s.SlideNumber, s.Role.ToString(), layoutName, shapeCount, preview));
        }
        return result;
    }

    public IReadOnlyList<ResolvedRunStyleDump> DumpResolvedStyles(string pptxPath)
    {
        var fullPath = Path.GetFullPath(pptxPath);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException($"PPTX not found: {fullPath}");

        using var doc = PresentationDocument.Open(fullPath, false);
        var ctx = BuildAuditContext(fullPath, doc, null);
        var rows = new List<ResolvedRunStyleDump>();
        foreach (var s in ctx.Slides)
        {
            var spTree = s.Document.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
            if (spTree is null) continue;
            var idx = 0;
            foreach (var sp in spTree.Elements(OpenXmlNamespaces.P + "sp"))
            {
                idx++;
                var (shapeId, shapeName) = SlideRoleClassifier.GetShapeIdentity(sp, idx);
                var runIdx = 0;
                foreach (var p in sp.Descendants(OpenXmlNamespaces.A + "p"))
                {
                    foreach (var r in p.Elements(OpenXmlNamespaces.A + "r"))
                    {
                        if (r.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                        var text = r.Element(OpenXmlNamespaces.A + "t")?.Value ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(text)) continue;
                        var st = ctx.StyleResolver.Resolve(s.SlidePart, sp, p, r);
                        rows.Add(new ResolvedRunStyleDump(s.SlideNumber, shapeId, shapeName, runIdx++, text, st.LatinFont, st.EastAsianFont, st.FontSizePt, st.Bold, st.Italic));
                    }
                }
            }
        }
        return rows;
    }

    public FixPlan Plan(string pptxPath, IReadOnlySet<string>? onlyRuleIds = null, IReadOnlyDictionary<int, SlideRole>? roleOverrides = null)
    {
        var fullPath = Path.GetFullPath(pptxPath);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException($"PPTX not found: {fullPath}");

        var sha = ComputeSha256Hex(fullPath);
        using var doc = PresentationDocument.Open(fullPath, false);
        var ctx = BuildAuditContext(fullPath, doc, roleOverrides);

        var enabledRuleIds = new List<string>();
        var changes = new List<PlannedChange>();
        var skippedNotes = new List<string>();

        foreach (var def in _spec.Registry.Rules)
        {
            if (!def.Enabled) continue;
            if (onlyRuleIds is not null && !onlyRuleIds.Contains(def.Id)) continue;
            if (!string.Equals(def.FixImplementation, "PptKit", StringComparison.Ordinal))
            {
                if (onlyRuleIds is not null)
                    skippedNotes.Add($"{def.Id}: FixImplementation={def.FixImplementation} (not executed by PptKit).");
                continue;
            }
            if (!_rulesById.TryGetValue(def.Id, out var impl)) continue;

            enabledRuleIds.Add(def.Id);
            changes.AddRange(impl.PlanFixes(ctx, def));
        }

        return new FixPlan(
            fullPath,
            sha,
            DateTimeOffset.Now,
            enabledRuleIds,
            changes.Count,
            changes,
            skippedNotes);
    }

    public ApplyReport ApplyAndVerify(
        string sourcePath,
        string outputPath,
        IReadOnlySet<string>? onlyRuleIds = null,
        IReadOnlyDictionary<int, SlideRole>? roleOverrides = null)
    {
        var fullSource = Path.GetFullPath(sourcePath);
        var fullOutput = Path.GetFullPath(outputPath);

        if (!File.Exists(fullSource))
            throw new FileNotFoundException($"Source PPTX not found: {fullSource}");
        if (string.Equals(fullSource, fullOutput, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("OutputPath must differ from SourcePath; source PPTX is never modified in place.");

        var outDir = Path.GetDirectoryName(fullOutput);
        if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
            Directory.CreateDirectory(outDir);

        // 1. Read-only scan & invariant baseline + explicit plan
        var beforeInvariant = InvariantExtractor.Extract(fullSource);
        var plan = Plan(fullSource, onlyRuleIds, roleOverrides);

        // 2. Copy to isolated working copy and apply only planned changes
        File.Copy(fullSource, fullOutput, overwrite: true);
        var appliedCount = 0;

        using (var doc = PresentationDocument.Open(fullOutput, true))
        {
            foreach (var group in plan.Changes.GroupBy(c => c.RuleId, StringComparer.Ordinal))
            {
                if (_rulesById.TryGetValue(group.Key, out var impl))
                {
                    appliedCount += impl.ApplyFixes(doc, group.ToList(), _spec);
                }
            }
            doc.Save();
        }

        // 3. Independent post-save reopen verification: invariant + Default-Deny PackageWriteGuard + lint
        var afterInvariant = InvariantExtractor.Extract(fullOutput);
        var allowCelsiusChange = plan.EnabledRules.Contains("SYMBOL.GB3102.CELSIUS_SPACE", StringComparer.Ordinal);
        var invariantResult = InvariantExtractor.Compare(beforeInvariant, afterInvariant, allowCelsiusChange);
        var writeGuardResult = PackageWriteGuard.Verify(fullSource, fullOutput, new WriteGuardOptions(
            AllowNewMediaParts: false,
            AllowTextColorChanges: false,
            AllowCelsiusTextCleanup: allowCelsiusChange,
            AllowBrandSlideStructuralChanges: false));

        var combinedDiffs = invariantResult.Differences.Concat(writeGuardResult.Differences).ToList();
        var combinedInvariant = new InvariantCheckResult(
            invariantResult.Passed && writeGuardResult.Passed,
            invariantResult.BlockerCount + writeGuardResult.BlockerCount,
            combinedDiffs);

        var postLint = Lint(fullOutput, new LintOptions(RoleOverrides: roleOverrides));

        var targetRuleSet = plan.EnabledRules.ToHashSet(StringComparer.Ordinal);
        targetRuleSet.Add("PACKAGE.OPENXML.VALID");
        var targetedViolations = postLint.Rules
            .Where(r => targetRuleSet.Contains(r.RuleId))
            .Sum(r => r.ViolationCount);

        var verificationPassed = combinedInvariant.Passed && targetedViolations == 0;
        var outSha = ComputeSha256Hex(fullOutput);

        return new ApplyReport(
            fullSource,
            plan.SourceSha256,
            fullOutput,
            outSha,
            DateTimeOffset.Now,
            plan.TotalChanges,
            appliedCount,
            combinedInvariant,
            postLint,
            verificationPassed);
    }

    public static string ComputeFindingFingerprint(RuleFinding f) =>
        $"{f.RuleId}|{f.SlideNumber}|{f.ShapeId ?? f.ShapeName}|{f.Actual}";

    public static IReadOnlySet<string> LoadBaselineFingerprints(string baselinePath)
    {
        var json = File.ReadAllText(baselinePath, Encoding.UTF8);
        var items = JsonSerializer.Deserialize<List<string>>(json) ?? [];
        return items.ToHashSet(StringComparer.Ordinal);
    }

    public static void ExportBaselineFingerprints(LintReport report, string baselinePath)
    {
        var fingerprints = report.Rules
            .SelectMany(r => r.Findings)
            .Where(f => f.Status == RuleStatus.Violated)
            .Select(ComputeFindingFingerprint)
            .Distinct(StringComparer.Ordinal)
            .OrderBy(s => s, StringComparer.Ordinal)
            .ToList();
        var dir = Path.GetDirectoryName(Path.GetFullPath(baselinePath));
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
        File.WriteAllText(baselinePath, JsonSerializer.Serialize(fingerprints, new JsonSerializerOptions { WriteIndented = true }), new UTF8Encoding(false));
    }

    public static IReadOnlyDictionary<int, SlideRole> LoadRoleOverrides(string rolesPath)
    {
        var json = File.ReadAllText(rolesPath, Encoding.UTF8);
        using var doc = JsonDocument.Parse(json);
        var map = new Dictionary<int, SlideRole>();
        if (doc.RootElement.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in doc.RootElement.EnumerateArray())
            {
                if (item.TryGetProperty("SlideNumber", out var snEl) && item.TryGetProperty("Role", out var rEl)
                    && snEl.TryGetInt32(out var sn) && Enum.TryParse<SlideRole>(rEl.GetString(), true, out var role))
                {
                    map[sn] = role;
                }
            }
        }
        return map;
    }

    public static string GenerateTeacherChecklistMarkdown(LintReport report, PhysicsPptSpecBundle spec)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"# 教师交付确认单 — {Path.GetFileName(report.PptxPath)}");
        sb.AppendLine();
        sb.AppendLine($"- 文件 SHA-256：`{report.PptxSha256}`");
        sb.AppendLine($"- 页数：{report.SlideCount} 页 | 机械合规门禁：`{(report.MechanicalGatePassed ? "PASSED" : "VIOLATED")}`");
        sb.AppendLine();
        sb.AppendLine("## 需教师/AI 视觉确认项（Tier 3）");
        sb.AppendLine();
        foreach (var r in report.Rules)
        {
            var def = spec.FindRule(r.RuleId);
            if (def?.IsTeacherChecklist == true || r.Status == RuleStatus.Indeterminate)
            {
                sb.AppendLine($"- [ ] **`{r.RuleId}` — {r.Name}**（{r.Status}，待确认条目：{Math.Max(1, r.IndeterminateCount)}）");
                if (def is not null)
                    sb.AppendLine($"  - 目标：{def.TargetState}");
            }
        }
        return sb.ToString();
    }

    private AuditContext BuildAuditContext(string fullPath, PresentationDocument doc, IReadOnlyDictionary<int, SlideRole>? roleOverrides)
    {
        var slideParts = SlideRoleClassifier.GetSlidePartsInPresentationOrder(doc.PresentationPart);
        var slides = new List<SlideContext>(slideParts.Count);
        for (var i = 0; i < slideParts.Count; i++)
        {
            var xdoc = XDocument.Parse(slideParts[i].Slide.OuterXml, LoadOptions.PreserveWhitespace);
            var role = SlideRoleClassifier.ClassifySlide(xdoc, i + 1, slideParts[i], roleOverrides);
            slides.Add(new SlideContext(i + 1, slideParts[i], xdoc, role));
        }

        return new AuditContext
        {
            PptxPath = fullPath,
            Document = doc,
            Spec = _spec,
            StyleResolver = new EffectiveStyleResolver(),
            Slides = slides
        };
    }

    public static string ComputeSha256Hex(string filePath)
    {
        using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var hash = SHA256.HashData(stream);
        return Convert.ToHexString(hash).ToLowerInvariant();
    }
}
