using PptKit.Core.Engine;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Text;
using System.Text.Json;

Console.OutputEncoding = Encoding.UTF8;

if (args.Length == 0 || args[0] is "--help" or "-h" or "help")
{
    PrintHelp();
    return 0;
}

var command = args[0].ToLowerInvariant();
var options = ParseOptions(args.Skip(1).ToArray());

var repoRoot = options.TryGetValue("repo", out var r) && !string.IsNullOrWhiteSpace(r)
    ? Path.GetFullPath(r)
    : FindRepoRoot(Directory.GetCurrentDirectory());

var jsonOptions = new JsonSerializerOptions { WriteIndented = true };

try
{
    var spec = SpecLoader.LoadFromRepoRoot(repoRoot);
    var engine = new PptKitEngine(spec);

    switch (command)
    {
        case "export-rules-doc":
        {
            var outPath = options.TryGetValue("out", out var o) && !string.IsNullOrWhiteSpace(o)
                ? Path.GetFullPath(o)
                : Path.Combine(repoRoot, "docs", "规范规则覆盖索引.md");
            var md = SpecLoader.GenerateRulesIndexMarkdown(spec);
            Directory.CreateDirectory(Path.GetDirectoryName(outPath)!);
            File.WriteAllText(outPath, md.Replace("\r\n", "\n"), new UTF8Encoding(false));
            Console.WriteLine($"Exported rules index to: {outPath}");
            return 0;
        }

        case "export-template":
        {
            var outPath = options.TryGetValue("out", out var o) && !string.IsNullOrWhiteSpace(o)
                ? Path.GetFullPath(o)
                : Path.Combine(repoRoot, "templates", "physics-16x9.potx");
            TemplateBuilder.BuildPhysicsTemplate(spec, outPath);
            Console.WriteLine($"Exported PowerPoint template to: {outPath}");
            return 0;
        }

        case "export-roles":
        {
            var input = RequireOption(options, "input");
            var overrides = LoadOptionalRoles(options);
            var roles = engine.ExportSlideRoles(input, overrides);
            WriteOptionalJson(options, "json", roles, jsonOptions);
            foreach (var item in roles)
            {
                Console.WriteLine($"  slide {item.SlideNumber,2} [{item.Role,-8}] shapes={item.ShapeCount,2} layout={item.LayoutName ?? "(none)"} | {item.PreviewText}");
            }
            return 0;
        }

        case "dump-styles":
        {
            var input = RequireOption(options, "input");
            var rows = engine.DumpResolvedStyles(input);
            WriteOptionalJson(options, "json", rows, jsonOptions);
            Console.WriteLine($"Dumped {rows.Count} resolved text run(s) from {Path.GetFileName(input)}.");
            return 0;
        }

        case "lint":
        {
            var input = RequireOption(options, "input");
            var ruleFilter = ParseRuleFilter(options);
            var strict = options.ContainsKey("strict");
            options.TryGetValue("profile", out var profile);
            var roles = LoadOptionalRoles(options);
            var baseline = LoadOptionalBaseline(options);

            var report = engine.Lint(input, new LintOptions(ruleFilter, profile, roles, baseline));

            WriteOptionalJson(options, "json", report, jsonOptions);
            if (options.TryGetValue("export-baseline", out var blOut) && !string.IsNullOrWhiteSpace(blOut) && blOut != "true")
            {
                PptKitEngine.ExportBaselineFingerprints(report, blOut);
                Console.WriteLine($"Exported baseline fingerprints to: {Path.GetFullPath(blOut)}");
            }
            if (options.TryGetValue("teacher-checklist", out var clOut) && !string.IsNullOrWhiteSpace(clOut) && clOut != "true")
            {
                var fullCl = Path.GetFullPath(clOut);
                Directory.CreateDirectory(Path.GetDirectoryName(fullCl)!);
                File.WriteAllText(fullCl, PptKitEngine.GenerateTeacherChecklistMarkdown(report, spec).Replace("\r\n", "\n"), new UTF8Encoding(false));
                Console.WriteLine($"Exported teacher checklist to: {fullCl}");
            }

            PrintLintSummary(report);

            if (strict && !report.MechanicalGatePassed) return 1;
            return 0;
        }

        case "plan":
        {
            var input = RequireOption(options, "input");
            var ruleFilter = ParseRuleFilter(options);
            var roles = LoadOptionalRoles(options);
            var plan = engine.Plan(input, ruleFilter, roles);

            WriteOptionalJson(options, "json", plan, jsonOptions);
            Console.WriteLine($"Plan for {Path.GetFileName(plan.SourcePath)}: {plan.TotalChanges} planned change(s) across {plan.EnabledRules.Count} rule(s).");
            foreach (var grp in plan.Changes.GroupBy(c => c.RuleId))
            {
                Console.WriteLine($"  - {grp.Key}: {grp.Count()} change(s)");
            }
            return 0;
        }

        case "apply":
        {
            var input = RequireOption(options, "input");
            var output = RequireOption(options, "output");
            var ruleFilter = ParseRuleFilter(options);
            var roles = LoadOptionalRoles(options);
            var report = engine.ApplyAndVerify(input, output, ruleFilter, roles);

            WriteOptionalJson(options, "json", report, jsonOptions);
            Console.WriteLine($"Apply {Path.GetFileName(report.SourcePath)} -> {report.OutputPath}");
            Console.WriteLine($"  Planned={report.PlannedChangeCount}, Applied={report.AppliedChangeCount}, Invariants+WriteGuard={(report.InvariantCheck.Passed ? "PASSED" : $"FAILED({report.InvariantCheck.BlockerCount})")}, Verification={(report.VerificationPassed ? "PASSED" : "FAILED")}");
            PrintLintSummary(report.PostApplyLint);

            return report.VerificationPassed ? 0 : 1;
        }

        case "remediate-overflow":
        {
            var source = RequireOption(options, "source");
            var candidate = RequireOption(options, "target");
            var output = RequireOption(options, "output");
            var regJson = RequireOption(options, "regressions");
            var action = options.TryGetValue("action", out var act) && !string.IsNullOrWhiteSpace(act) ? act : "shrink";
            var scale = options.TryGetValue("scale", out var sc) && double.TryParse(sc, out var scVal) ? scVal : 0.92;
            var minPt = options.TryGetValue("min-pt", out var mp) && double.TryParse(mp, out var mpVal) ? mpVal : 24.0;

            var targets = LayoutReflowRemediation.LoadRegressionsFromMeasureJson(regJson);
            var report = LayoutReflowRemediation.Remediate(spec, source, candidate, output, targets, action, scale, minPt);

            WriteOptionalJson(options, "json", report, jsonOptions);
            Console.WriteLine($"RemediateOverflow ({report.Mode}) -> {report.OutputPath}");
            Console.WriteLine($"  Shrunk={report.ShrunkCount}, RolledBack={report.RolledBackCount}, OpenXmlValid={(report.OpenXmlValid ? "PASSED" : "FAILED")}, WriteGuard={(report.WriteGuardPassed ? "PASSED" : "FAILED")}");
            foreach (var d in report.Decisions)
            {
                Console.WriteLine($"  slide {d.Slide,2} [{d.Action,-18}] {d.ShapeName} (id={d.ShapeId}): {d.Details}");
            }
            return (report.OpenXmlValid && report.WriteGuardPassed) ? 0 : 1;
        }

        case "brand-refresh":
        {
            var input = RequireOption(options, "input");
            var output = RequireOption(options, "output");
            options.TryGetValue("assets", out var assetsDir);
            var report = BrandRefreshProcessor.Apply(spec, input, output, assetsDir);

            WriteOptionalJson(options, "json", report, jsonOptions);
            Console.WriteLine($"BrandRefresh {Path.GetFileName(report.SourcePath)} -> {report.OutputPath}");
            Console.WriteLine($"  Slides={report.SlideCount}, Modified={report.ModifiedSlides}, OpenXmlValid={(report.OpenXmlValid ? "PASSED" : "FAILED")}");
            foreach (var s in report.Slides)
            {
                Console.WriteLine($"  slide {s.SlideNumber,2} {s.Role,-8} {string.Join("; ", s.Actions)}");
            }
            return report.OpenXmlValid ? 0 : 1;
        }

        default:
            Console.Error.WriteLine($"Unknown command: {command}");
            PrintHelp();
            return 2;
    }
}
catch (Exception ex)
{
    Console.Error.WriteLine($"ERROR: {ex.Message}");
    return 2;
}

static void PrintHelp()
{
    Console.WriteLine("pptkit - Deterministic OpenXML spec linter & planned fixer for physics-ppt-toolkit");
    Console.WriteLine("Commands:");
    Console.WriteLine("  pptkit lint --input <file.pptx> [--rules <ids>] [--profile style-only] [--roles <roles.json>] [--baseline <bl.json>] [--export-baseline <out.json>] [--teacher-checklist <out.md>] [--strict] [--json <out.json>] [--repo <root>]");
    Console.WriteLine("  pptkit export-roles --input <file.pptx> [--json <roles.json>] [--repo <root>]");
    Console.WriteLine("  pptkit plan --input <file.pptx> [--rules <ids>] [--roles <roles.json>] [--json <plan.json>] [--repo <root>]");
    Console.WriteLine("  pptkit apply --input <src.pptx> --output <dst.pptx> [--rules <ids>] [--roles <roles.json>] [--json <report.json>] [--repo <root>]");
    Console.WriteLine("  pptkit remediate-overflow --source <orig.pptx> --target <cand.pptx> --output <dst.pptx> --regressions <measure.json> [--action shrink|rollback] [--scale 0.92] [--min-pt 24] [--json <out.json>]");
    Console.WriteLine("  pptkit brand-refresh --input <src.pptx> --output <dst.pptx> [--assets <dir>] [--json <report.json>] [--repo <root>]");
    Console.WriteLine("  pptkit export-rules-doc [--out <path.md>] [--repo <root>]");
    Console.WriteLine("  pptkit export-template [--out <path.potx>] [--repo <root>]");
}

static IReadOnlyDictionary<int, SlideRole>? LoadOptionalRoles(Dictionary<string, string> options)
{
    if (!options.TryGetValue("roles", out var p) || string.IsNullOrWhiteSpace(p) || p == "true") return null;
    return PptKitEngine.LoadRoleOverrides(p);
}

static IReadOnlySet<string>? LoadOptionalBaseline(Dictionary<string, string> options)
{
    if (!options.TryGetValue("baseline", out var p) || string.IsNullOrWhiteSpace(p) || p == "true") return null;
    return PptKitEngine.LoadBaselineFingerprints(p);
}

static Dictionary<string, string> ParseOptions(string[] tokens)
{
    var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    for (var i = 0; i < tokens.Length; i++)
    {
        var tok = tokens[i];
        if (!tok.StartsWith("--", StringComparison.Ordinal)) continue;
        var key = tok[2..];
        if (i + 1 < tokens.Length && !tokens[i + 1].StartsWith("--", StringComparison.Ordinal))
        {
            map[key] = tokens[++i];
        }
        else
        {
            map[key] = "true";
        }
    }
    return map;
}

static string RequireOption(Dictionary<string, string> options, string name)
{
    if (!options.TryGetValue(name, out var val) || string.IsNullOrWhiteSpace(val) || val == "true")
        throw new ArgumentException($"Missing required option --{name}");
    return val;
}

static HashSet<string>? ParseRuleFilter(Dictionary<string, string> options)
{
    if (!options.TryGetValue("rules", out var raw) || string.IsNullOrWhiteSpace(raw) || raw == "true")
        return null;
    return raw.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
        .ToHashSet(StringComparer.Ordinal);
}

static void WriteOptionalJson<T>(Dictionary<string, string> options, string key, T payload, JsonSerializerOptions jsonOptions)
{
    if (!options.TryGetValue(key, out var jsonPath) || string.IsNullOrWhiteSpace(jsonPath) || jsonPath == "true")
        return;
    var full = Path.GetFullPath(jsonPath);
    Directory.CreateDirectory(Path.GetDirectoryName(full)!);
    File.WriteAllText(full, JsonSerializer.Serialize(payload, jsonOptions), new UTF8Encoding(false));
}

static void PrintLintSummary(LintReport report)
{
    Console.WriteLine($"Lint Summary: {Path.GetFileName(report.PptxPath)} ({report.SlideCount} slides, sha256={report.PptxSha256[..12]}...)");
    Console.WriteLine($"  MechanicalGate={(report.MechanicalGatePassed ? "PASSED" : "VIOLATED")} | TeacherChecklist={report.TeacherChecklistRules} | BaselineSuppressed={report.BaselineSuppressedFindings}");
    Console.WriteLine($"  Rules: Compliant={report.CompliantRules}, Violated={report.ViolatedRules}, NotApplicable={report.NotApplicableRules}, Indeterminate={report.IndeterminateRules}, ApprovedException={report.ApprovedExceptionRules}");
    foreach (var rule in report.Rules)
    {
        Console.WriteLine($"  [{rule.Status,-17}] {rule.RuleId,-36} cov=({rule.Coverage.Inspected}/{rule.Coverage.Discovered}, skip={rule.Coverage.Skipped}) viol={rule.ViolationCount} indet={rule.IndeterminateCount}");
    }
}

static string FindRepoRoot(string startDir)
{
    var dir = new DirectoryInfo(startDir);
    while (dir is not null)
    {
        if (File.Exists(Path.Combine(dir.FullName, "config", "physics-ppt-rules.json")))
            return dir.FullName;
        dir = dir.Parent;
    }
    return startDir;
}
