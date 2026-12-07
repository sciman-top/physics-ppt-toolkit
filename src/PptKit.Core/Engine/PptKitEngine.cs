using DocumentFormat.OpenXml.Packaging;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Rules;
using PptKit.Core.Spec;
using System.Security.Cryptography;
using System.Xml.Linq;

namespace PptKit.Core.Engine;

public sealed class PptKitEngine
{
    private readonly PhysicsPptSpecBundle _spec;
    private readonly Dictionary<string, IPptRule> _rulesById;

    public PptKitEngine(PhysicsPptSpecBundle spec)
    {
        _spec = spec;
        _rulesById = RuleRegistry.CreateAll().ToDictionary(r => r.RuleId, StringComparer.Ordinal);
    }

    public LintReport Lint(string pptxPath, IReadOnlySet<string>? onlyRuleIds = null)
    {
        var fullPath = Path.GetFullPath(pptxPath);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException($"PPTX not found: {fullPath}");

        var sha = ComputeSha256Hex(fullPath);
        using var doc = PresentationDocument.Open(fullPath, false);
        var ctx = BuildAuditContext(fullPath, doc);

        var outcomes = new List<RuleOutcome>();
        foreach (var def in _spec.Registry.Rules)
        {
            if (!def.Enabled) continue;
            if (onlyRuleIds is not null && !onlyRuleIds.Contains(def.Id)) continue;

            if (_rulesById.TryGetValue(def.Id, out var impl))
            {
                outcomes.Add(impl.Audit(ctx, def));
            }
            else
            {
                outcomes.Add(RuleRegistry.BuildManualOrUnimplementedOutcome(def));
            }
        }

        var violated = outcomes.Count(o => o.Status == RuleStatus.Violated);
        var compliant = outcomes.Count(o => o.Status == RuleStatus.Compliant);
        var notApplicable = outcomes.Count(o => o.Status == RuleStatus.NotApplicable);
        var indeterminate = outcomes.Count(o => o.Status == RuleStatus.Indeterminate);
        var approved = outcomes.Count(o => o.Status == RuleStatus.ApprovedException);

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
            outcomes);
    }

    public FixPlan Plan(string pptxPath, IReadOnlySet<string>? onlyRuleIds = null)
    {
        var fullPath = Path.GetFullPath(pptxPath);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException($"PPTX not found: {fullPath}");

        var sha = ComputeSha256Hex(fullPath);
        using var doc = PresentationDocument.Open(fullPath, false);
        var ctx = BuildAuditContext(fullPath, doc);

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

    public ApplyReport ApplyAndVerify(string sourcePath, string outputPath, IReadOnlySet<string>? onlyRuleIds = null)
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
        var plan = Plan(fullSource, onlyRuleIds);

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

        // 3. Independent post-save reopen verification: invariant comparison + lint
        var afterInvariant = InvariantExtractor.Extract(fullOutput);
        var allowCelsiusChange = plan.EnabledRules.Contains("SYMBOL.GB3102.CELSIUS_SPACE", StringComparer.Ordinal);
        var invariantResult = InvariantExtractor.Compare(beforeInvariant, afterInvariant, allowCelsiusChange);
        var postLint = Lint(fullOutput);

        // Check that all targeted rules have zero remaining violations and OpenXML package is valid
        var targetRuleSet = plan.EnabledRules.ToHashSet(StringComparer.Ordinal);
        targetRuleSet.Add("PACKAGE.OPENXML.VALID");
        var targetedViolations = postLint.Rules
            .Where(r => targetRuleSet.Contains(r.RuleId))
            .Sum(r => r.ViolationCount);

        var verificationPassed = invariantResult.Passed && targetedViolations == 0;
        var outSha = ComputeSha256Hex(fullOutput);

        return new ApplyReport(
            fullSource,
            plan.SourceSha256,
            fullOutput,
            outSha,
            DateTimeOffset.Now,
            plan.TotalChanges,
            appliedCount,
            invariantResult,
            postLint,
            verificationPassed);
    }

    private AuditContext BuildAuditContext(string fullPath, PresentationDocument doc)
    {
        var slideParts = SlideRoleClassifier.GetSlidePartsInPresentationOrder(doc.PresentationPart);
        var slides = new List<SlideContext>(slideParts.Count);
        for (var i = 0; i < slideParts.Count; i++)
        {
            var xdoc = XDocument.Parse(slideParts[i].Slide.OuterXml, LoadOptions.PreserveWhitespace);
            var role = SlideRoleClassifier.ClassifySlide(xdoc, i + 1);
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
