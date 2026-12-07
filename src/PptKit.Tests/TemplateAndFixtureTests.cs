using DocumentFormat.OpenXml.Presentation;
using PptKit.Core.Engine;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace PptKit.Tests;

public sealed class TemplateAndFixtureTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "pptkit-tpl-" + Guid.NewGuid().ToString("N"));
    private readonly PhysicsPptSpecBundle _spec;
    private readonly PptKitEngine _engine;

    public TemplateAndFixtureTests()
    {
        _spec = SpecLoader.LoadFromRepoRoot(TestDeckBuilder.FindRepoRoot());
        _engine = new PptKitEngine(_spec);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, recursive: true);
    }

    [Fact]
    public void ShippedTemplate_PassesStrictLint_AndExportTemplateMatches()
    {
        var templatePath = Path.Combine(_spec.RepoRoot, "templates", "physics-16x9.potx");
        Assert.True(File.Exists(templatePath), $"Missing shipped template: {templatePath}");

        var report = _engine.Lint(templatePath);
        Assert.True(report.StrictPassed, $"Template strict lint failed: {string.Join("; ", report.Rules.Where(r => r.Status == RuleStatus.Violated).Select(r => r.RuleId))}");
        Assert.Equal(0, report.ViolatedRules);

        var freshPath = Path.Combine(_tempDir, "fresh.potx");
        TemplateBuilder.BuildPhysicsTemplate(_spec, freshPath);
        var freshReport = _engine.Lint(freshPath);
        Assert.True(freshReport.StrictPassed);

        // Drift lock: shipped template must match fresh config-derived theme fonts, slide size and layout names.
        static (long Cx, long Cy, string? MajorLt, string? MajorEa, string? MinorLt, string? MinorEa, string[] Layouts) ExtractTemplateSignature(string path)
        {
            using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(path, false);
            var pres = doc.PresentationPart!;
            var sz = pres.Presentation!.SlideSize!;
            var master = pres.SlideMasterParts.First();
            var fontScheme = master.ThemePart!.Theme!.ThemeElements!.FontScheme!;
            var layouts = master.SlideLayoutParts
                .Select(lp => lp.SlideLayout?.CommonSlideData?.Name?.Value ?? string.Empty)
                .OrderBy(n => n, StringComparer.Ordinal)
                .ToArray();
            return (
                sz.Cx?.Value ?? 0,
                sz.Cy?.Value ?? 0,
                fontScheme.MajorFont?.LatinFont?.Typeface?.Value,
                fontScheme.MajorFont?.EastAsianFont?.Typeface?.Value,
                fontScheme.MinorFont?.LatinFont?.Typeface?.Value,
                fontScheme.MinorFont?.EastAsianFont?.Typeface?.Value,
                layouts);
        }

        var shippedSig = ExtractTemplateSignature(templatePath);
        var freshSig = ExtractTemplateSignature(freshPath);
        Assert.Equal(freshSig.Cx, shippedSig.Cx);
        Assert.Equal(freshSig.Cy, shippedSig.Cy);
        Assert.Equal(freshSig.MajorLt, shippedSig.MajorLt);
        Assert.Equal(freshSig.MajorEa, shippedSig.MajorEa);
        Assert.Equal(freshSig.MinorLt, shippedSig.MinorLt);
        Assert.Equal(freshSig.MinorEa, shippedSig.MinorEa);
        Assert.Equal(freshSig.Layouts, shippedSig.Layouts);
    }

    [Fact]
    public void ShippedRegressionFixture_TriggersExpectedHistoricalFailures_AndApplyFixesCleanly()
    {
        var fixturePath = Path.Combine(_spec.RepoRoot, "examples", "fixtures", "regression-mixed-failures.pptx");
        Assert.True(File.Exists(fixturePath), $"Missing regression fixture: {fixturePath}");

        var beforeReport = _engine.Lint(fixturePath);
        Assert.False(beforeReport.StrictPassed);

        var expectedViolated = new[]
        {
            "SLIDE.TRANSITION.ADVANCE_ON_CLICK",
            "SYMBOL.GB3102.CELSIUS_SPACE",
            "SYMBOL.GB3102.UPRIGHT_UNITS",
            "TEXT.FONT.FAMILY",
            "TEXT.FONT.SIZE_CAP",
            "TEXT.BOLD.VISIBILITY",
            "BOX.HIGHLIGHT.UNIFIED",
            "STYLE.DECORATIVE.EFFECTS"
        };
        foreach (var id in expectedViolated)
        {
            Assert.Equal(RuleStatus.Violated, beforeReport.Rules.Single(r => r.RuleId == id).Status);
        }

        var fixedPath = Path.Combine(_tempDir, "regression-fixed.pptx");
        var applyReport = _engine.ApplyAndVerify(fixturePath, fixedPath);
        Assert.True(applyReport.VerificationPassed);
        Assert.True(applyReport.InvariantCheck.Passed);
        foreach (var id in expectedViolated)
        {
            Assert.Equal(RuleStatus.Compliant, applyReport.PostApplyLint.Rules.Single(r => r.RuleId == id).Status);
        }
    }

    [Fact]
    public void ShippedRulesIndexDoc_MatchesGeneratedTruth_NoDriftAllowed()
    {
        var docPath = Path.Combine(_spec.RepoRoot, "docs", "规范规则覆盖索引.md");
        Assert.True(File.Exists(docPath), $"Missing derived rules index: {docPath}");

        var actual = File.ReadAllText(docPath).Replace("\r\n", "\n");
        var expected = SpecLoader.GenerateRulesIndexMarkdown(_spec).Replace("\r\n", "\n");
        Assert.Equal(expected, actual);
    }
}
