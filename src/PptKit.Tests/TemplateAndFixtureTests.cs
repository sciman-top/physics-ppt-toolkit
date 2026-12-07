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
