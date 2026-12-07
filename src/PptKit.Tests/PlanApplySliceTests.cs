using DocumentFormat.OpenXml.Presentation;
using PptKit.Core.Engine;
using PptKit.Core.Model;
using PptKit.Core.Spec;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace PptKit.Tests;

public sealed class PlanApplySliceTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "pptkit-slice-" + Guid.NewGuid().ToString("N"));
    private readonly PptKitEngine _engine;

    public PlanApplySliceTests()
    {
        var spec = SpecLoader.LoadFromRepoRoot(TestDeckBuilder.FindRepoRoot());
        _engine = new PptKitEngine(spec);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, recursive: true);
    }

    [Fact]
    public void PlanApplyVerify_FixesTargetedViolations_PreservesExemptionsAndInvariants_AndIsIdempotent()
    {
        var sourcePath = TestDeckBuilder.CreateMinimalDeck(_tempDir, "source.pptx", (_, slidePart) =>
        {
            var spTree = slidePart.Slide.CommonSlideData!.ShapeTree!;
            // 1. Unbolded body with italic unit and Celsius inner space
            spTree.Append(TestDeckBuilder.CreateTextBox(
                2, "Body1", "电流 2 A，温度 25 ° C",
                bold: false, italic: true));
            // 2. Footer placeholder (must stay unbolded!)
            spTree.Append(TestDeckBuilder.CreateTextBox(
                3, "Footer1", "页脚 1",
                sizeCentiPt: 2000, bold: false, placeholderType: PlaceholderValues.Footer));
            // 3. Legacy highlight box (#FFF2CC rectangle)
            spTree.Append(TestDeckBuilder.CreateTextBox(
                4, "LegacyHighlight", "重要结论",
                bold: true, fillHex: "FFF2CC", presetGeom: A.ShapeTypeValues.Rectangle));
            // Note: Transition omitted -> AdvanceOnClick defaults to enabled (violates rule).
        });

        var sourceHashBefore = PptKitEngine.ComputeSha256Hex(sourcePath);
        var outputPath = Path.Combine(_tempDir, "fixed.pptx");

        // Step 1: Plan
        var plan = _engine.Plan(sourcePath);
        Assert.True(plan.TotalChanges >= 4, $"Expected >= 4 planned changes, got {plan.TotalChanges}");
        Assert.DoesNotContain(plan.Changes, c => c.ShapeName == "Footer1");

        // Step 2: Apply & Independent Post-Save Reopen Verify
        var applyReport = _engine.ApplyAndVerify(sourcePath, outputPath);
        Assert.True(applyReport.VerificationPassed, "Post-apply verification failed.");
        Assert.True(applyReport.InvariantCheck.Passed,
            $"Invariant violations: {string.Join("; ", applyReport.InvariantCheck.Differences.Select(d => $"{d.Scope}:{d.Property}"))}");
        Assert.Equal(plan.TotalChanges, applyReport.AppliedChangeCount);

        // Source file must remain untouched
        Assert.Equal(sourceHashBefore, PptKitEngine.ComputeSha256Hex(sourcePath));

        // Step 3: Verify targeted rules are now 100% Compliant on reopened output
        var targeted = new[]
        {
            "SLIDE.TRANSITION.ADVANCE_ON_CLICK",
            "TEXT.BOLD.VISIBILITY",
            "SYMBOL.GB3102.CELSIUS_SPACE",
            "SYMBOL.GB3102.UPRIGHT_UNITS",
            "BOX.HIGHLIGHT.UNIFIED",
            "PACKAGE.OPENXML.VALID"
        };
        foreach (var ruleId in targeted)
        {
            var outcome = applyReport.PostApplyLint.Rules.Single(r => r.RuleId == ruleId);
            Assert.Equal(RuleStatus.Compliant, outcome.Status);
        }

        // Step 4: Idempotency check - planning again on fixed output must produce 0 changes!
        var secondPlan = _engine.Plan(outputPath);
        Assert.Equal(0, secondPlan.TotalChanges);
    }
}
