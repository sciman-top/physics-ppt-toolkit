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

    [Fact]
    public void PlanApplyVerify_FixesFontFamilySizeCapAndDecorativeEffects_PreservingTitleAndDisplayExemptions()
    {
        var sourcePath = TestDeckBuilder.CreateMinimalDeck(_tempDir, "typo-source.pptx", (_, slidePart) =>
        {
            var spTree = slidePart.Slide.CommonSlideData!.ShapeTree!;
            // 1. Non-standard Chinese font (宋体), oversized 44pt body, with outer shadow
            spTree.Append(TestDeckBuilder.CreateTextBox(
                2, "BodyZh", "滑动变阻器原理",
                eaFont: "宋体", sizeCentiPt: 4400, bold: true, withOuterShadow: true));
            // 2. Non-standard Latin font (Times New Roman)
            spTree.Append(TestDeckBuilder.CreateTextBox(
                3, "BodyEn", "I=U/R 220V",
                latinFont: "Times New Roman", sizeCentiPt: 3200, bold: true));
            // 3. Display title >= 56pt (must NOT be capped to 36pt!)
            spTree.Append(TestDeckBuilder.CreateTextBox(
                4, "BigDisplay", "欧姆定律",
                eaFont: "微软雅黑", sizeCentiPt: 6000, bold: true));
            // 4. Title placeholder 46pt (must NOT be capped!)
            spTree.Append(TestDeckBuilder.CreateTextBox(
                5, "SlideTitle", "探究电流与电压的关系",
                eaFont: "微软雅黑", sizeCentiPt: 4600, bold: true, placeholderType: PlaceholderValues.Title));

            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var outputPath = Path.Combine(_tempDir, "typo-fixed.pptx");
        var plan = _engine.Plan(sourcePath);

        Assert.Contains(plan.Changes, c => c.RuleId == "TEXT.FONT.FAMILY" && c.ShapeName == "BodyZh" && c.After == "微软雅黑");
        Assert.Contains(plan.Changes, c => c.RuleId == "TEXT.FONT.FAMILY" && c.ShapeName == "BodyEn" && c.After == "Arial");
        Assert.Contains(plan.Changes, c => c.RuleId == "TEXT.FONT.SIZE_CAP" && c.ShapeName == "BodyZh" && c.After == "3600");
        Assert.Contains(plan.Changes, c => c.RuleId == "STYLE.DECORATIVE.EFFECTS" && c.ShapeName == "BodyZh");
        Assert.DoesNotContain(plan.Changes, c => c.ShapeName == "BigDisplay" && c.RuleId == "TEXT.FONT.SIZE_CAP");
        Assert.DoesNotContain(plan.Changes, c => c.ShapeName == "SlideTitle" && c.RuleId == "TEXT.FONT.SIZE_CAP");

        var applyReport = _engine.ApplyAndVerify(sourcePath, outputPath);
        Assert.True(applyReport.VerificationPassed, "Post-apply verification failed for typography/effects slice.");
        Assert.True(applyReport.InvariantCheck.Passed);

        foreach (var ruleId in new[] { "TEXT.FONT.FAMILY", "TEXT.FONT.SIZE_CAP", "STYLE.DECORATIVE.EFFECTS", "PACKAGE.OPENXML.VALID" })
        {
            var outcome = applyReport.PostApplyLint.Rules.Single(r => r.RuleId == ruleId);
            Assert.Equal(RuleStatus.Compliant, outcome.Status);
        }

        // Idempotency
        Assert.Equal(0, _engine.Plan(outputPath).TotalChanges);
    }

    [Fact]
    public void ApplyFixes_PreservesWhitespaceOnlyRuns_AndSetsTransitionSpeedSlowOnNewTransition()
    {
        var sourcePath = TestDeckBuilder.CreateMinimalDeck(_tempDir, "ws-speed.pptx", (_, slidePart) =>
        {
            var xdoc = System.Xml.Linq.XDocument.Parse(slidePart.Slide.OuterXml, System.Xml.Linq.LoadOptions.PreserveWhitespace);
            var spTree = xdoc.Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "spTree").First();
            spTree.Add(System.Xml.Linq.XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="40" name="SpaceRunBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="4000000" cy="800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  <p:txBody><a:bodyPr/><a:lstStyle/><a:p>
                    <a:r><a:rPr lang="zh-CN" sz="3200" b="0"><a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>电阻</a:t></a:r>
                    <a:r><a:rPr lang="zh-CN" sz="3200" b="0"><a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>   </a:t></a:r>
                    <a:r><a:rPr lang="zh-CN" sz="3200" b="0"><a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>电压</a:t></a:r>
                  </a:p></p:txBody>
                </p:sp>
                """, System.Xml.Linq.LoadOptions.PreserveWhitespace));
            slidePart.Slide = new Slide(xdoc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
        });

        var outputPath = Path.Combine(_tempDir, "ws-speed-fixed.pptx");
        var report = _engine.ApplyAndVerify(sourcePath, outputPath);
        Assert.True(report.VerificationPassed);

        using var outDoc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(outputPath, false);
        var outSlide = PptKit.Core.OpenXml.SlideRoleClassifier.GetSlidePartsInPresentationOrder(outDoc.PresentationPart)[0];
        var outXml = System.Xml.Linq.XDocument.Parse(outSlide.Slide.OuterXml, System.Xml.Linq.LoadOptions.PreserveWhitespace);

        // Whitespace-only run must survive verbatim
        var allText = string.Concat(outXml.Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.A + "t").Select(t => t.Value));
        Assert.Equal("电阻   电压", allText);

        // Newly created p:transition must set spd="slow" and advClick="0"
        var transition = outXml.Root!.Element(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "transition");
        Assert.NotNull(transition);
        Assert.Equal("0", transition!.Attribute("advClick")?.Value);
        Assert.Equal("slow", transition.Attribute("spd")?.Value);
    }
}
