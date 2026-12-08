using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using PptKit.Core.Engine;
using PptKit.Core.Model;
using PptKit.Core.OpenXml;
using PptKit.Core.Spec;
using System.Xml.Linq;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace PptKit.Tests;

public sealed class RefactorHardeningTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "pptkit-hardening-" + Guid.NewGuid().ToString("N"));
    private readonly PhysicsPptSpecBundle _spec;
    private readonly PptKitEngine _engine;

    public RefactorHardeningTests()
    {
        _spec = SpecLoader.LoadFromRepoRoot(TestDeckBuilder.FindRepoRoot());
        _engine = new PptKitEngine(_spec);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, recursive: true);
    }

    [Theory]
    [InlineData("5 Kg", "kg")]
    [InlineData("2 KW", "kW")]
    [InlineData("100 pa", "Pa")]
    [InlineData("50 HZ", "Hz")]
    [InlineData("20 ml", "mL")]
    public void UnitCaseRule_RejectsInvalidGb3102UnitCasing(string badText, string expectedUnit)
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, $"case-{expectedUnit}.pptx", (_, slidePart) =>
        {
            slidePart.Slide.CommonSlideData!.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "UnitBox", $"测得数值为 {badText}"));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var report = _engine.Lint(pptx, new HashSet<string> { "SYMBOL.GB3102.UNIT_CASE" });
        var rule = Assert.Single(report.Rules);
        Assert.Equal(RuleStatus.Violated, rule.Status);
        Assert.Contains(rule.Findings, f => f.Expected == expectedUnit);
    }

    [Fact]
    public void NumberUnitSpace_And_SymbolEncoding_And_ColorContrast_And_TableReadability_WorkAccurately()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "extended-checks.pptx", (_, slidePart) =>
        {
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
            var spTree = xdoc.Descendants(OpenXmlNamespaces.P + "spTree").First();

            // 1. Missing space (5kg) + bad Ohm (U+2126) + bullet unit dot (kW•h) + low contrast light gray (#DDDDDD on #FFFFFF)
            spTree.Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="20" name="BadSymbolsBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="6000000" cy="800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  <p:txBody><a:bodyPr/><a:lstStyle/><a:p>
                    <a:r><a:rPr lang="zh-CN" sz="3200" b="1"><a:solidFill><a:srgbClr val="DDDDDD"/></a:solidFill><a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>质量5kg，电阻10Ω，电能2kW•h，占比85%</a:t></a:r>
                  </a:p></p:txBody>
                </p:sp>
                """));

            // 2. Table with unbolded header and tiny 18pt body cell
            spTree.Add(XElement.Parse("""
                <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGraphicFramePr><p:cNvPr id="21" name="DataTable"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
                  <p:xfrm><a:off x="500000" y="1800000"/><a:ext cx="6000000" cy="1800000"/></p:xfrm>
                  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                    <a:tbl>
                      <a:tblPr/><a:tblGrid><a:gridCol w="3000000"/></a:tblGrid>
                      <a:tr h="500000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="3000" b="0"/><a:t>表头</a:t></a:r></a:p></a:txBody></a:tc></a:tr>
                      <a:tr h="500000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800" b="1"/><a:t>过小数据</a:t></a:r></a:p></a:txBody></a:tc></a:tr>
                    </a:tbl>
                  </a:graphicData></a:graphic>
                </p:graphicFrame>
                """));

            slidePart.Slide = new Slide(xdoc.ToString(SaveOptions.DisableFormatting));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var report = _engine.Lint(pptx, new HashSet<string>
        {
            "SYMBOL.GB3102.NUMBER_UNIT_SPACE",
            "SYMBOL.ENCODING.STANDARD",
            "STYLE.COLOR.CONTRAST",
            "TABLE.READABILITY"
        });

        Assert.All(report.Rules, r => Assert.Equal(RuleStatus.Violated, r.Status));
        // Ensure 85% was NOT flagged as missing space
        var spaceRule = report.Rules.Single(r => r.RuleId == "SYMBOL.GB3102.NUMBER_UNIT_SPACE");
        Assert.DoesNotContain(spaceRule.Findings, f => f.Actual.Contains("85%"));
    }

    [Fact]
    public void VideoSlideTextStyle_FixesUnboldedSongtiTextOnDarkVideoSlide_WithoutExemptingIt()
    {
        var src = TestDeckBuilder.CreateMinimalDeck(_tempDir, "video-src.pptx", (_, slidePart) =>
        {
            slidePart.Slide.CommonSlideData!.Background = new Background(
                new BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "000000" }), new A.EffectList()));
            slidePart.Slide.CommonSlideData.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "VideoTask", "观察实验现象", eaFont: "宋体", bold: false));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var dst = Path.Combine(_tempDir, "video-dst.pptx");
        var apply = _engine.ApplyAndVerify(src, dst, new HashSet<string> { "SLIDE.VIDEO.TEXT_STYLE" });
        Assert.True(apply.VerificationPassed);
        Assert.Equal(RuleStatus.Compliant, apply.PostApplyLint.Rules.Single(r => r.RuleId == "SLIDE.VIDEO.TEXT_STYLE").Status);
        Assert.Equal(0, _engine.Plan(dst, new HashSet<string> { "SLIDE.VIDEO.TEXT_STYLE" }).TotalChanges);
    }

    [Fact]
    public void PackageWriteGuard_FaultInjection_BlocksUnauthorizedThemeOrColorMutation()
    {
        var src = TestDeckBuilder.CreateMinimalDeck(_tempDir, "guard-src.pptx", (_, slidePart) =>
        {
            slidePart.Slide.CommonSlideData!.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "Body1", "欧姆定律", bold: true));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var tampered = Path.Combine(_tempDir, "guard-tampered.pptx");
        File.Copy(src, tampered, overwrite: true);

        // Fault injection: inject unauthorized run text color into a:rPr
        using (var doc = PresentationDocument.Open(tampered, true))
        {
            var slidePart = SlideRoleClassifier.GetSlidePartsInPresentationOrder(doc.PresentationPart)[0];
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
            var rPr = xdoc.Descendants(OpenXmlNamespaces.A + "rPr").First();
            rPr.AddFirst(new XElement(OpenXmlNamespaces.A + "solidFill",
                new XElement(OpenXmlNamespaces.A + "srgbClr", new XAttribute("val", "FF0000"))));
            slidePart.Slide = new Slide(xdoc.ToString(SaveOptions.DisableFormatting));
            slidePart.Slide.Save();
            doc.Save();
        }

        var guardResult = PackageWriteGuard.Verify(src, tampered, new WriteGuardOptions(AllowTextColorChanges: false));
        Assert.False(guardResult.Passed);
        Assert.Contains(guardResult.Differences, d => d.Property == "UnauthorizedTextColorMutation");
    }

    [Fact]
    public void BaselineAndStyleOnlyProfile_And_RoleOverride_WorkAsDesigned()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "baseline-role.pptx", (_, slidePart) =>
        {
            slidePart.Slide.CommonSlideData!.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "SmallBox", "过小标注", sizeCentiPt: 1800, bold: true));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        // 1. Export baseline from source
        var initial = _engine.Lint(pptx, new LintOptions(Profile: "style-only"));
        Assert.False(initial.MechanicalGatePassed);
        Assert.Equal(RuleStatus.ApprovedException, initial.Rules.Single(r => r.RuleId == "FORMULA.CARRIER.NO_ACTIVE_OLE").Status);

        var blPath = Path.Combine(_tempDir, "baseline.json");
        PptKitEngine.ExportBaselineFingerprints(initial, blPath);
        var blSet = PptKitEngine.LoadBaselineFingerprints(blPath);

        // 2. Re-lint with baseline -> existing violation suppressed, mechanical gate passes!
        var withBaseline = _engine.Lint(pptx, new LintOptions(Profile: "style-only", BaselineFingerprints: blSet));
        Assert.True(withBaseline.MechanicalGatePassed);
        Assert.True(withBaseline.BaselineSuppressedFindings >= 1);

        // 3. Explicit role override turns slide 1 into Cover -> TEXT.FONT.SIZE_MIN skipped
        var withRoleOverride = _engine.Lint(pptx, new LintOptions(
            OnlyRuleIds: new HashSet<string> { "TEXT.FONT.SIZE_MIN" },
            RoleOverrides: new Dictionary<int, SlideRole> { [1] = SlideRole.Cover }));
        Assert.Equal(RuleStatus.NotApplicable, Assert.Single(withRoleOverride.Rules).Status);
    }

    [Fact]
    public void UpgradedTemplate_HasSixCanonicalLayouts_AndDefaultTextStyle_AndHansFont()
    {
        var potx = Path.Combine(_tempDir, "physics-6layouts.potx");
        TemplateBuilder.BuildPhysicsTemplate(_spec, potx);

        using var doc = PresentationDocument.Open(potx, false);
        Assert.NotNull(doc.PresentationPart?.Presentation?.DefaultTextStyle);
        var master = doc.PresentationPart!.SlideMasterParts.Single();
        Assert.Equal(6, master.SlideLayoutParts.Count());

        var themeXml = master.ThemePart!.Theme!.OuterXml;
        Assert.Contains("script=\"Hans\"", themeXml);

        var report = _engine.Lint(potx);
        Assert.True(report.MechanicalGatePassed, $"Template mechanical gate failed: {string.Join(", ", report.Rules.Where(r => r.Status == RuleStatus.Violated).Select(r => r.RuleId))}");
    }

    [Fact]
    public void AdvanceOnClick_InsideMcAlternateContent_UpdatesInPlaceWithoutDuplicateTransition()
    {
        var src = TestDeckBuilder.CreateMinimalDeck(_tempDir, "mc-transition.pptx", (_, slidePart) =>
        {
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml, LoadOptions.PreserveWhitespace);
            xdoc.Root!.Add(XElement.Parse("""
                <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
                  <mc:Choice Requires="p14"><p:transition spd="med"><p14:vortex/></p:transition></mc:Choice>
                  <mc:Fallback><p:transition spd="med"><p:fade/></p:transition></mc:Fallback>
                </mc:AlternateContent>
                """));
            slidePart.Slide = new Slide(xdoc.ToString(SaveOptions.DisableFormatting));
        });

        var dst = Path.Combine(_tempDir, "mc-transition-fixed.pptx");
        var report = _engine.ApplyAndVerify(src, dst, new HashSet<string> { "SLIDE.TRANSITION.ADVANCE_ON_CLICK" });
        Assert.True(report.VerificationPassed, "mc:AlternateContent transition update must remain OpenXML valid.");
        Assert.Equal(0, _engine.Plan(dst, new HashSet<string> { "SLIDE.TRANSITION.ADVANCE_ON_CLICK" }).TotalChanges);
    }

    [Fact]
    public void LayoutReflowRemediation_ShrinksAboveFloor_RollsBackAtFloor_AndPreservesSiblingShapes()
    {
        var src = TestDeckBuilder.CreateMinimalDeck(_tempDir, "remed-src.pptx", (_, slidePart) =>
        {
            var spTree = slidePart.Slide.CommonSlideData!.ShapeTree!;
            // Shape 2: 32pt body (can shrink safely to 29.0pt >= 24pt)
            spTree.Append(TestDeckBuilder.CreateTextBox(2, "ShrinkableBox", "电磁铁原理说明", eaFont: "宋体", sizeCentiPt: 3200, bold: false));
            // Shape 3: 24pt body (cannot shrink below 24pt floor -> must auto-rollback to source)
            spTree.Append(TestDeckBuilder.CreateTextBox(3, "FloorBox", "已达下限文字", eaFont: "宋体", sizeCentiPt: 2400, bold: false));
            // Shape 4: Healthy sibling shape (must keep its normalized bold/font untouched!)
            spTree.Append(TestDeckBuilder.CreateTextBox(4, "SiblingBox", "兄弟正常文本框", eaFont: "宋体", sizeCentiPt: 3200, bold: false));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var cand = Path.Combine(_tempDir, "remed-cand.pptx");
        var apply = _engine.ApplyAndVerify(src, cand, new HashSet<string> { "TEXT.FONT.FAMILY", "TEXT.BOLD.VISIBILITY" });
        Assert.True(apply.VerificationPassed);

        var remediated = Path.Combine(_tempDir, "remed-out.pptx");
        var targets = new List<LayoutRegressionTarget>
        {
            new(1, "2", "ShrinkableBox", 1, 2, true),
            new(1, "3", "FloorBox", 1, 2, true)
        };
        var rep = LayoutReflowRemediation.Remediate(_spec, src, cand, remediated, targets, action: "shrink", scaleFactor: 0.92, minFontSizeFloorPt: 24.0);

        Assert.True(rep.OpenXmlValid);
        Assert.True(rep.WriteGuardPassed);
        Assert.Equal(1, rep.ShrunkCount);
        Assert.Equal(1, rep.RolledBackCount);
        Assert.Contains(rep.Decisions, d => d.ShapeId == "2" && d.Action == "Shrunk");
        Assert.Contains(rep.Decisions, d => d.ShapeId == "3" && d.Action == "RolledBackAtFloor");

        // Verify sibling shape 4 kept its normalized Microsoft YaHei + bold while shape 3 reverted to Songti
        var dumped = _engine.DumpResolvedStyles(remediated);
        var s2 = dumped.Single(r => r.ShapeId == "2");
        var s3 = dumped.Single(r => r.ShapeId == "3");
        var s4 = dumped.Single(r => r.ShapeId == "4");
        Assert.True(s2.SizePt is >= 24.0 and < 32.0, $"Expected shrunk size in [24,32), got {s2.SizePt}");
        Assert.Equal("宋体", s3.EastAsianFont);
        Assert.Equal("微软雅黑", s4.EastAsianFont);
        Assert.True(s4.Bold);
    }
}
