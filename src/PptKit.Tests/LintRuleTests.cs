using DocumentFormat.OpenXml.Presentation;
using PptKit.Core.Engine;
using PptKit.Core.Model;
using PptKit.Core.Spec;
using System.Xml.Linq;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace PptKit.Tests;

public sealed class LintRuleTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "pptkit-tests-" + Guid.NewGuid().ToString("N"));
    private readonly PptKitEngine _engine;

    public LintRuleTests()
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
    public void CompliantDeck_PassesAllDeterministicRules_AndMarksManualRulesIndeterminate()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "clean.pptx", (_, slidePart) =>
        {
            var spTree = slidePart.Slide.CommonSlideData!.ShapeTree!;
            spTree.Append(TestDeckBuilder.CreateTextBox(
                2, "Body1", "质量为 5 kg，温度为 20 °C",
                latinFont: "Arial", eaFont: "微软雅黑", sizeCentiPt: 3200, bold: true, italic: false));
            spTree.Append(TestDeckBuilder.CreateTextBox(
                3, "Highlight1", "核心结论",
                fillHex: "FFFFCC", borderHex: "D6A300", borderWeightEmu: 25400,
                presetGeom: A.ShapeTypeValues.RoundRectangle, cornerAdj: 10000));
            spTree.Append(TestDeckBuilder.CreateTextBox(
                4, "Footer1", "第 1 页",
                sizeCentiPt: 2000, bold: false, placeholderType: PlaceholderValues.Footer));

            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        // Wait: "20 °C" has no space between ° and C; verify zero violations across all deterministic rules.
        var report = _engine.Lint(pptx);
        Assert.True(report.StrictPassed, $"Unexpected violations: {string.Join("; ", report.Rules.Where(r => r.Status == RuleStatus.Violated).Select(r => r.RuleId))}");
        Assert.Equal(0, report.ViolatedRules);
        Assert.Contains(report.Rules, r => r.RuleId == "CONTENT.TEACHING_JUDGMENT.MANUAL" && r.Status == RuleStatus.Indeterminate);
        Assert.Contains(report.Rules, r => r.RuleId == "SYMBOL.GB3102.QUANTITY_ITALIC" && r.Status == RuleStatus.Indeterminate);
        Assert.Contains(report.Rules, r => r.RuleId == "TEXT.BOLD.VISIBILITY" && r.Status == RuleStatus.Compliant);
    }

    [Fact]
    public void AdvanceOnClick_DefaultEnabled_IsRejected()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "adv-click-bad.pptx", (_, slidePart) =>
        {
            slidePart.Slide.CommonSlideData!.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "Body", "欧姆定律"));
        });

        var report = _engine.Lint(pptx, new HashSet<string> { "SLIDE.TRANSITION.ADVANCE_ON_CLICK" });
        Assert.False(report.StrictPassed);
        var rule = Assert.Single(report.Rules);
        Assert.Equal(RuleStatus.Violated, rule.Status);
        Assert.Equal(1, rule.ViolationCount);
    }

    [Fact]
    public void Gb3102Symbols_ItalicUnitAndCelsiusSpace_AreRejectedUsingConfigSymbols()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "gb3102-bad.pptx", (_, slidePart) =>
        {
            var spTree = slidePart.Slide.CommonSlideData!.ShapeTree!;
            spTree.Append(TestDeckBuilder.CreateTextBox(2, "UnitBox", "电压 220 V", italic: true));
            spTree.Append(TestDeckBuilder.CreateTextBox(3, "TempBox", "水温 20 ° C", italic: false));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var report = _engine.Lint(pptx, new HashSet<string>
        {
            "SYMBOL.GB3102.UPRIGHT_UNITS",
            "SYMBOL.GB3102.CELSIUS_SPACE"
        });
        Assert.False(report.StrictPassed);
        Assert.All(report.Rules, r => Assert.Equal(RuleStatus.Violated, r.Status));
    }

    [Fact]
    public void TypographyAndHighlightAndDecoration_ViolationsAreRejected()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "style-bad.pptx", (_, slidePart) =>
        {
            var spTree = slidePart.Slide.CommonSlideData!.ShapeTree!;
            // Non-standard font (宋体), unbolded body, oversized 44pt (<56pt display min), with outer shadow
            spTree.Append(TestDeckBuilder.CreateTextBox(
                2, "BadBody", "滑动变阻器",
                eaFont: "宋体", sizeCentiPt: 4400, bold: false, withOuterShadow: true));
            // Tiny text (<24pt)
            spTree.Append(TestDeckBuilder.CreateTextBox(
                3, "TinyBody", "注释过小", sizeCentiPt: 1800, bold: true));
            // Legacy yellow box (#FFF2CC, rectangle, no border)
            spTree.Append(TestDeckBuilder.CreateTextBox(
                4, "OldBox", "结论框", fillHex: "FFF2CC", presetGeom: A.ShapeTypeValues.Rectangle));
            // Out-of-slide box
            spTree.Append(TestDeckBuilder.CreateTextBox(
                5, "OutBox", "越界文本", x: 11500000, cx: 2000000));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var targets = new HashSet<string>
        {
            "TEXT.FONT.FAMILY",
            "TEXT.FONT.SIZE_CAP",
            "TEXT.FONT.SIZE_MIN",
            "TEXT.BOLD.VISIBILITY",
            "BOX.HIGHLIGHT.UNIFIED",
            "STYLE.DECORATIVE.EFFECTS",
            "LAYOUT.BOUNDS.OUT_OF_SLIDE"
        };

        var report = _engine.Lint(pptx, targets);
        Assert.False(report.StrictPassed);
        foreach (var id in targets)
        {
            var outcome = report.Rules.Single(r => r.RuleId == id);
            Assert.Equal(RuleStatus.Violated, outcome.Status);
        }
    }

    [Fact]
    public void ActiveOleEquation_IsRejected_WhileFallbackOnlyCopy_IsExempt()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "ole-test.pptx", (_, slidePart) =>
        {
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml);
            var spTree = xdoc.Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "spTree").First();

            // Active OLE equation
            spTree.Add(XElement.Parse("""
                <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:nvGraphicFramePr>
                    <p:cNvPr id="10" name="ActiveOleEq"/>
                    <p:cNvGraphicFramePr/>
                    <p:nvPr/>
                  </p:nvGraphicFramePr>
                  <p:xfrm><a:off x="100000" y="100000"/><a:ext cx="1000000" cy="500000"/></p:xfrm>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">
                      <p:oleObj progId="Equation.DSMT4" r:id="rIdOleActive"/>
                    </a:graphicData>
                  </a:graphic>
                </p:graphicFrame>
                """));

            // Fallback-only OLE equation inside mc:AlternateContent/mc:Fallback
            spTree.Add(XElement.Parse("""
                <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                                     xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <mc:Fallback>
                    <p:graphicFrame>
                      <p:nvGraphicFramePr>
                        <p:cNvPr id="11" name="FallbackOleEq"/>
                        <p:cNvGraphicFramePr/>
                        <p:nvPr/>
                      </p:nvGraphicFramePr>
                      <p:xfrm><a:off x="100000" y="700000"/><a:ext cx="1000000" cy="500000"/></p:xfrm>
                      <a:graphic>
                        <a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">
                          <p:oleObj progId="Equation.DSMT4" r:id="rIdOleFallback"/>
                        </a:graphicData>
                      </a:graphic>
                    </p:graphicFrame>
                  </mc:Fallback>
                </mc:AlternateContent>
                """));

            slidePart.Slide = new Slide(xdoc.ToString(SaveOptions.DisableFormatting));
        });

        var report = _engine.Lint(pptx, new HashSet<string> { "FORMULA.CARRIER.NO_ACTIVE_OLE" });
        var outcome = Assert.Single(report.Rules);
        Assert.Equal(RuleStatus.Violated, outcome.Status);
        Assert.Equal(1, outcome.ViolationCount);
        Assert.Equal(2, outcome.Coverage.Discovered);
        Assert.Equal(1, outcome.Coverage.Inspected);
        Assert.Equal(1, outcome.Coverage.Skipped);
    }

    [Fact]
    public void BrandDivider_WithoutXingkaiOrBelow56Pt_IsRejected()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "divider-bad.pptx", (_, slidePart) =>
        {
            slidePart.Slide.CommonSlideData!.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "DividerTitle", "第1课时", eaFont: "微软雅黑", sizeCentiPt: 4000, bold: true));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var report = _engine.Lint(pptx, new HashSet<string> { "SLIDE.BRAND.DIVIDER_AND_SPECIAL" });
        var outcome = Assert.Single(report.Rules);
        Assert.Equal(RuleStatus.Violated, outcome.Status);
        Assert.Equal(1, outcome.ViolationCount);
    }

    [Fact]
    public void MixedCjkLatinRun_NonStandardLatinFont_IsDetectedAndFixed()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "mixed-run.pptx", (_, slidePart) =>
        {
            slidePart.Slide.CommonSlideData!.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "MixedRun", "质量为 5 kg",
                    latinFont: "Times New Roman", eaFont: "微软雅黑", sizeCentiPt: 3200, bold: true));
            slidePart.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        var before = _engine.Lint(pptx, new HashSet<string> { "TEXT.FONT.FAMILY" });
        Assert.Equal(RuleStatus.Violated, Assert.Single(before.Rules).Status);

        var fixedPath = Path.Combine(_tempDir, "mixed-run-fixed.pptx");
        var apply = _engine.ApplyAndVerify(pptx, fixedPath, new HashSet<string> { "TEXT.FONT.FAMILY" });
        Assert.True(apply.VerificationPassed);
        Assert.Equal(1, apply.AppliedChangeCount);
        Assert.Equal(0, _engine.Plan(fixedPath, new HashSet<string> { "TEXT.FONT.FAMILY" }).TotalChanges);
    }

    [Fact]
    public void RunLevelTextShadow_AndLegacyContentCornerBadge_AreDetected_AndManualBottomFooterIsExempt()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "edge-audit.pptx", (_, slidePart) =>
        {
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml);
            var spTree = xdoc.Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "spTree").First();

            // 1. Text box with run-level outerShdw (a:rPr/a:effectLst)
            spTree.Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="20" name="RunShadowBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="4000000" cy="800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  <p:txBody>
                    <a:bodyPr/><a:lstStyle/>
                    <a:p>
                      <a:r>
                        <a:rPr lang="zh-CN" sz="3200" b="1">
                          <a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000"/></a:effectLst>
                          <a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/>
                        </a:rPr>
                        <a:t>带文字阴影正文</a:t>
                      </a:r>
                    </a:p>
                  </p:txBody>
                </p:sp>
                """));

            // 2. Manual non-placeholder bottom page-number footer (y=6300000 > 88% of 6858000, 18pt unbolded)
            spTree.Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="21" name="ManualFooter"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="5000000" y="6300000"/><a:ext cx="1200000" cy="300000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  <p:txBody>
                    <a:bodyPr/><a:lstStyle/>
                    <a:p>
                      <a:r>
                        <a:rPr lang="zh-CN" sz="1800" b="0"><a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/></a:rPr>
                        <a:t>第 1 页</a:t>
                      </a:r>
                    </a:p>
                  </p:txBody>
                </p:sp>
                """));

            // 3. Legacy brand corner badge picture on a content slide
            spTree.Add(XElement.Parse("""
                <p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:nvPicPr>
                    <p:cNvPr id="22" name="BrandIconTopRight" descr="sciman-icon.png"/>
                    <p:cNvPicPr/><p:nvPr/>
                  </p:nvPicPr>
                  <p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                  <p:spPr><a:xfrm><a:off x="11000000" y="100000"/><a:ext cx="600000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                </p:pic>
                """));

            xdoc.Root!.Add(new XElement(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "transition", new XAttribute("advClick", "0")));
            slidePart.Slide = new Slide(xdoc.ToString(SaveOptions.DisableFormatting));
        });

        var report = _engine.Lint(pptx, new HashSet<string>
        {
            "STYLE.DECORATIVE.EFFECTS",
            "SLIDE.BRAND.DIVIDER_AND_SPECIAL",
            "TEXT.BOLD.VISIBILITY",
            "TEXT.FONT.SIZE_MIN"
        });

        Assert.Equal(RuleStatus.Violated, report.Rules.Single(r => r.RuleId == "STYLE.DECORATIVE.EFFECTS").Status);
        Assert.Equal(RuleStatus.Violated, report.Rules.Single(r => r.RuleId == "SLIDE.BRAND.DIVIDER_AND_SPECIAL").Status);
        // Manual bottom footer must be exempted from bold enforcement and minimum-size warning
        Assert.Equal(RuleStatus.Compliant, report.Rules.Single(r => r.RuleId == "TEXT.BOLD.VISIBILITY").Status);
        Assert.Equal(RuleStatus.Compliant, report.Rules.Single(r => r.RuleId == "TEXT.FONT.SIZE_MIN").Status);

        var fixedPath = Path.Combine(_tempDir, "edge-fixed.pptx");
        var apply = _engine.ApplyAndVerify(pptx, fixedPath, new HashSet<string> { "STYLE.DECORATIVE.EFFECTS" });
        Assert.True(apply.VerificationPassed);
        Assert.Equal(RuleStatus.Compliant, apply.PostApplyLint.Rules.Single(r => r.RuleId == "STYLE.DECORATIVE.EFFECTS").Status);
    }

    [Fact]
    public void FormulaOmmlStyle_AndChemicalMathUpright_AndWhiteBorderHighlight_WorkCorrectly()
    {
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "m1-rules.pptx", (_, slidePart) =>
        {
            var xdoc = XDocument.Parse(slidePart.Slide.OuterXml);
            var spTree = xdoc.Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "spTree").First();

            // 1. Italic chemical formula H2O & math function sin (must be upright per physics-symbols.json)
            spTree.Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="30" name="ChemBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="3000000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="3200" b="1" i="1"><a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>H2O 和 sin 对比</a:t></a:r></a:p></p:txBody>
                </p:sp>
                """));

            // 2. White-fill box with legacy orange border (#ED7D31) + text -> Conclusion box!
            spTree.Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="31" name="WhiteOrangeBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="500000" y="1300000"/><a:ext cx="4000000" cy="700000"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
                    <a:ln w="19050"><a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></a:ln>
                  </p:spPr>
                  <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="3200" b="1"><a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>欧姆定律结论</a:t></a:r></a:p></p:txBody>
                </p:sp>
                """));

            // 3. Empty yellow swatch shape (NO text -> must NOT be touched by highlight rule)
            spTree.Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="32" name="EmptySwatch"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="500000" y="2200000"/><a:ext cx="600000" cy="600000"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>
                  </p:spPr>
                </p:sp>
                """));

            // 4. Non-bold OMML formula run with wrong font (Times New Roman instead of Cambria Math)
            spTree.Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                      xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                      xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
                      xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                  <p:nvSpPr><p:cNvPr id="33" name="OmmlBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="500000" y="3000000"/><a:ext cx="3000000" cy="700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  <p:txBody><a:bodyPr/><a:lstStyle/><a:p>
                    <mc:AlternateContent><mc:Choice Requires="a14"><a14:m><m:oMath><m:r><a:rPr b="0" sz="3800"><a:latin typeface="Times New Roman"/></a:rPr><m:t>I=U/R</m:t></m:r></m:oMath></a14:m></mc:Choice></mc:AlternateContent>
                  </a:p></p:txBody>
                </p:sp>
                """));

            xdoc.Root!.Add(new XElement(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "transition", new XAttribute("advClick", "0")));
            slidePart.Slide = new Slide(xdoc.ToString(SaveOptions.DisableFormatting));
        });

        var report = _engine.Lint(pptx, new HashSet<string>
        {
            "SYMBOL.GB3102.UPRIGHT_UNITS",
            "BOX.HIGHLIGHT.UNIFIED",
            "FORMULA.OMML.STYLE"
        });
        Assert.Equal(RuleStatus.Violated, report.Rules.Single(r => r.RuleId == "SYMBOL.GB3102.UPRIGHT_UNITS").Status);
        Assert.Equal(RuleStatus.Violated, report.Rules.Single(r => r.RuleId == "BOX.HIGHLIGHT.UNIFIED").Status);
        Assert.Equal(1, report.Rules.Single(r => r.RuleId == "BOX.HIGHLIGHT.UNIFIED").Coverage.Discovered); // empty swatch ignored
        Assert.Equal(RuleStatus.Violated, report.Rules.Single(r => r.RuleId == "FORMULA.OMML.STYLE").Status);

        var fixedPath = Path.Combine(_tempDir, "m1-fixed.pptx");
        var apply = _engine.ApplyAndVerify(pptx, fixedPath, new HashSet<string>
        {
            "SYMBOL.GB3102.UPRIGHT_UNITS",
            "BOX.HIGHLIGHT.UNIFIED"
        });
        Assert.True(apply.VerificationPassed);
        Assert.Equal(0, _engine.Plan(fixedPath, new HashSet<string> { "SYMBOL.GB3102.UPRIGHT_UNITS", "BOX.HIGHLIGHT.UNIFIED" }).TotalChanges);
    }

    [Fact]
    public void BrandRefreshProcessor_PureOpenXml_StylesDividerCoverAndRemovesContentBadge_Idempotently()
    {
        var spec = SpecLoader.LoadFromRepoRoot(TestDeckBuilder.FindRepoRoot());
        var pptx = TestDeckBuilder.CreateMinimalDeck(_tempDir, "brand-src.pptx", (_, slide1) =>
        {
            // Slide 1: Divider slide (unstyled 40pt 微软雅黑)
            slide1.Slide.CommonSlideData!.ShapeTree!.Append(
                TestDeckBuilder.CreateTextBox(2, "DividerTitle", "第1课时", eaFont: "微软雅黑", sizeCentiPt: 4000, bold: true));
            slide1.Slide.Append(new Transition { AdvanceOnClick = false });
        });

        // Add Slide 2 (Cover with 知乎主页) and Slide 3 (Content with stale sciman-brand-icon)
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(pptx, true))
        {
            var presPart = doc.PresentationPart!;
            var layoutPart = presPart.SlideMasterParts.First().SlideLayoutParts.First();
            var slideIdList = presPart.Presentation!.SlideIdList!;

            // Slide 2: Cover
            var s2 = presPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SlidePart>();
            s2.AddPart(layoutPart);
            s2.Slide = new Slide(
                new CommonSlideData(new ShapeTree(
                    new NonVisualGroupShapeProperties(new NonVisualDrawingProperties { Id = 1U, Name = "" }, new NonVisualGroupShapeDrawingProperties(), new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()),
                    TestDeckBuilder.CreateTextBox(2, "CoverTitle", "欧姆定律", eaFont: "华文行楷", sizeCentiPt: 4800, bold: true),
                    TestDeckBuilder.CreateTextBox(3, "CoverInfo", "知乎主页：sciman", eaFont: "微软雅黑", sizeCentiPt: 2400, bold: false))),
                new Transition { AdvanceOnClick = false });
            s2.Slide.Save();
            slideIdList.Append(new SlideId { Id = 257U, RelationshipId = presPart.GetIdOfPart(s2) });

            // Slide 3: Content with stale sciman-brand-icon
            var s3 = presPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SlidePart>();
            s3.AddPart(layoutPart);
            var s3Doc = XDocument.Parse(new Slide(
                new CommonSlideData(new ShapeTree(
                    new NonVisualGroupShapeProperties(new NonVisualDrawingProperties { Id = 1U, Name = "" }, new NonVisualGroupShapeDrawingProperties(), new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()),
                    TestDeckBuilder.CreateTextBox(2, "ContentBody", "电阻与长度有关，电压 3 V", eaFont: "微软雅黑", sizeCentiPt: 3200, bold: true))),
                new Transition { AdvanceOnClick = false }).OuterXml);
            s3Doc.Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "spTree").First().Add(XElement.Parse("""
                <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="50" name="sciman-brand-icon"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="11000000" y="100000"/><a:ext cx="600000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                </p:sp>
                """));
            s3.Slide = new Slide(s3Doc.ToString(SaveOptions.DisableFormatting));
            s3.Slide.Save();
            slideIdList.Append(new SlideId { Id = 258U, RelationshipId = presPart.GetIdOfPart(s3) });
            presPart.Presentation.Save();
        }

        var out1 = Path.Combine(_tempDir, "brand-out1.pptx");
        var report1 = PptKit.Core.OpenXml.BrandRefreshProcessor.Apply(spec, pptx, out1);
        Assert.True(report1.OpenXmlValid);
        Assert.Equal(3, report1.SlideCount);
        Assert.Equal(3, report1.ModifiedSlides);

        var lint1 = _engine.Lint(out1, new HashSet<string> { "SLIDE.BRAND.DIVIDER_AND_SPECIAL", "PACKAGE.OPENXML.VALID" });
        Assert.True(lint1.StrictPassed, $"Brand output lint failed: {string.Join("; ", lint1.Rules.Where(r => r.Status == RuleStatus.Violated).Select(r => r.RuleId))}");

        // Second pass must remain OpenXML valid and keep exactly 1 sciman-brand-icon on slide 1 (idempotent)
        var out2 = Path.Combine(_tempDir, "brand-out2.pptx");
        var report2 = PptKit.Core.OpenXml.BrandRefreshProcessor.Apply(spec, out1, out2);
        Assert.True(report2.OpenXmlValid);

        using var verifyDoc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(out2, false);
        var slides = PptKit.Core.OpenXml.SlideRoleClassifier.GetSlidePartsInPresentationOrder(verifyDoc.PresentationPart);
        var s1Icons = XDocument.Parse(slides[0].Slide.OuterXml)
            .Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "cNvPr")
            .Count(el => el.Attribute("name")?.Value == "sciman-brand-icon");
        Assert.Equal(1, s1Icons);
        var s2HasBg = XDocument.Parse(slides[1].Slide.OuterXml)
            .Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "bg").Any();
        Assert.True(s2HasBg);
        var s3Icons = XDocument.Parse(slides[2].Slide.OuterXml)
            .Descendants(PptKit.Core.OpenXml.OpenXmlNamespaces.P + "cNvPr")
            .Count(el => el.Attribute("name")?.Value == "sciman-brand-icon");
        Assert.Equal(0, s3Icons);
    }
}
