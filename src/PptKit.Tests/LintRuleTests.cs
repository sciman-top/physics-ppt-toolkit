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
}
