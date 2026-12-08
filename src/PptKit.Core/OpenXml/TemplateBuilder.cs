using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using PptKit.Core.Spec;
using A = DocumentFormat.OpenXml.Drawing;

namespace PptKit.Core.OpenXml;

public static class TemplateBuilder
{
    public static void BuildPhysicsTemplate(PhysicsPptSpecBundle spec, string outputPotxPath)
    {
        var fullOut = Path.GetFullPath(outputPotxPath);
        var dir = Path.GetDirectoryName(fullOut);
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            Directory.CreateDirectory(dir);

        var whiteHex = StripHash(spec.Style.Colors.White);
        var blackHex = StripHash(spec.Style.Colors.Black);
        var darkGrayHex = StripHash(spec.Style.Colors.DarkGray);
        var formulaBlueHex = StripHash(spec.Style.Colors.FormulaBlue);
        var emphasisRedHex = StripHash(spec.Style.Colors.EmphasisRed);
        var expGreenHex = StripHash(spec.Style.Colors.ExperimentGreen);
        var yellowBorderHex = StripHash(spec.Style.Colors.YellowBorder);
        var sectionBlueHex = StripHash(spec.Style.Colors.SectionTitle);

        var titleSz = (int)Math.Round(spec.Style.FontSizes.Title1 * 100.0);
        var title2Sz = (int)Math.Round(spec.Style.FontSizes.Title2 * 100.0);
        var bodySz = (int)Math.Round(spec.Style.FontSizes.Body * 100.0);
        var auxSz = (int)Math.Round(spec.Style.FontSizes.Auxiliary * 100.0);
        var footerSz = (int)Math.Round(spec.Style.FontSizes.Footer * 100.0);

        using var doc = PresentationDocument.Create(fullOut, PresentationDocumentType.Template);
        var presPart = doc.AddPresentationPart();
        presPart.Presentation = new Presentation(
            new SlideMasterIdList(new SlideMasterId { Id = 2147483648U, RelationshipId = "rIdMaster1" }),
            new SlideIdList(new SlideId { Id = 256U, RelationshipId = "rIdSlide1" }),
            new SlideSize { Cx = 12192000, Cy = 6858000, Type = SlideSizeValues.Screen16x9 },
            new NotesSize { Cx = 6858000, Cy = 9144000 },
            new DefaultTextStyle(
                new A.DefaultParagraphProperties(
                    new A.DefaultRunProperties(
                        new A.SolidFill(new A.RgbColorModelHex { Val = blackHex }),
                        new A.LatinFont { Typeface = spec.Style.Fonts.Latin },
                        new A.EastAsianFont { Typeface = spec.Style.Fonts.Chinese })
                    { Language = "zh-CN", FontSize = bodySz, Bold = true }),
                CreateLevelParagraphProps(bodySz, true, blackHex, spec)));

        var masterPart = presPart.AddNewPart<SlideMasterPart>("rIdMaster1");
        var themePart = masterPart.AddNewPart<ThemePart>("rIdTheme1");
        themePart.Theme = new A.Theme(
            new A.ThemeElements(
                new A.ColorScheme(
                    new A.Dark1Color(new A.RgbColorModelHex { Val = blackHex }),
                    new A.Light1Color(new A.RgbColorModelHex { Val = whiteHex }),
                    new A.Dark2Color(new A.RgbColorModelHex { Val = darkGrayHex }),
                    new A.Light2Color(new A.RgbColorModelHex { Val = StripHash(spec.Style.Colors.GrayFill) }),
                    new A.Accent1Color(new A.RgbColorModelHex { Val = formulaBlueHex }),
                    new A.Accent2Color(new A.RgbColorModelHex { Val = emphasisRedHex }),
                    new A.Accent3Color(new A.RgbColorModelHex { Val = expGreenHex }),
                    new A.Accent4Color(new A.RgbColorModelHex { Val = yellowBorderHex }),
                    new A.Accent5Color(new A.RgbColorModelHex { Val = sectionBlueHex }),
                    new A.Accent6Color(new A.RgbColorModelHex { Val = StripHash(spec.Style.Colors.VideoBlue) }),
                    new A.Hyperlink(new A.RgbColorModelHex { Val = formulaBlueHex }),
                    new A.FollowedHyperlinkColor(new A.RgbColorModelHex { Val = sectionBlueHex })
                ) { Name = "PhysicsClassroomTheme" },
                new A.FontScheme(
                    new A.MajorFont(
                        new A.LatinFont { Typeface = spec.Style.Fonts.Latin },
                        new A.EastAsianFont { Typeface = spec.Style.Fonts.Chinese },
                        new A.ComplexScriptFont { Typeface = spec.Style.Fonts.Latin },
                        new A.SupplementalFont { Script = "Hans", Typeface = spec.Style.Fonts.Chinese }),
                    new A.MinorFont(
                        new A.LatinFont { Typeface = spec.Style.Fonts.Latin },
                        new A.EastAsianFont { Typeface = spec.Style.Fonts.Chinese },
                        new A.ComplexScriptFont { Typeface = spec.Style.Fonts.Latin },
                        new A.SupplementalFont { Script = "Hans", Typeface = spec.Style.Fonts.Chinese })
                ) { Name = "PhysicsClassroomFonts" },
                new A.FormatScheme(
                    new A.FillStyleList(new A.NoFill(), new A.NoFill(), new A.NoFill()),
                    new A.LineStyleList(new A.Outline(), new A.Outline(), new A.Outline()),
                    new A.EffectStyleList(new A.EffectStyle(new A.EffectList()), new A.EffectStyle(new A.EffectList()), new A.EffectStyle(new A.EffectList())),
                    new A.BackgroundFillStyleList(new A.NoFill(), new A.NoFill(), new A.NoFill())
                ) { Name = "PhysicsClassroomFormats" }
            )) { Name = "PhysicsClassroomTheme" };

        // 6 canonical layouts whose names double as explicit Tier 0 slide-role declarations:
        var coverLayout = CreateCoverOrEndLayout(masterPart, "rIdLayout1", "物理封面页", spec, sectionBlueHex, whiteHex, StripHash(spec.Style.Colors.VideoYellow), 5600, title2Sz, SlideLayoutValues.Title);
        var dividerLayout = CreateDividerLayout(masterPart, "rIdLayout2", "章节分隔页", spec, whiteHex, sectionBlueHex);
        var contentLayout = CreateContentLayout(masterPart, "rIdLayout3", "物理知识页（白底）", spec, whiteHex, blackHex, titleSz, bodySz, footerSz);
        var exampleLayout = CreateContentLayout(masterPart, "rIdLayout4", "例题讲解页（白底）", spec, whiteHex, blackHex, titleSz, bodySz, footerSz);
        var videoLayout = CreateVideoLayout(masterPart, "rIdLayout5", "实验视频页（黑底）", spec, blackHex, whiteHex, StripHash(spec.Style.Colors.VideoYellow), auxSz);
        var endLayout = CreateCoverOrEndLayout(masterPart, "rIdLayout6", "课程结尾页", spec, sectionBlueHex, StripHash(spec.Style.Colors.VideoYellow), whiteHex, 6400, auxSz, SlideLayoutValues.TitleOnly);

        masterPart.SlideMaster = new SlideMaster(
            new CommonSlideData(
                new Background(new BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = whiteHex }), new A.EffectList())),
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()))),
            new ColorMap
            {
                Background1 = A.ColorSchemeIndexValues.Light1,
                Text1 = A.ColorSchemeIndexValues.Dark1,
                Background2 = A.ColorSchemeIndexValues.Light2,
                Text2 = A.ColorSchemeIndexValues.Dark2,
                Accent1 = A.ColorSchemeIndexValues.Accent1,
                Accent2 = A.ColorSchemeIndexValues.Accent2,
                Accent3 = A.ColorSchemeIndexValues.Accent3,
                Accent4 = A.ColorSchemeIndexValues.Accent4,
                Accent5 = A.ColorSchemeIndexValues.Accent5,
                Accent6 = A.ColorSchemeIndexValues.Accent6,
                Hyperlink = A.ColorSchemeIndexValues.Hyperlink,
                FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink
            },
            new SlideLayoutIdList(
                new SlideLayoutId { Id = 2147483649U, RelationshipId = "rIdLayout1" },
                new SlideLayoutId { Id = 2147483650U, RelationshipId = "rIdLayout2" },
                new SlideLayoutId { Id = 2147483651U, RelationshipId = "rIdLayout3" },
                new SlideLayoutId { Id = 2147483652U, RelationshipId = "rIdLayout4" },
                new SlideLayoutId { Id = 2147483653U, RelationshipId = "rIdLayout5" },
                new SlideLayoutId { Id = 2147483654U, RelationshipId = "rIdLayout6" }),
            new TextStyles(
                new TitleStyle(CreateLevelParagraphProps(titleSz, true, blackHex, spec)),
                new BodyStyle(CreateLevelParagraphProps(bodySz, true, blackHex, spec)),
                new OtherStyle(CreateLevelParagraphProps(footerSz, false, darkGrayHex, spec))));

        var slidePart = presPart.AddNewPart<SlidePart>("rIdSlide1");
        slidePart.AddPart(contentLayout);
        slidePart.Slide = new Slide(
            new CommonSlideData(
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()),
                    CreateSampleTextShape(2U, "Title 1", "物理课件标题（46 pt 加粗）", spec.Style.Fonts.Latin, spec.Style.Fonts.Chinese, titleSz, true, blackHex, PlaceholderValues.Title, 600000, 350000, 10992000, 1100000),
                    CreateSampleTextShape(3U, "Body 1", "正文示例（32 pt 加粗，微软雅黑 / Arial，5 kg，20 °C）", spec.Style.Fonts.Latin, spec.Style.Fonts.Chinese, bodySz, true, blackHex, null, 600000, 1750000, 10992000, 3200000))),
            new ColorMapOverride(new A.MasterColorMapping()),
            new Transition { AdvanceOnClick = false, Speed = TransitionSpeedValues.Slow });

        slidePart.Slide.Save();
        masterPart.SlideMaster.Save();
        presPart.Presentation.Save();
        doc.Save();
    }

    private static SlideLayoutPart CreateCoverOrEndLayout(
        SlideMasterPart masterPart, string relId, string name, PhysicsPptSpecBundle spec,
        string bgHex, string titleHex, string subHex, int titleSz, int subSz, SlideLayoutValues layoutType)
    {
        var layoutPart = masterPart.AddNewPart<SlideLayoutPart>(relId);
        layoutPart.AddPart(masterPart);
        layoutPart.SlideLayout = new SlideLayout(
            new CommonSlideData(
                new Background(new BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = bgHex }), new A.EffectList())),
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()),
                    CreatePlaceholderShape(2U, "Cover Title", PlaceholderValues.CenteredTitle, titleSz, true, titleHex, spec, 900000, 2100000, 10392000, 1500000),
                    CreatePlaceholderShape(3U, "Cover Subtitle", PlaceholderValues.SubTitle, subSz, true, subHex, spec, 1500000, 3900000, 9192000, 900000)))
            { Name = name },
            new ColorMapOverride(new A.MasterColorMapping()),
            new Transition { AdvanceOnClick = false, Speed = TransitionSpeedValues.Slow }) { Type = layoutType };
        layoutPart.SlideLayout.Save();
        return layoutPart;
    }

    private static SlideLayoutPart CreateDividerLayout(
        SlideMasterPart masterPart, string relId, string name, PhysicsPptSpecBundle spec,
        string bgHex, string fgHex)
    {
        var layoutPart = masterPart.AddNewPart<SlideLayoutPart>(relId);
        layoutPart.AddPart(masterPart);
        layoutPart.SlideLayout = new SlideLayout(
            new CommonSlideData(
                new Background(new BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = bgHex }), new A.EffectList())),
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()),
                    CreatePlaceholderShape(2U, "Divider Title", PlaceholderValues.CenteredTitle, 8000, true, fgHex, spec, 900000, 2500000, 10392000, 1800000, eaOverride: "华文行楷")))
            { Name = name },
            new ColorMapOverride(new A.MasterColorMapping()),
            new Transition { AdvanceOnClick = false, Speed = TransitionSpeedValues.Slow }) { Type = SlideLayoutValues.SectionHeader };
        layoutPart.SlideLayout.Save();
        return layoutPart;
    }

    private static SlideLayoutPart CreateContentLayout(
        SlideMasterPart masterPart, string relId, string name, PhysicsPptSpecBundle spec,
        string bgHex, string fgHex, int titleSz, int bodySz, int footerSz)
    {
        var layoutPart = masterPart.AddNewPart<SlideLayoutPart>(relId);
        layoutPart.AddPart(masterPart);
        layoutPart.SlideLayout = new SlideLayout(
            new CommonSlideData(
                new Background(new BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = bgHex }), new A.EffectList())),
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()),
                    CreatePlaceholderShape(2U, "Title Placeholder", PlaceholderValues.Title, titleSz, true, fgHex, spec, 600000, 350000, 10992000, 1100000),
                    CreatePlaceholderShape(3U, "Content Placeholder", PlaceholderValues.Body, bodySz, true, fgHex, spec, 600000, 1700000, 10992000, 4200000),
                    CreatePlaceholderShape(4U, "Footer Placeholder", PlaceholderValues.Footer, footerSz, false, StripHash(spec.Style.Colors.DarkGray), spec, 600000, 6200000, 7000000, 450000)))
            { Name = name },
            new ColorMapOverride(new A.MasterColorMapping()),
            new Transition { AdvanceOnClick = false, Speed = TransitionSpeedValues.Slow }) { Type = SlideLayoutValues.Object };
        layoutPart.SlideLayout.Save();
        return layoutPart;
    }

    private static SlideLayoutPart CreateVideoLayout(
        SlideMasterPart masterPart, string relId, string name, PhysicsPptSpecBundle spec,
        string bgHex, string titleHex, string taskHex, int taskSz)
    {
        var layoutPart = masterPart.AddNewPart<SlideLayoutPart>(relId);
        layoutPart.AddPart(masterPart);
        layoutPart.SlideLayout = new SlideLayout(
            new CommonSlideData(
                new Background(new BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = bgHex }), new A.EffectList())),
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()),
                    CreatePlaceholderShape(2U, "Video Title", PlaceholderValues.Title, (int)Math.Round(spec.Style.FontSizes.Title2 * 100.0), true, titleHex, spec, 600000, 250000, 10992000, 800000),
                    CreatePlaceholderShape(3U, "Observation Task", PlaceholderValues.Body, taskSz, true, taskHex, spec, 600000, 5800000, 10992000, 800000)))
            { Name = name },
            new ColorMapOverride(new A.MasterColorMapping()),
            new Transition { AdvanceOnClick = false, Speed = TransitionSpeedValues.Slow }) { Type = SlideLayoutValues.Text };
        layoutPart.SlideLayout.Save();
        return layoutPart;
    }

    private static A.Level1ParagraphProperties CreateLevelParagraphProps(int sizeCentiPt, bool bold, string colorHex, PhysicsPptSpecBundle spec, string? eaOverride = null) =>
        new(
            new A.DefaultRunProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = colorHex }),
                new A.LatinFont { Typeface = spec.Style.Fonts.Latin },
                new A.EastAsianFont { Typeface = eaOverride ?? spec.Style.Fonts.Chinese })
            { Language = "zh-CN", FontSize = sizeCentiPt, Bold = bold });

    private static Shape CreatePlaceholderShape(
        uint id, string name, PlaceholderValues phType, int sizeCentiPt, bool bold, string colorHex, PhysicsPptSpecBundle spec,
        long x, long y, long cx, long cy, string? eaOverride = null) =>
        new(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = id, Name = name },
                new NonVisualShapeDrawingProperties { TextBox = true },
                new ApplicationNonVisualDrawingProperties(new PlaceholderShape { Type = phType })),
            new ShapeProperties(
                new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }),
            new TextBody(
                new A.BodyProperties(),
                new A.ListStyle(CreateLevelParagraphProps(sizeCentiPt, bold, colorHex, spec, eaOverride)),
                new A.Paragraph(new A.EndParagraphRunProperties { Language = "zh-CN", FontSize = sizeCentiPt, Bold = bold })));

    private static Shape CreateSampleTextShape(
        uint id, string name, string text, string latinFont, string eaFont, int sizeCentiPt, bool bold, string colorHex,
        PlaceholderValues? phType, long x, long y, long cx, long cy)
    {
        var nvPr = new ApplicationNonVisualDrawingProperties();
        if (phType is not null) nvPr.Append(new PlaceholderShape { Type = phType.Value });

        return new Shape(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = id, Name = name },
                new NonVisualShapeDrawingProperties { TextBox = true },
                nvPr),
            new ShapeProperties(
                new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }),
            new TextBody(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(
                    new A.Run(
                        new A.RunProperties(
                            new A.SolidFill(new A.RgbColorModelHex { Val = colorHex }),
                            new A.LatinFont { Typeface = latinFont },
                            new A.EastAsianFont { Typeface = eaFont })
                        { Language = "zh-CN", FontSize = sizeCentiPt, Bold = bold },
                        new A.Text(text)))));
    }

    private static string StripHash(string hex) => hex.Trim().TrimStart('#').ToUpperInvariant();
}
