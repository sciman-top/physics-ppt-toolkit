using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;

namespace PptKit.Tests;

internal static class TestDeckBuilder
{
    public static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "config", "physics-ppt-rules.json")))
                return dir.FullName;
            dir = dir.Parent;
        }
        throw new DirectoryNotFoundException("Could not locate repository root containing config/physics-ppt-rules.json.");
    }

    public static string CreateMinimalDeck(
        string tempDir,
        string fileName,
        Action<PresentationDocument, SlidePart> customizeSlide,
        long slideWidthEmu = 12192000L,
        long slideHeightEmu = 6858000L)
    {
        Directory.CreateDirectory(tempDir);
        var path = Path.Combine(tempDir, fileName);

        using var doc = PresentationDocument.Create(path, PresentationDocumentType.Presentation);
        var presPart = doc.AddPresentationPart();
        presPart.Presentation = new Presentation(
            new SlideMasterIdList(new SlideMasterId { Id = 2147483648U, RelationshipId = "rIdMaster1" }),
            new SlideIdList(new SlideId { Id = 256U, RelationshipId = "rIdSlide1" }),
            new SlideSize { Cx = (int)slideWidthEmu, Cy = (int)slideHeightEmu, Type = SlideSizeValues.Screen16x9 },
            new NotesSize { Cx = 6858000, Cy = 9144000 });

        var masterPart = presPart.AddNewPart<SlideMasterPart>("rIdMaster1");
        var layoutPart = masterPart.AddNewPart<SlideLayoutPart>("rIdLayout1");
        var themePart = masterPart.AddNewPart<ThemePart>("rIdTheme1");

        themePart.Theme = new A.Theme(
            new A.ThemeElements(
                new A.ColorScheme(
                    new A.Dark1Color(new A.SystemColor { Val = A.SystemColorValues.WindowText, LastColor = "000000" }),
                    new A.Light1Color(new A.SystemColor { Val = A.SystemColorValues.Window, LastColor = "FFFFFF" }),
                    new A.Dark2Color(new A.RgbColorModelHex { Val = "1F4E79" }),
                    new A.Light2Color(new A.RgbColorModelHex { Val = "EEECE1" }),
                    new A.Accent1Color(new A.RgbColorModelHex { Val = "4472C4" }),
                    new A.Accent2Color(new A.RgbColorModelHex { Val = "ED7D31" }),
                    new A.Accent3Color(new A.RgbColorModelHex { Val = "A5A5A5" }),
                    new A.Accent4Color(new A.RgbColorModelHex { Val = "FFC000" }),
                    new A.Accent5Color(new A.RgbColorModelHex { Val = "5B9BD5" }),
                    new A.Accent6Color(new A.RgbColorModelHex { Val = "70AD47" }),
                    new A.Hyperlink(new A.RgbColorModelHex { Val = "0563C1" }),
                    new A.FollowedHyperlinkColor(new A.RgbColorModelHex { Val = "954F72" })
                ) { Name = "PhysicsTheme" },
                new A.FontScheme(
                    new A.MajorFont(
                        new A.LatinFont { Typeface = "Arial" },
                        new A.EastAsianFont { Typeface = "微软雅黑" },
                        new A.ComplexScriptFont { Typeface = "Arial" }),
                    new A.MinorFont(
                        new A.LatinFont { Typeface = "Arial" },
                        new A.EastAsianFont { Typeface = "微软雅黑" },
                        new A.ComplexScriptFont { Typeface = "Arial" })
                ) { Name = "PhysicsFonts" },
                new A.FormatScheme(
                    new A.FillStyleList(new A.NoFill(), new A.NoFill(), new A.NoFill()),
                    new A.LineStyleList(new A.Outline(), new A.Outline(), new A.Outline()),
                    new A.EffectStyleList(new A.EffectStyle(new A.EffectList()), new A.EffectStyle(new A.EffectList()), new A.EffectStyle(new A.EffectList())),
                    new A.BackgroundFillStyleList(new A.NoFill(), new A.NoFill(), new A.NoFill())
                ) { Name = "PhysicsFormats" }
            )) { Name = "PhysicsTheme" };

        layoutPart.SlideLayout = new SlideLayout(
            new CommonSlideData(
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()))),
            new ColorMapOverride(new A.MasterColorMapping())) { Type = SlideLayoutValues.Blank };
        layoutPart.AddPart(masterPart);

        masterPart.SlideMaster = new SlideMaster(
            new CommonSlideData(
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
            new SlideLayoutIdList(new SlideLayoutId { Id = 2147483649U, RelationshipId = "rIdLayout1" }));

        var slidePart = presPart.AddNewPart<SlidePart>("rIdSlide1");
        slidePart.AddPart(layoutPart);
        slidePart.Slide = new Slide(
            new CommonSlideData(
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new A.TransformGroup()))),
            new ColorMapOverride(new A.MasterColorMapping()));

        customizeSlide(doc, slidePart);
        slidePart.Slide.Save();
        presPart.Presentation.Save();
        doc.Save();
        return path;
    }

    public static Shape CreateTextBox(
        uint id,
        string name,
        string text,
        string? latinFont = "Arial",
        string? eaFont = "微软雅黑",
        int sizeCentiPt = 3200,
        bool bold = true,
        bool italic = false,
        string? fillHex = null,
        string? borderHex = null,
        long borderWeightEmu = 25400,
        A.ShapeTypeValues? presetGeom = null,
        int? cornerAdj = null,
        PlaceholderValues? placeholderType = null,
        long x = 1000000,
        long y = 1000000,
        long cx = 4000000,
        long cy = 1000000,
        bool withOuterShadow = false)
    {
        var nvPr = new ApplicationNonVisualDrawingProperties();
        if (placeholderType is not null)
            nvPr.Append(new PlaceholderShape { Type = placeholderType.Value });

        var spPr = new ShapeProperties(
            new A.Transform2D(
                new A.Offset { X = x, Y = y },
                new A.Extents { Cx = cx, Cy = cy }));

        var geom = new A.PresetGeometry { Preset = presetGeom ?? A.ShapeTypeValues.Rectangle };
        var avLst = new A.AdjustValueList();
        if (cornerAdj is not null)
            avLst.Append(new A.ShapeGuide { Name = "adj", Formula = $"val {cornerAdj.Value}" });
        geom.Append(avLst);
        spPr.Append(geom);

        if (!string.IsNullOrEmpty(fillHex))
            spPr.Append(new A.SolidFill(new A.RgbColorModelHex { Val = fillHex }));

        if (!string.IsNullOrEmpty(borderHex))
            spPr.Append(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = borderHex })) { Width = (int)borderWeightEmu });

        if (withOuterShadow)
            spPr.Append(new A.EffectList(new A.OuterShadow()));

        var rPr = new A.RunProperties { Language = "zh-CN", FontSize = sizeCentiPt, Bold = bold, Italic = italic };
        if (!string.IsNullOrEmpty(latinFont)) rPr.Append(new A.LatinFont { Typeface = latinFont });
        if (!string.IsNullOrEmpty(eaFont)) rPr.Append(new A.EastAsianFont { Typeface = eaFont });

        return new Shape(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = id, Name = name },
                new NonVisualShapeDrawingProperties { TextBox = true },
                nvPr),
            spPr,
            new TextBody(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(
                    new A.Run(rPr, new A.Text(text)))));
    }
}
