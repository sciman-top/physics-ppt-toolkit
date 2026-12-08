using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using PptKit.Core.Engine;
using PptKit.Core.Spec;
using System.Text.Json;
using System.Xml.Linq;

namespace PptKit.Core.OpenXml;

public sealed record LayoutRegressionTarget(
    int Slide,
    string ShapeId,
    string ShapeName,
    int BeforeLines,
    int AfterLines,
    bool NewOverflow);

public sealed record RemediationShapeDecision(
    int Slide,
    string ShapeId,
    string ShapeName,
    string Action,
    string Details);

public sealed record LayoutRemediationReport(
    string SourcePath,
    string CandidatePath,
    string OutputPath,
    string Mode,
    double ScaleFactor,
    double MinFontSizeFloorPt,
    int ShrunkCount,
    int RolledBackCount,
    bool OpenXmlValid,
    bool WriteGuardPassed,
    IReadOnlyList<RemediationShapeDecision> Decisions);

/// <summary>
/// Deterministic OpenXML remediator for Tier 2 layout/reflow regressions reported by
/// read-only PowerPoint host measurement:
/// - Shrink: scales effective run font sizes proportionally on overflowing shapes while
///   strictly enforcing a classroom visibility floor (default >= 24.0 pt). Any shape
///   that would drop below the floor is automatically rolled back to its source shape XML.
/// - Rollback: restores only the specified overflowing shapes from the untouched source PPTX,
///   preserving all other normalized shapes on the same slide.
/// </summary>
public static class LayoutReflowRemediation
{
    public static IReadOnlyList<LayoutRegressionTarget> LoadRegressionsFromMeasureJson(string measureJsonPath)
    {
        var json = File.ReadAllText(measureJsonPath);
        using var doc = JsonDocument.Parse(json);
        var list = new List<LayoutRegressionTarget>();
        if (!doc.RootElement.TryGetProperty("regressions", out var regs) || regs.ValueKind != JsonValueKind.Array)
            return list;

        foreach (var el in regs.EnumerateArray())
        {
            var slide = el.TryGetProperty("slide", out var s) ? s.GetInt32() : 0;
            var shapeId = el.TryGetProperty("shapeId", out var id) ? (id.GetString() ?? string.Empty) : string.Empty;
            var shapeName = el.TryGetProperty("shapeName", out var nm) ? (nm.GetString() ?? string.Empty) : string.Empty;
            var beforeLines = el.TryGetProperty("beforeLines", out var bl) ? bl.GetInt32() : 0;
            var afterLines = el.TryGetProperty("afterLines", out var al) ? al.GetInt32() : 0;
            var newOverflow = el.TryGetProperty("newOverflow", out var ov) && ov.GetBoolean();
            if (slide > 0 && !string.IsNullOrWhiteSpace(shapeId))
            {
                list.Add(new LayoutRegressionTarget(slide, shapeId, shapeName, beforeLines, afterLines, newOverflow));
            }
        }
        return list;
    }

    public static LayoutRemediationReport Remediate(
        PhysicsPptSpecBundle spec,
        string sourcePath,
        string candidatePath,
        string outputPath,
        IReadOnlyList<LayoutRegressionTarget> targets,
        string action,
        double scaleFactor = 0.92,
        double minFontSizeFloorPt = 24.0)
    {
        var fullSource = Path.GetFullPath(sourcePath);
        var fullCandidate = Path.GetFullPath(candidatePath);
        var fullOutput = Path.GetFullPath(outputPath);

        if (!File.Exists(fullSource)) throw new FileNotFoundException($"Source PPTX not found: {fullSource}");
        if (!File.Exists(fullCandidate)) throw new FileNotFoundException($"Candidate PPTX not found: {fullCandidate}");
        if (string.Equals(fullSource, fullOutput, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("OutputPath must differ from SourcePath.");

        var outDir = Path.GetDirectoryName(fullOutput);
        if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
            Directory.CreateDirectory(outDir);

        File.Copy(fullCandidate, fullOutput, overwrite: true);

        var decisions = new List<RemediationShapeDecision>();
        var shrunkCount = 0;
        var rolledBackCount = 0;
        var bySlide = targets.GroupBy(t => t.Slide).ToDictionary(g => g.Key, g => g.ToList());

        using (var srcDoc = PresentationDocument.Open(fullSource, false))
        using (var outDoc = PresentationDocument.Open(fullOutput, true))
        {
            var srcSlides = SlideRoleClassifier.GetSlidePartsInPresentationOrder(srcDoc.PresentationPart);
            var outSlides = SlideRoleClassifier.GetSlidePartsInPresentationOrder(outDoc.PresentationPart);
            var resolver = new EffectiveStyleResolver();

            foreach (var (slideNo, slideTargets) in bySlide.OrderBy(kv => kv.Key))
            {
                var idx = slideNo - 1;
                if (idx < 0 || idx >= outSlides.Count || idx >= srcSlides.Count) continue;

                var srcSlideXml = XDocument.Parse(srcSlides[idx].Slide.OuterXml, LoadOptions.PreserveWhitespace);
                var outSlideXml = XDocument.Parse(outSlides[idx].Slide.OuterXml, LoadOptions.PreserveWhitespace);
                var outSpTree = outSlideXml.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
                var srcSpTree = srcSlideXml.Descendants(OpenXmlNamespaces.P + "spTree").FirstOrDefault();
                if (outSpTree is null || srcSpTree is null) continue;

                var slideChanged = false;
                foreach (var target in slideTargets)
                {
                    var outShape = FindTopLevelShapeById(outSpTree, target.ShapeId);
                    var srcShape = FindTopLevelShapeById(srcSpTree, target.ShapeId);
                    if (outShape is null) continue;

                    var forceRollback = string.Equals(action, "rollback", StringComparison.OrdinalIgnoreCase);
                    if (!forceRollback)
                    {
                        var shrinkAttempt = TryScaleShapeRuns(outSlides[idx], outShape, resolver, scaleFactor, minFontSizeFloorPt);
                        if (shrinkAttempt.Succeeded)
                        {
                            shrunkCount++;
                            slideChanged = true;
                            decisions.Add(new RemediationShapeDecision(
                                slideNo, target.ShapeId, target.ShapeName, "Shrunk", shrinkAttempt.Details));
                            continue;
                        }
                        // Floor reached or unresolved sizes -> fall back to exact single-shape rollback.
                        forceRollback = true;
                        if (srcShape is not null)
                        {
                            outShape.ReplaceWith(new XElement(srcShape));
                            rolledBackCount++;
                            slideChanged = true;
                            decisions.Add(new RemediationShapeDecision(
                                slideNo, target.ShapeId, target.ShapeName, "RolledBackAtFloor",
                                $"{shrinkAttempt.Details}; restored source shape XML to preserve >= {minFontSizeFloorPt:F1} pt floor."));
                            continue;
                        }
                    }

                    if (forceRollback && srcShape is not null)
                    {
                        outShape.ReplaceWith(new XElement(srcShape));
                        rolledBackCount++;
                        slideChanged = true;
                        decisions.Add(new RemediationShapeDecision(
                            slideNo, target.ShapeId, target.ShapeName, "RolledBack",
                            "Restored exact source shape XML after persistent overflow."));
                    }
                }

                if (slideChanged)
                {
                    outSlides[idx].Slide = new Slide(outSlideXml.ToString(SaveOptions.DisableFormatting));
                    outSlides[idx].Slide.Save();
                }
            }

            outDoc.Save();
        }

        // Reopen validation: OpenXmlValidator + Default-Deny PackageWriteGuard against original source
        var engine = new PptKitEngine(spec);
        var validCheck = engine.Lint(fullOutput, new HashSet<string>(StringComparer.Ordinal) { "PACKAGE.OPENXML.VALID" });
        var writeGuard = PackageWriteGuard.Verify(fullSource, fullOutput, new WriteGuardOptions(
            AllowNewMediaParts: false,
            AllowTextColorChanges: false,
            AllowCelsiusTextCleanup: true,
            AllowBrandSlideStructuralChanges: false));

        return new LayoutRemediationReport(
            fullSource,
            fullCandidate,
            fullOutput,
            action,
            scaleFactor,
            minFontSizeFloorPt,
            shrunkCount,
            rolledBackCount,
            validCheck.StrictPassed,
            writeGuard.Passed,
            decisions);
    }

    private static (bool Succeeded, string Details) TryScaleShapeRuns(
        SlidePart slidePart,
        XElement shape,
        EffectiveStyleResolver resolver,
        double scaleFactor,
        double minFloorPt)
    {
        var runPlans = new List<(XElement Run, double OldPt, double NewPt)>();
        foreach (var p in shape.Descendants(OpenXmlNamespaces.A + "p"))
        {
            foreach (var run in p.Elements(OpenXmlNamespaces.A + "r"))
            {
                if (run.Ancestors(OpenXmlNamespaces.A14 + "m").Any()) continue;
                var text = run.Element(OpenXmlNamespaces.A + "t")?.Value;
                if (string.IsNullOrWhiteSpace(text)) continue;

                var style = resolver.Resolve(slidePart, shape, p, run);
                if (style.FontSizePt is null)
                    return (false, "Unresolved effective font size");

                var oldPt = style.FontSizePt.Value;
                // Round down to nearest 0.5 pt
                var scaled = Math.Floor(oldPt * scaleFactor * 2.0) / 2.0;
                if (scaled >= oldPt - 0.1) scaled = oldPt - 0.5;
                if (scaled < minFloorPt - 0.01)
                    return (false, $"Scaled size {scaled:F1} pt would drop below {minFloorPt:F1} pt floor (from {oldPt:F1} pt)");

                runPlans.Add((run, oldPt, scaled));
            }
        }

        if (runPlans.Count == 0)
            return (false, "No scalable text runs found");

        foreach (var (run, _, newPt) in runPlans)
        {
            var rPr = run.Element(OpenXmlNamespaces.A + "rPr");
            if (rPr is null)
            {
                rPr = new XElement(OpenXmlNamespaces.A + "rPr");
                run.AddFirst(rPr);
            }
            var centiPt = (int)Math.Round(newPt * 100.0);
            rPr.SetAttributeValue("sz", centiPt.ToString());
        }

        var minBefore = runPlans.Min(x => x.OldPt);
        var minAfter = runPlans.Min(x => x.NewPt);
        return (true, $"Scaled {runPlans.Count} run(s) by {scaleFactor:F2} (min {minBefore:F1} pt -> {minAfter:F1} pt)");
    }

    private static XElement? FindTopLevelShapeById(XElement spTree, string shapeId) =>
        spTree.Elements(OpenXmlNamespaces.P + "sp")
            .FirstOrDefault(sp => sp.Descendants(OpenXmlNamespaces.P + "cNvPr").FirstOrDefault()?.Attribute("id")?.Value == shapeId);
}
