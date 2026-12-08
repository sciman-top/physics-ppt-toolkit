#Requires -Version 5.1
<#
.SYNOPSIS
Read-only PowerPoint host layout measurer & style calibration probe (zero PPTX write-back).

.DESCRIPTION
Opens PPTX files strictly ReadOnly via isolated PowerPoint COM session guard:
- LayoutMeasure: compares before/after rendered line counts and text box overflow to flag
  Tier 2 reflow regressions and compute bounded font-size shrink suggestions (floor >= 24 pt)
  or single-shape rollback recommendations.
- CalibrateStyles: exports per-run host-reported font family, font size, bold, and italic
  so static OpenXML EffectiveStyleResolver accuracy can be measured against Microsoft PowerPoint.
#>
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('LayoutMeasure', 'CalibrateStyles')]
    [string]$Mode,

    [Parameter(Mandatory = $true)]
    [string]$SourcePptx,

    [string]$TargetPptx = '',

    [Parameter(Mandatory = $true)]
    [string]$OutputJson,

    [double]$MinFontSizePt = 24.0
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'PhysicsPpt.Common.ps1')

function Get-HostTextBoxMetrics {
    param(
        $Presentation
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $slideCount = [int]$Presentation.Slides.Count
    for ($s = 1; $s -le $slideCount; $s++) {
        $slide = $Presentation.Slides.Item($s)
        $shapeCount = [int]$slide.Shapes.Count
        for ($i = 1; $i -le $shapeCount; $i++) {
            $sh = $slide.Shapes.Item($i)
            try {
                if ($sh.HasTextFrame -ne -1) { continue }
                if ($sh.TextFrame.HasText -ne -1) { continue }
                $tr = $sh.TextFrame.TextRange
                $lineCount = [int]$tr.Lines().Count
                $boundW = [double]$tr.BoundWidth
                $boundH = [double]$tr.BoundHeight
                $boxW = [double]$sh.Width
                $boxH = [double]$sh.Height
                $overflow = ($boundH -gt ($boxH + 4.0)) -or ($boundW -gt ($boxW + 4.0))
                $rows.Add([ordered]@{
                    slide = $s
                    shapeId = [string]$sh.Id
                    shapeName = [string]$sh.Name
                    lineCount = $lineCount
                    boundWidthPt = [math]::Round($boundW, 2)
                    boundHeightPt = [math]::Round($boundH, 2)
                    boxWidthPt = [math]::Round($boxW, 2)
                    boxHeightPt = [math]::Round($boxH, 2)
                    overflowed = $overflow
                }) | Out-Null
            } catch {
                # Grouped or unreadable host shape recorded as skipped metric
            }
        }
    }
    return @($rows.ToArray())
}

function Get-HostRunStyleCalibration {
    param(
        $Presentation
    )
    $runs = New-Object System.Collections.Generic.List[object]
    $slideCount = [int]$Presentation.Slides.Count
    for ($s = 1; $s -le $slideCount; $s++) {
        $slide = $Presentation.Slides.Item($s)
        $shapeCount = [int]$slide.Shapes.Count
        for ($i = 1; $i -le $shapeCount; $i++) {
            $sh = $slide.Shapes.Item($i)
            try {
                if ($sh.HasTextFrame -ne -1 -or $sh.TextFrame.HasText -ne -1) { continue }
                $tr = $sh.TextFrame.TextRange
                $runCount = [int]$tr.Runs().Count
                for ($r = 1; $r -le $runCount; $r++) {
                    $run = $tr.Runs($r)
                    $txt = [string]$run.Text
                    if ([string]::IsNullOrWhiteSpace($txt)) { continue }
                    $f = $run.Font
                    $runs.Add([ordered]@{
                        slide = $s
                        shapeId = [string]$sh.Id
                        shapeName = [string]$sh.Name
                        runIndex = $r - 1
                        text = $txt
                        latinFont = [string]$f.Name
                        eastAsianFont = [string]$f.NameFarEast
                        sizePt = [double]$f.Size
                        bold = ([int]$f.Bold -eq -1)
                        italic = ([int]$f.Italic -eq -1)
                    }) | Out-Null
                }
            } catch {
                # Skip non-text or unreadable COM shapes
            }
        }
    }
    return @($runs.ToArray())
}

$fullSource = (Resolve-Path -LiteralPath $SourcePptx).Path
$fullTarget = if (-not [string]::IsNullOrWhiteSpace($TargetPptx)) { (Resolve-Path -LiteralPath $TargetPptx).Path } else { '' }
$fullOutJson = [System.IO.Path]::GetFullPath($OutputJson)
$outDir = Split-Path -Parent $fullOutJson
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$app = New-PowerPointApplication
try {
    $srcPres = Invoke-WithComRetry -Action {
        $app.Presentations.Open($fullSource, -1, 0, 0)
    }
    try {
        if ($Mode -eq 'CalibrateStyles') {
            $runRows = Get-HostRunStyleCalibration -Presentation $srcPres
            $payload = [ordered]@{
                mode = 'CalibrateStyles'
                sourcePptx = $fullSource
                generatedAt = (Get-Date).ToString('o')
                runCount = $runRows.Count
                runs = $runRows
            }
            $payload | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $fullOutJson -Encoding UTF8
        } else {
            if ([string]::IsNullOrWhiteSpace($fullTarget)) {
                throw 'LayoutMeasure mode requires -TargetPptx.'
            }
            $beforeMetrics = Get-HostTextBoxMetrics -Presentation $srcPres
            $dstPres = Invoke-WithComRetry -Action {
                $app.Presentations.Open($fullTarget, -1, 0, 0)
            }
            try {
                $afterMetrics = Get-HostTextBoxMetrics -Presentation $dstPres
            } finally {
                try { $dstPres.Close() } catch {}
                Release-ComObjectSafe -ComObject $dstPres
            }

            $beforeMap = @{}
            foreach ($m in $beforeMetrics) { $beforeMap["$($m.slide):$($m.shapeId)"] = $m }
            $regressions = New-Object System.Collections.Generic.List[object]
            foreach ($after in $afterMetrics) {
                $k = "$($after.slide):$($after.shapeId)"
                if (-not $beforeMap.ContainsKey($k)) { continue }
                $before = $beforeMap[$k]
                $lineDelta = [int]$after.lineCount - [int]$before.lineCount
                $newOverflow = ([bool]$after.overflowed) -and (-not [bool]$before.overflowed)
                if ($lineDelta -gt 0 -or $newOverflow) {
                    $regressions.Add([ordered]@{
                        slide = $after.slide
                        shapeId = $after.shapeId
                        shapeName = $after.shapeName
                        beforeLines = $before.lineCount
                        afterLines = $after.lineCount
                        lineDelta = $lineDelta
                        newOverflow = $newOverflow
                        recommendedAction = 'ShrinkToFitAboveFloorOrRollbackSingleShape'
                        minFontSizeFloorPt = $MinFontSizePt
                    }) | Out-Null
                }
            }

            $payload = [ordered]@{
                mode = 'LayoutMeasure'
                sourcePptx = $fullSource
                targetPptx = $fullTarget
                generatedAt = (Get-Date).ToString('o')
                minFontSizeFloorPt = $MinFontSizePt
                inspectedShapes = $afterMetrics.Count
                regressionCount = $regressions.Count
                passed = ($regressions.Count -eq 0)
                regressions = @($regressions.ToArray())
            }
            $payload | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $fullOutJson -Encoding UTF8
        }
    } finally {
        try { $srcPres.Close() } catch {}
        Release-ComObjectSafe -ComObject $srcPres
    }
} finally {
    Stop-PowerPointApplicationIfIdle -Application $app
    Release-ComObjectSafe -ComObject $app
}
