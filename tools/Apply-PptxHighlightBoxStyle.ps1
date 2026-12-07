<#
.SYNOPSIS
  Unify highlight/callout text-box styling (fill, border, corner) across a PPTX.

.DESCRIPTION
  Brings every yellow-family highlight box onto the configured highlight
  palette so conclusions, labels and media tags share one look:

    conclusion boxes  fill -> colors.yellowFill   (#FFFFCC)
    media tag chips   fill -> colors.videoYellow  (#FFD966)
    all of them       border -> colors.yellowBorder (#D6A300),
                      border weight -> STYLE.HIGHLIGHT.BOX_SHAPE.borderWeightPt,
                      corner -> rounded rectangle with
                      STYLE.HIGHLIGHT.BOX_SHAPE.cornerRadiusAdj.

  A box joins the conclusion family when its solid fill is pale yellow
  (#FFFFCC, since 2026-11-30 also the configured yellowFill target itself;
  older #FFF2CC decks are migrated by changing the config), bright pure
  yellow (#FFFF00), or plain white while already carrying a legacy
  orange/red border (white boxes without any border are plain text and stay
  untouched).  The media-tag family covers the amber (#FFDB93) video chips.

  Text content, animation and pictures/OLE objects are never modified.
  Conclusion boxes may expand horizontally within slide margins to fit text;
  other geometry is restored. Grouped shapes are skipped and only counted.
  The input PPTX is never modified: output goes to a fresh versioned
  delivery folder with a per-shape CSV report and an original backup.

.EXAMPLE
  $inputPptx = 'D:\课件\待处理课件.normalized.brand.pptx'
  .\Apply-PptxHighlightBoxStyle.ps1 -PptxPath $inputPptx
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$PptxPath,
    [string]$OutputRoot = '',
    # Chain-in-place mode (workflow -HighlightBox): write the styled copy to
    # this exact path inside the caller's delivery tree instead of claiming a
    # new reports/<stem>_v<N> generation; the caller owns backup and report dirs.
    [string]$OutputPath = '',
    [double]$BorderWeightPt = 0,
    [double]$CornerRadiusAdj = -1
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'tools\PhysicsPpt.Common.ps1')

if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $OutputRoot = Join-Path $root 'reports'
}
# PowerPoint COM resolves relative paths against its own process CWD, never
# the caller's — delivery paths must be absolute before any COM use.
$OutputRoot = [System.IO.Path]::GetFullPath($OutputRoot)
$PptxPath = [System.IO.Path]::GetFullPath($PptxPath)
if (-not (Test-Path -LiteralPath $PptxPath)) {
    throw "Input PPTX not found: $PptxPath"
}

$configPath = Join-Path $root 'config\physics-ppt-style.config.json'
$config = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json

$boxRule = $null
foreach ($styleRule in @($config.styleRules)) {
    if ([string]$styleRule.id -eq 'STYLE.HIGHLIGHT.BOX_SHAPE') { $boxRule = $styleRule; break }
}
if ($null -eq $boxRule) { throw 'Config styleRules is missing STYLE.HIGHLIGHT.BOX_SHAPE.' }
if (-not $boxRule.enabled) {
    throw 'STYLE.HIGHLIGHT.BOX_SHAPE is disabled by configuration; enable it before unifying highlight boxes.'
}
if ($null -eq $config.fontSizes -or $null -eq $config.fontSizes.bodyMax) {
    throw 'Config fontSizes.bodyMax is required: conclusion box text size must come from the sanctioned config.'
}
[int]$script:ConclusionTextSize = [int]$config.fontSizes.bodyMax

function Get-BoxRuleNumber {
    param([string]$Name, [double]$Fallback)
    $prop = $boxRule.PSObject.Properties[$Name]
    if ($null -eq $prop -or $null -eq $prop.Value) { return $Fallback }
    return [double]$prop.Value
}

function Convert-RgbLongToHex {
    param([int]$Rgb)
    $r = $Rgb -band 0xFF
    $g = ($Rgb -shr 8) -band 0xFF
    $b = ($Rgb -shr 16) -band 0xFF
    return ('#{0:X2}{1:X2}{2:X2}' -f $r, $g, $b)
}

$script:MsoTrue = -1
$script:MsoFillSolid = 1
$script:MsoGroup = 6
$script:MsoShapeRectangle = 1
$script:MsoShapeRoundedRectangle = 5

$rgbConclusionFill = Convert-HexToRgbLong ([string]$config.colors.yellowFill)
$rgbChipFill = Convert-HexToRgbLong ([string]$config.colors.videoYellow)
$rgbBorder = Convert-HexToRgbLong ([string]$config.colors.yellowBorder)
# Legacy pale yellow equals the configured yellowFill target since the
# 2026-11-30 palette change (#FFF2CC -> #FFFFCC); keeping the constant makes
# pre-change decks classify identically and re-runs stay idempotent.
$rgbLegacyYellow = Convert-HexToRgbLong '#FFFFCC'
$rgbBrightYellow = Convert-HexToRgbLong '#FFFF00'
$rgbChipAmber = Convert-HexToRgbLong '#FFDB93'
# The MediaTag target color must also be a recognized MediaTag source, or a
# second run of this tool would not even classify the converted chips (no
# AlreadyApplied rows, no idempotency).
$rgbChipTargetYellow = Convert-HexToRgbLong '#FFD966'
$rgbWhite = 0xFFFFFF
$rgbLegacyBorderOrange = Convert-HexToRgbLong '#FF9900'
$rgbLegacyBorderRed = Convert-HexToRgbLong '#C00000'

if ($BorderWeightPt -le 0) { $BorderWeightPt = Get-BoxRuleNumber -Name 'borderWeightPt' -Fallback 2.0 }
if ($CornerRadiusAdj -lt 0) { $CornerRadiusAdj = Get-BoxRuleNumber -Name 'cornerRadiusAdj' -Fallback 0.1 }
if ($BorderWeightPt -le 0 -or $BorderWeightPt -gt 6) { throw "BorderWeightPt out of range: $BorderWeightPt" }
if ($CornerRadiusAdj -le 0 -or $CornerRadiusAdj -ge 0.5) { throw "CornerRadiusAdj out of range: $CornerRadiusAdj" }

$PptxPath = [IO.Path]::GetFullPath($PptxPath)
$sourceExtension = [IO.Path]::GetExtension($PptxPath)
if ($sourceExtension -notin @('.pptx', '.pptm')) { throw 'Input must be .pptx or .pptm.' }
$stem = Get-CanonicalDeckStem -FileName $PptxPath
# Re-running on an already callout-styled file keeps the canonical output name
# and the same version lineage instead of compounding '.callout.callout';
# compound lineage names (X.brand.callout) resolve fully so the delivery
# directory stays in the reports/<deck>_v<N> layout (a letter directly before
# _v<N> is a layout-gate violation).
if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
    if ($OutputPath -ieq $PptxPath -or [IO.Path]::GetExtension($OutputPath) -ine $sourceExtension) { throw 'Output must be a distinct path retaining the source format.' }
    $deliveryRoot = Split-Path -Parent (Split-Path -Parent $OutputPath)
    $deliveryDir = Split-Path -Parent $OutputPath
    $reportDir = Join-Path $deliveryRoot '00_检查报告'
    $backupDir = Join-Path $deliveryRoot '03_原始备份'
    foreach ($dir in @($deliveryDir, $reportDir, $backupDir)) {
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }
    Copy-Item -LiteralPath $PptxPath -Destination (Join-Path $backupDir ([System.IO.Path]::GetFileName($PptxPath))) -Force
    $workingPptx = $OutputPath
    $workingPptxPreExisting = (Test-Path -LiteralPath $workingPptx)
    if ($workingPptxPreExisting) { throw "OutputPath already exists; refusing to overwrite evidence: $workingPptx" }
    Copy-Item -LiteralPath $PptxPath -Destination $workingPptx -Force
} else {
    $deliveryRoot = New-VersionedDeliveryRoot -Stem $stem -ReportsRoot $OutputRoot
    $deliveryDir = Join-Path $deliveryRoot '01_交付物'
    $reportDir = Join-Path $deliveryRoot '00_检查报告'
    $backupDir = Join-Path $deliveryRoot '03_原始备份'
    foreach ($dir in @($deliveryDir, $reportDir, $backupDir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    Copy-Item -LiteralPath $PptxPath -Destination (Join-Path $backupDir "$stem$sourceExtension") -Force

    $workingPptx = Join-Path $deliveryDir "$stem.callout$sourceExtension"
    # A freshly claimed versioned delivery root cannot contain the copy, but
    # record pre-existence anyway so failure cleanup only ever deletes what
    # this run created.
    $workingPptxPreExisting = (Test-Path -LiteralPath $workingPptx)
    Copy-Item -LiteralPath $PptxPath -Destination $workingPptx -Force
}

$reportRows = New-Object System.Collections.Generic.List[object]
$script:counters = @{ Changed = 0; AlreadyApplied = 0; GroupsSkipped = 0; Failed = 0 }

function Get-ShapeStyleSnapshot {
    param($Shape)
    $fillRgb = -1
    $lineRgb = -1
    $lineVisible = $false
    $weight = 0.0
    $autoShapeType = -1
    $adj = -1.0
    try { if ($Shape.Fill.Visible -eq $script:MsoTrue) { $fillRgb = [int]$Shape.Fill.ForeColor.RGB } } catch { }
    try { $lineVisible = ($Shape.Line.Visible -eq $script:MsoTrue) } catch { }
    if ($lineVisible) {
        try { $lineRgb = [int]$Shape.Line.ForeColor.RGB } catch { }
        try { $weight = [double]$Shape.Line.Weight } catch { }
    }
    try { $autoShapeType = [int]$Shape.AutoShapeType } catch { }
    try { if ($Shape.Adjustments.Count -ge 1) { $adj = [double]$Shape.Adjustments.Item(1) } } catch { }
    return [pscustomobject]@{
        Fill = $(if ($fillRgb -ge 0) { Convert-RgbLongToHex $fillRgb } else { 'none' })
        LineColor = $(if ($lineRgb -ge 0) { Convert-RgbLongToHex $lineRgb } else { 'none' })
        LineWeightPt = $weight
        AutoShapeType = $autoShapeType
        CornerAdj = $adj
        Frame = [pscustomobject]@{
            Left = $(try { [double]$Shape.Left } catch { 0.0 })
            Top = $(try { [double]$Shape.Top } catch { 0.0 })
            Width = $(try { [double]$Shape.Width } catch { 0.0 })
            Height = $(try { [double]$Shape.Height } catch { 0.0 })
        }
    }
}

function Get-HighlightBoxClass {
    param($Shape)
    try {
        if (-not $Shape.HasTextFrame) { return $null }
        if ($Shape.TextFrame.HasText -ne $script:MsoTrue) { return $null }
        if ($Shape.Fill.Type -ne $script:MsoFillSolid) { return $null }
        if ($Shape.Fill.Visible -ne $script:MsoTrue) { return $null }
        $rgb = [int]$Shape.Fill.ForeColor.RGB
        # Bright FFFF00 is the same conclusion family as pale FFFFCC — some
        # decks (18.2 slides 5/6/7) key their takeaway lines in pure yellow;
        # leaving them unconverted produced two different fills for one
        # semantic box. Empty FFFF00 blocks (diagram swatches) never reach
        # here because of the HasText gate above.
        if ($rgb -eq $rgbLegacyYellow -or $rgb -eq $rgbConclusionFill -or $rgb -eq $rgbBrightYellow) { return 'Conclusion' }
        if ($rgb -eq $rgbChipAmber -or $rgb -eq $rgbChipTargetYellow) { return 'MediaTag' }
        if ($rgb -eq $rgbWhite -and $Shape.Line.Visible -eq $script:MsoTrue) {
            $lineRgb = [int]$Shape.Line.ForeColor.RGB
            if ($lineRgb -eq $rgbLegacyBorderOrange -or $lineRgb -eq $rgbLegacyBorderRed) { return 'Conclusion' }
        }
    } catch {
        # Transient COM rejections (RPC_E_CALL_REJECTED and family) must
        # propagate to the Invoke-WithComRetry wrapper at the call site: a
        # blanket swallow here made the wrapper dead code and the stage lost
        # its only resilience against busy-reject storms. Deterministic read
        # failures stay a fast ClassifyFailed — burning retries on a permanent
        # shape state (e.g. ForeColor on a gradient fill) only delays the same
        # loud Failed row.
        if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
        return 'ClassifyFailed'
    }
    return $null
}

function Add-ReportRow {
    param([int]$SlideNumber, [string]$ShapeName, [string]$Class, $Before, $After, [string]$Result, [string]$Details)
    $reportRows.Add([pscustomobject]@{
        File = (Split-Path -Leaf $workingPptx)
        SlideNumber = $SlideNumber
        ShapeName = $ShapeName
        Class = $Class
        FillBefore = $Before.Fill
        FillAfter = $After.Fill
        LineColorBefore = $Before.LineColor
        LineColorAfter = $After.LineColor
        LineWeightBeforePt = $Before.LineWeightPt
        LineWeightAfterPt = $After.LineWeightPt
        CornerAdjBefore = $Before.CornerAdj
        CornerAdjAfter = $After.CornerAdj
        Result = $Result
        Details = $Details
    }) | Out-Null
}

function Set-HighlightBoxStyle {
    param($Shape, [int]$SlideNumber, [string]$ShapeName, [string]$Class)
    $isConclusion = $Class -eq 'Conclusion'
    $targetFill = if ($isConclusion) { $rgbConclusionFill } else { $rgbChipFill }
    $before = Get-ShapeStyleSnapshot -Shape $Shape
    # Script scope on purpose: the retry wrapper invokes its action block in a
    # child scope, so a function-local flag set inside the block would never
    # surface here (and -Scope N is call-depth fragile).
    $script:radiusRestoredForTextFit = $false
    $script:conversionRevertedForTextFit = $false
    try {
        $slideWidth = 960.0
        try {
            $pageSetup = $Shape.Parent.Parent.PageSetup
            $slideWidth = [double]$pageSetup.SlideWidth
        } catch { }
        # Author-frame constants are captured OUTSIDE the retry closure: the
        # closure may transiently fail after the AutoShapeType assignment
        # (which rewrites the bounding box), and re-reading inside attempt 2
        # would adopt the rewritten box as the author frame — the rewrite
        # would become permanent and the restore/evidence rows below would
        # record the wrong frame. The closure resolves these names through
        # its parent function scope, like $Shape/$before already do.
        $left0 = Invoke-WithComRetry -Action { [double]$Shape.Left }
        $top0 = Invoke-WithComRetry -Action { [double]$Shape.Top }
        $width0 = Invoke-WithComRetry -Action { [double]$Shape.Width }
        $height0 = Invoke-WithComRetry -Action { [double]$Shape.Height }
        $name0 = Invoke-WithComRetry -Action { [string]$Shape.Name }
        # Geometry first: it is the assignment most likely to be refused, and
        # failing before any write keeps the shape free of half-applied styles.
        # Assigning AutoShapeType (even the same value) makes PowerPoint rewrite
        # the bounding box, so the original frame is restored inside the same
        # idempotent block; type is only switched for true rectangles. A
        # conclusion box can also need a modest symmetric expansion when the
        # 36pt display guard makes its text wider than the source frame.
        Invoke-WithComRetry -Action {
            $expanded = $false
            if ([int]$Shape.AutoShapeType -eq $script:MsoShapeRectangle) {
                $Shape.AutoShapeType = $script:MsoShapeRoundedRectangle
            }
            if ($Shape.Adjustments.Count -ge 1) { $Shape.Adjustments.Item(1) = $CornerRadiusAdj }
            $Shape.Fill.ForeColor.RGB = $targetFill
            $Shape.Line.Visible = $script:MsoTrue
            $Shape.Line.ForeColor.RGB = $rgbBorder
            $Shape.Line.Weight = $BorderWeightPt
            # Text size guard, honest scope: COM Font.Size reports an
            # effective size for inherited runs too, so TryParse below almost
            # always succeeds and this loop only intercepts runs whose size
            # read fails or yields an unusable value. True inherited-size
            # protection would need run-level XML rPr sz inspection, which
            # this tool does not do. Runs already carrying a size are left
            # untouched (per-box overrides stay respected).
            if ($isConclusion) {
                $tr = $Shape.TextFrame.TextRange
                $runCount = $tr.Runs().Count
                for ($runIndex = 1; $runIndex -le $runCount; $runIndex++) {
                    $run = $tr.Runs($runIndex, 1)
                    $runSizeText = [string]$run.Font.Size
                    $runSize = [double]0
                    if (-not [double]::TryParse($runSizeText, [ref]$runSize) -or $runSize -lt 1) {
                        $run.Font.Size = $script:ConclusionTextSize
                    }
                }
                $textWidth = [double]$tr.BoundWidth
                $marginWidth = [double]$Shape.TextFrame.MarginLeft + [double]$Shape.TextFrame.MarginRight
                $requiredWidth = $textWidth + $marginWidth + 4.0
                $edgeMargin = 8.0
                $minLeft = $edgeMargin
                $maxRight = $slideWidth - $edgeMargin
                if ($requiredWidth -gt ($width0 + 0.5)) {
                    $targetWidth = $requiredWidth
                    $targetLeft = $left0 - ($targetWidth - $width0) / 2
                    if ($targetLeft -lt $minLeft) {
                        $targetWidth -= ($minLeft - $targetLeft)
                        $targetLeft = $minLeft
                    }
                    if (($targetLeft + $targetWidth) -gt $maxRight) {
                        $targetWidth -= (($targetLeft + $targetWidth) - $maxRight)
                    }
                    if ($targetWidth -ge $requiredWidth - 0.5 -and $targetWidth -gt $width0) {
                        $Shape.Width = [single][Math]::Round($targetWidth, 1)
                        $Shape.Left = [single][Math]::Round($targetLeft, 1)
                        $expanded = $true
                    }
                }
            }
            # AutoShapeType assignment rewrites the bounding box even when the
            # style itself is unchanged, so left/width are restored unless an
            # intentional conclusion expansion claimed them this run.
            $keepLeftWidth = $isConclusion -and $expanded
            if (-not $keepLeftWidth -and [Math]::Abs([double]$Shape.Left - $left0) -gt 0.1) { $Shape.Left = $left0 }
            if ([Math]::Abs([double]$Shape.Top - $top0) -gt 0.1) { $Shape.Top = $top0 }
            if (-not $keepLeftWidth -and [Math]::Abs([double]$Shape.Width - $width0) -gt 0.1) { $Shape.Width = $width0 }
            if ([Math]::Abs([double]$Shape.Height - $height0) -gt 0.1) { $Shape.Height = $height0 }
            # Assigning AutoShapeType renames the default shape name; downstream
            # tooling matches shapes by name across saves, so keep it stable.
            if ([string]$Shape.Name -ne $name0) { $Shape.Name = $name0 }
            # Text-fit verification runs HERE, against the FINAL frame, both
            # axes. The earlier probe location (before the fill/line writes)
            # measured the AutoShapeType-rewritten frame instead of the author
            # frame this block restores, so a standard radius that only wraps
            # the text against the author frame shipped as a render-time wrap:
            # five single-line 19 s33 labels and the 18.4 s6 top box dropped
            # their last characters below the box (2026-11-09 judge findings).
            # Probe families the standard radius NEWLY threatens: a rectangle
            # just converted to a roundRect (no author radius exists) and an
            # author roundRect pinned at adj 0, besides the classic authored
            # radius that differs from the standard one. A roundRect's preset
            # text rectangle insets by the corner radius on each side, so all
            # three can overflow where the author geometry did not — hence the
            # horizontal check against the radius-inset width, not just the
            # classic vertical wrap check (17.1 slides 14/20 precedent).
            $convertedFromRectangle = ([int]$before.AutoShapeType -eq $script:MsoShapeRectangle)
            if (($before.CornerAdj -gt 0 -and [Math]::Abs([double]$before.CornerAdj - $CornerRadiusAdj) -gt 0.001) -or
                    $convertedFromRectangle -or $before.CornerAdj -eq 0) {
                $fitProbe = $Shape.TextFrame.TextRange
                $boundHeight = [double]$fitProbe.BoundHeight
                $boundWidth = [double]$fitProbe.BoundWidth
                $radiusInset = [double]$Shape.Adjustments.Item(1) * [Math]::Min([double]$Shape.Width, [double]$Shape.Height)
                $frameTextHeight = [double]$Shape.Height - [double]$Shape.TextFrame.MarginTop - [double]$Shape.TextFrame.MarginBottom
                $frameTextWidth = [double]$Shape.Width - [double]$Shape.TextFrame.MarginLeft - [double]$Shape.TextFrame.MarginRight - (2.0 * $radiusInset)
                if (($boundHeight -gt $frameTextHeight + 1.0) -or ($boundWidth -gt $frameTextWidth + 1.0)) {
                    if ($convertedFromRectangle) {
                        # No author radius to restore: revert the conversion
                        # so the author rectangle survives the style pass.
                        # Idempotent — a re-run converts again, detects the
                        # same overflow, and reverts again.
                        $Shape.AutoShapeType = $script:MsoShapeRectangle
                        $script:conversionRevertedForTextFit = $true
                    } else {
                        $Shape.Adjustments.Item(1) = $before.CornerAdj
                        $script:radiusRestoredForTextFit = $true
                    }
                    # The type/radius write rewrote the bounding box again:
                    # restore the author frame once more, honouring the same
                    # expansion claim as the first restore.
                    if (-not $keepLeftWidth -and [Math]::Abs([double]$Shape.Left - $left0) -gt 0.1) { $Shape.Left = $left0 }
                    if ([Math]::Abs([double]$Shape.Top - $top0) -gt 0.1) { $Shape.Top = $top0 }
                    if (-not $keepLeftWidth -and [Math]::Abs([double]$Shape.Width - $width0) -gt 0.1) { $Shape.Width = $width0 }
                    if ([Math]::Abs([double]$Shape.Height - $height0) -gt 0.1) { $Shape.Height = $height0 }
                }
            }
        } | Out-Null
    } catch {
        $script:counters.Failed++
        Add-ReportRow -SlideNumber $SlideNumber -ShapeName $ShapeName -Class $Class -Before $before -After $before `
            -Result 'Failed' -Details ([string]$_.Exception.Message)
        return
    }
    $after = Get-ShapeStyleSnapshot -Shape $Shape
    $frameMotion = 0.0
    try {
        $frameMotion = [Math]::Max(
            [Math]::Abs([double]$Shape.Left - [double]$before.Frame.Left),
            [Math]::Abs([double]$Shape.Top - [double]$before.Frame.Top)
        )
        $frameMotion = [Math]::Max($frameMotion, [Math]::Abs([double]$Shape.Width - [double]$before.Frame.Width))
        $frameMotion = [Math]::Max($frameMotion, [Math]::Abs([double]$Shape.Height - [double]$before.Frame.Height))
    } catch { }
    $changed = ($before.Fill -ne $after.Fill) -or ($before.LineColor -ne $after.LineColor) -or
        ([Math]::Abs($before.LineWeightPt - $after.LineWeightPt) -gt 0.01) -or
        ([Math]::Abs($before.CornerAdj - $after.CornerAdj) -gt 0.001) -or
        ($frameMotion -gt 0.1)
    if ($changed) {
        $script:counters.Changed++
        $details = if ($frameMotion -gt 0.1) {
            'Frame expanded symmetrically for 36pt conclusion text; top/height preserved.'
        } else { '' }
        if ($script:radiusRestoredForTextFit) {
            $details = ($details + ' Author corner radius restored: standard radius wrapped the text beyond the frame (COM-measured).').Trim()
        }
        if ($script:conversionRevertedForTextFit) {
            $details = ($details + ' Rounded conversion reverted for text fit: rectangle restored because the roundRect text rectangle wrapped the text (COM-measured).').Trim()
        }
        Add-ReportRow -SlideNumber $SlideNumber -ShapeName $ShapeName -Class $Class -Before $before -After $after -Result 'Changed' -Details $details
    } else {
        $script:counters.AlreadyApplied++
        Add-ReportRow -SlideNumber $SlideNumber -ShapeName $ShapeName -Class $Class -Before $after -After $after -Result 'AlreadyApplied' -Details ''
    }
}

$application = New-PowerPointApplication
$presentation = $null
$slideCount = 0
$presentationFailed = $false
try {
    $presentation = Invoke-WithComRetry -Action { $application.Presentations.Open($workingPptx, $false, $false, $false) }
    $slideCount = Invoke-WithComRetry -Action { $presentation.Slides.Count }
    for ($i = 1; $i -le $slideCount; $i++) {
        $slide = Invoke-WithComRetry -Action { $presentation.Slides.Item($i) }
        try {
            # The comma preserves the COM collection identity through the
            # retry wrapper: `& $Action` unrolls an enumerable COM Shapes
            # collection into a 0-based object[], and the 1-based
            # $shapes.Item($j) loop then reads shapes off-by-one and dies
            # with "Index was outside the bounds of the array" on the last
            # iteration (2026-11-05, 17.1 v4).
            $shapes = Invoke-WithComRetry -Action { , $slide.Shapes }
            $shapeCount = Invoke-WithComRetry -Action { $shapes.Count }
            for ($j = 1; $j -le $shapeCount; $j++) {
                $shape = Invoke-WithComRetry -Action { $shapes.Item($j) }
                try {
                    $shapeName = ''
                    try { $shapeName = Invoke-WithComRetry -Action { [string]$shape.Name }.GetNewClosure() } catch { }
                    # A bare type read here would let one transient rejection
                    # turn the whole slide into a Failed row with zero retry;
                    # the same single-statement wrappers above cover it.
                    $shapeType = Invoke-WithComRetry -Action { [int]$shape.Type }.GetNewClosure()
                    if ($shapeType -eq $script:MsoGroup) {
                        $script:counters.GroupsSkipped++
                        Add-ReportRow -SlideNumber $i -ShapeName $shapeName -Class 'Group' `
                            -Before ([pscustomobject]@{ Fill = 'none'; LineColor = 'none'; LineWeightPt = 0; AutoShapeType = -1; CornerAdj = -1 }) `
                            -After ([pscustomobject]@{ Fill = 'none'; LineColor = 'none'; LineWeightPt = 0; AutoShapeType = -1; CornerAdj = -1 }) `
                            -Result 'GroupSkipped' -Details 'Grouped shapes are skipped by invariant.'
                        continue
                    }
                    $class = $null
                    try {
                        # Transient COM rejections must not silently skip a box
                        # (Changed counts would quietly shrink); retryable
                        # failures retry here, persistent ones surface as a
                        # Failed row below.
                        $class = Invoke-WithComRetry -MaxRetries 3 -DelayMs 800 -Action { Get-HighlightBoxClass -Shape $shape }
                    } catch {
                        $class = 'ClassifyFailed'
                    }
                    if ($class -eq 'ClassifyFailed') {
                        $script:counters.Failed++
                        Add-ReportRow -SlideNumber $i -ShapeName $shapeName -Class 'Unknown' `
                            -Before ([pscustomobject]@{ Fill = 'none'; LineColor = 'none'; LineWeightPt = 0; AutoShapeType = -1; CornerAdj = -1 }) `
                            -After ([pscustomobject]@{ Fill = 'none'; LineColor = 'none'; LineWeightPt = 0; AutoShapeType = -1; CornerAdj = -1 }) `
                            -Result 'Failed' -Details 'Highlight-box classification reads failed; the shape may be an unhandled box.'
                        continue
                    }
                    if ($null -eq $class) { continue }
                    Set-HighlightBoxStyle -Shape $shape -SlideNumber $i -ShapeName $shapeName -Class $class
                } finally {
                    Release-ComObjectSafe $shape
                }
            }
        } finally {
            Release-ComObjectSafe $slide
        }
    }
    Invoke-WithComRetry -Action { $presentation.Save() } | Out-Null
} catch {
    # Snapshot-shaped placeholder rows (same pattern as the GroupSkipped rows):
    # passing raw $null here would crash inside Add-ReportRow under
    # StrictMode and defeat the whole failure walk-down below.
    $presentationFailed = $true
    $failedSnapshot = [pscustomobject]@{ Fill = 'none'; LineColor = 'none'; LineWeightPt = 0; AutoShapeType = -1; CornerAdj = -1 }
    Add-ReportRow -SlideNumber 0 -ShapeName '(presentation)' -Class 'Presentation' -Before $failedSnapshot -After $failedSnapshot `
        -Result 'Failed' -Details ([string]$_.Exception.Message)
} finally {
    if ($null -ne $presentation) {
        try { $presentation.Close() } catch { }
        Release-ComObjectSafe $presentation
    }
    try { Stop-PowerPointApplicationIfIdle -Application $application } catch { }
    Release-ComObjectSafe $application
}
if ($presentationFailed -and -not $workingPptxPreExisting -and (Test-Path -LiteralPath $workingPptx)) {
    # Only now is the COM session fully released; removing earlier would hit
    # the live PowerPoint file lock and silently leave the half-done copy.
    # The pre-existence guard scopes cleanup to the copy this run created:
    # a file that already existed before the run is never deleted.
    try { Remove-Item -LiteralPath $workingPptx -Force -ErrorAction Stop } catch {
        Write-Warning ("Could not remove the incomplete highlight-box copy: {0}" -f $_.Exception.Message)
    }
}

function Get-FileSha256Safe {
    # Never-throw wrapper for delivery-manifest hashing; the shared
    # Get-FileSha256Hex already opens with FileShare.ReadWrite for files a
    # live PowerPoint session still holds.
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { return '' }
    try { return (Get-FileSha256Hex -Path $Path) } catch { return '' }
}

$reportCsv = Join-Path $reportDir 'highlight-box-unify-report.csv'
Write-Utf8BomCsv -InputObject $reportRows -Path $reportCsv

# Delivery manifest: an output-PPTX change must carry reviewable evidence
# (source/output hashes + counters + delivery status), same contract as the
# brand-refresh pass.
$deliverySource = if (Test-Path -LiteralPath (Join-Path $backupDir (Split-Path -Leaf $PptxPath))) { Join-Path $backupDir (Split-Path -Leaf $PptxPath) } else { $PptxPath }
$deliveryManifest = [ordered]@{
    schemaVersion = 1
    generatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    tool = 'Apply-PptxHighlightBoxStyle'
    source = [ordered]@{ path = $PptxPath; sha256 = (Get-FileSha256Safe -Path $deliverySource) }
    output = [ordered]@{ path = $workingPptx; sha256 = (Get-FileSha256Safe -Path $workingPptx) }
    counters = [ordered]@{ changed = $script:counters.Changed; alreadyApplied = $script:counters.AlreadyApplied; groupsSkipped = $script:counters.GroupsSkipped; failed = $script:counters.Failed }
    slideCount = $slideCount
    report = $reportCsv
    deliveryStatus = if ($script:counters.Failed -gt 0) { 'BlockedHighlightFailures' } else { 'PendingManualVisualReview' }
}
$deliveryManifestPath = Join-Path $reportDir 'highlight-box-unify-manifest.json'
Write-Utf8BomText -Text ($deliveryManifest | ConvertTo-Json -Depth 6) -Path $deliveryManifestPath

if ($script:counters.Failed -gt 0 -or @($reportRows | Where-Object { $_.Result -eq 'Failed' }).Count -gt 0) {
    throw 'Highlight-box styling failed; inspect highlight-box-unify-report.csv and manifest.'
}

Write-Host "Highlight box unify complete: $workingPptx"
Write-Host ("Changed={0} AlreadyApplied={1} GroupsSkipped={2} Failed={3} SlideCount={4}" -f `
    $script:counters.Changed, $script:counters.AlreadyApplied, $script:counters.GroupsSkipped, $script:counters.Failed, $slideCount)
Write-Host "Report: $reportCsv"
Write-Host "Manifest: $deliveryManifestPath"
