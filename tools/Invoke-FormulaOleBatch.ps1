<#
.SYNOPSIS
  Orchestrate one explicit MathType/OLE → OfficeMath migration batch.

.DESCRIPTION
  Chains the OLE pipeline end to end into a versioned delivery directory
  (reports/<stem>_v<N>): carrier inventory (with optional page-kind annotation)
  -> rendered pages -> OLE crops -> GoldSet mapping -> OMML candidates -> apply
  (new copy, mc:Fallback preserved) -> size fit (PowerPoint-measured overflow
  guard, shrinks FormulaOmml shapes back into the original OLE box) -> Open XML
  validator -> visual audit. Any step failure stops the batch and records the
  completed prefix in the batch manifest. The source PPTX is never modified.

  This is an explicit migration entry point. The default workflow does not call
  it, and config formulaProcessing switches remain untouched.

.PARAMETER InputPath
  Chain-head .pptx copy to convert. The file is copied, never edited.

.PARAMETER GoldSetCsv
  Approved GoldSet CSV (ReviewStatus=Approved rows); see docs/公式GoldSet编制SOP.md.

.PARAMETER PagesDir
  Optional pre-rendered pages directory (slide-NNN.png). When omitted the batch
  renders pages via Export-PptxVisualAudit.

.PARAMETER DeliveryRoot
  Optional delivery directory override. Must stay outside reports/ (reports/ is
  reserved for auto-versioned <deck>_v<N> deliveries).

.PARAMETER MaxItems
  Maximum mapping rows applied. Defaults to 20.

.PARAMETER SkipVisualAudit
  Skip before/after page rendering. Requires -PagesDir for the crop step.

.PARAMETER Resume
  Reuse recorded steps from an existing batch manifest when input hashes and
  outputs still match.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$GoldSetCsv,

    [string]$PagesDir,

    [string]$DeliveryRoot,

    [ValidateRange(1, 100)]
    [int]$MaxItems = 20,

    [switch]$SkipVisualAudit,

    [switch]$Resume
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'PhysicsPpt.Common.ps1')

$inputFullPath = [System.IO.Path]::GetFullPath($InputPath)
$goldSetPath = [System.IO.Path]::GetFullPath($GoldSetCsv)
foreach ($path in @($inputFullPath, $goldSetPath)) {
    if (-not (Test-Path -LiteralPath $path)) { throw "Required input not found: $path" }
}
if (-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'Export-FormulaOleCrops.ps1'))) {
    throw 'Export-FormulaOleCrops.ps1 is missing; the batch requires the full OLE pipeline.'
}

function Get-FileSha256 {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { return '' }
    # Directories (e.g. the pre-rendered -PagesDir tree) are hashed as a
    # deterministic sorted manifest of relative path + file hash, so any
    # content change still changes the step signature.
    if (Test-Path -LiteralPath $Path -PathType Container) {
        $dirFullPath = [System.IO.Path]::GetFullPath($Path)
        $entries = @(Get-ChildItem -LiteralPath $dirFullPath -Recurse -File | Sort-Object FullName | ForEach-Object {
            $relative = $_.FullName.Substring($dirFullPath.Length).TrimStart('\', '/')
            '{0}:{1}' -f $relative, (Get-FileSha256Hex -Path $_.FullName)
        })
        return (Get-TextSha256Hex -Text ($entries -join "`n"))
    }
    return (Get-FileSha256Hex -Path $Path)
}

function Get-BatchManifestPath {
    param([string]$Root)
    return (Join-Path $Root '00_检查报告\formula-ole-batch-manifest.json')
}

function New-StepSignature {
    # Tool-script, config and batch-parameter hashes are part of the signature:
    # a code/config/parameter change must invalidate recorded steps, otherwise
    # -Resume replays stale artifacts (a tokenizer fix would be ignored).
    param([string]$StepName, [string[]]$InputPaths, [string[]]$Flags)
    $material = @($StepName) + @($Flags) + @($InputPaths | ForEach-Object { Get-FileSha256 -Path $_ }) + @(
        $script:SignatureToolHash, $script:SignatureConfigHash, [string]$MaxItems
    )
    return (Get-TextSha256Hex -Text ($material -join '|'))
}

function Test-StepReusable {
    param($Step)
    if ($null -eq $Step) { return $false }
    if ([string]$Step.status -ne 'Passed') { return $false }
    if ($null -eq $Step.PSObject.Properties['outputHashes']) { return $false }
    if (@($Step.outputHashes).Count -ne @($Step.outputs).Count) { return $false }
    $outputIndex = 0
    foreach ($output in @($Step.outputs)) {
        if ([string]::IsNullOrWhiteSpace([string]$output) -or -not (Test-Path -LiteralPath ([string]$output))) { return $false }
        if ((Get-FileSha256 -Path $output) -cne [string]$Step.outputHashes[$outputIndex]) { return $false }
        $outputIndex++
    }
    return ((New-StepSignature -StepName ([string]$Step.name) -InputPaths @([string[]]$Step.inputs) -Flags @([string[]]$step.flags)) -ceq [string]$Step.signature)
}

# --- signature inputs: child tool scripts + style config (hashed once) ---
$signatureToolFiles = @(
    'Export-FormulaCarrierInventory.ps1', 'Export-PptxVisualAudit.ps1', 'Export-FormulaOleCrops.ps1',
    'Export-FormulaOleMapping.ps1', 'Export-FormulaOmmlCandidates.ps1', 'Apply-FormulaOmmlForOle.ps1',
    'PhysicsPpt.Common.ps1', 'PhysicsPpt.Formula.ps1', 'Invoke-FormulaOleBatch.ps1',
    'FormulaOfficeMathValidator/Program.cs', 'FormulaOfficeMathValidator/FormulaOfficeMathValidator.csproj'
)
$script:SignatureToolHash = $null
$toolHashMaterial = @()
foreach ($toolFile in $signatureToolFiles) { $toolHashMaterial += (Get-FileSha256 -Path (Join-Path $PSScriptRoot $toolFile)) }
$toolHashSha = [System.Security.Cryptography.SHA256]::Create()
try {
    $toolHashBytes = [System.Text.Encoding]::UTF8.GetBytes(($toolHashMaterial -join '|'))
    $script:SignatureToolHash = ([System.BitConverter]::ToString($toolHashSha.ComputeHash($toolHashBytes)) -replace '-', '').ToLowerInvariant()
} finally { $toolHashSha.Dispose() }
$repoConfigDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'config'
$styleConfigPath = Join-Path $repoConfigDir 'physics-ppt-style.config.json'
$whitelistConfigPath = Join-Path $repoConfigDir 'formula-lesson-whitelist.json'
$configHashMaterial = @(
    $(if (Test-Path -LiteralPath $styleConfigPath) { Get-FileSha256 -Path $styleConfigPath } else { 'no-style-config' }),
    $(if (Test-Path -LiteralPath $whitelistConfigPath) { Get-FileSha256 -Path $whitelistConfigPath } else { 'no-whitelist-config' })
)
$configHashSha = [System.Security.Cryptography.SHA256]::Create()
try {
    $configHashBytes = [System.Text.Encoding]::UTF8.GetBytes(($configHashMaterial -join '|'))
    $script:SignatureConfigHash = ([System.BitConverter]::ToString($configHashSha.ComputeHash($configHashBytes)) -replace '-', '').ToLowerInvariant()
} finally { $configHashSha.Dispose() }

# --- rendered size fit -------------------------------------------------------
# OMML display fractions are laid out by the renderer at roughly 2.24x the
# base font size (PowerPoint TextRange.BoundHeight measurement, consistent
# across sizes), while the source MathType bitmaps pack the same glyphs far
# tighter. A GoldSet SizePt that matches the original bitmap glyphs can
# therefore overflow the original OLE box; the applier centers the text in
# that box, so the overflow bleeds symmetrically and clips wherever the box
# touches a slide edge (16.3 slide17 shipped with the numerator cut off at
# the slide top). The batch measures the applied copy in PowerPoint and
# shrinks overflowing shapes back into their box; the decision itself is a
# pure function so the gate can probe it.

$script:NsDrawingMain = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$script:NsPresentationMain = 'http://schemas.openxmlformats.org/presentationml/2006/main'

function Get-OmmlFormulaFitSizePt {
    # Pure decision: half-point stepped corrected base size that brings the
    # PowerPoint-measured formula text bound inside its shape box (+tolerance).
    # $null means no fitted size exists (already fits, below the 8pt mapping
    # floor, or not smaller than current) and the caller must fail the shape
    # loudly instead of writing a clipped formula.
    param(
        [double]$CurrentSizePt,
        [double]$TextBoundHeightPt,
        [double]$BoxHeightPt,
        [double]$TolerancePt = 2.0
    )
    if ($CurrentSizePt -le 0 -or $TextBoundHeightPt -le 0 -or $BoxHeightPt -le 0) { return $null }
    $scale = (($BoxHeightPt + $TolerancePt) / $TextBoundHeightPt) * 0.98
    if ($scale -ge 1.0) { return $null }
        $fitted = [Math]::Floor(($CurrentSizePt * $scale) * 2.0) / 2.0
        if ($fitted -lt 8 -or $fitted -ge $CurrentSizePt) { return $null }
        return $fitted
    }

function Measure-FormulaOmmlRenderBounds {
    # PowerPoint-measured laid-out text bounds for every FormulaOmml shape.
    # COM is the only authority: OMML stack height is renderer layout, not
    # derivable from the XML alone. TextBoundHeightPt = -1 marks a shape the
    # COM probe could not measure; callers must treat that as a failure.
    # Measures at UNWRAPPED width (shape widened to the slide gutter first,
    # then restored) so narrow-box wrapping does not inflate the bounds, and
    # records geometry + max run size for the fit passes. Read-only: the
    # presentation is closed WITHOUT saving, so in-memory writes are
    # discarded. Activation and enumeration retry on transient COM failures.
    param([string]$PptxPath)
    $fullPath = [System.IO.Path]::GetFullPath($PptxPath)
    $attempts = 0
    while ($true) {
        $attempts++
        $powerPoint = $null
        $presentation = $null
        try {
            $powerPoint = Invoke-WithComRetry -MaxRetries 3 -DelayMs 1200 -Action { New-PowerPointApplication }
            $presentation = Invoke-WithComRetry -MaxRetries 3 -DelayMs 1200 -Action {
                $powerPoint.Presentations.Open($fullPath, $true, $false, $false)
            }.GetNewClosure()
            $rows = New-Object System.Collections.Generic.List[object]
            foreach ($slide in @($presentation.Slides)) {
                $slideW = [double]$presentation.PageSetup.SlideWidth
                $slideH = [double]$presentation.PageSetup.SlideHeight
                foreach ($shape in @($slide.Shapes)) {
                    if ([string]$shape.Name -notlike 'FormulaOmml*') { continue }
                    $boundHeight = -1.0
                    $boundWidth = -1.0
                    $maxSz = 0.0
                    $left = [double]$shape.Left
                    $top = [double]$shape.Top
                    $width = [double]$shape.Width
                    $height = [double]$shape.Height
                    try {
                        # Unwrapped measurement: widen to the slide gutter,
                        # measure, restore. In-memory only (never saved).
                        $shape.Width = [single]($slideW - 40)
                        $boundHeight = [double]$shape.TextFrame2.TextRange.BoundHeight
                        $boundWidth = [double]$shape.TextFrame2.TextRange.BoundWidth
                        foreach ($run in @($shape.TextFrame2.TextRange.Runs())) {
                            $sz = 0.0
                            if ([double]::TryParse([string]$run.Font.Size, [ref]$sz)) { if ($sz -gt $maxSz) { $maxSz = $sz } }
                        }
                        $shape.Width = [single]$width
                    } catch {
                        $boundHeight = -1.0
                        $boundWidth = -1.0
                        try { $shape.Width = [single]$width } catch { }
                    }
                    $null = $rows.Add([pscustomobject]@{
                        Slide = [int]$slide.SlideIndex
                        Name = [string]$shape.Name
                        BoxHeightPt = $height
                        BoxWidthPt = $width
                        LeftPt = $left
                        TopPt = $top
                        TextBoundHeightPt = $boundHeight
                        TextBoundWidthPt = $boundWidth
                        MaxRunSizePt = $maxSz
                        SlideWidthPt = $slideW
                        SlideHeightPt = $slideH
                    })
                }
            }
            return ,$rows.ToArray()
        } catch {
            $category = Get-ComFailureCategory -ErrorRecord $_
            if ($attempts -ge 4 -or -not (Test-IsRetryablePresentationFailure -Category $category -Message $_.Exception.Message)) { throw }
            Write-Host ("[size-fit] COM attempt {0} failed transiently, retrying: {1}" -f $attempts, (Format-ComFailureDetails -ErrorRecord $_))
            Start-Sleep -Seconds (3 * $attempts)
        } finally {
            # Close WITHOUT saving: the widened-measure writes are in-memory
            # measurement scaffolding and must be discarded. Quit is
            # idle-guarded: COM activation attaches to the running POWERPNT
            # process (single-instance), which may hold the USER'S OWN open
            # decks — a blind Quit closed them (2026-11-06 user report).
            if ($null -ne $presentation) { try { $presentation.Close() } catch { } }
            Stop-PowerPointApplicationIfIdle -Application $powerPoint
            Release-ComObjectSafe $presentation
            Release-ComObjectSafe $powerPoint
        }
    }
}
function Repair-FormulaOmmlOverflowSizes {
    # One deterministic XML rewrite pass: scale every a:rPr sz inside each
    # overflowing FormulaOmml shape by fitted/base, so subscript runs keep
    # their 0.72 ratio (the applier's 800 floor is re-applied). The measurement
    # comes from Measure-FormulaOmmlRenderBounds; this function is pure zip/XML.
    # Returns $true when at least one shape was rewritten.
    param(
        [object[]]$Measurements,
        [double]$TolerancePt,
        [string]$PptxPath,
        [System.Collections.Generic.List[object]]$ReportRows,
        [int]$Iteration
    )
    $fullPath = [System.IO.Path]::GetFullPath($PptxPath)
    $bySlide = @{}
    foreach ($item in @($Measurements)) {
        if ([double]$item.TextBoundHeightPt -lt 0) { continue }
        # Height-only: a width overflow is the collision guard's problem — the
        # guard knows whether the overflowing ink actually hits a neighbour
        # (18.2 s37 等号四分之一 overflowed into empty space and a width fit
        # crushed it to 16pt while the right shift at full size was free).
        if ([double]$item.TextBoundHeightPt -le ([double]$item.BoxHeightPt + $TolerancePt)) { continue }
        $key = [int]$item.Slide
        if (-not $bySlide.ContainsKey($key)) { $bySlide[$key] = New-Object System.Collections.Generic.List[object] }
        $null = $bySlide[$key].Add($item)
    }
    if ($bySlide.Count -eq 0) { return $false }
    $zip = $null
    $openAttempts = 0
    while ($null -eq $zip) {
        $openAttempts++
        if ($openAttempts -gt 5) { throw ("Output pptx still locked after {0} open attempts: {1}" -f ($openAttempts - 1), $fullPath) }
        try {
            $zip = [System.IO.Compression.ZipFile]::Open($fullPath, [System.IO.Compression.ZipArchiveMode]::Update)
        } catch {
            Start-Sleep -Seconds (2 * $openAttempts)
        }
    }
    $rewroteAny = $false
    try {
        # Measurements carry the COM presentation-order slide index, while
        # slideN.xml numbering is creation order; resolve through the sldId
        # map (the same rule the apply chain uses) instead of assuming the
        # two agree on reordered decks.
        $partByPresentationOrder = Get-PresentationOrderSlidePartMap -Zip $zip
        foreach ($slideNumber in @($bySlide.Keys | Sort-Object)) {
            if (-not $partByPresentationOrder.ContainsKey([int]$slideNumber)) {
                throw ("Presentation-order slide part not found for size fit: slideIndex={0}" -f $slideNumber)
            }
            $partName = [string]$partByPresentationOrder[[int]$slideNumber]
            $doc = New-Object System.Xml.XmlDocument
            $doc.PreserveWhitespace = $false
            $doc.LoadXml((Read-ZipEntryText -Zip $zip -EntryName $partName))
            $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
            $ns.AddNamespace('p', $script:NsPresentationMain)
            $ns.AddNamespace('a', $script:NsDrawingMain)
            $changed = $false
            foreach ($item in $bySlide[$slideNumber]) {
                # Name matching must stay unambiguous: two same-name
                # FormulaOmml shapes on one slide would make every
                # measurement row shrink the document-order first shape
                # twice, so refuse instead of guessing.
                $candidates = @(@($doc.SelectNodes('//p:sp', $ns)) | Where-Object {
                    $cNvPr = $_.SelectSingleNode('./p:nvSpPr/p:cNvPr', $ns)
                    $null -ne $cNvPr -and [string]$cNvPr.GetAttribute('name') -eq [string]$item.Name
                })
                if ($candidates.Count -gt 1) {
                    throw ("FormulaOmml size fit found {1} same-name shapes; refusing ambiguous shrink: slide={0} name={2}" -f $slideNumber, $candidates.Count, $item.Name)
                }
                $target = if ($candidates.Count -eq 1) { $candidates[0] } else { $null }
                if ($null -eq $target) {
                    throw ("FormulaOmml shape not found for size fit: slide={0} name={1}" -f $slideNumber, $item.Name)
                }
                $szNodes = @($target.SelectNodes('.//a:rPr[@sz]', $ns))
                if ($szNodes.Count -eq 0) {
                    throw ("FormulaOmml shape carries no sz runs: slide={0} name={1}" -f $slideNumber, $item.Name)
                }
                $baseSz = 0
                foreach ($szNode in $szNodes) {
                    $value = 0
                    if ([int]::TryParse([string]$szNode.GetAttribute('sz'), [ref]$value) -and $value -gt $baseSz) { $baseSz = $value }
                }
                if ($baseSz -le 0) {
                    throw ("FormulaOmml shape has no positive sz: slide={0} name={1}" -f $slideNumber, $item.Name)
                }
                $basePt = $baseSz / 100.0
                $fittedPt = Get-OmmlFormulaFitSizePt -CurrentSizePt $basePt -TextBoundHeightPt ([double]$item.TextBoundHeightPt) -BoxHeightPt ([double]$item.BoxHeightPt)
                $rowBase = [ordered]@{
                    Slide = $slideNumber
                    Shape = [string]$item.Name
                    Iteration = $Iteration
                    BoxHeightPt = [Math]::Round([double]$item.BoxHeightPt, 2)
                    TextBoundHeightPt = [Math]::Round([double]$item.TextBoundHeightPt, 2)
                    SizePtBefore = $basePt
                    SizePtFitted = ''
                    Status = 'Unfittable'
                }
                if ($null -eq $fittedPt) {
                    $ReportRows.Add([pscustomobject]$rowBase) | Out-Null
                    continue
                }
                $factor = $fittedPt / $basePt
                foreach ($szNode in $szNodes) {
                    $value = 0
                    if (-not [int]::TryParse([string]$szNode.GetAttribute('sz'), [ref]$value)) { continue }
                    $newSz = [int][Math]::Round($value * $factor)
                    if ($newSz -lt 800) { $newSz = 800 }
                    $szNode.SetAttribute('sz', [string]$newSz)
                }
                $changed = $true
                $rewroteAny = $true
                $rowBase.Status = 'Fitted'
                $rowBase.SizePtFitted = $fittedPt
                $ReportRows.Add([pscustomobject]$rowBase) | Out-Null
            }
            if ($changed) {
                Write-ZipEntryText -Zip $zip -EntryName $partName -Text (Convert-XmlDocumentToString -Document $doc)
            }
        }
    } finally {
        $zip.Dispose()
    }
    return $rewroteAny
}

# --- delivery root: explicit (outside reports/) or auto-versioned ---
$reportsRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'reports'
if (-not [string]::IsNullOrWhiteSpace($DeliveryRoot)) {
    $deliveryFullPath = [System.IO.Path]::GetFullPath($DeliveryRoot)
    if (($deliveryFullPath + '\').StartsWith(($reportsRoot + '\'), [System.StringComparison]::OrdinalIgnoreCase) -or
        $deliveryFullPath -eq $reportsRoot) {
        throw ("reports/ is reserved for <deck>_v<N> versioned deliveries; point -DeliveryRoot outside reports/ (got: {0})" -f $deliveryFullPath)
    }
    if (-not (Test-Path -LiteralPath $deliveryFullPath)) { New-Item -ItemType Directory -Path $deliveryFullPath -Force | Out-Null }
} else {
    $stem = Get-CanonicalDeckStem -FileName ([System.IO.Path]::GetFileName($inputFullPath))
    # Pipeline-stage suffixes (.callout/.brand/.normalized) describe the file,
    # not the deck: deliveries must keep the <deck>_v<N> directory convention
    # (a letter directly before _v<N> is a layout-gate violation). The shared
    # helper loops until stable, unlike a single pass over a fixed suffix list.
    if (-not (Test-Path -LiteralPath $reportsRoot)) { New-Item -ItemType Directory -Path $reportsRoot -Force | Out-Null }
    $maxVersion = 0
    $resumableVersion = 0
    foreach ($dir in @(Get-ChildItem -LiteralPath $reportsRoot -Directory -ErrorAction SilentlyContinue)) {
        if ($dir.Name -match ('^' + [regex]::Escape($stem) + '_v(\d+)$')) {
            $maxVersion = [Math]::Max($maxVersion, [int]$Matches[1])
            # -Resume must target the latest existing batch manifest; a fresh
            # max+1 dir would never contain the manifest to resume from.
            if ($Resume -and (Test-Path -LiteralPath (Get-BatchManifestPath -Root $dir.FullName))) {
                $resumableVersion = [Math]::Max($resumableVersion, [int]$Matches[1])
            }
        }
    }
    if ($resumableVersion -gt 0) {
        $deliveryFullPath = Join-Path $reportsRoot ('{0}_v{1}' -f $stem, $resumableVersion)
    } else {
        $deliveryFullPath = Join-Path $reportsRoot ('{0}_v{1}' -f $stem, ($maxVersion + 1))
        New-Item -ItemType Directory -Path $deliveryFullPath | Out-Null
    }
}
$reportDir = Join-Path $deliveryFullPath '00_检查报告'
$deliveryDir = Join-Path $deliveryFullPath '01_交付物'
foreach ($dir in @($reportDir, $deliveryDir)) {
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
}
$manifestPath = Get-BatchManifestPath -Root $deliveryFullPath

# --- resume baseline ---
$batchSteps = New-Object System.Collections.Generic.List[object]
if ($Resume -and (Test-Path -LiteralPath $manifestPath)) {
    $previous = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($step in @($previous.steps)) { $batchSteps.Add($step) | Out-Null }
}

function Get-RecordedStep {
    param([string]$StepName)
    foreach ($step in $batchSteps) {
        if ([string]$step.name -eq $StepName) { return $step }
    }
    return $null
}

function Invoke-BatchStep {
    param(
        [string]$StepName,
        [scriptblock]$Action,
        [string[]]$Inputs = @(),
        [string[]]$Flags = @(),
        [string[]]$Outputs = @()
    )
    # Whether THIS run executed the action (vs a -Resume receipt reuse).
    # Callers read it immediately after the step returns to decide whether
    # step outputs were produced by this run and are therefore owned by it.
    $script:LastBatchStepExecutedByRun = $false
    $existing = $null
    if ($Resume) { $existing = Get-RecordedStep -StepName $StepName }
    $expectedSignature = New-StepSignature -StepName $StepName -InputPaths $Inputs -Flags $Flags
    $samePaths = $null -ne $existing -and
        ((@($existing.inputs) -join "`n") -ceq (@($Inputs) -join "`n")) -and
        ((@($existing.outputs) -join "`n") -ceq (@($Outputs) -join "`n"))
    if ($samePaths -and [string]$existing.signature -ceq $expectedSignature -and (Test-StepReusable -Step $existing)) {
        Write-Output ("[resume] step '{0}' reused (signature unchanged, outputs present)." -f $StepName)
        return
    }
    # Drop any stale recording of this step before rerunning it.
    for ($i = $batchSteps.Count - 1; $i -ge 0; $i--) {
        if ([string]$batchSteps[$i].name -eq $StepName) { $batchSteps.RemoveAt($i) }
    }
    Write-Output ("[step] {0}" -f $StepName)
    $script:LastBatchStepExecutedByRun = $true
    $null = & $Action
    foreach ($output in $Outputs) {
        if ([string]::IsNullOrWhiteSpace($output) -or -not (Test-Path -LiteralPath $output)) {
            throw "Step '$StepName' did not produce its required output: $output"
        }
    }
    $batchSteps.Add([pscustomobject]@{
        name = $StepName
        status = 'Passed'
        inputs = @($Inputs)
        flags = @($Flags)
        signature = New-StepSignature -StepName $StepName -InputPaths $Inputs -Flags $Flags
        outputs = @($Outputs)
        outputHashes = @($Outputs | ForEach-Object { Get-FileSha256 -Path $_ })
        at = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    }) | Out-Null
}

$inputSha256 = Get-FileSha256 -Path $inputFullPath
$goldSetSha256 = Get-FileSha256 -Path $goldSetPath
$completedManifestWritten = $false
# Pre-declared so the catch-side partial-output cleanup can reference them
# even when the batch failed before the delivery steps assigned them.
$outputPptx = $null
$finalPdfPath = $null
# Creator tracking for the same cleanup: only outputs THIS run produced are
# removed on failure — a refused-overwrite pre-existing final PDF or a
# -Resume carryover from a crashed earlier run must survive with its
# evidence and reusable step receipts intact.
$outputPptxCreatedByRun = $false
$finalPdfCreatedByRun = $false
try {
    # --- step 1: carrier inventory ---
    $inventoryDir = Join-Path $reportDir 'inventory'
    $inventoryJson = Join-Path $inventoryDir 'formula-carrier-inventory.json'
    Invoke-BatchStep -StepName 'inventory' -Inputs @($inputFullPath) -Outputs @($inventoryJson) -Action {
        & (Join-Path $PSScriptRoot 'Export-FormulaCarrierInventory.ps1') -InputPath $inputFullPath -OutputDir $inventoryDir | Out-Null
    }

    # --- step 2: rendered pages (before-audit) ---
    $beforeAuditDir = Join-Path $reportDir 'before-audit'
    $resolvedPagesDir = $PagesDir
    if ([string]::IsNullOrWhiteSpace($resolvedPagesDir) -and -not $SkipVisualAudit) {
        Invoke-BatchStep -StepName 'before-audit' -Inputs @($inputFullPath) -Outputs @((Join-Path $beforeAuditDir 'pptx-visual-audit.csv'), $beforeAuditDir) -Action {
            & (Join-Path $PSScriptRoot 'Export-PptxVisualAudit.ps1') -InputPath $inputFullPath -OutputDir $beforeAuditDir | Out-Null
        }
        $resolvedPagesDir = Join-Path $beforeAuditDir 'pages'
    }
    if ([string]::IsNullOrWhiteSpace($resolvedPagesDir)) {
        throw 'Crops require rendered pages: pass -PagesDir or drop -SkipVisualAudit.'
    }
    $resolvedPagesDir = [System.IO.Path]::GetFullPath($resolvedPagesDir)

    # --- step 3: OLE crops ---
    $cropsDir = Join-Path $reportDir 'crops'
    $cropsCsv = Join-Path $cropsDir 'ole-crops.csv'
    Invoke-BatchStep -StepName 'crops' -Inputs @($inputFullPath, $inventoryJson, $resolvedPagesDir) -Outputs @($cropsCsv, $cropsDir) -Action {
        & (Join-Path $PSScriptRoot 'Export-FormulaOleCrops.ps1') -CarrierInventoryJson $inventoryJson -PagesDir $resolvedPagesDir -OutputDir $cropsDir -Carrier Convertable | Out-Null
    }

    # --- step 4: GoldSet mapping (page-kind exclusion lives here) ---
    $mappingCsv = Join-Path $reportDir 'formula-ole-mapping.csv'
    $reviewCsv = Join-Path $reportDir 'formula-ole-review.csv'
    Invoke-BatchStep -StepName 'mapping' -Inputs @($inventoryJson, $goldSetPath) -Outputs @($mappingCsv, $reviewCsv) -Action {
        & (Join-Path $PSScriptRoot 'Export-FormulaOleMapping.ps1') -CarrierInventoryJson $inventoryJson -GoldSetCsv $goldSetPath -OutputDir $reportDir -MaxItems $MaxItems | Out-Null
    }

    # --- step 5: OMML candidates ---
    $fragmentsDir = Join-Path $reportDir 'omml-fragments'
    $candidatesCsv = Join-Path $fragmentsDir 'formula-omml-candidates.csv'
    Invoke-BatchStep -StepName 'candidates' -Inputs @($reviewCsv, $goldSetPath) -Outputs @($candidatesCsv, $fragmentsDir) -Action {
        & (Join-Path $PSScriptRoot 'Export-FormulaOmmlCandidates.ps1') -FormulaReviewCsv $reviewCsv -OutputDir $fragmentsDir | Out-Null
    }

    # --- step 5b: mapping size gate ---
    # The GoldSet SizePt is a review decision, but its ratio to the crop glyph
    # height is structural: fraction rows must sit near suggested/2.24 (the
    # renderer's stack ratio) and inline rows near suggested/0.66 (cap glyphs).
    # 18.2 v8 shipped six inline formulas at ~0.47x the glyph-derived size —
    # visually half the author's original — because the draft applied the
    # fraction ratio uniformly. This gate fails the batch BEFORE any write so
    # the draft must be re-approved instead of shipping shrunken formulas.
    $sizeGateReport = Join-Path $reportDir 'formula-ole-size-gate-report.csv'
    Invoke-BatchStep -StepName 'mapping-size-gate' -Inputs @($mappingCsv, $candidatesCsv, $cropsCsv) -Outputs @($sizeGateReport) -Action {
        $mappingRows = @(Import-Csv -LiteralPath $mappingCsv -Encoding UTF8)
        $candidateRows = @(Import-Csv -LiteralPath $candidatesCsv -Encoding UTF8 | Where-Object { [string]$_.Status -eq 'Generated' })
        $candidateByName = @{}
        foreach ($c in $candidateRows) { if (-not $candidateByName.ContainsKey([string]$c.Name)) { $candidateByName[[string]$c.Name] = $c } }
        $cropByRecordId = @{}
        foreach ($c in @(Import-Csv -LiteralPath $cropsCsv -Encoding UTF8)) {
            if (-not $cropByRecordId.ContainsKey([string]$c.RecordId)) { $cropByRecordId[[string]$c.RecordId] = $c }
        }
        $gateRows = New-Object System.Collections.Generic.List[object]
        $violations = New-Object System.Collections.Generic.List[string]
        foreach ($row in $mappingRows) {
            $name = [string]$row.WhitelistName
            $slideNo = [int]$row.Slide
            $label = 'slide {0} {1}' -f $slideNo, $name
            $sizePt = 0.0
            if (-not [double]::TryParse([string]$row.SizePt, [ref]$sizePt) -or $sizePt -le 0) {
                $violations.Add("$label : SizePt='$($row.SizePt)' is not a positive number") | Out-Null
                $gateRows.Add([pscustomobject]@{ Slide = $slideNo; Shape = $name; SizePt = [string]$row.SizePt; SuggestedSizePt = ''; HasFraction = ''; Plausible = $false; Reason = 'unparsable SizePt' }) | Out-Null
                continue
            }
            $recordId = ([string]$row.InventoryRecordIds -split ';')[0].Trim()
            $crop = if ($cropByRecordId.ContainsKey($recordId)) { $cropByRecordId[$recordId] } else { $null }
            if ($null -eq $crop) {
                $violations.Add("$label : no crop row for RecordId '$recordId'") | Out-Null
                $gateRows.Add([pscustomobject]@{ Slide = $slideNo; Shape = $name; SizePt = $sizePt; SuggestedSizePt = ''; HasFraction = ''; Plausible = $false; Reason = "no crop row for '$recordId'" }) | Out-Null
                continue
            }
            $suggestedPt = 0.0
            if (-not [double]::TryParse([string]$crop.SuggestedSizePt, [ref]$suggestedPt) -or $suggestedPt -le 0) {
                $violations.Add("$label : crop SuggestedSizePt='$($crop.SuggestedSizePt)' unusable") | Out-Null
                $gateRows.Add([pscustomobject]@{ Slide = $slideNo; Shape = $name; SizePt = $sizePt; SuggestedSizePt = [string]$crop.SuggestedSizePt; HasFraction = ''; Plausible = $false; Reason = 'unusable crop glyph height' }) | Out-Null
                continue
            }
            $candidate = if ($candidateByName.ContainsKey($name)) { $candidateByName[$name] } else { $null }
            if ($null -eq $candidate) {
                $violations.Add("$label : no Generated candidate named '$name'") | Out-Null
                $gateRows.Add([pscustomobject]@{ Slide = $slideNo; Shape = $name; SizePt = $sizePt; SuggestedSizePt = $suggestedPt; HasFraction = ''; Plausible = $false; Reason = 'no Generated candidate' }) | Out-Null
                continue
            }
            $hasFraction = Test-FormulaOmmlFragmentHasFraction -FragmentPath ([string]$candidate.OmmlFragment)
            $verdict = Test-FormulaOleMappingSizePlausible -MappedSizePt $sizePt -SuggestedSizePt $suggestedPt -HasFraction $hasFraction
            $gateRows.Add([pscustomobject]@{
                Slide = $slideNo
                Shape = $name
                SizePt = $sizePt
                SuggestedSizePt = $suggestedPt
                HasFraction = $hasFraction
                Plausible = [bool]$verdict.Plausible
                Reason = [string]$verdict.Reason
            }) | Out-Null
            if (-not [bool]$verdict.Plausible) { $violations.Add("$label : $($verdict.Reason)") | Out-Null }
        }
        Write-Utf8BomCsv -InputObject $gateRows.ToArray() -Path $sizeGateReport
        if ($violations.Count -gt 0) {
            throw ("Mapping size gate rejected {0} row(s); fix the GoldSet draft and re-approve: {1}" -f $violations.Count, ($violations -join '; '))
        }
    }

    # --- step 6: apply to a new copy ---
    # The delivery artifact is named after the canonical deck stem (the
    # 2026-09-17 deliverable rule: no stage suffixes), not after the chain
    # head's .callout/.brand file name.
    $outputStem = Get-CanonicalDeckStem -FileName ([System.IO.Path]::GetFileName($inputFullPath))
    $outputName = "$outputStem$([System.IO.Path]::GetExtension($inputFullPath))"
    $outputPptx = Join-Path $deliveryDir $outputName
    $applyReport = Join-Path $reportDir 'formula-ole-apply-report.csv'
    Invoke-BatchStep -StepName 'apply' -Inputs @($inputFullPath, $mappingCsv, $fragmentsDir) -Outputs @($outputPptx, $applyReport) -Action {
        # Attempted-run marker, set when the action STARTS rather than after
        # Invoke-BatchStep returns: a mid-action failure (copy done, zip open
        # or mid-write failed) leaves a half-converted PPTX in the delivery
        # directory, and the failed-batch contract requires this run to own
        # and remove it — a post-return assignment cannot run on that path.
        $script:outputPptxCreatedByRun = $true
        & (Join-Path $PSScriptRoot 'Apply-FormulaOmmlForOle.ps1') -InputPath $inputFullPath -MappingCsv $mappingCsv -OmmlCandidateCsv $candidatesCsv -OutputPath $outputPptx -ReportPath $applyReport -MaxItems $MaxItems | Out-Null
    }

    # --- step 7: rendered size fit (PowerPoint-measured overflow guard) ---
    $sizeFitReport = Join-Path $reportDir 'formula-ole-size-fit-report.csv'
    $calibrationReport = Join-Path $reportDir 'formula-omml-inline-size-calibration.csv'
    Invoke-BatchStep -StepName 'size-fit' -Inputs @($outputPptx) -Outputs @($outputPptx, $sizeFitReport, $calibrationReport) -Action {
        # Same attempted-run ownership as apply: this step rewrites the
        # delivery PPTX in place, so once it starts, the (possibly mutated)
        # file belongs to this run and must not survive a later failure as a
        # stray deliverable.
        $script:outputPptxCreatedByRun = $true
        $fitRows = New-Object System.Collections.Generic.List[object]
        $sizeFitTolerancePt = 2.0
        # Two-pass display fit (2026-11-06/09 rework):
        # Pass A (grow): PowerPoint measures each FormulaOmml at its judge
        #   base size; the shape's own box grows to the natural unwrapped
        #   layout, centered on the original box and clamped to the slide.
        #   This pass is pure XML on the apply output — no COM save (a COM
        #   save re-writes a14:m OMML into native+fallback duplicates).
        # Two-pass display fit (2026-11-09 final form): the box-grow passes
        # were reverted — growing into a packed page only moved collisions
        # onto siblings (17.3 v16 s4/s17, 17.4 v21 s5). The proven font-shrink
        # fit is the single authority: shrink to the OLE box so the formula
        # keeps the author's footprint, with the 8pt floor and the loud
        # Unfittable failure preserved.
        # --- inline size calibration (before the overflow loop) ---
        # Fraction formulas lay out at ~2.24x the base size, but fraction-free
        # inline runs only reach ~0.66x cap glyphs: mapping sizes derived with
        # the fraction ratio halved inline formulas visually (18.2 v8 shipped
        # W=Pt/UI/P=UI at 18-19pt for ~36pt originals). Recalibrate every
        # inline row from its crop glyph height before the fit loop measures
        # anything; the existing overflow loop stays the box-bound authority.
        $calibrationReport = Join-Path $reportDir 'formula-omml-inline-size-calibration.csv'
        $mappingRowsForCalibration = @(Import-Csv -LiteralPath $mappingCsv -Encoding UTF8)
        $candidateRowsForCalibration = @(Import-Csv -LiteralPath $candidatesCsv -Encoding UTF8 | Where-Object { [string]$_.Status -eq 'Generated' })
        $candidateByNameForCalibration = @{}
        foreach ($c in $candidateRowsForCalibration) { if (-not $candidateByNameForCalibration.ContainsKey([string]$c.Name)) { $candidateByNameForCalibration[[string]$c.Name] = $c } }
        $cropByRecordIdForCalibration = @{}
        foreach ($c in @(Import-Csv -LiteralPath $cropsCsv -Encoding UTF8)) {
            if (-not $cropByRecordIdForCalibration.ContainsKey([string]$c.RecordId)) { $cropByRecordIdForCalibration[[string]$c.RecordId] = $c }
        }
        $calibrationPlan = New-Object System.Collections.Generic.List[object]
        $calibrationRows = New-Object System.Collections.Generic.List[object]
        $boxHeightByName = @{}
        if ($mappingRowsForCalibration.Count -gt 0) {
            $calibZip = [System.IO.Compression.ZipFile]::Open([System.IO.Path]::GetFullPath($outputPptx), [System.IO.Compression.ZipArchiveMode]::Read)
            try {
                $calibPartMap = Get-PresentationOrderSlidePartMap -Zip $calibZip
                foreach ($row in $mappingRowsForCalibration) {
                    $slideNo = [int]$row.Slide
                    if (-not $calibPartMap.ContainsKey($slideNo)) { continue }
                    $doc = New-Object System.Xml.XmlDocument
                    $doc.PreserveWhitespace = $false
                    $doc.LoadXml((Read-ZipEntryText -Zip $calibZip -EntryName ([string]$calibPartMap[$slideNo])))
                    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
                    $ns.AddNamespace('p', $script:NsPresentationMain)
                    $ns.AddNamespace('a', $script:NsDrawingMain)
                    $shapeName = 'FormulaOmml {0}' -f [string]$row.WhitelistName
                    $target = @(@($doc.SelectNodes('//p:sp', $ns)) | Where-Object {
                        $cNvPr = $_.SelectSingleNode('./p:nvSpPr/p:cNvPr', $ns)
                        $null -ne $cNvPr -and [string]$cNvPr.GetAttribute('name') -eq $shapeName
                    }) | Select-Object -First 1
                    if ($null -eq $target) { continue }
                    $ext = $target.SelectSingleNode('./p:spPr/a:xfrm/a:ext', $ns)
                    if ($null -eq $ext) { continue }
                    $boxHeightByName["$slideNo|$shapeName"] = [double]$ext.GetAttribute('cy') / 12700.0
                }
            } finally { $calibZip.Dispose() }
        }
        foreach ($row in $mappingRowsForCalibration) {
            $slideNo = [int]$row.Slide
            $name = [string]$row.WhitelistName
            $shapeName = 'FormulaOmml {0}' -f $name
            $sizePt = 0.0
            if (-not [double]::TryParse([string]$row.SizePt, [ref]$sizePt) -or $sizePt -le 0) { continue }
            $candidate = if ($candidateByNameForCalibration.ContainsKey($name)) { $candidateByNameForCalibration[$name] } else { $null }
            if ($null -eq $candidate) { continue }
            $hasFraction = Test-FormulaOmmlFragmentHasFraction -FragmentPath ([string]$candidate.OmmlFragment)
            if ($hasFraction) {
                $calibrationRows.Add([pscustomobject]@{ Slide = $slideNo; Shape = $shapeName; MappedSizePt = $sizePt; SuggestedSizePt = ''; BoxHeightPt = ''; CalibratedSizePt = ''; Status = 'SkippedFraction' }) | Out-Null
                continue
            }
            $recordId = ([string]$row.InventoryRecordIds -split ';')[0].Trim()
            $crop = if ($cropByRecordIdForCalibration.ContainsKey($recordId)) { $cropByRecordIdForCalibration[$recordId] } else { $null }
            $suggestedPt = 0.0
            if ($null -eq $crop -or -not [double]::TryParse([string]$crop.SuggestedSizePt, [ref]$suggestedPt) -or $suggestedPt -le 0) {
                throw ("Inline calibration needs a usable crop glyph height: slide {0} {1} (RecordId '{2}')" -f $slideNo, $name, $recordId)
            }
            $boxKey = "$slideNo|$shapeName"
            if (-not $boxHeightByName.ContainsKey($boxKey)) {
                throw ("Inline calibration could not read the applied box height: slide {0} {1}" -f $slideNo, $shapeName)
            }
            $calibratedPt = Get-FormulaOmmlInlineCalibrationSizePt -MappedSizePt $sizePt -SuggestedSizePt $suggestedPt -BoxHeightPt ([double]$boxHeightByName[$boxKey])
            $status = if ($null -ne $calibratedPt) { 'Applied' } else { 'Kept' }
            $calibrationRows.Add([pscustomobject]@{
                Slide = $slideNo
                Shape = $shapeName
                MappedSizePt = $sizePt
                SuggestedSizePt = $suggestedPt
                BoxHeightPt = [Math]::Round([double]$boxHeightByName[$boxKey], 2)
                CalibratedSizePt = if ($null -ne $calibratedPt) { $calibratedPt } else { $sizePt }
                Status = $status
            }) | Out-Null
            if ($null -ne $calibratedPt) {
                $calibrationPlan.Add([pscustomobject]@{ Slide = $slideNo; Shape = $shapeName; Action = 'SetSize'; ShiftXPt = 0.0; NewSizePt = $calibratedPt; Status = $status }) | Out-Null
            }
        }
        if ($calibrationPlan.Count -gt 0) {
            $null = Repair-FormulaOmmlShapeGeometry -PptxPath $outputPptx -Plans $calibrationPlan.ToArray()
        }
        Write-Utf8BomCsv -InputObject $calibrationRows.ToArray() -Path $calibrationReport

        $measurementsClean = $false
        foreach ($iteration in 1..2) {
            $measurements = Measure-FormulaOmmlRenderBounds -PptxPath $outputPptx
            if (@($measurements).Count -eq 0) { $measurementsClean = $true; break }
            $unmeasured = @($measurements | Where-Object { [double]$_.TextBoundHeightPt -lt 0 })
            if (@($unmeasured).Count -gt 0) {
                throw ("FormulaOmml shapes could not be measured in PowerPoint: {0}" -f (($unmeasured | ForEach-Object { 'slide={0} {1}' -f $_.Slide, $_.Name }) -join '; '))
            }
            $overflowNow = @($measurements | Where-Object { [double]$_.TextBoundHeightPt -gt ([double]$_.BoxHeightPt + $sizeFitTolerancePt) })
            if ($overflowNow.Count -eq 0) { $measurementsClean = $true; break }
            foreach ($m in @($measurements | Where-Object { [double]$_.TextBoundHeightPt -le ([double]$_.BoxHeightPt + $sizeFitTolerancePt) })) {
                $fitRows.Add([pscustomobject]@{
                    Slide = [int]$m.Slide
                    Shape = [string]$m.Name
                    Iteration = $iteration
                    BoxHeightPt = [Math]::Round([double]$m.BoxHeightPt, 2)
                    TextBoundHeightPt = [Math]::Round([double]$m.TextBoundHeightPt, 2)
                    SizePtBefore = ''
                    SizePtFitted = ''
                    Status = 'Ok'
                }) | Out-Null
            }
            $rewrote = Repair-FormulaOmmlOverflowSizes -Measurements $measurements -TolerancePt $sizeFitTolerancePt -PptxPath $outputPptx -ReportRows $fitRows -Iteration $iteration
            if (-not $rewrote) { break }
        }
        Write-Utf8BomCsv -InputObject $fitRows.ToArray() -Path $sizeFitReport
        if (-not $measurementsClean) {
            # The loop exited with a known-overflow state: the repair ran out
            # of moves (Unfittable rows) or iterations. Re-measure so the
            # failure names the shapes that would still render clipped.
            $finalMeasurements = Measure-FormulaOmmlRenderBounds -PptxPath $outputPptx
            $stillOverflow = @($finalMeasurements | Where-Object { [double]$_.TextBoundHeightPt -gt ([double]$_.BoxHeightPt + $sizeFitTolerancePt) })
            if (@($stillOverflow).Count -gt 0) {
                throw ("FormulaOmml shapes still overflow their box after size fit: {0}" -f (($stillOverflow | ForEach-Object { 'slide={0} {1} (bound {2:N1}pt > box {3:N1}pt)' -f $_.Slide, $_.Name, $_.TextBoundHeightPt, $_.BoxHeightPt }) -join '; '))
            }
        }
    }

    # --- step 7b: ink collision guard ---
    # The OLE applier reuses the original frame geometry, and native ink fills
    # that frame where the MathType bitmap carried white padding: authors
    # butted neighbour shapes against the bitmap's visible edge, so frames that
    # overlapped harmlessly before now visibly collide (18.2 v8: the s15 '='
    # struck through the next fraction, the s37 rated-current chain covered the
    # 解: label). Size-fit only guarantees own-box fit; this step measures the
    # rendered ink rect of every FormulaOmml shape against sibling rects from
    # the slide XML and resolves collisions (shift own shapes, else shrink,
    # else fail the batch loudly).
    $collisionReport = Join-Path $reportDir 'formula-omml-collision-report.csv'
    Invoke-BatchStep -StepName 'collision-guard' -Inputs @($outputPptx) -Outputs @($outputPptx, $collisionReport) -Action {
        $script:outputPptxCreatedByRun = $true

        # Composed-line placement pass. The author laid the OLE fragments as
        # one visual line whose native ink is wider than the OLE ink was; the
        # fragments must be re-spaced by their MEASURED native ink extents so
        # the line keeps clear 4pt gaps at full size (18.2 s15: a 9pt OLE gap
        # became a 28pt '='-through-the-fraction merge). Pairs qualify when
        # their PRIOR OLE inks kept a ≥3pt gap (a composed line, not stacked
        # rows — the s37 chains are y-disjoint or x-interleaved and stay at
        # the accepted footprint) and their measured inks y-overlap.
        $partMap = $null
        $partMapZip = [System.IO.Compression.ZipFile]::Open([System.IO.Path]::GetFullPath($outputPptx), [System.IO.Compression.ZipArchiveMode]::Read)
        try { $partMap = Get-PresentationOrderSlidePartMap -Zip $partMapZip } finally { $partMapZip.Dispose() }
        $allSlideNumbers = @($partMap.Keys | Sort-Object)
        $priorInkRects = Get-OleFallbackInkRects -PptxPath $outputPptx -PartByPresentationOrder $partMap -SlideNumbers $allSlideNumbers
        $priorRectByName = @{}
        foreach ($prior in @($priorInkRects)) { $priorRectByName[('{0}|{1}' -f [int]$prior.Slide, [string]$prior.Name)] = $prior.Rect }

        # Measurement session 1: true native ink extents drive the placement.
        $measurements = Measure-FormulaOmmlRenderBounds -PptxPath $outputPptx
        $reportRows = New-Object System.Collections.Generic.List[object]
        $maxRounds = 3
        $shiftedKeys = @{}
        if (@($measurements).Count -eq 0) {
            Write-Utf8BomCsv -InputObject $reportRows.ToArray() -Path $collisionReport
            return
        }
        $slideNumbers = @(@($measurements) | ForEach-Object { [int]$_.Slide } | Sort-Object -Unique)
        $slideWidthPt = [double]$measurements[0].SlideWidthPt
        $slideHeightPt = [double]$measurements[0].SlideHeightPt
        $placementClearancePt = 4.0
        $nativeWidthFactor = 1.4

        $measuredBySlide = @{}
        foreach ($m in @($measurements)) {
            if ([double]$m.TextBoundHeightPt -lt 0) { continue }
            $key = [int]$m.Slide
            if (-not $measuredBySlide.ContainsKey($key)) { $measuredBySlide[$key] = New-Object System.Collections.Generic.List[object] }
            $ink = Get-FormulaOmmlInkRect -LeftPt ([double]$m.LeftPt) -TopPt ([double]$m.TopPt) `
                -BoxWidthPt ([double]$m.BoxWidthPt) -BoxHeightPt ([double]$m.BoxHeightPt) `
                -BoundWidthPt ([double]$m.TextBoundWidthPt) -BoundHeightPt ([double]$m.TextBoundHeightPt)
            $priorRect = $priorRectByName[('{0}|{1}' -f $key, [string]$m.Name)]
            $null = $measuredBySlide[$key].Add([pscustomobject]@{ Name = [string]$m.Name; Ink = $ink; Prior = $priorRect }) | Out-Null
        }
        $placementRows = New-Object System.Collections.Generic.List[object]
        foreach ($slideNo in @($measuredBySlide.Keys | Sort-Object)) {
            $shapeList = @($measuredBySlide[[int]$slideNo] | Sort-Object { [double]$_.Ink.Left })
            if ($shapeList.Count -lt 2) { continue }
            $accumulated = @{}
            for ($i = 1; $i -lt $shapeList.Count; $i++) {
                $prev = $shapeList[$i - 1]
                $own = $shapeList[$i]
                if ($null -eq $own.Prior -or $null -eq $prev.Prior) { continue }
                $prevAccum = if ($accumulated.ContainsKey([string]$prev.Name)) { [double]$accumulated[[string]$prev.Name] } else { 0.0 }
                $ownAccum = if ($accumulated.ContainsKey([string]$own.Name)) { [double]$accumulated[[string]$own.Name] } else { 0.0 }
                # Composed-line test from the PRIOR geometry: the OLE inks kept
                # a ≥3pt gap and the rows y-overlap (a line, not a stack) — OR
                # the frames themselves overlap (centered native ink spills
                # past a frame narrower than the math zone), which for this
                # pair means one visual line that must be re-spaced.
                $priorGap = [double]$own.Prior.Left - ([double]$prev.Prior.Left + [double]$prev.Prior.Width)
                $prevBoxRight = [double]$prev.Prior.Left + [double]$prev.Prior.Width
                $boxOverlap = [Math]::Min($prevBoxRight, ([double]$own.Prior.Left + [double]$own.Prior.Width)) - [Math]::Max([double]$prev.Prior.Left, [double]$own.Prior.Left)
                if ($priorGap -lt 3 -and $boxOverlap -le 2) { continue }
                $prevBottom = [double]$prev.Prior.Top + [double]$prev.Prior.Height
                $ownBottom = [double]$own.Prior.Top + [double]$own.Prior.Height
                if ((($prevBottom - [double]$own.Prior.Top) -le 2) -or (($ownBottom - [double]$prev.Prior.Top) -le 2)) { continue }
                # Deterministic native-ink estimate (COM BoundWidth varies up
                # to ~30% between sessions on math zones — the same s15 shape
                # measured 131pt then 175.5pt — so the cascade uses the
                # prior-ink width scaled by a conservative 1.4 factor instead
                # of live bounds): close the estimated overlap plus 4pt
                # clearance by shifting the whole fragment. Native ink is
                # centered on the frame, so each edge = frame center ± estW/2.
                $prevNativeRightPost = ([double]$prev.Prior.Left + $prevAccum + ([double]$prev.Prior.Width / 2)) + (($nativeWidthFactor * [double]$prev.Prior.Width) / 2)
                $ownNativeLeft = ([double]$own.Prior.Left + $ownAccum + ([double]$own.Prior.Width / 2)) - (($nativeWidthFactor * [double]$own.Prior.Width) / 2)
                $delta = ($prevNativeRightPost + $placementClearancePt) - $ownNativeLeft
                if ($delta -le 0) { continue }
                $accumulated[[string]$own.Name] = $ownAccum + $delta
                $placementRows.Add([pscustomobject]@{ Slide = [int]$slideNo; Shape = [string]$own.Name; Action = 'ShiftX'; ShiftXPt = [Math]::Round($delta, 2); NewSizePt = ''; Status = 'Placement' }) | Out-Null
            }
        }
        if ($placementRows.Count -gt 0) {
            $null = Repair-FormulaOmmlShapeGeometry -PptxPath $outputPptx -Plans $placementRows.ToArray()
            # Re-measure so the guard rounds see the placed geometry.
            $measurements = Measure-FormulaOmmlRenderBounds -PptxPath $outputPptx
            if (@($measurements).Count -eq 0) {
                Write-Utf8BomCsv -InputObject $reportRows.ToArray() -Path $collisionReport
                return
            }
        }

        $resolved = $false
        foreach ($round in 1..$maxRounds) {
            $siblings = Get-FormulaSlideSiblingRects -PptxPath $outputPptx -PartByPresentationOrder $partMap -SlideNumbers $slideNumbers
            $plan = Get-FormulaOmmlCollisionPlan -Measurements $measurements -SiblingRects $siblings `
                -SlideWidthPt $slideWidthPt -SlideHeightPt $slideHeightPt -PriorInkRects $priorInkRects `
                -ForceShrinkKeys $shiftedKeys
            foreach ($row in @($plan)) {
                $reportRows.Add([pscustomobject]@{
                    Round = $round
                    Slide = $row.Slide
                    Shape = $row.Shape
                    Neighbor = $row.Neighbor
                    NeighborKind = $row.NeighborKind
                    OverlapPt = $row.OverlapPt
                    Action = $row.Action
                    ShiftXPt = $row.ShiftXPt
                    NewSizePt = $row.NewSizePt
                    Status = if ([string]$row.Action -eq 'Unresolvable') { 'Unresolved' } else { 'Planned' }
                    Reason = $row.Reason
                }) | Out-Null
            }
            if (@($plan).Count -eq 0) { $resolved = $true; break }
            $unresolvable = @(@($plan) | Where-Object { [string]$_.Action -eq 'Unresolvable' })
            if ($unresolvable.Count -gt 0) { break }
            $actionable = @(@($plan) | Where-Object { [string]$_.Action -ne 'Unresolvable' })
            $null = Repair-FormulaOmmlShapeGeometry -PptxPath $outputPptx -Plans $actionable
            foreach ($done in @($actionable)) {
                if ([string]$done.Action -eq 'ShiftX') { $shiftedKeys[('{0}|{1}' -f [int]$done.Slide, [string]$done.Shape)] = $true }
            }
            $measurements = Measure-FormulaOmmlRenderBounds -PptxPath $outputPptx
        }
        if (-not $resolved) {
            # Loud failure naming the shapes that would still collide; the
            # failed-batch contract removes the outputs downstream.
            $final = Measure-FormulaOmmlRenderBounds -PptxPath $outputPptx
            $siblings = Get-FormulaSlideSiblingRects -PptxPath $outputPptx -PartByPresentationOrder $partMap -SlideNumbers $slideNumbers
            $plan = Get-FormulaOmmlCollisionPlan -Measurements $final -SiblingRects $siblings `
                -SlideWidthPt $slideWidthPt -SlideHeightPt $slideHeightPt -PriorInkRects $priorInkRects
            foreach ($row in @($plan)) {
                $reportRows.Add([pscustomobject]@{
                    Round = 'final'
                    Slide = $row.Slide
                    Shape = $row.Shape
                    Neighbor = $row.Neighbor
                    NeighborKind = $row.NeighborKind
                    OverlapPt = $row.OverlapPt
                    Action = $row.Action
                    ShiftXPt = $row.ShiftXPt
                    NewSizePt = $row.NewSizePt
                    Status = 'Unresolved'
                    Reason = $row.Reason
                }) | Out-Null
            }
            if (@($plan).Count -gt 0) {
                # Persist the evidence BEFORE failing: a lost plan (the first
                # v10 run threw before the CSV write) is not diagnosable after
                # the failed-batch cleanup.
                try { Write-Utf8BomCsv -InputObject $reportRows.ToArray() -Path $collisionReport } catch { }
                throw ("FormulaOmml ink still collides with siblings after {0} resolution rounds: {1}" -f $maxRounds, (($plan | ForEach-Object { 'slide={0} {1} vs {2} ({3:N1}pt)' -f $_.Slide, $_.Shape, $_.Neighbor, $_.OverlapPt }) -join '; '))
            }
        }
        $evidenceRows = New-Object System.Collections.Generic.List[object]
        foreach ($p in $placementRows.ToArray()) {
            $evidenceRows.Add([pscustomobject]@{
                Round = 'placement'
                Slide = $p.Slide
                Shape = $p.Shape
                Neighbor = ''
                NeighborKind = ''
                OverlapPt = ''
                Action = $p.Action
                ShiftXPt = $p.ShiftXPt
                NewSizePt = ''
                Status = 'Placed'
                Reason = 'deterministic OLE-spacing pre-pass (prior-ink gap restored)'
            }) | Out-Null
        }
        foreach ($r in $reportRows.ToArray()) { $evidenceRows.Add($r) | Out-Null }
        Write-Utf8BomCsv -InputObject $evidenceRows.ToArray() -Path $collisionReport
    }
    $validatorJson = Join-Path $reportDir 'validator.json'
    $dotnetPath = $null
    foreach ($candidatePath in @(Get-DotNetCommandCandidates)) {
        $sdkOutput = Invoke-NativeCommandWithEapGuard -FilePath $candidatePath -Arguments @('--list-sdks')
        if ($LASTEXITCODE -eq 0 -and @($sdkOutput | Where-Object { [string]$_ -match '^10\.' }).Count -gt 0) {
            $dotnetPath = $candidatePath
            break
        }
    }
    Invoke-BatchStep -StepName 'validator' -Inputs @($outputPptx) -Outputs @($validatorJson) -Action {
        if ([string]::IsNullOrWhiteSpace($dotnetPath)) { throw 'No .NET 10 SDK found for the Open XML validator.' }
        $validatorOutput = & $dotnetPath run --project (Join-Path $PSScriptRoot 'FormulaOfficeMathValidator\FormulaOfficeMathValidator.csproj') -c Release -- $outputPptx --max-errors 10 --json $validatorJson
        $validatorOutput | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "FormulaOfficeMathValidator failed with exit code $LASTEXITCODE." }
    }

    # --- step 9: same-name final PDF (delivery completeness) ---
    # The converted PPTX is the new final deliverable; its PDF must match it,
    # not the pre-conversion copy the upstream full chain exported.
    $finalPdfPath = Join-Path $deliveryDir "$outputStem.pdf"
    Invoke-BatchStep -StepName 'final-pdf' -Inputs @($outputPptx) -Outputs @($finalPdfPath) -Action {
        # Activation races with the size-fit session that just released
        # PowerPoint (0x800706B5 family), so each attempt activates, opens,
        # and saves as one unit: a failure tears the attempt's objects down
        # before the next retry, and the finally block only handles the last
        # attempt's state.
        $attempts = 0
        # $true until an attempt proves the target was absent before it ran;
        # early COM failures must never delete a pre-existing file.
        $pdfExistedBeforeAttempt = $true
        while ($true) {
            $attempts++
            $powerPoint = $null
            $presentation = $null
            try {
                $powerPoint = New-PowerPointApplication
                # No GetNewClosure(): it snapshots variables AT CAPTURE TIME, and
                # $outputPptx is assigned in the enclosing Invoke-BatchStep action
                # scope that this literal only reaches at invocation — the probe
                # showed the snapshot is stale/null while a plain scriptblock's
                # dynamic-scope lookup resolves the live value (:657 empty-path
                # GetFullPath throw, v8 resume run).
                $presentation = Invoke-WithComRetry -MaxRetries 3 -DelayMs 1200 -Action {
                    $powerPoint.Presentations.Open([System.IO.Path]::GetFullPath($outputPptx), $true, $false, $false)
                }
                $pdfFullPath = [System.IO.Path]::GetFullPath($finalPdfPath)
                $pdfExistedBeforeAttempt = Test-Path -LiteralPath $pdfFullPath -PathType Leaf
                if ($pdfExistedBeforeAttempt) { throw "Final PDF target already exists; refusing to overwrite stale evidence: $pdfFullPath" }
                $sameNamePptx = [System.IO.Path]::ChangeExtension($pdfFullPath, [System.IO.Path]::GetExtension($outputPptx))
                $sameNameExisted = Test-Path -LiteralPath $sameNamePptx
                $sameNameHash = if ($sameNameExisted) { Get-FileSha256 -Path $sameNamePptx } else { '' }
                $directExportOk = $false
                try {
                    Invoke-WithComRetry -MaxRetries 3 -DelayMs 1200 -Action {
                        $presentation.ExportAsFixedFormat($pdfFullPath, 2, 0, 0, 0, 0, 0, 0) | Out-Null
                    }
                    $directExportOk = $true
                } catch {
                    # 2026-11-04: the host's ExportAsFixedFormat COM binding
                    # broke (even the 2-arg form fails with an int→Object
                    # binder error) right after an Office automation update;
                    # the visual audit tool survives via its SaveAs fallback.
                    # Mirror that proven fallback instead of hard-failing.
                    Write-Host "[final-pdf] ExportAsFixedFormat rejected, falling back to SaveAs PDF: $($_.Exception.Message)"
                }
                if (-not $directExportOk) {
                    Invoke-WithComRetry -MaxRetries 3 -DelayMs 1200 -Action {
                        $presentation.SaveAs($pdfFullPath, 32) | Out-Null
                    }
                }
                $pdfHeader = if (Test-Path -LiteralPath $pdfFullPath -PathType Leaf) { $bytes = [IO.File]::ReadAllBytes($pdfFullPath); if ($bytes.Length -ge 5) { [Text.Encoding]::ASCII.GetString($bytes, 0, 5) } else { '' } } else { '' }
                if ($pdfHeader -cne '%PDF-') { throw "PowerPoint did not create a valid final PDF: $finalPdfPath" }
                if ((Test-Path -LiteralPath $sameNamePptx) -and ((-not $sameNameExisted) -or (Get-FileSha256 -Path $sameNamePptx) -cne $sameNameHash)) {
                    throw "Unexpected same-name presentation was created during PDF export: $sameNamePptx"
                }
                break
            } catch {
                if ($null -ne $presentation) {
                    try { $presentation.Close() | Out-Null } catch { }
                    Release-ComObjectSafe $presentation
                    $presentation = $null
                }
                if ($null -ne $powerPoint) {
                    try { Stop-PowerPointApplicationIfIdle -Application $powerPoint | Out-Null } catch { }
                    Release-ComObjectSafe $powerPoint
                    $powerPoint = $null
                }
                # A failed attempt can leave a half-written (or header-invalid)
                # PDF behind; the next attempt would refuse its own stale
                # artifact ("already exists"), so remove only what this
                # attempt created. Pre-existing targets are never touched.
                if (-not $pdfExistedBeforeAttempt) {
                    try { Remove-Item -LiteralPath $pdfFullPath -Force -ErrorAction Stop } catch {
                        Write-Warning ("Failed to remove the partial final PDF; the next attempt will refuse it: {0}" -f $_.Exception.Message)
                    }
                }
                if ($attempts -ge 4 -or -not (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message)) { throw }
                Write-Host "[final-pdf] COM attempt $attempts failed transiently, retrying: $(Format-ComFailureDetails -ErrorRecord $_)"
                Start-Sleep -Seconds (3 * $attempts)
            } finally {
                if ($null -ne $presentation) {
                    try { $presentation.Close() | Out-Null } catch { }
                    Release-ComObjectSafe $presentation
                }
                if ($null -ne $powerPoint) {
                    try { Stop-PowerPointApplicationIfIdle -Application $powerPoint | Out-Null } catch { }
                    Release-ComObjectSafe $powerPoint
                }
            }
        }
    }
    # Only a run that actually executed the final-pdf action owns the PDF. A
    # -Resume receipt reuse must leave the carryover PDF untouched so a later
    # failure keeps its evidence and reusable step receipts; the action itself
    # refuses pre-existing targets and self-cleans only attempt-created
    # partials (pdfExistedBeforeAttempt).
    if ($script:LastBatchStepExecutedByRun) { $finalPdfCreatedByRun = $true }

    # --- step 10: after visual audit (PowerPoint open proof + pages) ---
    if (-not $SkipVisualAudit) {
        $afterAuditDir = Join-Path $reportDir 'after-audit'
        Invoke-BatchStep -StepName 'after-audit' -Inputs @($outputPptx) -Outputs @((Join-Path $afterAuditDir 'pptx-visual-audit.csv'), $afterAuditDir) -Action {
            & (Join-Path $PSScriptRoot 'Export-PptxVisualAudit.ps1') -InputPath $outputPptx -OutputDir $afterAuditDir | Out-Null
        }
    }

    # --- step 11: unified PptKit terminal audit (shared with main workflow) ---
    # Contract: PACKAGE.OPENXML.VALID & FORMULA.CARRIER.NO_ACTIVE_OLE are Error-level
    # delivery blockers; FORMULA.OMML.STYLE is Warning-level (routed to reviewRuleIds).
    $formulaTerminalRuleIds = @('PACKAGE.OPENXML.VALID', 'FORMULA.CARRIER.NO_ACTIVE_OLE', 'FORMULA.OMML.STYLE')
    $pptkitLintJson = Join-Path $reportDir 'pptkit-terminal-lint.json'
    $repoRootForLint = Split-Path -Parent $PSScriptRoot
    $pptkitTerminalAudit = Invoke-PptKitTerminalAudit -PptxPath $outputPptx -RepoRoot $repoRootForLint -ReportJsonPath $pptkitLintJson -AllowOleFormulaCarriers:$false -RuleIds $formulaTerminalRuleIds

    # --- batch manifest ---
    $applyRows = @()
    if (Test-Path -LiteralPath $applyReport) {
        $applyRows = @(Import-Csv -LiteralPath $applyReport -Encoding UTF8)
    }
    $replacedCount = @($applyRows | Where-Object { $_.Issue -eq 'OleFormulaReplaced' }).Count
    $refusedCount = @($applyRows | Where-Object { $_.Issue -notin @('OleFormulaReplaced', 'SavedAs') }).Count
    $sizeFitRowsForManifest = @()
    if (Test-Path -LiteralPath $sizeFitReport) {
        $sizeFitRowsForManifest = @(Import-Csv -LiteralPath $sizeFitReport -Encoding UTF8)
    }
    $sizeFitAppliedCount = @($sizeFitRowsForManifest | Where-Object { [string]$_.Status -eq 'Fitted' }).Count
    $calibrationRowsForManifest = @()
    if (Test-Path -LiteralPath $calibrationReport) {
        $calibrationRowsForManifest = @(Import-Csv -LiteralPath $calibrationReport -Encoding UTF8)
    }
    $calibrationAppliedCount = @($calibrationRowsForManifest | Where-Object { [string]$_.Status -eq 'Applied' }).Count
    $sizeGateRowsForManifest = @()
    $sizeGateReport = Join-Path $reportDir 'formula-ole-size-gate-report.csv'
    if (Test-Path -LiteralPath $sizeGateReport) {
        $sizeGateRowsForManifest = @(Import-Csv -LiteralPath $sizeGateReport -Encoding UTF8)
    }
    $collisionRowsForManifest = @()
    if (Test-Path -LiteralPath $collisionReport) {
        $collisionRowsForManifest = @(Import-Csv -LiteralPath $collisionReport -Encoding UTF8)
    }
    $collisionAdjustedCount = @($collisionRowsForManifest | Where-Object { [string]$_.Action -in @('ShiftX', 'Shrink', 'SetSize') }).Count
    # A batch whose mapping promised rows but replaced nothing is a failure,
    # not a quiet pass: the whole point of the run was the conversion.
    $batchStatus = 'Passed'
    $writeBackAllowed = $true
    $batchNote = 'Explicit migration batch on a new copy. Source PPTX untouched; mc:Fallback keeps original OLE objects.'
    if ($replacedCount -eq 0) {
        $batchStatus = 'Failed'
        $writeBackAllowed = $false
        $batchNote = 'Nothing was replaced; the batch outputs were removed per the failed-batch contract. Investigate the mapping/apply reports before rerunning.'
    } elseif (-not $pptkitTerminalAudit.passed) {
        $batchStatus = 'Failed'
        $writeBackAllowed = $false
        $blockerText = if ($pptkitTerminalAudit.blockingRuleIds.Count -gt 0) { $pptkitTerminalAudit.blockingRuleIds -join ', ' } else { $pptkitTerminalAudit.error }
        $batchNote = "PptKit terminal audit blocked delivery ($blockerText); see 00_检查报告/pptkit-terminal-lint.json."
    } elseif ($refusedCount -gt 0) {
        $batchStatus = 'Degraded'
        $batchNote = 'Some mapping rows were refused; see formula-ole-apply-report.csv for the per-row reasons before accepting this delivery.'
    } elseif ($pptkitTerminalAudit.reviewRuleIds.Count -gt 0) {
        $batchNote = "Passed Error gates; Warning-level review items require manual check ($($pptkitTerminalAudit.reviewRuleIds -join ', '))."
    }
    $manifest = [ordered]@{
        schemaVersion = 1
        generatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        status = $batchStatus
        input = [ordered]@{ path = $inputFullPath; sha256 = $inputSha256 }
        goldSet = [ordered]@{ path = $goldSetPath; sha256 = $goldSetSha256 }
        deliveryRoot = $deliveryFullPath
        outputPptx = $outputPptx
        outputSha256 = Get-FileSha256 -Path $outputPptx
        finalPdf = $finalPdfPath
        finalPdfSha256 = Get-FileSha256 -Path $finalPdfPath
        applySummary = [ordered]@{
            replaced = $replacedCount
            refused = $refusedCount
        }
        sizeFit = [ordered]@{
            report = $sizeFitReport
            appliedCount = $sizeFitAppliedCount
        }
        inlineSizeCalibration = [ordered]@{
            report = $calibrationReport
            appliedCount = $calibrationAppliedCount
        }
        sizeGate = [ordered]@{
            report = $sizeGateReport
            rowCount = $sizeGateRowsForManifest.Count
            fractionRows = @($sizeGateRowsForManifest | Where-Object { [string]$_.HasFraction -eq 'True' }).Count
            inlineRows = @($sizeGateRowsForManifest | Where-Object { [string]$_.HasFraction -eq 'False' }).Count
        }
        collisionGuard = [ordered]@{
            report = $collisionReport
            adjustedCount = $collisionAdjustedCount
        }
        pptkitTerminalAudit = $pptkitTerminalAudit
        steps = $batchSteps.ToArray()
        writeBackAllowed = $writeBackAllowed
        note = $batchNote
    }
    Write-Utf8BomText -Text ($manifest | ConvertTo-Json -Depth 10) -Path $manifestPath
    $completedManifestWritten = $true

    # Root summary.md: the same top-level overview the full-chain deliveries
    # carry, so every versioned delivery answers "which file is the final
    # deliverable" the same way regardless of which producer built it.
    $summaryLines = New-Object System.Collections.Generic.List[string]
    $summaryLines.Add('# 公式迁移批次交付总览') | Out-Null
    $summaryLines.Add('') | Out-Null
    $summaryLines.Add("- 生成时间：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')") | Out-Null
    $summaryLines.Add("- 批次状态：$batchStatus") | Out-Null
    $summaryLines.Add("- 输入（链头）：$inputFullPath") | Out-Null
    $summaryLines.Add("- 输出：$outputPptx") | Out-Null
    $summaryLines.Add("- 同名 PDF：$finalPdfPath") | Out-Null
    $summaryLines.Add("- 公式写回：replaced=$($manifest.applySummary.replaced)；refused=$($manifest.applySummary.refused)") | Out-Null
    $summaryLines.Add("- 字号门禁：mapping-size-gate 通过（$($manifest.sizeGate.rowCount) 行 = 分式 $($manifest.sizeGate.fractionRows) + 行内 $($manifest.sizeGate.inlineRows)，明细见 00_检查报告/formula-ole-size-gate-report.csv）") | Out-Null
    $summaryLines.Add("- 行内字号校准：$($manifest.inlineSizeCalibration.appliedCount) 处（明细见 00_检查报告/formula-omml-inline-size-calibration.csv）") | Out-Null
    $summaryLines.Add("- 尺寸守卫：size-fit 收缩 $($manifest.sizeFit.appliedCount) 处（明细见 00_检查报告/formula-ole-size-fit-report.csv）") | Out-Null
    $summaryLines.Add("- 碰撞守卫：调整 $($manifest.collisionGuard.adjustedCount) 处（明细见 00_检查报告/formula-omml-collision-report.csv）") | Out-Null
    $pptkitRuleSummary = (@($pptkitTerminalAudit.scopedOutcomes | ForEach-Object { "$($_.ruleId)=$($_.status)($($_.findingsCount))" }) -join '; ')
    $summaryLines.Add("- PptKit 终态审计（统一口径：Error 阻断 / Warning 复核）：status=$($pptkitTerminalAudit.status)，passed=$($pptkitTerminalAudit.passed)；$pptkitRuleSummary（明细见 00_检查报告/pptkit-terminal-lint.json）") | Out-Null
    $summaryLines.Add("- GoldSet：$goldSetPath") | Out-Null
    $summaryLines.Add('- 交付物说明：`01_交付物/` 内与源件同名的 PPTX/PDF 为唯一正式交付物；检查报告与逐页审查在 `00_检查报告/`。') | Out-Null
    $summaryLines.Add('- 结构化清单：`00_检查报告/formula-ole-batch-manifest.json`（步骤收据与哈希绑定）。') | Out-Null
    Write-Utf8BomText -Text ($summaryLines -join "`r`n") -Path (Join-Path $deliveryFullPath 'summary.md')

    if ($batchStatus -eq 'Passed') {
        Write-Output ("Batch passed: {0}" -f $deliveryFullPath)
    } else {
        Write-Output ("Batch {0}: {1}" -f $batchStatus, $deliveryFullPath)
    }
    Write-Output ("Output: {0} (replaced={1}; refused={2})" -f $outputPptx, $manifest.applySummary.replaced, $manifest.applySummary.refused)
    if ($batchStatus -eq 'Failed') {
        # Failed-batch contract (AGENTS.md D): no deliverable survives a
        # failed batch. Reports/manifest keep the evidence; outputs are
        # removed so a rerun or -Resume (whose step receipts now miss their
        # outputs) starts from the source PPTX again.
        foreach ($staleOutput in @($outputPptx, $finalPdfPath)) {
            if (Test-Path -LiteralPath $staleOutput) {
                try { Remove-Item -LiteralPath $staleOutput -Force -ErrorAction Stop } catch {
                    Write-Warning ("Failed to remove the failed-batch output: {0}" -f $_.Exception.Message)
                }
            }
        }
        throw "Formula migration batch failed: $batchNote"
    }
} catch {
    # A failure after the Passed manifest was written (e.g. a reporting crash)
    # must not clobber the completed batch record with a Failed status.
    if (-not $completedManifestWritten) {
        # An incomplete batch must not leave half-built deliverables behind
        # either; the apply step's output is removed with the same contract.
        # Only outputs this run created are removed. A refused-overwrite
        # pre-existing final PDF (the final-pdf step refuses stale evidence
        # loudly) or a -Resume carryover from a crashed earlier run must
        # survive this failure with its evidence and reusable receipts
        # intact; deleting it here contradicted the step-level guard.
        $runCreatedOutputs = @()
        if ($outputPptxCreatedByRun) { $runCreatedOutputs += $outputPptx }
        if ($finalPdfCreatedByRun) { $runCreatedOutputs += $finalPdfPath }
        foreach ($partialOutput in $runCreatedOutputs) {
            if (-not [string]::IsNullOrWhiteSpace([string]$partialOutput) -and (Test-Path -LiteralPath $partialOutput)) {
                try { Remove-Item -LiteralPath $partialOutput -Force -ErrorAction Stop } catch {
                    Write-Warning ("Failed to remove the partial batch output: {0}" -f $_.Exception.Message)
                }
            }
        }
        $manifest = [ordered]@{
            schemaVersion = 1
            generatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            status = 'Failed'
            error = $_.Exception.Message
            input = [ordered]@{ path = $inputFullPath; sha256 = $inputSha256 }
            goldSet = [ordered]@{ path = $goldSetPath; sha256 = $goldSetSha256 }
            deliveryRoot = $deliveryFullPath
            steps = $batchSteps.ToArray()
            writeBackAllowed = $false
            note = 'Batch failed; completed prefix recorded. Delete the delivery dir to rerun from scratch or use -Resume.'
        }
        Write-Utf8BomText -Text ($manifest | ConvertTo-Json -Depth 10) -Path $manifestPath
    }
    Write-Output ("Batch FAILED at: {0}" -f $_.Exception.Message)
    throw
}
