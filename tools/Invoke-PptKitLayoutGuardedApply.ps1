#Requires -Version 5.1
<#
.SYNOPSIS
Closed-loop Tier 1/2 OpenXML apply guarded by read-only PowerPoint layout measurement:
Apply -> ReadOnly Host LayoutMeasure -> Bounded Shrink (<= 2 rounds, floor >= 24 pt) ->
Exact Single-Shape Rollback for persistent overflows -> Final ReadOnly Host Verification.
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [string]$Rules = 'SLIDE.TRANSITION.ADVANCE_ON_CLICK,TEXT.FONT.FAMILY,TEXT.FONT.SIZE_CAP,TEXT.BOLD.VISIBILITY,SLIDE.VIDEO.TEXT_STYLE,FORMULA.OMML.STYLE,STYLE.DECORATIVE.EFFECTS,BOX.HIGHLIGHT.UNIFIED,SYMBOL.GB3102.CELSIUS_SPACE,SYMBOL.GB3102.UPRIGHT_UNITS',

    [string]$RolesJson = '',

    [double]$MinFontSizeFloorPt = 24.0,

    [string]$ReceiptJson = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$fullInput = (Resolve-Path -LiteralPath $InputPath).Path
$fullOutput = [System.IO.Path]::GetFullPath($OutputPath)
if ($fullInput -ieq $fullOutput) {
    throw 'OutputPath must differ from InputPath; source PPTX is never modified in place.'
}

$outDir = Split-Path -Parent $fullOutput
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$cliProj = Join-Path $repoRoot 'src\PptKit.Cli\PptKit.Cli.csproj'
$cliDll = Join-Path $repoRoot 'src\PptKit.Cli\bin\Release\net10.0\pptkit.dll'
if (-not (Test-Path -LiteralPath $cliDll)) {
    & dotnet build $cliProj -c Release --nologo | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Failed to build PptKit.Cli (exit $LASTEXITCODE)." }
}

$measureScript = Join-Path $PSScriptRoot 'Measure-PptxHostLayout.ps1'
$workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("pptkit-layout-guard-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workDir -Force | Out-Null

$rounds = New-Object System.Collections.Generic.List[object]

try {
    # Step 1: Initial deterministic OpenXML apply + Default-Deny PackageWriteGuard
    $cand0 = Join-Path $workDir 'cand_0.pptx'
    $applyJson = Join-Path $workDir 'apply_0.json'
    $applyArgs = @($cliDll, 'apply', '--input', $fullInput, '--output', $cand0, '--rules', $Rules, '--repo', $repoRoot, '--json', $applyJson)
    if (-not [string]::IsNullOrWhiteSpace($RolesJson)) { $applyArgs += @('--roles', $RolesJson) }
    & dotnet @applyArgs | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Initial pptkit apply failed (exit $LASTEXITCODE)." }

    $current = $cand0

    # Step 2: Baseline read-only PowerPoint host layout measurement
    $measure0 = Join-Path $workDir 'measure_0.json'
    & $measureScript -Mode LayoutMeasure -SourcePptx $fullInput -TargetPptx $current -OutputJson $measure0 -MinFontSizePt $MinFontSizeFloorPt
    if ($LASTEXITCODE -ne 0) { throw "Initial Measure-PptxHostLayout failed (exit $LASTEXITCODE)." }
    $mData = Get-Content -LiteralPath $measure0 -Raw -Encoding UTF8 | ConvertFrom-Json
    $initialRegressions = [int]$mData.regressionCount
    Write-Host ("  [LayoutGuard] Initial host layout check: regressions={0}" -f $initialRegressions)
    $rounds.Add([ordered]@{ round = 0; action = 'InitialApply'; regressions = $initialRegressions }) | Out-Null

    # Step 3: Up to 2 bounded proportional shrink rounds (hard floor >= MinFontSizeFloorPt)
    $shrinkScales = @(0.92, 0.86)
    $lastMeasurePath = $measure0
    for ($r = 0; $r -lt $shrinkScales.Count -and [int]$mData.regressionCount -gt 0; $r++) {
        $roundNo = $r + 1
        $scale = $shrinkScales[$r]
        $nextCand = Join-Path $workDir ("cand_shrink_{0}.pptx" -f $roundNo)
        $remJson = Join-Path $workDir ("remediate_shrink_{0}.json" -f $roundNo)

        & dotnet $cliDll remediate-overflow --source $fullInput --target $current --output $nextCand --regressions $lastMeasurePath --action shrink --scale $scale --min-pt $MinFontSizeFloorPt --repo $repoRoot --json $remJson | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "remediate-overflow shrink round $roundNo failed (exit $LASTEXITCODE)." }

        $current = $nextCand
        $nextMeasure = Join-Path $workDir ("measure_shrink_{0}.json" -f $roundNo)
        & $measureScript -Mode LayoutMeasure -SourcePptx $fullInput -TargetPptx $current -OutputJson $nextMeasure -MinFontSizePt $MinFontSizeFloorPt
        if ($LASTEXITCODE -ne 0) { throw "Measure-PptxHostLayout failed after shrink round $roundNo." }

        $mData = Get-Content -LiteralPath $nextMeasure -Raw -Encoding UTF8 | ConvertFrom-Json
        $remData = Get-Content -LiteralPath $remJson -Raw -Encoding UTF8 | ConvertFrom-Json
        $lastMeasurePath = $nextMeasure
        Write-Host ("  [LayoutGuard] Shrink round {0} (scale={1}): shrunk={2}, rolledBackAtFloor={3}, remainingRegressions={4}" -f $roundNo, $scale, $remData.ShrunkCount, $remData.RolledBackCount, $mData.regressionCount)
        $rounds.Add([ordered]@{
            round = $roundNo
            action = 'Shrink'
            scale = $scale
            shrunk = [int]$remData.ShrunkCount
            rolledBackAtFloor = [int]$remData.RolledBackCount
            remainingRegressions = [int]$mData.regressionCount
            decisions = @($remData.Decisions)
        }) | Out-Null
    }

    # Step 4: Exact single-shape rollback for any persistent overflow shapes
    if ([int]$mData.regressionCount -gt 0) {
        $rbCand = Join-Path $workDir 'cand_rollback.pptx'
        $rbJson = Join-Path $workDir 'remediate_rollback.json'
        & dotnet $cliDll remediate-overflow --source $fullInput --target $current --output $rbCand --regressions $lastMeasurePath --action rollback --min-pt $MinFontSizeFloorPt --repo $repoRoot --json $rbJson | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "remediate-overflow rollback failed (exit $LASTEXITCODE)." }

        $current = $rbCand
        $finalMeasure = Join-Path $workDir 'measure_final.json'
        & $measureScript -Mode LayoutMeasure -SourcePptx $fullInput -TargetPptx $current -OutputJson $finalMeasure -MinFontSizePt $MinFontSizeFloorPt
        if ($LASTEXITCODE -ne 0) { throw "Final Measure-PptxHostLayout failed after rollback." }

        $mData = Get-Content -LiteralPath $finalMeasure -Raw -Encoding UTF8 | ConvertFrom-Json
        $rbData = Get-Content -LiteralPath $rbJson -Raw -Encoding UTF8 | ConvertFrom-Json
        Write-Host ("  [LayoutGuard] Final single-shape rollback: rolledBack={0}, finalRegressions={1}" -f $rbData.RolledBackCount, $mData.regressionCount)
        $rounds.Add([ordered]@{
            round = 3
            action = 'ExactSingleShapeRollback'
            rolledBack = [int]$rbData.RolledBackCount
            remainingRegressions = [int]$mData.regressionCount
            decisions = @($rbData.Decisions)
        }) | Out-Null
    }

    Copy-Item -LiteralPath $current -Destination $fullOutput -Force
    $finalPassed = ([int]$mData.regressionCount -eq 0)

    $receipt = [ordered]@{
        sourcePptx = $fullInput
        outputPptx = $fullOutput
        generatedAt = (Get-Date).ToString('o')
        minFontSizeFloorPt = $MinFontSizeFloorPt
        initialRegressions = $initialRegressions
        finalRegressions = [int]$mData.regressionCount
        layoutGuardPassed = $finalPassed
        rounds = @($rounds.ToArray())
    }
    if (-not [string]::IsNullOrWhiteSpace($ReceiptJson)) {
        $fullReceipt = [System.IO.Path]::GetFullPath($ReceiptJson)
        $rDir = Split-Path -Parent $fullReceipt
        if (-not [string]::IsNullOrWhiteSpace($rDir) -and -not (Test-Path -LiteralPath $rDir)) { New-Item -ItemType Directory -Path $rDir -Force | Out-Null }
        $receipt | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $fullReceipt -Encoding UTF8
    }

    Write-Host ("LayoutGuardedApply COMPLETE -> {0} (initialRegressions={1}, finalRegressions={2}, passed={3})" -f $fullOutput, $initialRegressions, $mData.regressionCount, $finalPassed)
    if (-not $finalPassed) { exit 1 }
} finally {
    if (Test-Path -LiteralPath $workDir) {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
