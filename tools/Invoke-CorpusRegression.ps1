#Requires -Version 5.1
<#
.SYNOPSIS
Full real-corpus regression & PowerPoint host style calibration harness for physics-ppt-toolkit.

.DESCRIPTION
- ApplyRegression (zero COM): runs `pptkit apply` + Default-Deny PackageWriteGuard + 2nd-pass
  idempotency `pptkit plan` across every PPTX under `-CorpusDir` (default `PPTX/`) using
  isolated temporary copies. Never modifies any source deck.
- HostCalibration (read-only PowerPoint COM): compares `pptkit dump-styles` against
  `Measure-PptxHostLayout.ps1 -Mode CalibrateStyles` per run to measure parser accuracy
  against real Microsoft PowerPoint.
#>
param(
    [ValidateSet('ApplyRegression', 'HostCalibration')]
    [string]$Mode = 'ApplyRegression',

    [string]$CorpusDir = '',

    [string]$Filter = '*.pptx',

    [string]$ReportJson = '',

    [int]$MaxDecks = 0
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($CorpusDir)) {
    $CorpusDir = Join-Path $repoRoot 'PPTX'
}
if (-not (Test-Path -LiteralPath $CorpusDir)) {
    throw "Corpus directory not found: $CorpusDir"
}

$cliProj = Join-Path $repoRoot 'src\PptKit.Cli\PptKit.Cli.csproj'
$cliDll = Join-Path $repoRoot 'src\PptKit.Cli\bin\Release\net10.0\pptkit.dll'
if (-not (Test-Path -LiteralPath $cliDll)) {
    & dotnet build $cliProj -c Release --nologo | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Failed to build PptKit.Cli (exit $LASTEXITCODE)." }
}

$decks = @(Get-ChildItem -LiteralPath $CorpusDir -Filter $Filter -File | Where-Object { $_.Name -notlike '~$*' } | Sort-Object Name)
if ($MaxDecks -gt 0 -and $decks.Count -gt $MaxDecks) {
    $decks = @($decks | Select-Object -First $MaxDecks)
}
if ($decks.Count -eq 0) {
    throw "No PPTX files found under $CorpusDir matching $Filter."
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("pptkit-corpus-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null

try {
    if ($Mode -eq 'ApplyRegression') {
        $rulesCsv = 'SLIDE.TRANSITION.ADVANCE_ON_CLICK,TEXT.FONT.FAMILY,TEXT.FONT.SIZE_CAP,TEXT.BOLD.VISIBILITY,SLIDE.VIDEO.TEXT_STYLE,FORMULA.OMML.STYLE,STYLE.DECORATIVE.EFFECTS,BOX.HIGHLIGHT.UNIFIED,SYMBOL.GB3102.CELSIUS_SPACE,SYMBOL.GB3102.UPRIGHT_UNITS'
        $results = New-Object System.Collections.Generic.List[object]
        $failedCount = 0

        foreach ($deck in $decks) {
            $stem = [System.IO.Path]::GetFileNameWithoutExtension($deck.Name)
            $dstPptx = Join-Path $tempRoot ($stem + '.fixed.pptx')
            $applyJson = Join-Path $tempRoot ($stem + '.apply.json')
            $plan2Json = Join-Path $tempRoot ($stem + '.plan2.json')

            $null = & dotnet $cliDll apply --input $deck.FullName --output $dstPptx --rules $rulesCsv --repo $repoRoot --json $applyJson 2>&1
            $applyExit = $LASTEXITCODE
            $applyData = if (Test-Path -LiteralPath $applyJson) { Get-Content -LiteralPath $applyJson -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }

            $secondChanges = -1
            if (Test-Path -LiteralPath $dstPptx) {
                $null = & dotnet $cliDll plan --input $dstPptx --rules $rulesCsv --repo $repoRoot --json $plan2Json 2>&1
                if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $plan2Json)) {
                    $plan2Data = Get-Content -LiteralPath $plan2Json -Raw -Encoding UTF8 | ConvertFrom-Json
                    $secondChanges = [int]$plan2Data.TotalChanges
                }
            }

            $guardPassed = ($null -ne $applyData -and [bool]$applyData.InvariantCheck.Passed)
            $verifyPassed = ($null -ne $applyData -and [bool]$applyData.VerificationPassed)
            $ok = ($applyExit -eq 0) -and $guardPassed -and $verifyPassed -and ($secondChanges -eq 0)
            if (-not $ok) { $failedCount++ }

            $rec = [ordered]@{
                file = $deck.Name
                passed = $ok
                exitCode = $applyExit
                planned = if ($null -ne $applyData) { [int]$applyData.PlannedChangeCount } else { -1 }
                applied = if ($null -ne $applyData) { [int]$applyData.AppliedChangeCount } else { -1 }
                writeGuardPassed = $guardPassed
                verificationPassed = $verifyPassed
                secondPlanChanges = $secondChanges
            }
            $results.Add([pscustomobject]$rec) | Out-Null
            Write-Host ("  [{0}] {1}: planned={2} applied={3} guard={4} verify={5} idempotent2nd={6}" -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $deck.Name, $rec.planned, $rec.applied, $guardPassed, $verifyPassed, $secondChanges)
        }

        $summary = [ordered]@{
            mode = 'ApplyRegression'
            generatedAt = (Get-Date).ToString('o')
            deckCount = $results.Count
            passedCount = ($results.Count - $failedCount)
            failedCount = $failedCount
            decks = @($results.ToArray())
        }
        if (-not [string]::IsNullOrWhiteSpace($ReportJson)) {
            $fullReport = [System.IO.Path]::GetFullPath($ReportJson)
            $rDir = Split-Path -Parent $fullReport
            if (-not [string]::IsNullOrWhiteSpace($rDir) -and -not (Test-Path -LiteralPath $rDir)) { New-Item -ItemType Directory -Path $rDir -Force | Out-Null }
            $summary | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $fullReport -Encoding UTF8
        }
        Write-Host ("Corpus ApplyRegression: {0}/{1} passed & idempotent." -f ($results.Count - $failedCount), $results.Count)
        if ($failedCount -gt 0) { exit 1 }
    } else {
        $measureScript = Join-Path $PSScriptRoot 'Measure-PptxHostLayout.ps1'
        $results = New-Object System.Collections.Generic.List[object]

        foreach ($deck in $decks) {
            $stem = [System.IO.Path]::GetFileNameWithoutExtension($deck.Name)
            $staticJson = Join-Path $tempRoot ($stem + '.static.json')
            $hostJson = Join-Path $tempRoot ($stem + '.host.json')

            $null = & dotnet $cliDll dump-styles --input $deck.FullName --repo $repoRoot --json $staticJson 2>&1
            if ($LASTEXITCODE -ne 0) { throw "pptkit dump-styles failed on $($deck.Name)" }

            & $measureScript -Mode CalibrateStyles -SourcePptx $deck.FullName -OutputJson $hostJson
            if ($LASTEXITCODE -ne 0) { throw "Measure-PptxHostLayout CalibrateStyles failed on $($deck.Name)" }

            $staticRows = @(Get-Content -LiteralPath $staticJson -Raw -Encoding UTF8 | ConvertFrom-Json)
            $hostData = Get-Content -LiteralPath $hostJson -Raw -Encoding UTF8 | ConvertFrom-Json
            $hostRows = @($hostData.runs)

            $hostBuckets = @{}
            foreach ($h in $hostRows) {
                $k = "{0}|{1}|{2}" -f [int]$h.slide, [string]$h.shapeId, ([string]$h.text).Trim()
                if (-not $hostBuckets.ContainsKey($k)) { $hostBuckets[$k] = New-Object System.Collections.Queue }
                $hostBuckets[$k].Enqueue($h)
            }

            $matched = 0
            $sizeOk = 0
            $boldOk = 0
            $italicOk = 0
            foreach ($s in $staticRows) {
                $k = "{0}|{1}|{2}" -f [int]$s.Slide, [string]$s.ShapeId, ([string]$s.Text).Trim()
                if (-not $hostBuckets.ContainsKey($k) -or $hostBuckets[$k].Count -eq 0) { continue }
                $h = $hostBuckets[$k].Dequeue()
                $matched++
                if ($null -ne $s.SizePt -and $null -ne $h.sizePt -and ([math]::Abs([double]$s.SizePt - [double]$h.sizePt) -le 0.5)) { $sizeOk++ }
                if ([bool]($s.Bold -eq $true) -eq [bool]$h.bold) { $boldOk++ }
                if ([bool]($s.Italic -eq $true) -eq [bool]$h.italic) { $italicOk++ }
            }

            $rec = [ordered]@{
                file = $deck.Name
                matchedRuns = $matched
                sizeAgreementPct = if ($matched -gt 0) { [math]::Round(($sizeOk / $matched) * 100.0, 2) } else { 0.0 }
                boldAgreementPct = if ($matched -gt 0) { [math]::Round(($boldOk / $matched) * 100.0, 2) } else { 0.0 }
                italicAgreementPct = if ($matched -gt 0) { [math]::Round(($italicOk / $matched) * 100.0, 2) } else { 0.0 }
            }
            $results.Add([pscustomobject]$rec) | Out-Null
            Write-Host ("  [CALIBRATE] {0}: matched={1} size={2}% bold={3}% italic={4}%" -f $deck.Name, $matched, $rec.sizeAgreementPct, $rec.boldAgreementPct, $rec.italicAgreementPct)
        }

        if (-not [string]::IsNullOrWhiteSpace($ReportJson)) {
            $fullReport = [System.IO.Path]::GetFullPath($ReportJson)
            $rDir = Split-Path -Parent $fullReport
            if (-not [string]::IsNullOrWhiteSpace($rDir) -and -not (Test-Path -LiteralPath $rDir)) { New-Item -ItemType Directory -Path $rDir -Force | Out-Null }
            [ordered]@{
                mode = 'HostCalibration'
                generatedAt = (Get-Date).ToString('o')
                decks = @($results.ToArray())
            } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $fullReport -Encoding UTF8
        }
    }
} finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
