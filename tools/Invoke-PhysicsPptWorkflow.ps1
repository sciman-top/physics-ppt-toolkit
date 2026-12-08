<#
.SYNOPSIS
  One-command workflow for checking, normalizing, exporting PDF, and summarizing physics PPT files.

.DESCRIPTION
  Creates a timestamped output workspace, runs a light self-check (full repository gate with -FullSelfCheck),
  optionally runs report-only inspection,
  normalizes PPTX/PPTM files, exports same-name PDFs, and writes summary.md plus review-manifest.json.
  -FullChain makes the complete style sequence atomic: normalize, brand refresh, highlight-box styling,
  then export a PDF from the final highlight-box copy. Every stage is verified in the manifest.
  SafeNormalize can be used explicitly when PDF/page image export is not needed.
  Detailed visual review artifacts can be generated explicitly with -IncludeReviewArtifacts.
  Rule-based rendered visual audits and deterministic low-risk layout fixes can be enabled with
  -IncludeVisualAudit and -ApplyVisualAuditFixes.

.PARAMETER InputPath
  Path to a .pptx/.pptm file or a directory containing PPT files.

.PARAMETER OutputRoot
  Advanced escape hatch. Must point OUTSIDE reports/ — reports/ is reserved
  for versioned deliveries (<deck>_v<N>) and the toolkit refuses ad-hoc
  output roots inside it. Omit this switch for normal deliveries.

.PARAMETER Mode
  CheckOnly: only generate report.
  SafeNormalize: generate normalized PPTX without PDF.
  NormalizeAndPdf: generate normalized PPTX plus same-name PDF.
  ForceRebuild: regenerate outputs even when existing files are newer than input.

.PARAMETER Recurse
  Search subdirectories when InputPath is a directory.

.PARAMETER OpenOutput
  Open the output folder when the workflow completes.

.PARAMETER OpenGeneratedPptx
  Open the generated PPTX when exactly one file was processed; otherwise open the generated PPTX folder.

.PARAMETER IncludeReviewArtifacts
  Also export page images, contact sheets, before/after sheets, and review indexes for detailed visual review.

.PARAMETER PrepareAiVisualReview
  Export original/normalized page pairs and a read-only request packet for host-AI visual review.

.PARAMETER AiVisualReviewResult
  A completed JSON result conforming to the prepared host-AI packet. Blocked results are
  recorded in the manifest and surfaced in the summary; this parameter never writes a PPTX.

.PARAMETER IncludeVisualAudit
  Also export rendered page images/PDF and run rule-based visual/layout checks on generated PPTX files.

.PARAMETER ApplyVisualAuditFixes
  Copy generated PPTX files and apply only deterministic layout fixes from the visual audit.

.PARAMETER ApplyFormulaOmmlWhitelist
  Generate editable OfficeMath/OMML copies for formula whitelist hits (text-carrier formulas only; OLE-carrier
  conversion is the separate standalone formula batch), then validate them with Open XML. When a brand/highlight
  chain ran, a Passed conversion is promoted to the chain final BEFORE the final PDF export and final visual audit,
  so 01_交付物 ships the converted bytes; a non-Passed output keeps the unconverted chain final and the promotion
  receipt records why.

.PARAMETER FullChain
  Run the complete style chain: normalization -> brand refresh -> highlight-box styling -> final PDF export.
  Requires NormalizeAndPdf or ForceRebuild. Formula OMML write-back remains a separate explicit option.

.PARAMETER FormulaOmmlVisualAudit
  Also run the slow rendered visual audit on OMML copies. The default fast formula path uses Open XML validation only.

.PARAMETER SkipPreflightReport
  Skip the initial report-only pass for NormalizeAndPdf/SafeNormalize runs. The normalize pass still writes the final report.

.PARAMETER DisableAdvanceOnClick
  Explicitly disable mouse-click slide advance on every slide. Defaults to true via config rules.disableAdvanceOnClick.

.PARAMETER KeepAdvanceOnClick
  Preserve click-to-advance (disables anti-misclick mode).

.PARAMETER FullSelfCheck
  Run the full repository self-check (Test-ToolkitFiles.ps1) before the run.
  The default light check validates only what a deck run depends on: style
  config integrity (parsed and fail-fast at startup), toolchain availability,
  and PowerPoint automation readiness. The full gate belongs to code changes
  and CI, not to every delivery run.

.PARAMETER FormulaOmmlMaxItems
Maximum formula whitelist rows to convert per run.

.PARAMETER FormulaProcessingMode
Formula processing policy recorded in the manifest.  The configured default
is ReportOnly.  Passing -ApplyFormulaOmmlWhitelist without an explicit mode
selects ExplicitMigration for backward-compatible explicit write-back.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$InputPath,

    [string]$OutputRoot,

    [ValidateSet('CheckOnly', 'SafeNormalize', 'NormalizeAndPdf', 'ForceRebuild')]
    [string]$Mode = 'NormalizeAndPdf',

    [string]$FilePattern = '*.ppt*',

    [switch]$Recurse,
    [switch]$OpenOutput,
    [switch]$OpenGeneratedPptx,
    [switch]$IncludeReviewArtifacts,
    [switch]$PrepareAiVisualReview,
    [string]$AiVisualReviewResult,
    [switch]$IncludeVisualAudit,
    [switch]$ApplyVisualAuditFixes,
    [switch]$FullChain,
    [switch]$BrandRefresh,
    [switch]$HighlightBox,
    [switch]$ApplyFormulaOmmlWhitelist,
    [switch]$FormulaOmmlVisualAudit,
    # Explicit acknowledgment for shipping MathType OLE equation carriers that
    # the carrier audit finds in the final delivery (e.g. awaiting a separate
    # OLE batch). Without it, oleEquation > 0 fails the full chain.
    [switch]$AllowOleFormulaCarriers,
    [ValidateSet('ReportOnly', 'CandidateOnly', 'ReviewRequired', 'ExplicitMigration')]
    [string]$FormulaProcessingMode = '',
    [switch]$SkipPreflightReport,
    [switch]$DisableAdvanceOnClick,
    [switch]$KeepAdvanceOnClick,
    [switch]$FullSelfCheck,
    [switch]$LegacyComEngine,

    [ValidateRange(1, 100)]
    [int]$FormulaOmmlMaxItems = 100
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'PhysicsPpt.Common.ps1')
# Review-artifact builders and evidence metrics live in their own module;
# dot-sourcing lands them in this script's scope exactly where they were defined.
. (Join-Path $PSScriptRoot 'PhysicsPpt.ReviewArtifacts.ps1')

function Read-FormulaProcessingConfig {
    $configPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'config\physics-ppt-style.config.json'
    if (-not (Test-Path -LiteralPath $configPath -PathType Leaf)) { throw "Formula processing config not found: $configPath" }
    $config = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $section = $config.PSObject.Properties['formulaProcessing']
    if ($null -eq $section -or $null -eq $section.Value) { throw 'Config formulaProcessing section is missing.' }
    return $section.Value
}

$script:FormulaProcessingConfig = Read-FormulaProcessingConfig
$script:FormulaProcessingModeExplicit = -not [string]::IsNullOrWhiteSpace($FormulaProcessingMode)
$script:FormulaProcessingMode = if ($script:FormulaProcessingModeExplicit) {
    $FormulaProcessingMode
} elseif ($ApplyFormulaOmmlWhitelist) {
    # The legacy switch is itself an explicit user action.  Preserve existing
    # command lines while making the safety mode visible in the receipt.
    'ExplicitMigration'
} else {
    [string]$script:FormulaProcessingConfig.defaultMode
}
$allowedFormulaModes = @($script:FormulaProcessingConfig.allowedModes | ForEach-Object { [string]$_ })
$script:EffectiveDisableAdvanceOnClick = if ($KeepAdvanceOnClick) {
    $false
} elseif ($PSBoundParameters.ContainsKey('DisableAdvanceOnClick')) {
    [bool]$DisableAdvanceOnClick
} else {
    $rulesConfig = $null
    try {
        $configPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'config\physics-ppt-style.config.json'
        if (Test-Path -LiteralPath $configPath -PathType Leaf) {
            $rulesConfig = (Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json).rules
        }
    } catch { }
    if ($null -ne $rulesConfig -and $null -ne $rulesConfig.disableAdvanceOnClick) {
        [bool]$rulesConfig.disableAdvanceOnClick
    } else {
        $true
    }
}
if ($script:FormulaProcessingMode -notin $allowedFormulaModes) {
    throw "Formula processing mode is not allowed by config: $($script:FormulaProcessingMode)"
}
if ($script:FormulaProcessingModeExplicit -and
    $script:FormulaProcessingMode -in @('ReportOnly', 'CandidateOnly', 'ReviewRequired') -and
    $ApplyFormulaOmmlWhitelist) {
    throw "Formula processing mode $($script:FormulaProcessingMode) forbids PPTX write-back; use ExplicitMigration or remove -ApplyFormulaOmmlWhitelist."
}
if ($FullChain) {
    if ($Mode -notin @('NormalizeAndPdf', 'ForceRebuild')) {
        throw '-FullChain requires -Mode NormalizeAndPdf or ForceRebuild because the final style copy must be exported and page-count verified as PDF.'
    }
    # Treat the named chain as one contract. Callers must not remember two
    # independent stage switches and accidentally produce a partial result.
    $BrandRefresh = [System.Management.Automation.SwitchParameter]::Present
    $HighlightBox = [System.Management.Automation.SwitchParameter]::Present
    if ($PrepareAiVisualReview -or -not [string]::IsNullOrWhiteSpace($AiVisualReviewResult)) {
        throw '-FullChain cannot use -PrepareAiVisualReview/-AiVisualReviewResult: the current AI packet reviews normalized pages, not the final brand/highlight copy. Review the final PPTX or PDF directly.'
    }
}
if (($BrandRefresh -or $HighlightBox -or $ApplyFormulaOmmlWhitelist) -and $Mode -eq 'CheckOnly') {
    throw '-BrandRefresh/-HighlightBox/-ApplyFormulaOmmlWhitelist produce PPTX write-backs and require a normalization mode; CheckOnly never writes deliverables.'
}

if ($ApplyVisualAuditFixes -and -not $IncludeVisualAudit) {
    $IncludeVisualAudit = [System.Management.Automation.SwitchParameter]::Present
}
if ($PrepareAiVisualReview -and -not $IncludeReviewArtifacts) {
    $IncludeReviewArtifacts = [System.Management.Automation.SwitchParameter]::Present
}
if (-not [string]::IsNullOrWhiteSpace($AiVisualReviewResult) -and -not $IncludeReviewArtifacts) {
    $IncludeReviewArtifacts = [System.Management.Automation.SwitchParameter]::Present
}

function Get-PowerPointAutomationBlockers {
    try {
        $processes = @(Get-Process POWERPNT -ErrorAction SilentlyContinue)
        return @($processes | Where-Object {
            $_.MainWindowTitle -like '*受保护的视图*' -or
            $_.MainWindowTitle -like '*Protected View*'
        } | ForEach-Object {
            [pscustomobject]@{
                Id = $_.Id
                Title = $_.MainWindowTitle
            }
        })
    } catch {
        return @()
    }
}

function Assert-PowerPointAutomationReady {
    $blockers = @(Get-PowerPointAutomationBlockers)
    if ($blockers.Count -eq 0) { return }

    $details = ($blockers | ForEach-Object { "PID $($_.Id): $($_.Title)" }) -join '; '
    throw "PowerPoint automation is blocked by an existing Protected View window. Close it and rerun. Blockers: $details"
}

function Convert-ReportCsv {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return @() }
    return @(Import-Csv -LiteralPath $Path -Encoding UTF8)
}

function Get-IssueCount {
    param([string]$Issue, $Index)
    # $Index is the precomputed issue-name -> count map built in Write-Summary.
    $count = $Index[$Issue]
    return $(if ($null -eq $count) { 0 } else { [int]$count })
}

function Get-VideoCandidateCount {
    param($Rows)
    return @($Rows | Where-Object { $_.Issue -eq 'SlideType' -and $_.Details -eq 'VideoOrMediaCandidate' }).Count
}

function Get-SmallTextCount {
    param($Index)
    $total = 0
    foreach ($name in @('SmallText', 'SmallTextPreserved', 'SmallTextAfterNormalize')) {
        $count = $Index[$name]
        if ($null -ne $count) { $total += [int]$count }
    }
    return $total
}

function Get-ImageExportMismatchCount {
    param($Index)
    $count = $Index['ImageExportCountMismatch']
    return $(if ($null -eq $count) { 0 } else { [int]$count })
}


function Get-ObjectPropertyValue {
    param(
        $Object,
        [string]$PropertyName,
        $DefaultValue = $null
    )

    if ($null -eq $Object) { return $DefaultValue }
    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($PropertyName)) { return $Object[$PropertyName] }
        return $DefaultValue
    }
    $property = $Object.PSObject.Properties[$PropertyName]
    if ($null -eq $property) { return $DefaultValue }
    return $property.Value
}

function Test-PdfFileSignature {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    return (Test-PdfPackageIntegrity -Path $Path)
}

function Test-PptxFileSignature {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf) -or (Get-Item -LiteralPath $Path).Length -le 0) { return $false }
    return (Test-PptxPackageIntegrity -Path $Path)
}

function Test-PreparedManifestMatchesCurrent {
    param($Prepared, $Current)

    if ($null -eq $Prepared -or $null -eq $Current) { return $false }
    foreach ($propertyName in @('mode', 'source', 'output')) {
        $preparedValue = [string](Get-ObjectPropertyValue -Object $Prepared -PropertyName $propertyName -DefaultValue '')
        $currentValue = [string](Get-ObjectPropertyValue -Object $Current -PropertyName $propertyName -DefaultValue '')
        if (-not [string]::Equals($preparedValue, $currentValue, [System.StringComparison]::OrdinalIgnoreCase)) { return $false }
    }

    $preparedFiles = @((Get-ObjectPropertyValue -Object $Prepared -PropertyName 'files' -DefaultValue @()))
    $currentFiles = @((Get-ObjectPropertyValue -Object $Current -PropertyName 'files' -DefaultValue @()))
    if ($preparedFiles.Count -ne $currentFiles.Count) { return $false }
    $preparedByInput = @{}
    foreach ($preparedFile in $preparedFiles) {
        $input = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'input' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($input) -or $preparedByInput.ContainsKey($input)) { return $false }
        $preparedByInput[$input] = $preparedFile
    }

    foreach ($currentFile in $currentFiles) {
        $input = [string](Get-ObjectPropertyValue -Object $currentFile -PropertyName 'input' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($input)) { return $false }
        $matchingKey = @($preparedByInput.Keys | Where-Object { [string]::Equals([string]$_, $input, [System.StringComparison]::OrdinalIgnoreCase) })
        if ($matchingKey.Count -ne 1) { return $false }
        $preparedFile = $preparedByInput[$matchingKey[0]]

        foreach ($propertyName in @('inputRelativePath', 'displayName', 'outputStem', 'inputSha256', 'normalizedPptx', 'normalizedPptxSha256', 'pdf', 'pdfSha256', 'pageImages', 'sourcePageImages', 'status')) {
            $preparedValue = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName $propertyName -DefaultValue '')
            $currentValue = [string](Get-ObjectPropertyValue -Object $currentFile -PropertyName $propertyName -DefaultValue '')
            if (-not [string]::Equals($preparedValue, $currentValue, [System.StringComparison]::OrdinalIgnoreCase)) { return $false }
        }

        $preparedValidation = Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'validation' -DefaultValue $null
        $currentValidation = Get-ObjectPropertyValue -Object $currentFile -PropertyName 'validation' -DefaultValue $null
        foreach ($propertyName in @('expectedSlides', 'pageImageCount', 'sourcePageImageCount', 'pdfPageCount', 'pageImagesMatchExpected', 'sourceImagesMatchExpected', 'pdfPagesMatchExpected')) {
            $preparedValue = [string](Get-ObjectPropertyValue -Object $preparedValidation -PropertyName $propertyName -DefaultValue '')
            $currentValue = [string](Get-ObjectPropertyValue -Object $currentValidation -PropertyName $propertyName -DefaultValue '')
            if ($preparedValue -ne $currentValue) { return $false }
        }
    }

    $preparedInvariant = Get-ObjectPropertyValue -Object $Prepared -PropertyName 'invariantGate' -DefaultValue $null
    $currentInvariant = Get-ObjectPropertyValue -Object $Current -PropertyName 'invariantGate' -DefaultValue $null
    foreach ($propertyName in @('status', 'blockedCount')) {
        if ([string](Get-ObjectPropertyValue -Object $preparedInvariant -PropertyName $propertyName -DefaultValue '') -ne
            [string](Get-ObjectPropertyValue -Object $currentInvariant -PropertyName $propertyName -DefaultValue '')) { return $false }
    }
    foreach ($propertyName in @('fullChainEnabled', 'fullChainStatus', 'deliveryBlocked', 'deliveryStatus')) {
        if ([string](Get-ObjectPropertyValue -Object $Prepared -PropertyName $propertyName -DefaultValue '') -ne
            [string](Get-ObjectPropertyValue -Object $Current -PropertyName $propertyName -DefaultValue '')) { return $false }
    }
    return $true
}

function Test-PreparedPacketMatchesCurrent {
    param($Packet, $Current)

    if ($null -eq $Packet -or $null -eq $Current) { return $false }
    if ([int](Get-ObjectPropertyValue -Object $Packet -PropertyName 'protocolVersion' -DefaultValue 0) -ne 1) { return $false }
    $packetStatus = [string](Get-ObjectPropertyValue -Object $Packet -PropertyName 'status' -DefaultValue '')
    if ($packetStatus -notin @('Ready', 'ReviewUnavailable')) { return $false }
    $packetFiles = @((Get-ObjectPropertyValue -Object $Packet -PropertyName 'files' -DefaultValue @()))
    $currentFiles = @((Get-ObjectPropertyValue -Object $Current -PropertyName 'files' -DefaultValue @()))
    if ($packetFiles.Count -ne $currentFiles.Count) { return $false }
    $packetByInput = @{}
    foreach ($packetFile in $packetFiles) {
        $input = [string](Get-ObjectPropertyValue -Object $packetFile -PropertyName 'input' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($input) -or $packetByInput.ContainsKey($input)) { return $false }
        $packetByInput[$input] = $packetFile
    }

    foreach ($currentFile in $currentFiles) {
        $input = [string](Get-ObjectPropertyValue -Object $currentFile -PropertyName 'input' -DefaultValue '')
        $matchingKey = @($packetByInput.Keys | Where-Object { [string]::Equals([string]$_, $input, [System.StringComparison]::OrdinalIgnoreCase) })
        if ($matchingKey.Count -ne 1) { return $false }
        $packetFile = $packetByInput[$matchingKey[0]]
        $packetFileStatus = [string](Get-ObjectPropertyValue -Object $packetFile -PropertyName 'status' -DefaultValue '')
        $packetPages = @((Get-ObjectPropertyValue -Object $packetFile -PropertyName 'pages' -DefaultValue @()))
        $currentPageDir = [string](Get-ObjectPropertyValue -Object $currentFile -PropertyName 'pageImages' -DefaultValue '')
        $currentSourcePageDir = [string](Get-ObjectPropertyValue -Object $currentFile -PropertyName 'sourcePageImages' -DefaultValue '')
        $currentValidation = Get-ObjectPropertyValue -Object $currentFile -PropertyName 'validation' -DefaultValue $null
        $expectedSlides = [int](Get-ObjectPropertyValue -Object $currentValidation -PropertyName 'expectedSlides' -DefaultValue 0)

        if ($packetFileStatus -eq 'ReviewUnavailable') {
            if ($packetPages.Count -ne 0 -or $packetStatus -ne 'ReviewUnavailable') { return $false }
            continue
        }
        if ($packetFileStatus -ne 'Ready' -or $packetStatus -ne 'Ready' -or $expectedSlides -le 0 -or $packetPages.Count -ne $expectedSlides) { return $false }
        if (-not (Test-PageImageSet -ImageDir $currentPageDir -ExpectedCount $expectedSlides) -or
            -not (Test-PageImageSet -ImageDir $currentSourcePageDir -ExpectedCount $expectedSlides)) { return $false }

        foreach ($packetPage in $packetPages) {
            $slide = [int](Get-ObjectPropertyValue -Object $packetPage -PropertyName 'slide' -DefaultValue 0)
            if ($slide -lt 1) { return $false }
            $sourcePath = Join-Path $currentSourcePageDir ('page-{0:000}.png' -f $slide)
            $normalizedPath = Join-Path $currentPageDir ('page-{0:000}.png' -f $slide)
            foreach ($pair in @(
                @('sourceImage', $sourcePath, 'sourceSha256'),
                @('normalizedImage', $normalizedPath, 'normalizedSha256')
            )) {
                $packetPath = [string](Get-ObjectPropertyValue -Object $packetPage -PropertyName $pair[0] -DefaultValue '')
                if (-not [string]::Equals($packetPath, $pair[1], [System.StringComparison]::OrdinalIgnoreCase)) { return $false }
                $packetHash = [string](Get-ObjectPropertyValue -Object $packetPage -PropertyName $pair[2] -DefaultValue '')
                if ([string]::IsNullOrWhiteSpace($packetHash) -or (Get-FileSha256OrNull -Path $pair[1]) -ne $packetHash) { return $false }
            }
        }
    }
    return $true
}

function Get-ExistingPreparedAiEvidence {
    param(
        [string]$ManifestPath,
        [string]$PacketPath,
        [string]$InputFullPath,
        [string]$OutputRoot,
        [string]$Mode,
        [System.IO.FileInfo[]]$Files
    )

    $empty = [pscustomobject]@{ reusable = $false; manifest = $null; sourceImageDirs = @{} }
    if ($Mode -eq 'ForceRebuild') { return $empty }
    if (-not (Test-Path -LiteralPath $ManifestPath) -or -not (Test-Path -LiteralPath $PacketPath)) { return $empty }

    $prepared = Read-JsonObject -Path $ManifestPath
    $packet = Read-JsonObject -Path $PacketPath
    if ($null -eq $prepared -or $null -eq $packet) { return $empty }
    foreach ($pair in @(
        @('mode', $Mode),
        @('source', $InputFullPath),
        @('output', $OutputRoot)
    )) {
        if (-not [string]::Equals([string](Get-ObjectPropertyValue -Object $prepared -PropertyName $pair[0] -DefaultValue ''), [string]$pair[1], [System.StringComparison]::OrdinalIgnoreCase)) {
            return $empty
        }
    }

    $preparedFiles = @((Get-ObjectPropertyValue -Object $prepared -PropertyName 'files' -DefaultValue @()))
    if ($preparedFiles.Count -ne $Files.Count) { return $empty }
    $preparedByInput = @{}
    foreach ($preparedFile in $preparedFiles) {
        $input = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'input' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($input) -or $preparedByInput.ContainsKey($input)) { return $empty }
        $preparedByInput[$input] = $preparedFile
    }

    $sourceImageDirs = @{}
    foreach ($file in $Files) {
        $matchingKey = @($preparedByInput.Keys | Where-Object { [string]::Equals([string]$_, $file.FullName, [System.StringComparison]::OrdinalIgnoreCase) })
        if ($matchingKey.Count -ne 1) { return $empty }
        $preparedFile = $preparedByInput[$matchingKey[0]]
        if ([string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'inputSha256' -DefaultValue '') -ne (Get-FileSha256OrNull -Path $file.FullName)) { return $empty }

        $normalizedPath = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'normalizedPptx' -DefaultValue '')
        $normalizedHash = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'normalizedPptxSha256' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($normalizedPath) -or [string]::IsNullOrWhiteSpace($normalizedHash) -or
            (Get-FileSha256OrNull -Path $normalizedPath) -ne $normalizedHash) { return $empty }

        if ($Mode -in @('NormalizeAndPdf', 'ForceRebuild')) {
            $pdfPath = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'pdf' -DefaultValue '')
            $pdfHash = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'pdfSha256' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($pdfPath) -or [string]::IsNullOrWhiteSpace($pdfHash) -or
                (Get-FileSha256OrNull -Path $pdfPath) -ne $pdfHash) { return $empty }
        }

        $validation = Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'validation' -DefaultValue $null
        $expectedSlides = [int](Get-ObjectPropertyValue -Object $validation -PropertyName 'expectedSlides' -DefaultValue 0)
        $pageImageDir = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'pageImages' -DefaultValue '')
        $sourcePageImageDir = [string](Get-ObjectPropertyValue -Object $preparedFile -PropertyName 'sourcePageImages' -DefaultValue '')
        if ($expectedSlides -le 0 -or -not (Test-PageImageSet -ImageDir $pageImageDir -ExpectedCount $expectedSlides) -or
            -not (Test-PageImageSet -ImageDir $sourcePageImageDir -ExpectedCount $expectedSlides)) { return $empty }
        $sourceImageDirs[$file.FullName] = $sourcePageImageDir
    }

    if (-not (Test-PreparedPacketMatchesCurrent -Packet $packet -Current $prepared)) { return $empty }
    return [pscustomobject]@{ reusable = $true; manifest = $prepared; sourceImageDirs = $sourceImageDirs }
}

function Get-VisualArtifactCountSum {
    param(
        $Items,
        [string]$PropertyName
    )

    [int]$sum = 0
    foreach ($item in @($Items)) {
        $value = Get-ObjectPropertyValue -Object $item -PropertyName $PropertyName -DefaultValue $null
        if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { continue }
        [int]$parsed = 0
        if ([int]::TryParse([string]$value, [ref]$parsed)) {
            $sum += $parsed
        }
    }
    return $sum
}

function Get-DeliveryGateAssessment {
    param(
        $Manifest,
        [string]$Mode,
        [bool]$IncludeReviewArtifacts,
        [bool]$IncludeVisualAudit
    )
    $blocked = New-Object System.Collections.Generic.List[string]
    $review = New-Object System.Collections.Generic.List[string]
    $requiresDeliveryArtifacts = ($Mode -ne 'CheckOnly')
    $invariantEvidence = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'invariantGate' -DefaultValue $null
    if ($requiresDeliveryArtifacts) {
        foreach ($invariantFile in @((Get-ObjectPropertyValue -Object $invariantEvidence -PropertyName 'files' -DefaultValue @()))) {
            if ([int](Get-ObjectPropertyValue -Object $invariantFile -PropertyName 'needsReviewCount' -DefaultValue 0) -gt 0) {
                $review.Add("$($invariantFile.file): invariant snapshot contains unreadable properties; preservation requires review") | Out-Null
            }
        }
        $finalBehavior = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'finalTeachingBehaviorGate' -DefaultValue $null
        if ($null -ne $finalBehavior) {
            $behaviorStages = @((Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null) -PropertyName 'files' -DefaultValue @()))
            if (@($finalBehavior.files).Count -ne $behaviorStages.Count) {
                $blocked.Add('Final teaching-behavior receipts do not cover every stage output.') | Out-Null
            }
            foreach ($behaviorFile in @($finalBehavior.files)) {
                if (-not $behaviorFile.passed) {
                    $blocked.Add("$($behaviorFile.file): final teaching-behavior preservation failed ($($behaviorFile.error))") | Out-Null
                } elseif ($behaviorFile.needsReviewCount -gt 0) {
                    $review.Add("$($behaviorFile.file): final teaching behavior contains unreadable properties") | Out-Null
                }
                $behaviorStage = @($behaviorStages | Where-Object { $_.file -eq $behaviorFile.file })
                if ($behaviorStage.Count -ne 1 -or
                    [string]::IsNullOrWhiteSpace([string](Get-ObjectPropertyValue -Object $behaviorFile -PropertyName 'finalPptxSha256' -DefaultValue '')) -or
                    $behaviorFile.finalPptxSha256 -cne (Get-FileSha256OrNull -Path $behaviorStage[0].finalPptx)) {
                    $blocked.Add("$($behaviorFile.file): final teaching-behavior receipt is not bound to delivered bytes") | Out-Null
                }
            }
        }
        $pptKitLint = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'pptKitFinalLint' -DefaultValue $null
        if ($null -ne $pptKitLint) {
            $lintStages = @((Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null) -PropertyName 'files' -DefaultValue @()))
            $lintFiles = @((Get-ObjectPropertyValue -Object $pptKitLint -PropertyName 'files' -DefaultValue @()))
            if ($lintStages.Count -gt 0 -and $lintFiles.Count -ne $lintStages.Count) {
                $blocked.Add('PptKit final lint receipts do not cover every stage output.') | Out-Null
            }
            foreach ($lintFile in $lintFiles) {
                $lintStatus = [string](Get-ObjectPropertyValue -Object $lintFile -PropertyName 'status' -DefaultValue 'Unavailable')
                if ($lintStatus -ne 'Completed') {
                    $blocked.Add("$($lintFile.file): PptKit final compliance lint failed ($lintStatus; $($lintFile.error))") | Out-Null
                    continue
                }
                $blockingRuleIds = @((Get-ObjectPropertyValue -Object $lintFile -PropertyName 'blockingRuleIds' -DefaultValue @()))
                if ($blockingRuleIds.Count -gt 0) {
                    $blocked.Add("$($lintFile.file): PptKit final lint blocked on error-level rules ($($blockingRuleIds -join ', '))") | Out-Null
                }
                $reviewRuleIds = @((Get-ObjectPropertyValue -Object $lintFile -PropertyName 'reviewRuleIds' -DefaultValue @()))
                if ($reviewRuleIds.Count -gt 0) {
                    $review.Add("$($lintFile.file): PptKit final lint reported warning/review rules ($($reviewRuleIds -join ', '))") | Out-Null
                }
                if ([int](Get-ObjectPropertyValue -Object $lintFile -PropertyName 'indeterminateRules' -DefaultValue 0) -gt 0) {
                    $review.Add("$($lintFile.file): PptKit final lint has $([int]$lintFile.indeterminateRules) Indeterminate rule(s) requiring manual/visual confirmation") | Out-Null
                }
                if ($lintStages.Count -gt 0) {
                    $lintStage = @($lintStages | Where-Object { $_.file -eq $lintFile.file })
                    if ($lintStage.Count -ne 1 -or
                        [string]::IsNullOrWhiteSpace([string](Get-ObjectPropertyValue -Object $lintFile -PropertyName 'finalPptxSha256' -DefaultValue '')) -or
                        $lintFile.finalPptxSha256 -cne (Get-FileSha256OrNull -Path $lintStage[0].finalPptx)) {
                        $blocked.Add("$($lintFile.file): PptKit final lint receipt is not bound to delivered bytes") | Out-Null
                    }
                }
            }
        }
    }
    foreach ($failure in @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainFailures' -DefaultValue @()))) {
        $blocked.Add([string]$failure) | Out-Null
    }
    foreach ($file in @($Manifest.files)) {
        $name = [string](Get-ObjectPropertyValue -Object $file -PropertyName 'displayName' -DefaultValue $file.input)
        if ($Mode -ne 'CheckOnly' -and [string]$file.status -ne 'success') {
            $blocked.Add("${name}: normalized output status is $($file.status)") | Out-Null
        }
        if ($Mode -ne 'CheckOnly' -and [string]::IsNullOrWhiteSpace([string]$file.normalizedPptx)) {
            $blocked.Add("${name}: normalized PPTX is missing") | Out-Null
        }
        $validation = Get-ObjectPropertyValue -Object $file -PropertyName 'validation' -DefaultValue $null
        if ($null -eq $validation) {
            if ($Mode -ne 'CheckOnly') { $blocked.Add("${name}: validation record is missing") | Out-Null }
            continue
        }
        if ($requiresDeliveryArtifacts -and $IncludeReviewArtifacts -and -not [bool]$validation.pageImagesMatchExpected) {
            $blocked.Add("${name}: normalized page-image set is incomplete") | Out-Null
        }
        if ($requiresDeliveryArtifacts -and $IncludeReviewArtifacts -and -not [bool]$validation.sourceImagesMatchExpected) {
            $blocked.Add("${name}: source page-image set is incomplete") | Out-Null
        }
        if ($Mode -in @('NormalizeAndPdf', 'ForceRebuild') -and -not [bool]$validation.pdfPagesMatchExpected) {
            $blocked.Add("${name}: PDF page count is missing or mismatched") | Out-Null
        }
    }
    if ($requiresDeliveryArtifacts -and $IncludeVisualAudit) {
        foreach ($visual in @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'visualAuditArtifacts' -DefaultValue @()))) {
            $name = [string](Get-ObjectPropertyValue -Object $visual -PropertyName 'file' -DefaultValue 'visual audit')
            $auditStatus = [string](Get-ObjectPropertyValue -Object $visual -PropertyName 'visualAuditStatus' -DefaultValue '')
            if ($auditStatus -ne 'Completed') {
                $blocked.Add("${name}: visual audit status is $auditStatus") | Out-Null
                continue
            }
            $confirmationGate = [string](Get-ObjectPropertyValue -Object $visual -PropertyName 'visualConfirmationGateStatus' -DefaultValue '')
            if ($confirmationGate -eq 'Failed') {
                $blocked.Add("${name}: visual confirmation failed") | Out-Null
            } elseif ($confirmationGate -ne 'Passed') {
                $review.Add("${name}: visual confirmation requires review ($confirmationGate)") | Out-Null
            }
        }
        if ([bool](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainEnabled' -DefaultValue $false)) {
            foreach ($final in @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'finalVisualAuditArtifacts' -DefaultValue @()))) {
                $name = [string](Get-ObjectPropertyValue -Object $final -PropertyName 'file' -DefaultValue 'final visual audit')
                if ([string](Get-ObjectPropertyValue -Object $final -PropertyName 'status' -DefaultValue '') -ne 'Completed') {
                    $blocked.Add("${name}: final visual audit status is $((Get-ObjectPropertyValue -Object $final -PropertyName 'status' -DefaultValue 'Missing')).") | Out-Null
                    continue
                }
                $auditStatus = [string](Get-ObjectPropertyValue -Object $final -PropertyName 'visualAuditStatus' -DefaultValue '')
                if ($auditStatus -eq 'NeedsReviewNoNormalizedBaseline') {
                    $review.Add("${name}: final visual audit has no normalized baseline") | Out-Null
                } elseif ($auditStatus -eq 'NeedsReview') {
                    $review.Add("${name}: final visual audit requests rendered-page review") | Out-Null
                } elseif ($auditStatus -ne 'Passed') {
                    $blocked.Add("${name}: final visual audit is $auditStatus") | Out-Null
                }
                $newErrors = [int](Get-ObjectPropertyValue -Object $final -PropertyName 'newErrorCount' -DefaultValue 0)
                $newWarnings = [int](Get-ObjectPropertyValue -Object $final -PropertyName 'newWarningCount' -DefaultValue 0)
                if ($newErrors -gt 0 -or $newWarnings -gt 0) {
                    $blocked.Add("${name}: final visual audit introduced $newErrors error(s) and $newWarnings warning(s) versus the normalized stage") | Out-Null
                }
            }
        }
    }
    [pscustomobject]@{ blocked = @($blocked.ToArray() | Select-Object -Unique); review = @($review.ToArray() | Select-Object -Unique) }
}

function Get-PostPackagingFailureAssessment {
    # Rebuild every receipt from the current manifest after files have moved.
    # Pre-packaging verdicts intentionally are not reused.
    param($Manifest, [string]$Mode, [bool]$IncludeReviewArtifacts, [bool]$IncludeVisualAudit)

    $failureList = New-Object System.Collections.Generic.List[string]
    foreach ($failure in @(Get-FullChainDeliveryFailures -Manifest $Manifest)) { $failureList.Add([string]$failure) | Out-Null }
    $receipt = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'deliveryPackaging' -DefaultValue $null
    if ([bool](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainEnabled' -DefaultValue $false)) {
        if (-not [bool](Get-ObjectPropertyValue -Object $receipt -PropertyName 'applied' -DefaultValue $false)) {
            $failureList.Add('FullChain did not commit the final delivery layout.') | Out-Null
        }
        # Expected final layout, per delivery directory. Two live sources:
        # receipt 'Final' moves (the same-name PPTX) and each completed chain
        # record's finalPdf — the PDF is exported in place at its delivery
        # name and never moves, so it has no receipt move of its own. Per-dir
        # derivation covers multi-deck runs; a single first-file lookup would
        # silently cover only deck one.
        $expectedByDeliveryDir = @{}
        foreach ($movedFinal in @((Get-ObjectPropertyValue -Object $receipt -PropertyName 'files' -DefaultValue @()))) {
            if ([string](Get-ObjectPropertyValue -Object $movedFinal -PropertyName 'kind' -DefaultValue '') -ne 'Final') { continue }
            $finalDir = Split-Path -Parent ([string](Get-ObjectPropertyValue -Object $movedFinal -PropertyName 'new' -DefaultValue ''))
            if ([string]::IsNullOrWhiteSpace($finalDir)) { continue }
            if (-not $expectedByDeliveryDir.ContainsKey($finalDir)) { $expectedByDeliveryDir[$finalDir] = New-Object System.Collections.Generic.List[string] }
            $expectedByDeliveryDir[$finalDir].Add([IO.Path]::GetFileName([string](Get-ObjectPropertyValue -Object $movedFinal -PropertyName 'new')))
        }
        foreach ($chainRecord in @((Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null) -PropertyName 'files' -DefaultValue @()))) {
            if ([string](Get-ObjectPropertyValue -Object $chainRecord -PropertyName 'status' -DefaultValue '') -ne 'Completed') { continue }
            $finalPdf = [string](Get-ObjectPropertyValue -Object $chainRecord -PropertyName 'finalPdf' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($finalPdf)) { continue }
            $finalDir = Split-Path -Parent $finalPdf
            if ([string]::IsNullOrWhiteSpace($finalDir)) { continue }
            if (-not $expectedByDeliveryDir.ContainsKey($finalDir)) { $expectedByDeliveryDir[$finalDir] = New-Object System.Collections.Generic.List[string] }
            $expectedByDeliveryDir[$finalDir].Add([IO.Path]::GetFileName($finalPdf))
        }
        foreach ($deliveryEntry in @($expectedByDeliveryDir.GetEnumerator())) {
            # Duplicate names (same deck delivered twice into one dir) are
            # refused upstream as collisions; de-duplicate so the count
            # comparison matches the real file set.
            $expectedDeliveryFiles = @(@($deliveryEntry.Value) | Select-Object -Unique)
            foreach ($deliveryItem in @(Get-ChildItem -LiteralPath $deliveryEntry.Key -ErrorAction SilentlyContinue)) {
                if ($deliveryItem.PSIsContainer) {
                    # Subdirectories (e.g. a _backup_originals residue from a
                    # locked backup move) violate the 01_交付物 layout as much
                    # as stray files do; the file-only probe missed them.
                    $failureList.Add("FullChain delivery directory contains an unexpected subdirectory: $($deliveryItem.Name)") | Out-Null
                } elseif ($deliveryItem.Name -like '*.cache.json') {
                    $failureList.Add("FullChain delivery directory contains a normalization cache: $($deliveryItem.Name)") | Out-Null
                } elseif ($deliveryItem.Name -notin $expectedDeliveryFiles) {
                    $failureList.Add("FullChain delivery directory contains a non-final artifact: $($deliveryItem.Name)") | Out-Null
                }
            }
            if (@(Get-ChildItem -LiteralPath $deliveryEntry.Key -File -ErrorAction SilentlyContinue).Count -ne $expectedDeliveryFiles.Count) {
                $failureList.Add('FullChain delivery directory does not match its committed final-file receipt.') | Out-Null
            }
        }
        foreach ($file in @((Get-ObjectPropertyValue -Object $receipt -PropertyName 'files' -DefaultValue @()))) {
            if ([string](Get-ObjectPropertyValue -Object $file -PropertyName 'state' -DefaultValue '') -ne 'Committed') {
                $failureList.Add('FullChain has an uncommitted or unverified packaging move.') | Out-Null
            }
        }
    }
    $currentGate = Get-DeliveryGateAssessment -Manifest $Manifest -Mode $Mode -IncludeReviewArtifacts $IncludeReviewArtifacts -IncludeVisualAudit $IncludeVisualAudit
    foreach ($failure in @($currentGate.blocked)) { $failureList.Add([string]$failure) | Out-Null }
    return [pscustomobject]@{
        blocked = @($failureList.ToArray() | Select-Object -Unique)
        review = @($currentGate.review)
    }
}

function Write-WorkflowFailureReceipt {
    param([string]$Path, [string]$Phase, [System.Management.Automation.ErrorRecord]$ErrorRecord)
    if ([string]::IsNullOrWhiteSpace($Path)) { return }
    try {
        $parent = Split-Path -Parent $Path
        if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
        $existing = $null
        if (Test-Path -LiteralPath $Path) {
            try { $existing = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json } catch { }
        }
        $errorMessage = if ($null -ne $ErrorRecord) { [string]$ErrorRecord.Exception.Message } else { '' }
        $preservedPhase = ''
        if ($null -ne $existing -and [string](Get-ObjectPropertyValue -Object $existing -PropertyName 'phase' -DefaultValue '') -in @('FinalPdfAndVisualAudit', 'BrandAndHighlight', 'FinalDeliveryGate')) {
            $preservedPhase = [string](Get-ObjectPropertyValue -Object $existing -PropertyName 'phase' -DefaultValue '')
        }
        $receipt = [ordered]@{
            schemaVersion = 1
            generatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            status = 'Failed'
            phase = if ([string]::IsNullOrWhiteSpace($preservedPhase)) { $Phase } else { $preservedPhase }
            deliveryStatus = 'BlockedWorkflowFailure'
            error = if (-not [string]::IsNullOrWhiteSpace($preservedPhase) -and $null -ne $existing) { [string](Get-ObjectPropertyValue -Object $existing -PropertyName 'error' -DefaultValue 'Workflow failed.') } elseif (-not [string]::IsNullOrWhiteSpace($errorMessage)) { $errorMessage } else { 'Workflow stopped before producing final receipts.' }
            previousError = if ([string]::IsNullOrWhiteSpace($preservedPhase)) { '' } else { [string](Get-ObjectPropertyValue -Object $existing -PropertyName 'error' -DefaultValue '') }
            detail = if (-not [string]::IsNullOrWhiteSpace($errorMessage)) { $errorMessage } else { [string](Get-ObjectPropertyValue -Object $existing -PropertyName 'detail' -DefaultValue '') }
            note = 'This run is not a successful delivery. Do not infer success from an older manifest in the same directory.'
        }
        [IO.File]::WriteAllText($Path, ($receipt | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}

function Read-JsonObject {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { return $null }
    try {
        return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json)
    } catch {
        return $null
    }
}

function Invoke-VisualConfirmationArtifact {
    param(
        [string]$VisualAuditDir,
        [string]$BaselineVisualAuditDir
    )

    if ([string]::IsNullOrWhiteSpace($VisualAuditDir)) {
        throw 'Visual confirmation requires an explicit audit directory.'
    }
    $confirmationCsv = if ([string]::IsNullOrWhiteSpace($VisualAuditDir)) { $null } else { Join-Path $VisualAuditDir 'pptx-visual-confirmation.csv' }
    $confirmationManifestPath = if ([string]::IsNullOrWhiteSpace($VisualAuditDir)) { $null } else { Join-Path $VisualAuditDir 'pptx-visual-confirmation-manifest.json' }
    $confirmationContactSheet = if ([string]::IsNullOrWhiteSpace($VisualAuditDir)) { $null } else { Join-Path $VisualAuditDir 'pptx-visual-confirmation.contact-sheet.png' }
    $result = [ordered]@{
        status = 'SkippedNoVisualAuditDir'
        gateStatus = 'Skipped'
        error = ''
        csv = $null
        manifest = $null
        contactSheet = $null
        passedCount = 0
        passedWithKnownIssuesCount = 0
        needsReviewCount = 0
        failedCount = 0
        newErrorCount = 0
        newWarningCount = 0
    }

    if ([string]::IsNullOrWhiteSpace($VisualAuditDir) -or -not (Test-Path -LiteralPath $VisualAuditDir)) {
        return [pscustomobject]$result
    }

    try {
        $confirmationArgs = @{
            VisualAuditDir = $VisualAuditDir
            OutputDir = $VisualAuditDir
            ContactSheet = $true
        }
        if (-not [string]::IsNullOrWhiteSpace($BaselineVisualAuditDir) -and (Test-Path -LiteralPath $BaselineVisualAuditDir)) {
            $confirmationArgs['BaselineVisualAuditDir'] = $BaselineVisualAuditDir
        }
        & (Join-Path $PSScriptRoot 'Export-PptxVisualConfirmation.ps1') @confirmationArgs
        $manifest = Read-JsonObject -Path $confirmationManifestPath
        $result.status = [string](Get-ObjectPropertyValue -Object $manifest -PropertyName 'confirmationStatus' -DefaultValue 'Completed')
        $result.gateStatus = [string](Get-ObjectPropertyValue -Object $manifest -PropertyName 'automationGateStatus' -DefaultValue 'Skipped')
        $result.passedCount = [int](Get-ObjectPropertyValue -Object $manifest -PropertyName 'passedCount' -DefaultValue 0)
        $result.passedWithKnownIssuesCount = [int](Get-ObjectPropertyValue -Object $manifest -PropertyName 'passedWithKnownIssuesCount' -DefaultValue 0)
        $result.needsReviewCount = [int](Get-ObjectPropertyValue -Object $manifest -PropertyName 'needsReviewCount' -DefaultValue 0)
        $result.failedCount = [int](Get-ObjectPropertyValue -Object $manifest -PropertyName 'failedCount' -DefaultValue 0)
        $result.newErrorCount = [int](Get-ObjectPropertyValue -Object $manifest -PropertyName 'newErrorCount' -DefaultValue 0)
        $result.newWarningCount = [int](Get-ObjectPropertyValue -Object $manifest -PropertyName 'newWarningCount' -DefaultValue 0)
    } catch {
        $result.status = 'Failed'
        $result.gateStatus = 'Failed'
        $result.error = $_.Exception.Message
    }

    $result.csv = if ($null -ne $confirmationCsv -and (Test-Path -LiteralPath $confirmationCsv)) { $confirmationCsv } else { $null }
    $result.manifest = if ($null -ne $confirmationManifestPath -and (Test-Path -LiteralPath $confirmationManifestPath)) { $confirmationManifestPath } else { $null }
    $result.contactSheet = if ($null -ne $confirmationContactSheet -and (Test-Path -LiteralPath $confirmationContactSheet)) { $confirmationContactSheet } else { $null }
    return [pscustomobject]$result
}

function Resolve-DotNetCommand {
    foreach ($candidate in (Get-DotNetCommandCandidates)) {
        try {
            $sdks = Invoke-NativeCommandWithEapGuard -FilePath $candidate -Arguments @('--list-sdks')
            if ($LASTEXITCODE -eq 0 -and @($sdks | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -gt 0) {
                return $candidate
            }
        } catch {
            continue
        }
    }

    return ''
}

function Get-FormulaOmmlFiles {
    param($FormulaOmmlArtifacts)

    if ($null -eq $FormulaOmmlArtifacts) { return @() }
    $files = Get-ObjectPropertyValue -Object $FormulaOmmlArtifacts -PropertyName 'files' -DefaultValue @()
    return @($files)
}

function Invoke-FormulaWhitelistSuggestionArtifacts {
    param(
        [string]$FormulaReviewIndex,
        [string]$OutputRoot,
        [int]$MaxSuggestions = 120
    )

    $suggestionDir = Join-Path $OutputRoot '10_复核索引\formula-whitelist-suggestions'
    $suggestionCsv = Join-Path $suggestionDir 'formula-whitelist-suggestions.csv'
    $suggestionManifest = Join-Path $suggestionDir 'formula-whitelist-suggestions-manifest.json'

    if ([string]::IsNullOrWhiteSpace($FormulaReviewIndex) -or -not (Test-Path -LiteralPath $FormulaReviewIndex)) {
        return [pscustomobject]@{
            status = 'SkippedNoFormulaReviewIndex'
            outputDir = $suggestionDir
            suggestionCsv = $null
            suggestionManifest = $null
            promoteCandidateCount = 0
            reviewCandidateCount = 0
            reviewSubscriptOnlyCount = 0
            existingWhitelistCount = 0
        }
    }

    try {
        & (Join-Path $PSScriptRoot 'Export-FormulaWhitelistSuggestions.ps1') -FormulaReviewCsv $FormulaReviewIndex -OutputDir $suggestionDir -MaxSuggestions $MaxSuggestions
        $manifest = Read-JsonObject -Path $suggestionManifest
        return [pscustomobject]@{
            status = 'Completed'
            outputDir = $suggestionDir
            suggestionCsv = if (Test-Path -LiteralPath $suggestionCsv) { $suggestionCsv } else { $null }
            suggestionManifest = if (Test-Path -LiteralPath $suggestionManifest) { $suggestionManifest } else { $null }
            promoteCandidateCount = Get-ObjectPropertyValue -Object $manifest -PropertyName 'promoteCandidateCount' -DefaultValue 0
            reviewCandidateCount = Get-ObjectPropertyValue -Object $manifest -PropertyName 'reviewCandidateCount' -DefaultValue 0
            reviewSubscriptOnlyCount = Get-ObjectPropertyValue -Object $manifest -PropertyName 'reviewSubscriptOnlyCount' -DefaultValue 0
            existingWhitelistCount = Get-ObjectPropertyValue -Object $manifest -PropertyName 'existingWhitelistCount' -DefaultValue 0
        }
    } catch {
        Write-Warning "Formula whitelist suggestions failed: $($_.Exception.Message)"
        return [pscustomobject]@{
            status = 'Failed'
            outputDir = $suggestionDir
            suggestionCsv = $null
            suggestionManifest = $null
            promoteCandidateCount = 0
            reviewCandidateCount = 0
            reviewSubscriptOnlyCount = 0
            existingWhitelistCount = 0
            error = $_.Exception.Message
        }
    }
}

function New-FormulaReviewIndex {
    param(
        $Rows,
        [string]$OutputRoot,
        $IdentityMap
    )

    $formulaIssues = @(
        'FormulaCandidate',
        'FormulaCandidateClass',
        'FormulaWhitelistCandidate',
        'FormulaConversionSkipped',
        'FormulaConversionPending',
        'FormulaTextStyleNormalized',
        'FormulaStyleAutoSizeMathFamily',
        'FormulaStyleSkipped',
        'FormulaTextStyleFailed'
    )

    $formulaRows = @($Rows | Where-Object { $_.Issue -in $formulaIssues })
    if ($formulaRows.Count -eq 0) { return $null }

    $items = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $formulaRows.Count; $i++) {
        $row = $formulaRows[$i]
        if ($row.Issue -ne 'FormulaCandidate') { continue }
        $fileKey = Get-ReportRowFileKey -Row $row
        $identity = if (-not [string]::IsNullOrWhiteSpace($fileKey) -and $null -ne $IdentityMap -and $IdentityMap.ContainsKey($fileKey)) { $IdentityMap[$fileKey] } else { $null }

        $details = @{
            FormulaCandidateClass = ''
            FormulaWhitelistCandidate = ''
            FormulaConversionSkipped = ''
            FormulaConversionPending = ''
            FormulaTextStyleNormalized = ''
            FormulaStyleAutoSizeMathFamily = ''
            FormulaStyleSkipped = ''
            FormulaTextStyleFailed = ''
        }

        $j = $i + 1
        while ($j -lt $formulaRows.Count -and $formulaRows[$j].Issue -ne 'FormulaCandidate') {
            $next = $formulaRows[$j]
            if ((Get-ReportRowFileKey -Row $next) -eq $fileKey -and $next.Slide -eq $row.Slide -and $next.Shape -eq $row.Shape -and $details.ContainsKey($next.Issue)) {
                $details[$next.Issue] = $next.Details
            }
            $j++
        }

        $suggestedAction = 'ReviewCandidate'
        if (-not [string]::IsNullOrWhiteSpace($details.FormulaTextStyleFailed)) {
            $suggestedAction = 'FixStyleFailure'
        } elseif (-not [string]::IsNullOrWhiteSpace($details.FormulaWhitelistCandidate)) {
            $suggestedAction = 'ReviewWhitelistConversion'
        } elseif (-not [string]::IsNullOrWhiteSpace($details.FormulaStyleSkipped)) {
            $suggestedAction = 'ManualReview'
        } elseif (-not [string]::IsNullOrWhiteSpace($details.FormulaTextStyleNormalized)) {
            $suggestedAction = 'TextStyleNormalized'
        } elseif (-not [string]::IsNullOrWhiteSpace($details.FormulaStyleAutoSizeMathFamily)) {
            $suggestedAction = 'MathFamilyNormalized'
        }

        $items.Add([pscustomobject]@{
            File = if ($null -ne $identity) { $identity.displayName } else { $row.File }
            FilePath = if ($null -ne $identity) { $identity.key } elseif (-not [string]::IsNullOrWhiteSpace($fileKey)) { $fileKey } else { $row.File }
            FileRelativePath = if ($null -ne $identity) { $identity.relativePath } else { $row.File }
            Slide = $row.Slide
            Shape = $row.Shape
            FormulaText = $row.Details
            CandidateClass = $details.FormulaCandidateClass
            WhitelistCandidate = $details.FormulaWhitelistCandidate
            ConversionStatus = if (-not [string]::IsNullOrWhiteSpace($details.FormulaConversionPending)) { $details.FormulaConversionPending } else { $details.FormulaConversionSkipped }
            StyleStatus = if (-not [string]::IsNullOrWhiteSpace($details.FormulaTextStyleNormalized)) { $details.FormulaTextStyleNormalized } elseif (-not [string]::IsNullOrWhiteSpace($details.FormulaStyleAutoSizeMathFamily)) { $details.FormulaStyleAutoSizeMathFamily } elseif (-not [string]::IsNullOrWhiteSpace($details.FormulaTextStyleFailed)) { $details.FormulaTextStyleFailed } else { $details.FormulaStyleSkipped }
            SuggestedAction = $suggestedAction
        }) | Out-Null
    }

    if ($items.Count -eq 0) { return $null }

    $indexRoot = Join-Path $OutputRoot '10_复核索引'
    if (-not (Test-Path -LiteralPath $indexRoot)) { New-Item -ItemType Directory -Path $indexRoot -Force | Out-Null }
    $indexPath = Join-Path $indexRoot 'formula-review.csv'
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $csvLines = $items | ConvertTo-Csv -NoTypeInformation
    [System.IO.File]::WriteAllLines($indexPath, $csvLines, $utf8Bom)
    return $indexPath
}

function New-Manifest {
    param(
        [System.IO.FileInfo[]]$Files,
        [string]$InputFullPath,
        [string]$OutputRoot,
        [string]$ReportPath,
        [string]$Mode,
        [string]$FormulaProcessingMode,
        [bool]$FormulaProcessingModeExplicit,
        [bool]$FormulaWriteBackRequested,
        [bool]$IncludeReviewArtifacts,
        $ReportRows,
        $ContactSheets,
        $ReviewSheets,
        $SourceImageDirs,
        $BeforeAfterSheets,
        $ReviewPagePackages,
        $ReviewIndexes,
        [string]$FormulaReviewIndex,
        $IdentityMap
    )

    # One grouping pass replaces the old per-file full-table filter, which was
    # O(files x rows) with two reflective property lookups per row per file.
    $rowsByFileKey = @{}
    foreach ($row in $ReportRows) {
        $key = Get-ReportRowFileKey -Row $row
        if ([string]::IsNullOrEmpty($key)) { continue }
        $bucket = $rowsByFileKey[$key]
        if ($null -eq $bucket) {
            $bucket = [System.Collections.Generic.List[object]]::new()
            $rowsByFileKey[$key] = $bucket
        }
        $bucket.Add($row)
    }

    $items = foreach ($file in $Files) {
        $identity = $IdentityMap[$file.FullName]
        $safeName = $identity.safeStem
        $pptxPath = Join-Path $OutputRoot "01_交付物\$safeName.normalized$($file.Extension)"
        $pdfPath = Join-Path $OutputRoot "01_交付物\$safeName.normalized.pdf"
        $imageDir = Join-Path $OutputRoot ('04_页面图片\' + $safeName)
        $fileRowsBucket = $rowsByFileKey[$file.FullName]
        $fileRows = @($(if ($null -ne $fileRowsBucket) { $fileRowsBucket.ToArray() } else { @() }))
        $failed = @($fileRows | Where-Object { Test-IsFinalFailureIssue -Issue $_.Issue }).Count -gt 0
        $saved = Test-Path -LiteralPath $pptxPath
        $pdf = Test-Path -LiteralPath $pdfPath
        $pageImageCount = Get-PageImageCount -ImageDir $imageDir
        $images = ($pageImageCount -gt 0)
        $contactSheet = if ($null -ne $ContactSheets -and $ContactSheets.ContainsKey($file.FullName)) { $ContactSheets[$file.FullName] } else { $null }
        $reviewSheet = if ($null -ne $ReviewSheets -and $ReviewSheets.ContainsKey($file.FullName)) { $ReviewSheets[$file.FullName] } else { $null }
        $sourceImageDir = if ($null -ne $SourceImageDirs -and $SourceImageDirs.ContainsKey($file.FullName)) { $SourceImageDirs[$file.FullName] } else { $null }
        $beforeAfterSheet = if ($null -ne $BeforeAfterSheets -and $BeforeAfterSheets.ContainsKey($file.FullName)) { $BeforeAfterSheets[$file.FullName] } else { $null }
        $reviewPagePackage = if ($null -ne $ReviewPagePackages -and $ReviewPagePackages.ContainsKey($file.FullName)) { $ReviewPagePackages[$file.FullName] } else { $null }
        $reviewIndex = if ($null -ne $ReviewIndexes -and $ReviewIndexes.ContainsKey($file.FullName)) { $ReviewIndexes[$file.FullName] } else { $null }
        $reviewSlides = @(Get-ReviewSlideRecords -Rows $fileRows -ImageDir $imageDir -SourceImageDir $sourceImageDir)
        $normalizedPptxPath = if (Test-Path -LiteralPath $pptxPath) { $pptxPath } else { '' }
        $expectedSlides = Get-ExpectedSlideCount -Rows $fileRows -NormalizedPptxPath $normalizedPptxPath
        if ($null -eq $expectedSlides -and $IncludeReviewArtifacts) {
            # A valid normalization cache reports only SkippedUpToDate at
            # slide 0. Recover the count from the already validated contiguous
            # page set instead of treating a cache hit as an unknown deck.
            $cachedPageCount = @(Get-ChildItem -LiteralPath $imageDir -Filter 'page-*.png' -File -ErrorAction SilentlyContinue).Count
            if ($cachedPageCount -gt 0 -and (Test-PageImageSet -ImageDir $imageDir -ExpectedCount $cachedPageCount)) {
                $expectedSlides = $cachedPageCount
            }
        }
        $sourcePageImageCount = Get-PageImageCount -ImageDir $sourceImageDir
        $pdfPageCount = Get-PdfPageCount -PdfPath $pdfPath
        $pageImagesMatchExpected = if (-not $IncludeReviewArtifacts -or $Mode -eq 'CheckOnly') { $true } else { $null -ne $expectedSlides -and (Test-PageImageSet -ImageDir $imageDir -ExpectedCount ([int]$expectedSlides)) }
        $sourceImagesMatchExpected = if (-not $IncludeReviewArtifacts -or $Mode -eq 'CheckOnly') { $true } else { $null -ne $expectedSlides -and (Test-PageImageSet -ImageDir $sourceImageDir -ExpectedCount ([int]$expectedSlides)) }
        $status = if ($failed) { 'failed' } elseif ($Mode -eq 'CheckOnly') { 'checked' } elseif ($saved) { 'success' } else { 'unknown' }

            [pscustomobject]@{
                input = $file.FullName
                inputRelativePath = $identity.relativePath
                displayName = $identity.displayName
                outputStem = $safeName
            inputBytes = Get-FileLength -Path $file.FullName
            inputSha256 = Get-FileSha256OrNull -Path $file.FullName
            normalizedPptx = if ($saved) { $pptxPath } elseif ($Mode -eq 'CheckOnly') { $null } else { $pptxPath }
            normalizedPptxBytes = Get-FileLength -Path $pptxPath
            normalizedPptxSha256 = Get-FileSha256OrNull -Path $pptxPath
            pdf = if ($pdf) { $pdfPath } elseif ($Mode -in @('CheckOnly', 'SafeNormalize')) { $null } else { $pdfPath }
            pdfBytes = Get-FileLength -Path $pdfPath
            pdfSha256 = Get-FileSha256OrNull -Path $pdfPath
            pageImages = if ($images) { $imageDir } elseif ($Mode -eq 'CheckOnly' -or -not $IncludeReviewArtifacts) { $null } else { $imageDir }
            sourcePageImages = if ($IncludeReviewArtifacts) { $sourceImageDir } else { $null }
            contactSheet = $contactSheet
            reviewSheet = $reviewSheet
            beforeAfterSheet = $beforeAfterSheet
            reviewPagePackage = $reviewPagePackage
            reviewIndex = $reviewIndex
            reviewSlides = $reviewSlides
            inputMedia = Get-PptxMediaSummary -PptxPath $file.FullName
            normalizedMedia = Get-PptxMediaSummary -PptxPath $pptxPath
            validation = [pscustomobject]@{
                expectedSlides = $expectedSlides
                pageImageCount = $pageImageCount
                sourcePageImageCount = $sourcePageImageCount
                pdfPageCount = $pdfPageCount
                pageImagesMatchExpected = $pageImagesMatchExpected
                sourceImagesMatchExpected = $sourceImagesMatchExpected
                pdfPagesMatchExpected = ($Mode -notin @('NormalizeAndPdf', 'ForceRebuild') -or ($null -ne $expectedSlides -and $null -ne $pdfPageCount -and $pdfPageCount -eq $expectedSlides))
            }
            report = $ReportPath
            status = $status
            issues = @($fileRows | Group-Object Issue | ForEach-Object {
                [pscustomobject]@{ issue = $_.Name; count = $_.Count }
            })
        }
    }

    [pscustomobject]@{
        generatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        mode = $Mode
        formulaProcessing = [ordered]@{
            schemaVersion = [int]$script:FormulaProcessingConfig.schemaVersion
            requestedMode = if ($FormulaProcessingModeExplicit) { $FormulaProcessingMode } else { $null }
            effectiveMode = $FormulaProcessingMode
            defaultMode = [string]$script:FormulaProcessingConfig.defaultMode
            writeBackRequested = $FormulaWriteBackRequested
            writeBackAllowedByDefault = [bool]$script:FormulaProcessingConfig.writeBackEnabled
            imageFormulaWriteBackAllowedByDefault = [bool]$script:FormulaProcessingConfig.imageFormulaWriteBackEnabled
            modelInferenceAllowedByDefault = [bool]$script:FormulaProcessingConfig.modelInferenceEnabled
            actualWriteBack = $false
            scope = if ($FormulaWriteBackRequested) { 'ExplicitFormulaWhitelistPathOnly' } else { 'NoFormulaWriteBack' }
            note = 'Mode selection is a policy receipt. Formula writes still require the separate explicit switch and downstream gates.'
        }
        source = $InputFullPath
        output = $OutputRoot
        report = $ReportPath
        reviewArtifactsEnabled = $IncludeReviewArtifacts
        fullChainEnabled = $false
        fullChainDefinition = @('Normalize', 'BrandRefresh', 'HighlightBox', 'FinalPdf')
        fullChainStatus = 'NotRequested'
        fullChainFailures = @()
        formulaReviewIndex = $FormulaReviewIndex
        files = @($items)
    }
}

function Get-FullChainDeliveryFailures {
    param($Manifest)

    if (-not [bool](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainEnabled' -DefaultValue $false)) {
        return @()
    }

    $failures = New-Object System.Collections.Generic.List[string]
    $manifestFiles = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'files' -DefaultValue @()))
    $chain = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null
    if ($null -eq $chain) {
        return @('FullChain: brand/highlight stage receipt is missing.')
    }
    if (-not [bool](Get-ObjectPropertyValue -Object $chain -PropertyName 'runBrand' -DefaultValue $false)) {
        $failures.Add('FullChain: brand refresh stage was not enabled.') | Out-Null
    }
    if (-not [bool](Get-ObjectPropertyValue -Object $chain -PropertyName 'runHighlight' -DefaultValue $false)) {
        $failures.Add('FullChain: highlight-box stage was not enabled.') | Out-Null
    }

    $chainFiles = @((Get-ObjectPropertyValue -Object $chain -PropertyName 'files' -DefaultValue @()))
    if ($chainFiles.Count -ne $manifestFiles.Count) {
        $failures.Add("FullChain: stage receipts cover $($chainFiles.Count) of $($manifestFiles.Count) input file(s).") | Out-Null
    }

    foreach ($file in $manifestFiles) {
        $name = [string](Get-ObjectPropertyValue -Object $file -PropertyName 'displayName' -DefaultValue (Get-ObjectPropertyValue -Object $file -PropertyName 'input' -DefaultValue 'input'))
        $inputPath = [string](Get-ObjectPropertyValue -Object $file -PropertyName 'input' -DefaultValue '')
        $records = @($chainFiles | Where-Object { [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq $inputPath })
        if ($records.Count -ne 1) {
            $failures.Add("${name}: FullChain stage receipt count is $($records.Count); expected exactly one.") | Out-Null
            continue
        }
        $record = $records[0]
        if ([string](Get-ObjectPropertyValue -Object $record -PropertyName 'status' -DefaultValue '') -ne 'Completed') {
            $failures.Add("${name}: FullChain stage status is $((Get-ObjectPropertyValue -Object $record -PropertyName 'status' -DefaultValue 'Missing')).") | Out-Null
        }

        $requiredArtifacts = @(
            @{ Property = 'normalizedPptx'; Label = 'normalized PPTX'; HashProperty = 'normalizedPptxSha256'; File = $file },
            @{ Property = 'brandSourcePptx'; Label = 'brand-stage input'; HashProperty = 'brandSourcePptxSha256'; File = $record },
            @{ Property = 'brandPptx'; Label = 'brand-refresh PPTX'; HashProperty = 'brandPptxSha256'; File = $record },
            @{ Property = 'highlightSourcePptx'; Label = 'highlight-box stage input'; HashProperty = 'highlightSourcePptxSha256'; File = $record },
            @{ Property = 'highlightPptx'; Label = 'highlight-box PPTX'; HashProperty = 'highlightPptxSha256'; File = $record },
            @{ Property = 'finalPptx'; Label = 'final PPTX'; HashProperty = 'finalPptxSha256'; File = $record },
            @{ Property = 'finalPdf'; Label = 'final PDF'; HashProperty = 'finalPdfSha256'; File = $record }
        )
        foreach ($artifact in $requiredArtifacts) {
            $path = [string](Get-ObjectPropertyValue -Object $artifact.File -PropertyName $artifact.Property -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($path) -or -not (Test-Path -LiteralPath $path -PathType Leaf)) {
                $failures.Add("${name}: FullChain $($artifact.Label) is missing.") | Out-Null
                continue
            }
            if ((Get-Item -LiteralPath $path).Length -le 0) {
                $failures.Add("${name}: FullChain $($artifact.Label) is empty.") | Out-Null
                continue
            }
            $expectedHash = [string](Get-ObjectPropertyValue -Object $artifact.File -PropertyName $artifact.HashProperty -DefaultValue '')
            $actualHash = Get-FileSha256OrNull -Path $path
            if ([string]::IsNullOrWhiteSpace($expectedHash) -or $actualHash -cne $expectedHash) {
                $failures.Add("${name}: FullChain $($artifact.Label) hash is missing or changed.") | Out-Null
            }
        }

        $highlightPath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'highlightPptx' -DefaultValue '')
        $brandSourcePath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'brandSourcePptx' -DefaultValue '')
        $normalizedPath = [string](Get-ObjectPropertyValue -Object $file -PropertyName 'normalizedPptx' -DefaultValue '')
        $visualFixes = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'visualAuditArtifacts' -DefaultValue @()) | Where-Object {
            [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq $inputPath -and
            [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'fixedPptx' -DefaultValue '') -eq $brandSourcePath
        })
        if ($brandSourcePath -cne $normalizedPath -and $visualFixes.Count -ne 1) {
            $failures.Add("${name}: brand refresh input is neither the normalized PPTX nor a recorded visual-fix copy.") | Out-Null
        }
        $highlightSourcePath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'highlightSourcePptx' -DefaultValue '')
        $brandOutputPath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'brandPptx' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($brandOutputPath) -or $highlightSourcePath -cne $brandOutputPath) {
            $failures.Add("${name}: highlight-box stage did not consume the brand-refresh output.") | Out-Null
        }
        $finalPptxPath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'finalPptx' -DefaultValue '')
        # A promoted formula stage output legitimately replaces the highlight-box
        # copy as the chain final; the highlight output must then be the recorded
        # pre-formula final (promotedPreFormulaFinalPptx), which is exactly what
        # the promotion rebind consumed. Without the promotion the original
        # identity contract holds unchanged.
        $promotedFrom = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'promotedPreFormulaFinalPptx' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($highlightPath) -or ($finalPptxPath -cne $highlightPath -and $promotedFrom -cne $highlightPath)) {
            $failures.Add("${name}: final PPTX is not the highlight-box stage output.") | Out-Null
        }
        $expectedFinalPresentation = Join-Path (Split-Path -Parent $finalPptxPath) ([System.IO.Path]::GetFileName($inputPath))
        if ($finalPptxPath -cne $expectedFinalPresentation) {
            $failures.Add("${name}: final PPTX is not the same-name delivery PPTX.") | Out-Null
        }
        if (-not (Test-PptxFileSignature -Path $finalPptxPath)) {
            $failures.Add("${name}: final PPTX is not a readable presentation.") | Out-Null
        }

        $finalPdfPath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'finalPdf' -DefaultValue '')
        $manifestPdfPath = [string](Get-ObjectPropertyValue -Object $file -PropertyName 'pdf' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($finalPdfPath) -or $manifestPdfPath -cne $finalPdfPath) {
            $failures.Add("${name}: manifest PDF is not bound to the final-chain PDF.") | Out-Null
        }
        $inputStem = [System.IO.Path]::GetFileNameWithoutExtension($inputPath)
        $expectedPdfPath = Join-Path (Split-Path -Parent $finalPdfPath) ($inputStem + '.pdf')
        if ([string]::IsNullOrWhiteSpace($finalPdfPath) -or $finalPdfPath -ine $expectedPdfPath) {
            $failures.Add("${name}: final-chain PDF is not the same-stem delivery PDF.") | Out-Null
        }
        if (-not (Test-PdfFileSignature -Path $finalPdfPath)) {
            $failures.Add("${name}: final-chain PDF signature is missing or invalid.") | Out-Null
        }
        $manifestPdfHash = [string](Get-ObjectPropertyValue -Object $file -PropertyName 'pdfSha256' -DefaultValue '')
        $chainPdfHash = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'finalPdfSha256' -DefaultValue '')
        if ([string]::IsNullOrWhiteSpace($manifestPdfHash) -or $manifestPdfHash -cne $chainPdfHash) {
            $failures.Add("${name}: manifest PDF hash is not bound to the final-chain PDF.") | Out-Null
        }
        $expectedSlides = Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $file -PropertyName 'validation' -DefaultValue $null) -PropertyName 'expectedSlides' -DefaultValue $null
        $finalPdfPages = Get-ObjectPropertyValue -Object $record -PropertyName 'finalPdfPageCount' -DefaultValue $null
        if ($null -eq $expectedSlides -or [int]$expectedSlides -le 0 -or $null -eq $finalPdfPages -or [int]$finalPdfPages -ne [int]$expectedSlides) {
            $failures.Add("${name}: final-chain PDF page count is missing or mismatched.") | Out-Null
        }
        $validation = Get-ObjectPropertyValue -Object $file -PropertyName 'validation' -DefaultValue $null
        if ($null -eq $validation -or -not [bool](Get-ObjectPropertyValue -Object $validation -PropertyName 'pdfPagesMatchExpected' -DefaultValue $false)) {
            $failures.Add("${name}: final-chain PDF page-count validation did not pass.") | Out-Null
        }
        $finalVisuals = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'finalVisualAuditArtifacts' -DefaultValue @()) | Where-Object {
            [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq $inputPath
        })
        if ($finalVisuals.Count -ne 1) {
            $failures.Add("${name}: final visual audit receipt count is $($finalVisuals.Count); expected exactly one.") | Out-Null
        } else {
            $finalVisual = $finalVisuals[0]
            $finalVisualStatus = [string](Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'status' -DefaultValue '')
            if ($finalVisualStatus -ne 'Completed') {
                $failures.Add("${name}: final visual audit status is $finalVisualStatus.") | Out-Null
            }
            $auditStatus = [string](Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'visualAuditStatus' -DefaultValue '')
            if ($auditStatus -notin @('Passed', 'NeedsReview', 'NeedsReviewNoNormalizedBaseline')) {
                $failures.Add("${name}: final visual audit is $auditStatus.") | Out-Null
            }
            if (-not [bool](Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'ruleAuditEnabled' -DefaultValue $false)) {
                $failures.Add("${name}: final pages have not been checked against the rule audit baseline.") | Out-Null
            }
            $finalVisualPath = [string](Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'finalPptx' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($finalVisualPath) -or $finalVisualPath -cne $finalPptxPath) {
                $failures.Add("${name}: final visual audit is not bound to the final PPTX.") | Out-Null
            }
            $finalVisualHash = [string](Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'finalPptxSha256' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($finalVisualHash) -or $finalVisualHash -cne (Get-FileSha256OrNull -Path $finalPptxPath)) {
                $failures.Add("${name}: final visual audit source hash is missing or changed.") | Out-Null
            }
            $pages = Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'finalPageCount' -DefaultValue 0
            if ($null -eq $expectedSlides -or [int]$pages -ne [int]$expectedSlides) {
                $failures.Add("${name}: final visual audit page count is missing or mismatched.") | Out-Null
            }
            $newErrors = [int](Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'newErrorCount' -DefaultValue 0)
            $newWarnings = [int](Get-ObjectPropertyValue -Object $finalVisual -PropertyName 'newWarningCount' -DefaultValue 0)
            if ($newErrors -gt 0 -or $newWarnings -gt 0) {
                $failures.Add("${name}: final visual audit introduced $newErrors error(s) and $newWarnings warning(s).") | Out-Null
            }
        }
    }

    return @($failures.ToArray() | Select-Object -Unique)
}

function Write-Summary {
    param(
        [string]$Path,
        [string]$Mode,
        [string]$InputFullPath,
        [string]$OutputRoot,
        [string]$ReportPath,
        [string]$ManifestPath,
        [System.IO.FileInfo[]]$Files,
        [bool]$IncludeReviewArtifacts,
        $Rows,
        $Manifest
    )

    # Precomputed once so the ~30 summary count lines below are O(1) lookups
    # instead of one full-table scan each.
    $rowIssueIndex = @{}
    foreach ($row in $Rows) {
        $issueName = [string]$row.Issue
        $rowIssueIndex[$issueName] = 1 + $(if ($rowIssueIndex.ContainsKey($issueName)) { [int]$rowIssueIndex[$issueName] } else { 0 })
    }

    $reviewItems = @(Get-ReviewSlides -Rows $Rows)
    $manifestFiles = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'files' -DefaultValue @()))
    $visualAuditItems = @()
    if ($null -ne $Manifest -and ($Manifest.PSObject.Properties.Name -contains 'visualAuditArtifacts')) {
        $visualAuditItems = @($Manifest.visualAuditArtifacts)
    }
    $formulaOmmlArtifacts = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaOmmlArtifacts' -DefaultValue $null
    $formulaOmmlVisualAuditEnabled = [bool](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaOmmlVisualAuditEnabled' -DefaultValue $false)
    $formulaOmmlFiles = @(Get-FormulaOmmlFiles -FormulaOmmlArtifacts $formulaOmmlArtifacts)
    $successCount = @($manifestFiles | Where-Object { $_.status -eq 'success' -or $_.status -eq 'checked' }).Count
    $failedCount = @($manifestFiles | Where-Object { $_.status -eq 'failed' }).Count
    $invariantGate = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'invariantGate' -DefaultValue $null
    $invariantBlockedCount = [int](Get-ObjectPropertyValue -Object $invariantGate -PropertyName 'blockedCount' -DefaultValue 0)
    $aiVisualReview = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'aiVisualReview' -DefaultValue $null
    $aiVisualReviewStatus = [string](Get-ObjectPropertyValue -Object $aiVisualReview -PropertyName 'status' -DefaultValue 'NotPrepared')
    $deliveryStatus = [string](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'deliveryStatus' -DefaultValue 'Pending')
    $configuredFontsAvailableCount = Get-IssueCount -Index $rowIssueIndex -Issue 'ConfiguredFontsAvailable'
    $configuredFontsMissingCount = Get-IssueCount -Index $rowIssueIndex -Issue 'ConfiguredFontsMissing'
    $configuredFontCheckUnavailableCount = Get-IssueCount -Index $rowIssueIndex -Issue 'ConfiguredFontCheckUnavailable'
    $slideAspect16By9Count = Get-IssueCount -Index $rowIssueIndex -Issue 'SlideAspectRatio16By9'
    $slideAspectMismatchCount = Get-IssueCount -Index $rowIssueIndex -Issue 'SlideAspectRatioMismatch'
    $slideAspectCheckUnavailableCount = Get-IssueCount -Index $rowIssueIndex -Issue 'SlideAspectRatioCheckUnavailable'
    $pdfCount = @($manifestFiles | Where-Object { -not [string]::IsNullOrWhiteSpace($_.pdf) -and (Test-Path -LiteralPath $_.pdf) }).Count
    $visualAuditCount = @($visualAuditItems | Where-Object { (Get-ObjectPropertyValue -Object $_ -PropertyName 'visualAuditStatus' -DefaultValue '') -eq 'Completed' }).Count
    $visualAuditFailedCount = @($visualAuditItems | Where-Object { (Get-ObjectPropertyValue -Object $_ -PropertyName 'visualAuditStatus' -DefaultValue '') -eq 'Failed' }).Count
    $visualAuditErrorCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'visualAuditErrorCount'
    $visualAuditWarningCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'visualAuditWarningCount'
    $visualConfirmationGatePassedCount = @($visualAuditItems | Where-Object { (Get-ObjectPropertyValue -Object $_ -PropertyName 'visualConfirmationGateStatus' -DefaultValue '') -eq 'Passed' }).Count
    $visualConfirmationNeedsReviewCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'visualConfirmationNeedsReviewCount'
    $visualConfirmationFailedCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'visualConfirmationFailedCount'
    $visualFixedCount = @($visualAuditItems | Where-Object {
        $fixed = Get-ObjectPropertyValue -Object $_ -PropertyName 'fixedPptx' -DefaultValue ''
        -not [string]::IsNullOrWhiteSpace($fixed) -and (Test-Path -LiteralPath $fixed)
    }).Count
    $fixedVisualAuditErrorCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'fixedVisualAuditErrorCount'
    $fixedVisualAuditWarningCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'fixedVisualAuditWarningCount'
    $fixedVisualConfirmationGatePassedCount = @($visualAuditItems | Where-Object { (Get-ObjectPropertyValue -Object $_ -PropertyName 'fixedVisualConfirmationGateStatus' -DefaultValue '') -eq 'Passed' }).Count
    $fixedVisualConfirmationNeedsReviewCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'fixedVisualConfirmationNeedsReviewCount'
    $fixedVisualConfirmationFailedCount = Get-VisualArtifactCountSum -Items $visualAuditItems -PropertyName 'fixedVisualConfirmationFailedCount'
    $formulaOmmlCopyCount = @($formulaOmmlFiles | Where-Object {
        $outputPptx = Get-ObjectPropertyValue -Object $_ -PropertyName 'outputPptx' -DefaultValue ''
        -not [string]::IsNullOrWhiteSpace($outputPptx) -and (Test-Path -LiteralPath $outputPptx)
    }).Count
    $formulaOmmlInsertedCount = Get-VisualArtifactCountSum -Items $formulaOmmlFiles -PropertyName 'insertedCount'
    $formulaOmmlApplyIssueCount = Get-VisualArtifactCountSum -Items $formulaOmmlFiles -PropertyName 'applyIssueCount'
    $formulaOmmlOpenXmlErrorCount = Get-VisualArtifactCountSum -Items $formulaOmmlFiles -PropertyName 'openXmlErrorCount'
    $formulaOmmlVisualErrorCount = Get-VisualArtifactCountSum -Items $formulaOmmlFiles -PropertyName 'visualAuditErrorCount'
    $formulaOmmlVisualWarningCount = Get-VisualArtifactCountSum -Items $formulaOmmlFiles -PropertyName 'visualAuditWarningCount'
    $formulaOmmlVisualConfirmationFailedCount = Get-VisualArtifactCountSum -Items $formulaOmmlFiles -PropertyName 'visualConfirmationFailedCount'
    $formulaOmmlVisualConfirmationNeedsReviewCount = Get-VisualArtifactCountSum -Items $formulaOmmlFiles -PropertyName 'visualConfirmationNeedsReviewCount'
    $formulaOmmlGatePassedCount = @($formulaOmmlFiles | Where-Object { (Get-ObjectPropertyValue -Object $_ -PropertyName 'automationGateStatus' -DefaultValue '') -eq 'Passed' }).Count
    $formulaOmmlGateFailedCount = @($formulaOmmlFiles | Where-Object { (Get-ObjectPropertyValue -Object $_ -PropertyName 'automationGateStatus' -DefaultValue '') -eq 'Failed' }).Count
    $imageCount = if ($IncludeReviewArtifacts) { @($manifestFiles | Where-Object { $null -ne $_.validation -and $_.validation.pageImageCount -gt 0 }).Count } else { 0 }
    $sourceImageCount = if ($IncludeReviewArtifacts) { @($manifestFiles | Where-Object { $null -ne $_.validation -and $_.validation.sourcePageImageCount -gt 0 }).Count } else { 0 }
    $contactSheetCount = if ($IncludeReviewArtifacts) { @($manifestFiles | Where-Object { -not [string]::IsNullOrWhiteSpace($_.contactSheet) -and (Test-Path -LiteralPath $_.contactSheet) }).Count } else { 0 }
    $reviewSheetCount = if ($IncludeReviewArtifacts) { @($manifestFiles | Where-Object { -not [string]::IsNullOrWhiteSpace($_.reviewSheet) -and (Test-Path -LiteralPath $_.reviewSheet) }).Count } else { 0 }
    $beforeAfterSheetCount = if ($IncludeReviewArtifacts) { @($manifestFiles | Where-Object { -not [string]::IsNullOrWhiteSpace($_.beforeAfterSheet) -and (Test-Path -LiteralPath $_.beforeAfterSheet) }).Count } else { 0 }
    $reviewPagePackageCount = if ($IncludeReviewArtifacts) { @($manifestFiles | Where-Object { -not [string]::IsNullOrWhiteSpace($_.reviewPagePackage) -and (Test-Path -LiteralPath $_.reviewPagePackage) }).Count } else { 0 }
    $reviewIndexCount = if ($IncludeReviewArtifacts) { @($manifestFiles | Where-Object { -not [string]::IsNullOrWhiteSpace($_.reviewIndex) -and (Test-Path -LiteralPath $_.reviewIndex) }).Count } else { 0 }
        $formulaReviewIndexValue = [string](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaReviewIndex' -DefaultValue '')
        $formulaReviewIndex = if (-not [string]::IsNullOrWhiteSpace($formulaReviewIndexValue) -and (Test-Path -LiteralPath $formulaReviewIndexValue)) { $formulaReviewIndexValue } else { $null }
    $formulaReviewCount = if ($null -ne $formulaReviewIndex) { @((Import-Csv -LiteralPath $formulaReviewIndex -Encoding UTF8)).Count } else { 0 }
    $formulaWhitelistSuggestionArtifacts = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaWhitelistSuggestionArtifacts' -DefaultValue $null
    $formulaWhitelistSuggestionStatus = Get-ObjectPropertyValue -Object $formulaWhitelistSuggestionArtifacts -PropertyName 'status' -DefaultValue ''
    $formulaWhitelistSuggestionCsv = Get-ObjectPropertyValue -Object $formulaWhitelistSuggestionArtifacts -PropertyName 'suggestionCsv' -DefaultValue $null
    $formulaWhitelistPromoteCount = Get-ObjectPropertyValue -Object $formulaWhitelistSuggestionArtifacts -PropertyName 'promoteCandidateCount' -DefaultValue 0
    $formulaWhitelistReviewCount = Get-ObjectPropertyValue -Object $formulaWhitelistSuggestionArtifacts -PropertyName 'reviewCandidateCount' -DefaultValue 0
    $formulaWhitelistSubscriptOnlyCount = Get-ObjectPropertyValue -Object $formulaWhitelistSuggestionArtifacts -PropertyName 'reviewSubscriptOnlyCount' -DefaultValue 0
    $reviewSlideCount = @($manifestFiles | ForEach-Object { @($_.reviewSlides).Count } | Measure-Object -Sum).Sum
    $highVisualDeltaCount = if ($IncludeReviewArtifacts) { @($manifestFiles | ForEach-Object { @($_.reviewSlides) } | Where-Object { $null -ne $_.visualDeltaPercent -and $_.visualDeltaPercent -ge 8 }).Count } else { 0 }
    $visuallyBlankCount = if ($IncludeReviewArtifacts) { @($manifestFiles | ForEach-Object { @($_.reviewSlides) } | Where-Object { $_.isVisuallyBlank }).Count } else { 0 }
    $validationMismatchCount = @(
        $manifestFiles |
            Where-Object {
                $null -ne $_.validation -and (
                    -not $_.validation.pageImagesMatchExpected -or
                    -not $_.validation.sourceImagesMatchExpected -or
                    -not $_.validation.pdfPagesMatchExpected
                )
            }
    ).Count

    $lines = New-Object System.Collections.Generic.List[string]
    $exportsPdf = $Mode -notin @('CheckOnly', 'SafeNormalize')
    $lines.Add('# 物理 PPT 处理结果总览')
    $lines.Add('')
    $lines.Add("- 生成时间：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    $lines.Add("- 模式：$Mode")
    $writeEngineLabel = [string](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'writeEngine' -DefaultValue 'LegacyCom')
    $lines.Add("- 写回引擎：$writeEngineLabel")
    $formulaProcessing = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaProcessing' -DefaultValue $null
    if ($null -ne $formulaProcessing) {
        $lines.Add("- 公式处理模式：$(Get-ObjectPropertyValue -Object $formulaProcessing -PropertyName 'effectiveMode' -DefaultValue 'Unknown')")
        $lines.Add("- 公式写回请求：$(Get-ObjectPropertyValue -Object $formulaProcessing -PropertyName 'writeBackRequested' -DefaultValue $false)")
        $lines.Add("- 公式写回范围：$(Get-ObjectPropertyValue -Object $formulaProcessing -PropertyName 'scope' -DefaultValue 'Unknown')")
    }
    $lines.Add("- 输入：$InputFullPath")
    $lines.Add("- 输出目录：$OutputRoot")
    $lines.Add("- 报告：$ReportPath")
    $lines.Add("- 结构化清单：$ManifestPath")
    $lines.Add("- 复核方式：必要时打开生成的 PPTX 全文件复核")
    $lines.Add('')
    $lines.Add('## 处理概况')
    $lines.Add('')
    $lines.Add("- 文件数：$(@($Files).Count)")
    $lines.Add("- 成功/已检查：$successCount")
    $lines.Add("- 失败：$failedCount")
    $lines.Add("- 不可变属性门禁阻断：$invariantBlockedCount")
    $invariantReviewCount = 0
    foreach ($invariantFile in @((Get-ObjectPropertyValue -Object $invariantGate -PropertyName 'files' -DefaultValue @()))) {
        $invariantReviewCount += [int](Get-ObjectPropertyValue -Object $invariantFile -PropertyName 'needsReviewCount' -DefaultValue 0)
    }
    $lines.Add("- 不可变属性未读全待审项：$invariantReviewCount")
    $finalBehaviorEvidence = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'finalTeachingBehaviorGate' -DefaultValue $null
    if ($null -ne $finalBehaviorEvidence) {
        $finalBehaviorFiles = @($finalBehaviorEvidence.files)
        $finalBehaviorPassed = @($finalBehaviorFiles | Where-Object { $_.passed }).Count
        $lines.Add("- 最终副本教学行为检查通过/总数：$finalBehaviorPassed / $($finalBehaviorFiles.Count)（页序、隐藏、动画与换片；不代表版式验收）")
    }
    $pptKitLintEvidence = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'pptKitFinalLint' -DefaultValue $null
    if ($null -ne $pptKitLintEvidence) {
        $pkFiles = @($pptKitLintEvidence.files)
        $pkZeroViol = @($pkFiles | Where-Object { $_.status -eq 'Completed' -and [int]$_.violatedRules -eq 0 }).Count
        $pkViolTotal = (@($pkFiles | Measure-Object -Property violatedRules -Sum).Sum)
        $pkIndetTotal = (@($pkFiles | Measure-Object -Property indeterminateRules -Sum).Sum)
        $lines.Add("- PptKit 终态规则合规审计（五态）：零违规文件 $pkZeroViol / $($pkFiles.Count)（总违规规则数=$pkViolTotal，无法判定/需人工规则数=$pkIndetTotal）")
    }
    $lines.Add("- 宿主 AI 视觉门禁：$aiVisualReviewStatus")
    $lines.Add("- 交付状态：$deliveryStatus")
    $fullChainEnabled = [bool](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainEnabled' -DefaultValue $false)
    $fullChainStatus = [string](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainStatus' -DefaultValue 'NotRequested')
    if ($fullChainEnabled) {
        $fullChainFailures = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainFailures' -DefaultValue @()))
        $lines.Add("- 全链一键状态：$fullChainStatus；失败项：$($fullChainFailures.Count)")
        $lines.Add('- 全链定义：规范化 → 品牌刷新 → 强调框统一 → 从最终强调框副本导出并验证 PDF')
        $finalVisualItems = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'finalVisualAuditArtifacts' -DefaultValue @()))
        if ($finalVisualItems.Count -gt 0) {
            $finalRenderedCount = @($finalVisualItems | Where-Object { [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'status' -DefaultValue '') -eq 'Completed' }).Count
            $finalRuleAuditedCount = @($finalVisualItems | Where-Object {
                [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'visualAuditStatus' -DefaultValue '') -in @('Passed', 'NeedsReview') -and
                [int](Get-ObjectPropertyValue -Object $_ -PropertyName 'newErrorCount' -DefaultValue 0) -eq 0 -and
                [int](Get-ObjectPropertyValue -Object $_ -PropertyName 'newWarningCount' -DefaultValue 0) -eq 0
            }).Count
            $finalReviewCount = @($finalVisualItems | Where-Object { [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'visualAuditStatus' -DefaultValue '') -in @('NeedsReview', 'NeedsReviewNoNormalizedBaseline') }).Count
            $finalNewErrorCount = Get-VisualArtifactCountSum -Items $finalVisualItems -PropertyName 'newErrorCount'
            $finalNewWarningCount = Get-VisualArtifactCountSum -Items $finalVisualItems -PropertyName 'newWarningCount'
            $lines.Add("- 全链最终逐页渲染：$finalRenderedCount / $($finalVisualItems.Count)；规则审计且相对规范化无新增问题：$finalRuleAuditedCount / $($finalVisualItems.Count)；待人工复核：$finalReviewCount；新增错误/警告：$finalNewErrorCount / $finalNewWarningCount")
            if ($finalRuleAuditedCount -ne $finalVisualItems.Count) {
                $lines.Add('- 全链视觉验收：未完成全部最终副本的规则审计')
            } else {
                $lines.Add('- 全链视觉验收：最终交付 PPTX 已完成渲染、边界规则审计和规范化基线差异门禁')
            }
        } else {
            $lines.Add('- 全链视觉验收：需检查最终 PPTX/PDF')
        }
    } else {
        $lines.Add('- 全链一键状态：NotRequested（本次没有请求全部样式阶段）')
    }
    $lines.Add("- 配置字体可用/缺失/检查不可用：$configuredFontsAvailableCount / $configuredFontsMissingCount / $configuredFontCheckUnavailableCount（缺失或不可用意味着存在字体回退风险）")
    $lines.Add("- 16:9 课件画布通过/非 16:9/检查不可用：$slideAspect16By9Count / $slideAspectMismatchCount / $slideAspectCheckUnavailableCount（非 16:9 仅报告，不自动缩放画布）")
    if ($exportsPdf) {
        $lines.Add("- 已导出 PDF：$pdfCount")
    } else {
        $lines.Add("- PDF 导出：已跳过")
    }
    if ($IncludeReviewArtifacts) {
        $lines.Add("- 已导出页面图片目录：$imageCount")
        $lines.Add("- 已导出原始页面图片目录：$sourceImageCount")
    }
    if ($visualAuditItems.Count -gt 0) {
        $lines.Add("- 视觉审查完成/失败：$visualAuditCount / $visualAuditFailedCount")
        $lines.Add("- 视觉审查错误/警告：$visualAuditErrorCount / $visualAuditWarningCount")
        $lines.Add("- 视觉自动确认通过/需复核/失败：$visualConfirmationGatePassedCount / $visualConfirmationNeedsReviewCount / $visualConfirmationFailedCount")
        if ($visualFixedCount -gt 0) {
            $lines.Add("- 已生成视觉修复副本：$visualFixedCount")
            $lines.Add("- 修复后视觉审查错误/警告：$fixedVisualAuditErrorCount / $fixedVisualAuditWarningCount")
            $lines.Add("- 修复后视觉自动确认通过/需复核/失败：$fixedVisualConfirmationGatePassedCount / $fixedVisualConfirmationNeedsReviewCount / $fixedVisualConfirmationFailedCount")
        }
    }
    $finalVisualItemsForStructure = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'finalVisualAuditArtifacts' -DefaultValue @()))
    if ($finalVisualItemsForStructure.Count -gt 0) {
        $lines.Add('- `17_全链最终审查/`：从全链最终 PPTX 副本导出的逐页 PNG；启用深度审查时包含规则审计与规范化基线差异确认')
    }
    # Carrier audit line: the delivery-facing quantification of what was NOT
    # converted. Locked text format (see gate probe) — oleEquation > 0 must be
    # visible here in every delivery, declared or not.
    $carrierAuditItems = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaCarrierAudit' -DefaultValue @()))
    if ($carrierAuditItems.Count -gt 0) {
        $carrierNativeTotal = 0
        $carrierOleTotal = 0
        $carrierOlePages = New-Object System.Collections.Generic.List[string]
        $carrierAuditFailedDecks = 0
        foreach ($carrierItem in $carrierAuditItems) {
            if ([string](Get-ObjectPropertyValue -Object $carrierItem -PropertyName 'status' -DefaultValue '') -ne 'Completed') { $carrierAuditFailedDecks++; continue }
            $carrierNativeTotal += [int](Get-ObjectPropertyValue -Object $carrierItem -PropertyName 'nativeOfficeMath' -DefaultValue 0)
            $itemOleCount = [int](Get-ObjectPropertyValue -Object $carrierItem -PropertyName 'oleEquation' -DefaultValue 0)
            $carrierOleTotal += $itemOleCount
            if ($itemOleCount -gt 0) {
                $carrierOlePages.Add(($(Get-ObjectPropertyValue -Object $carrierItem -PropertyName 'oleBySlide' -DefaultValue (@{})).GetEnumerator() | ForEach-Object { "p$($_.Key)=$($_.Value)" }) -join ',') | Out-Null
            }
        }
        $carrierNote = if ($carrierOleTotal -gt 0 -and $AllowOleFormulaCarriers) { '；已声明保留（-AllowOleFormulaCarriers）' } elseif ($carrierOleTotal -gt 0) { '；未声明保留即全链失败' } else { '' }
        $carrierPagesText = if ($carrierOlePages.Count -gt 0) { '（' + ($carrierOlePages.ToArray() -join '；') + '）' } else { '' }
        $lines.Add("- 公式载体审计（交付件）：原生 oMath=$carrierNativeTotal，OLE 公式=$carrierOleTotal$carrierPagesText$carrierNote")
        if ($carrierAuditFailedDecks -gt 0) {
            $lines.Add("- 公式载体审计失败：$carrierAuditFailedDecks 个文件（见 manifest.formulaCarrierAudit[].error）")
        }
    }
    if ($null -ne $formulaOmmlArtifacts) {
        $candidateStatus = Get-ObjectPropertyValue -Object $formulaOmmlArtifacts -PropertyName 'candidateStatus' -DefaultValue ''
        $candidateCount = Get-ObjectPropertyValue -Object $formulaOmmlArtifacts -PropertyName 'candidateCount' -DefaultValue 0
        $generatedCandidateCount = Get-ObjectPropertyValue -Object $formulaOmmlArtifacts -PropertyName 'generatedCandidateCount' -DefaultValue 0
        $lines.Add("- OMML 候选生成：$candidateStatus，$generatedCandidateCount / $candidateCount")
        $lines.Add("- 已生成可编辑公式副本：$formulaOmmlCopyCount")
        $lines.Add("- 已写入 OMML 公式（文本白名单载体；OLE 载体走独立公式批次）：$formulaOmmlInsertedCount")
        $lines.Add("- OMML 写入需复核项：$formulaOmmlApplyIssueCount")
        $lines.Add("- OMML Open XML 错误：$formulaOmmlOpenXmlErrorCount")
        if ($formulaOmmlVisualAuditEnabled) {
            $lines.Add("- OMML 副本视觉审查错误/警告：$formulaOmmlVisualErrorCount / $formulaOmmlVisualWarningCount")
            $lines.Add("- OMML 副本视觉自动确认需复核/失败：$formulaOmmlVisualConfirmationNeedsReviewCount / $formulaOmmlVisualConfirmationFailedCount")
        } else {
            $lines.Add("- OMML 副本视觉审查：已跳过（快速公式闭环）")
        }
        $lines.Add("- OMML 自动门禁通过/失败：$formulaOmmlGatePassedCount / $formulaOmmlGateFailedCount")
        $promotionReceipt = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaOmmlPromotion' -DefaultValue $null
        if ($null -ne $promotionReceipt) {
            $promotedCount = [int](Get-ObjectPropertyValue -Object $promotionReceipt -PropertyName 'promoted' -DefaultValue 0)
            $consideredCount = [int](Get-ObjectPropertyValue -Object $promotionReceipt -PropertyName 'considered' -DefaultValue 0)
            if ([bool](Get-ObjectPropertyValue -Object $promotionReceipt -PropertyName 'enabled' -DefaultValue $false)) {
                $lines.Add("- 公式写回进入交付件：${promotedCount} / ${consideredCount}（Passed 门禁的转换副本已回绑链 final，01_交付物 即转换后字节）")
            } else {
                $lines.Add("- 公式写回进入交付件：0 / ${consideredCount}（无品牌/强调框链，转换副本仅存 14_公式OMML副本）")
            }
            foreach ($promotionReason in @((Get-ObjectPropertyValue -Object $promotionReceipt -PropertyName 'reasons' -DefaultValue @()))) {
                $lines.Add("- 公式写回未晋升：$promotionReason")
            }
        }
    }
    $lines.Add("- 疑似公式：$(Get-IssueCount -Index $rowIssueIndex -Issue 'FormulaCandidate')")
    $lines.Add("- 已归一低风险文本公式：$(Get-IssueCount -Index $rowIssueIndex -Issue 'FormulaTextStyleNormalized')")
    $lines.Add("- 公式类文本数学字体（AutoSize 几何保护）：$(Get-IssueCount -Index $rowIssueIndex -Issue 'FormulaStyleAutoSizeMathFamily')")
    $lines.Add("- 公式样式跳过：$(Get-IssueCount -Index $rowIssueIndex -Issue 'FormulaStyleSkipped')")
    $lines.Add("- 白名单公式候选：$(Get-IssueCount -Index $rowIssueIndex -Issue 'FormulaWhitelistCandidate')")
    $lines.Add("- 公式转换跳过：$(Get-IssueCount -Index $rowIssueIndex -Issue 'FormulaConversionSkipped')")
    $lines.Add("- 小字号：$(Get-SmallTextCount -Index $rowIssueIndex)")
    $lines.Add("- 大图/位图文字需复核：$(Get-IssueCount -Index $rowIssueIndex -Issue 'RasterPicturePreserved')")
    $lines.Add("- 分节标题页：$(Get-IssueCount -Index $rowIssueIndex -Issue 'SectionTitleSlide')")
    $lines.Add("- 封面页保留样式：$(Get-IssueCount -Index $rowIssueIndex -Issue 'CoverSlideStylePreserved')")
    $lines.Add("- 结束页保留样式：$(Get-IssueCount -Index $rowIssueIndex -Issue 'EndingSlideStylePreserved')")
    $lines.Add("- 资源页保留样式：$(Get-IssueCount -Index $rowIssueIndex -Issue 'ResourceSlideStylePreserved')")
    $lines.Add("- 补充说明页保留样式：$(Get-IssueCount -Index $rowIssueIndex -Issue 'AppendixTextSlideStylePreserved')")
    $lines.Add("- 已横向扩展文本框：$(Get-IssueCount -Index $rowIssueIndex -Issue 'TextBoxWidthExpanded')")
    $lines.Add("- 已上下对齐答案框：$(Get-IssueCount -Index $rowIssueIndex -Issue 'AnswerTextAligned')")
    $lines.Add("- 已检查答案框对齐：$(Get-IssueCount -Index $rowIssueIndex -Issue 'AnswerTextAlignmentChecked')")
    $lines.Add("- 已设置答案劈裂动画：$((Get-IssueCount -Index $rowIssueIndex -Issue 'AnswerAnimationSet') + (Get-IssueCount -Index $rowIssueIndex -Issue 'AnswerAnimationAdded'))")
    $lines.Add("- 组合对象跳过：$(Get-IssueCount -Index $rowIssueIndex -Issue 'GroupShapeSkipped')")
    $lines.Add("- 空白页候选：$(Get-IssueCount -Index $rowIssueIndex -Issue 'EmptySlideCandidate')")
    $lines.Add("- 页面背景候选/写回：$(Get-IssueCount -Index $rowIssueIndex -Issue 'SlideBackgroundCandidate') / $(Get-IssueCount -Index $rowIssueIndex -Issue 'SlideBackgroundNormalized')")
    $lines.Add("- 装饰效果清理：$(Get-IssueCount -Index $rowIssueIndex -Issue 'DecorativeEffectsCleared')")
    $lines.Add("- 已禁用单击换片：$(Get-IssueCount -Index $rowIssueIndex -Issue 'AdvanceOnClickDisabled')")
    $lines.Add("- 视频页候选：$(Get-VideoCandidateCount -Rows $Rows)")
    if ($exportsPdf) {
        $lines.Add("- PDF 导出失败：$(Get-IssueCount -Index $rowIssueIndex -Issue 'PdfExportFailed')")
    }
    if ($IncludeReviewArtifacts) {
        $lines.Add("- 页面图片数量异常：$(Get-ImageExportMismatchCount -Index $rowIssueIndex)")
        $lines.Add("- 页面总览图：$contactSheetCount")
        $lines.Add("- 重点复核图：$reviewSheetCount")
        $lines.Add("- 前后对比图：$beforeAfterSheetCount")
        $lines.Add("- 重点单页包：$reviewPagePackageCount")
        $lines.Add("- 复核索引：$reviewIndexCount")
    }
    $lines.Add("- 公式复核清单：$formulaReviewCount")
    if (-not [string]::IsNullOrWhiteSpace($formulaWhitelistSuggestionStatus)) {
        $lines.Add("- 公式白名单建议：$formulaWhitelistSuggestionStatus；可晋升/需复核/下标待看：$formulaWhitelistPromoteCount / $formulaWhitelistReviewCount / $formulaWhitelistSubscriptOnlyCount")
    }
    $lines.Add("- 重点复核页：$reviewSlideCount")
    if ($IncludeReviewArtifacts) {
        $lines.Add("- 视觉变化较大页：$highVisualDeltaCount")
        $lines.Add("- 视觉空白页：$visuallyBlankCount")
    }
    $lines.Add("- 输出校验异常：$validationMismatchCount")
    $lines.Add('')
    $lines.Add('## 需要人工复核')
    $lines.Add('')

    if ($reviewItems.Count -eq 0) {
        $lines.Add('- 未从报告中发现需要优先复核的页。')
    } else {
        foreach ($item in $reviewItems) {
            $lines.Add("- $($item.File)：第 $($item.Slides -join '、') 页；问题：$($item.Issues -join '、')")
        }
    }

    $lines.Add('')
    $lines.Add('## 输出校验')
    $lines.Add('')
    foreach ($file in $manifestFiles) {
        $validation = $file.validation
        $inputName = if (-not [string]::IsNullOrWhiteSpace($file.inputRelativePath)) { [string]$file.inputRelativePath } else { Split-Path $file.input -Leaf }
        $inputMb = [Math]::Round(([double]$file.inputBytes / 1MB), 1)
        $normalizedMb = [Math]::Round(([double]$file.normalizedPptxBytes / 1MB), 1)
        $pdfMb = [Math]::Round(([double]$file.pdfBytes / 1MB), 1)
        $imageChecksOk = ($null -ne $validation -and (-not $IncludeReviewArtifacts -or ($validation.pageImagesMatchExpected -and $validation.sourceImagesMatchExpected)))
        $checksOk = ($null -ne $validation -and $imageChecksOk -and (-not $exportsPdf -or $validation.pdfPagesMatchExpected))
        $checkText = if ($checksOk) { '通过' } else { '需复核' }
        if ($null -eq $validation) {
            $lines.Add("- $inputName：无输出校验数据。")
        } elseif ($IncludeReviewArtifacts) {
            $line = "- $inputName：页数 $($validation.expectedSlides)；规范化图 $($validation.pageImageCount)；原始图 $($validation.sourcePageImageCount)；输入 $inputMb MB；规范化 PPTX $normalizedMb MB"
            if ($exportsPdf) { $line += "；PDF 页 $($validation.pdfPageCount)；PDF $pdfMb MB" }
            $line += "；校验 $checkText"
            $lines.Add($line)
        } else {
            $line = "- $inputName：页数 $($validation.expectedSlides)；输入 $inputMb MB；规范化 PPTX $normalizedMb MB"
            if ($exportsPdf) { $line += "；PDF 页 $($validation.pdfPageCount)；PDF $pdfMb MB" }
            $line += "；校验 $checkText"
            $lines.Add($line)
            $mediaMb = [Math]::Round(([double]$file.inputMedia.totalBytes / 1MB), 1)
            $largest = @($file.inputMedia.largest | Select-Object -First 1)
            if ($largest.Count -gt 0) {
                $largestName = ([string]$largest[0].name) -replace '^ppt/media/', ''
                $largestMb = [Math]::Round(([double]$largest[0].bytes / 1MB), 1)
                $lines.Add("- $inputName 媒体：$($file.inputMedia.mediaCount) 个；合计 $mediaMb MB；最大 $largestName $largestMb MB")
            } else {
                $lines.Add("- $inputName 媒体：0 个；合计 0 MB")
            }
        }
    }

    $lines.Add('')
    $lines.Add('## 输出结构')
    $lines.Add('')
    $lines.Add('- `00_检查报告/`：检查报告与规范化报告')
    $lines.Add('- `01_交付物/`：正式交付物——仅与源件同名的最终 PPTX 和 PDF（唯一对外 PPTX）')
    if (-not $exportsPdf) {
        $lines.Add('  （当前模式不导出 PDF，目录内仅包含 PPTX/PPTM）')
    }
    $lines.Add('- `03_原始备份/`：原始文件备份')
    if ($IncludeReviewArtifacts) {
        $lines.Add('- `04_页面图片/`：处理后 PPTX 导出的逐页 PNG')
        $lines.Add('- `05_页面总览/`：逐页 PNG 的缩略总览图')
        $lines.Add('- `06_重点复核/`：报告命中的高风险页缩略总览图')
        $lines.Add('- `07_原始页面图片/`：原始 PPTX 导出的逐页 PNG，供前后对比')
        $lines.Add('- `08_前后对比/`：重点复核页的原始/规范化后并排总览图')
        $lines.Add('- `09_重点单页/`：报告命中的高风险页单页 PNG 包')
        $lines.Add('- `10_复核索引/`：重点复核页 CSV 索引，包含问题、图片路径和视觉指标')
    }
    if ($null -ne $formulaReviewIndex) {
        $lines.Add("- 公式复核清单：``$formulaReviewIndex``")
    }
    if (-not [string]::IsNullOrWhiteSpace($formulaWhitelistSuggestionCsv) -and (Test-Path -LiteralPath $formulaWhitelistSuggestionCsv)) {
        $lines.Add("- 公式白名单建议清单：``$formulaWhitelistSuggestionCsv``")
    }
    if ($visualAuditItems.Count -gt 0) {
        $lines.Add('- `11_视觉审查/_原始基线/`：原始 PPTX 的 PNG/PDF、形状越界与视觉指标审查，供识别既有问题')
        $lines.Add('- `11_视觉审查/`：对生成 PPTX 导出的 PNG/PDF、形状越界、视觉指标和基线对比确认门禁')
        $lines.Add('- `12_视觉修复/`：仅包含规则可确定的低风险修复副本，不覆盖规范化 PPTX')
        $lines.Add('- `13_视觉修复审查/`：对视觉修复副本再次导出的审查报告和自动确认门禁')
    }
    $brandStageArtifacts = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null
    if ($null -ne $brandStageArtifacts) {
        $chainFiles = @((Get-ObjectPropertyValue -Object $brandStageArtifacts -PropertyName 'files' -DefaultValue @()))
        $chainCompleted = @($chainFiles | Where-Object { [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'status' -DefaultValue '') -eq 'Completed' }).Count
        $lines.Add("- 品牌链阶段副本（规范化→品牌→强调框）：$chainCompleted 份，存放在 ``02_阶段副本/``（哈希与回溯用，不对外交付）；正式交付物为 01_交付物 内与源件同名的 PPTX/PDF")
    }
    if ($null -ne $formulaOmmlArtifacts) {
        $lines.Add('- `14_公式OMML副本/`：白名单公式转换为可编辑 OfficeMath/OMML 的 PPTX 副本')
        if ($formulaOmmlVisualAuditEnabled) {
            $lines.Add('- `15_公式OMML审查/`：OMML 副本的 Open XML 校验、PDF/PNG 和视觉审查报告')
        } else {
            $lines.Add('- `15_公式OMML审查/`：OMML 副本的 Open XML 校验报告；逐页视觉审查默认跳过')
        }
    }
    $lines.Add('- `review-manifest.json`：结构化处理清单')

    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllLines($Path, $lines, $utf8Bom)
}

function Open-PathForReview {
    # Opening the result is a convenience, never a delivery step: on headless
    # hosts it degrades to a warning instead of flipping a successful run to a
    # non-zero exit.
    param([string]$Path)
    try {
        Invoke-Item -LiteralPath $Path
    } catch {
        Write-Warning "Could not open '$Path' — $($_.Exception.Message)"
    }
}

function Open-GeneratedPptxResult {
    param(
        $Manifest,
        [string]$NormalizedDir,
        [string]$VisualFixDir,
        [string]$OutputRoot
    )

    $formulaOutputs = @()
    if ($null -ne $Manifest -and ($Manifest.PSObject.Properties.Name -contains 'formulaOmmlArtifacts')) {
        $formulaOutputs = @(
            Get-FormulaOmmlFiles -FormulaOmmlArtifacts $Manifest.formulaOmmlArtifacts |
                Where-Object {
                    $outputPptx = Get-ObjectPropertyValue -Object $_ -PropertyName 'outputPptx' -DefaultValue ''
                    $gate = Get-ObjectPropertyValue -Object $_ -PropertyName 'automationGateStatus' -DefaultValue ''
                    -not [string]::IsNullOrWhiteSpace($outputPptx) -and (Test-Path -LiteralPath $outputPptx) -and ($gate -eq 'Passed')
                } |
                ForEach-Object { Get-ObjectPropertyValue -Object $_ -PropertyName 'outputPptx' -DefaultValue '' } |
                Select-Object -Unique
        )
    }

    if ($formulaOutputs.Count -eq 1) {
        Open-PathForReview -Path $formulaOutputs[0]
        return
    } elseif ($formulaOutputs.Count -gt 1) {
        $formulaDir = Join-Path $OutputRoot '14_公式OMML副本'
        if (Test-Path -LiteralPath $formulaDir) {
            Open-PathForReview -Path $formulaDir
            return
        }
    }

    $fixedOutputs = @()
    if ($null -ne $Manifest) {
        $fixedOutputs = @(
            @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'visualAuditArtifacts' -DefaultValue @())) |
                Where-Object {
                    $fixed = Get-ObjectPropertyValue -Object $_ -PropertyName 'fixedPptx' -DefaultValue ''
                    $fixedGate = Get-ObjectPropertyValue -Object $_ -PropertyName 'fixedVisualConfirmationGateStatus' -DefaultValue ''
                    -not [string]::IsNullOrWhiteSpace($fixed) -and (Test-Path -LiteralPath $fixed) -and $fixedGate -eq 'Passed'
                } |
                ForEach-Object { Get-ObjectPropertyValue -Object $_ -PropertyName 'fixedPptx' -DefaultValue '' } |
                Select-Object -Unique
        )
    }

    if ($fixedOutputs.Count -eq 1) {
        Open-PathForReview -Path $fixedOutputs[0]
        return
    } elseif ($fixedOutputs.Count -gt 1 -and -not [string]::IsNullOrWhiteSpace($VisualFixDir) -and (Test-Path -LiteralPath $VisualFixDir)) {
        Open-PathForReview -Path $VisualFixDir
        return
    }

    if ([bool](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainEnabled' -DefaultValue $false) -and
        [string](Get-ObjectPropertyValue -Object $Manifest -PropertyName 'fullChainStatus' -DefaultValue '') -eq 'Completed') {
        $finalOutputs = @(
            @((Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null) -PropertyName 'files' -DefaultValue @())) |
                Where-Object {
                    $finalPath = [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'finalPptx' -DefaultValue '')
                    [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'status' -DefaultValue '') -eq 'Completed' -and
                    -not [string]::IsNullOrWhiteSpace($finalPath) -and (Test-Path -LiteralPath $finalPath)
                } |
                ForEach-Object { [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'finalPptx' -DefaultValue '') } |
                Select-Object -Unique
        )
        if ($finalOutputs.Count -eq 1) {
            Open-PathForReview -Path $finalOutputs[0]
            return
        }
    }

    $outputs = @(
        @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'files' -DefaultValue @())) |
            Where-Object {
                $normalizedOutput = [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'normalizedPptx' -DefaultValue '')
                -not [string]::IsNullOrWhiteSpace($normalizedOutput) -and (Test-Path -LiteralPath $normalizedOutput)
            } |
            ForEach-Object { [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'normalizedPptx' -DefaultValue '') } |
            Select-Object -Unique
    )

    if ($outputs.Count -eq 1) {
        Open-PathForReview -Path $outputs[0]
    } elseif ($outputs.Count -gt 1 -and (Test-Path -LiteralPath $NormalizedDir)) {
        Open-PathForReview -Path $NormalizedDir
    } else {
        Open-PathForReview -Path $OutputRoot
    }
}

function Invoke-VisualAuditArtifacts {
    param(
        $Manifest,
        [string]$OutputRoot,
        [bool]$ApplyFixes,
        [string]$Mode
    )

    $items = New-Object System.Collections.Generic.List[object]
    if ($Mode -eq 'CheckOnly') {
        foreach ($file in @($Manifest.files)) {
            $items.Add([pscustomobject]@{
                file = $file.input
                fileRelativePath = $file.inputRelativePath
                baselinePptx = $null
                baselineVisualAuditDir = $null
                baselineVisualAuditStatus = 'SkippedCheckOnly'
                baselineVisualAuditError = ''
                baselineVisualAuditErrorCount = 0
                baselineVisualAuditWarningCount = 0
                sourcePptx = $null
                visualAuditDir = $null
                visualAuditCsv = $null
                visualAuditContactSheet = $null
                visualAuditStatus = 'SkippedCheckOnly'
                visualAuditError = ''
                visualAuditErrorCount = 0
                visualAuditWarningCount = 0
                visualConfirmationStatus = 'SkippedCheckOnly'
                visualConfirmationGateStatus = 'Skipped'
                visualConfirmationCsv = $null
                visualConfirmationManifest = $null
                visualConfirmationContactSheet = $null
                visualConfirmationError = ''
                visualConfirmationNeedsReviewCount = 0
                visualConfirmationFailedCount = 0
                fixedPptx = $null
                fixReport = $null
                fixStatus = 'SkippedCheckOnly'
                fixError = ''
                fixedVisualAuditDir = $null
                fixedVisualAuditCsv = $null
                fixedVisualAuditContactSheet = $null
                fixedVisualAuditErrorCount = 0
                fixedVisualAuditWarningCount = 0
                fixedVisualConfirmationStatus = 'SkippedCheckOnly'
                fixedVisualConfirmationGateStatus = 'Skipped'
                fixedVisualConfirmationCsv = $null
                fixedVisualConfirmationManifest = $null
                fixedVisualConfirmationContactSheet = $null
                fixedVisualConfirmationError = ''
                fixedVisualConfirmationNeedsReviewCount = 0
                fixedVisualConfirmationFailedCount = 0
            }) | Out-Null
        }
        return @($items.ToArray())
    }

    $auditRoot = Join-Path $OutputRoot '11_视觉审查'
    $baselineAuditRoot = Join-Path $auditRoot '_原始基线'
    $fixRoot = Join-Path $OutputRoot '12_视觉修复'
    $fixedAuditRoot = Join-Path $OutputRoot '13_视觉修复审查'
    foreach ($dir in @($baselineAuditRoot, $auditRoot, $(if ($ApplyFixes) { $fixRoot }), $(if ($ApplyFixes) { $fixedAuditRoot }))) {
        if (-not [string]::IsNullOrWhiteSpace($dir) -and -not (Test-Path -LiteralPath $dir)) {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
        }
    }

    foreach ($file in @($Manifest.files)) {
        $inputName = Split-Path $file.input -Leaf
        $baselinePptx = [string]$file.input
        $sourcePptx = [string]$file.normalizedPptx
        $safeName = [string](Get-ObjectPropertyValue -Object $file -PropertyName 'outputStem' -DefaultValue '')
        $baselineAuditDir = Join-Path $baselineAuditRoot $safeName
        $baselineAuditManifestPath = Join-Path $baselineAuditDir 'pptx-visual-audit-manifest.json'
        $baselineAuditStatus = 'SkippedNoInputPptx'
        $baselineAuditError = ''
        [int]$baselineAuditErrorCount = 0
        [int]$baselineAuditWarningCount = 0
        $auditDir = Join-Path $auditRoot $safeName
        $auditCsv = Join-Path $auditDir 'pptx-visual-audit.csv'
        $auditManifestPath = Join-Path $auditDir 'pptx-visual-audit-manifest.json'
        $auditContactSheet = Join-Path $auditDir 'pptx-visual-audit.contact-sheet.png'
        $auditStatus = 'SkippedNoNormalizedPptx'
        $auditError = ''
        [int]$auditErrorCount = 0
        [int]$auditWarningCount = 0
        $visualConfirmation = $null

        $fixedPptx = $null
        $fixReport = $null
        $fixStatus = if ($ApplyFixes) { 'SkippedNoAudit' } else { 'Disabled' }
        $fixError = ''
        $fixedAuditDir = $null
        $fixedAuditCsv = $null
        $fixedAuditContactSheet = $null
        [int]$fixedAuditErrorCount = 0
        [int]$fixedAuditWarningCount = 0
        $fixedVisualConfirmation = $null

        if (-not [string]::IsNullOrWhiteSpace($baselinePptx) -and (Test-Path -LiteralPath $baselinePptx)) {
            try {
                & (Join-Path $PSScriptRoot 'Export-PptxVisualAudit.ps1') -InputPath $baselinePptx -OutputDir $baselineAuditDir -ContactSheet
                $baselineAuditStatus = 'Completed'
                $baselineAuditManifest = Read-JsonObject -Path $baselineAuditManifestPath
                $baselineAuditErrorCount = [int](Get-ObjectPropertyValue -Object $baselineAuditManifest -PropertyName 'errorCount' -DefaultValue 0)
                $baselineAuditWarningCount = [int](Get-ObjectPropertyValue -Object $baselineAuditManifest -PropertyName 'warningCount' -DefaultValue 0)
            } catch {
                $baselineAuditStatus = 'Failed'
                $baselineAuditError = $_.Exception.Message
            }
        }

        if (-not [string]::IsNullOrWhiteSpace($sourcePptx) -and (Test-Path -LiteralPath $sourcePptx)) {
            try {
                & (Join-Path $PSScriptRoot 'Export-PptxVisualAudit.ps1') -InputPath $sourcePptx -OutputDir $auditDir -ContactSheet
                $auditStatus = 'Completed'
                $auditManifest = Read-JsonObject -Path $auditManifestPath
                $auditErrorCount = [int](Get-ObjectPropertyValue -Object $auditManifest -PropertyName 'errorCount' -DefaultValue 0)
                $auditWarningCount = [int](Get-ObjectPropertyValue -Object $auditManifest -PropertyName 'warningCount' -DefaultValue 0)
                $visualConfirmation = Invoke-VisualConfirmationArtifact -VisualAuditDir $auditDir -BaselineVisualAuditDir $(if ($baselineAuditStatus -eq 'Completed') { $baselineAuditDir } else { $null })
            } catch {
                $auditStatus = 'Failed'
                $auditError = $_.Exception.Message
            }
        }

        if ($ApplyFixes -and $auditStatus -eq 'Completed' -and (Test-Path -LiteralPath $auditCsv)) {
            $fileFixDir = Join-Path $fixRoot $safeName
            if (-not (Test-Path -LiteralPath $fileFixDir)) { New-Item -ItemType Directory -Path $fileFixDir -Force | Out-Null }
            $sourceBase = [System.IO.Path]::GetFileNameWithoutExtension($sourcePptx)
            $sourceExt = [System.IO.Path]::GetExtension($sourcePptx)
            $fixedPptx = Join-Path $fileFixDir ($sourceBase + '.visual-fixed' + $sourceExt)
            $fixReport = Join-Path $fileFixDir 'pptx-visual-audit-fixes.csv'
            try {
                & (Join-Path $PSScriptRoot 'Apply-PptxVisualAuditFixes.ps1') -InputPath $sourcePptx -VisualAuditCsv $auditCsv -OutputPath $fixedPptx
                $fixStatus = if (Test-Path -LiteralPath $fixedPptx) { 'Completed' } else { 'FailedNoOutput' }
            } catch {
                $fixStatus = 'Failed'
                $fixError = $_.Exception.Message
            }

            if ($fixStatus -eq 'Completed') {
                $fixedAuditDir = Join-Path $fixedAuditRoot $safeName
                $fixedAuditCsv = Join-Path $fixedAuditDir 'pptx-visual-audit.csv'
                $fixedAuditContactSheet = Join-Path $fixedAuditDir 'pptx-visual-audit.contact-sheet.png'
                $fixedAuditManifestPath = Join-Path $fixedAuditDir 'pptx-visual-audit-manifest.json'
                try {
                    & (Join-Path $PSScriptRoot 'Export-PptxVisualAudit.ps1') -InputPath $fixedPptx -OutputDir $fixedAuditDir -ContactSheet
                    $fixedAuditManifest = Read-JsonObject -Path $fixedAuditManifestPath
                    $fixedAuditErrorCount = [int](Get-ObjectPropertyValue -Object $fixedAuditManifest -PropertyName 'errorCount' -DefaultValue 0)
                    $fixedAuditWarningCount = [int](Get-ObjectPropertyValue -Object $fixedAuditManifest -PropertyName 'warningCount' -DefaultValue 0)
                    $fixedVisualConfirmation = Invoke-VisualConfirmationArtifact -VisualAuditDir $fixedAuditDir -BaselineVisualAuditDir $auditDir
                } catch {
                    $fixStatus = 'FixedAuditFailed'
                    $fixError = $_.Exception.Message
                }
            }
        }

        $items.Add([pscustomobject]@{
            file = $file.input
            fileRelativePath = $file.inputRelativePath
            baselinePptx = $baselinePptx
            baselineVisualAuditDir = if (Test-Path -LiteralPath $baselineAuditDir) { $baselineAuditDir } else { $null }
            baselineVisualAuditStatus = $baselineAuditStatus
            baselineVisualAuditError = $baselineAuditError
            baselineVisualAuditErrorCount = $baselineAuditErrorCount
            baselineVisualAuditWarningCount = $baselineAuditWarningCount
            sourcePptx = $sourcePptx
            visualAuditDir = $auditDir
            visualAuditCsv = if (Test-Path -LiteralPath $auditCsv) { $auditCsv } else { $null }
            visualAuditContactSheet = if (Test-Path -LiteralPath $auditContactSheet) { $auditContactSheet } else { $null }
            visualAuditStatus = $auditStatus
            visualAuditError = $auditError
            visualAuditErrorCount = $auditErrorCount
            visualAuditWarningCount = $auditWarningCount
            visualConfirmationStatus = if ($null -ne $visualConfirmation) { $visualConfirmation.status } else { 'SkippedNoAudit' }
            visualConfirmationGateStatus = if ($null -ne $visualConfirmation) { $visualConfirmation.gateStatus } else { 'Skipped' }
            visualConfirmationCsv = if ($null -ne $visualConfirmation) { $visualConfirmation.csv } else { $null }
            visualConfirmationManifest = if ($null -ne $visualConfirmation) { $visualConfirmation.manifest } else { $null }
            visualConfirmationContactSheet = if ($null -ne $visualConfirmation) { $visualConfirmation.contactSheet } else { $null }
            visualConfirmationError = if ($null -ne $visualConfirmation) { $visualConfirmation.error } else { '' }
            visualConfirmationNeedsReviewCount = if ($null -ne $visualConfirmation) { $visualConfirmation.needsReviewCount } else { 0 }
            visualConfirmationFailedCount = if ($null -ne $visualConfirmation) { $visualConfirmation.failedCount } else { 0 }
            fixedPptx = if (-not [string]::IsNullOrWhiteSpace($fixedPptx) -and (Test-Path -LiteralPath $fixedPptx)) { $fixedPptx } else { $null }
            fixReport = if (-not [string]::IsNullOrWhiteSpace($fixReport) -and (Test-Path -LiteralPath $fixReport)) { $fixReport } else { $null }
            fixStatus = $fixStatus
            fixError = $fixError
            fixedVisualAuditDir = $fixedAuditDir
            fixedVisualAuditCsv = if (-not [string]::IsNullOrWhiteSpace($fixedAuditCsv) -and (Test-Path -LiteralPath $fixedAuditCsv)) { $fixedAuditCsv } else { $null }
            fixedVisualAuditContactSheet = if (-not [string]::IsNullOrWhiteSpace($fixedAuditContactSheet) -and (Test-Path -LiteralPath $fixedAuditContactSheet)) { $fixedAuditContactSheet } else { $null }
            fixedVisualAuditErrorCount = $fixedAuditErrorCount
            fixedVisualAuditWarningCount = $fixedAuditWarningCount
            fixedVisualConfirmationStatus = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.status } else { 'SkippedNoFixedAudit' }
            fixedVisualConfirmationGateStatus = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.gateStatus } else { 'Skipped' }
            fixedVisualConfirmationCsv = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.csv } else { $null }
            fixedVisualConfirmationManifest = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.manifest } else { $null }
            fixedVisualConfirmationContactSheet = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.contactSheet } else { $null }
            fixedVisualConfirmationError = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.error } else { '' }
            fixedVisualConfirmationNeedsReviewCount = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.needsReviewCount } else { 0 }
            fixedVisualConfirmationFailedCount = if ($null -ne $fixedVisualConfirmation) { $fixedVisualConfirmation.failedCount } else { 0 }
        }) | Out-Null
    }

    return @($items.ToArray())
}

function Resolve-PptKitCliBinary {
    param([string]$RepoRoot)
    $dotnetCmd = Get-Command 'dotnet' -ErrorAction SilentlyContinue
    if ($null -eq $dotnetCmd) {
        throw 'dotnet CLI not found; install .NET 10 SDK or pass -LegacyComEngine for legacy PowerPoint COM fallback.'
    }
    $cliProj = Join-Path $RepoRoot 'src\PptKit.Cli\PptKit.Cli.csproj'
    $cliDll = Join-Path $RepoRoot 'src\PptKit.Cli\bin\Release\net10.0\pptkit.dll'
    if (-not (Test-Path -LiteralPath $cliDll -PathType Leaf)) {
        if (-not (Test-Path -LiteralPath $cliProj -PathType Leaf)) {
            throw "PptKit CLI project not found: $cliProj"
        }
        Write-Host '  building PptKit.Cli (Release)...'
        & $dotnetCmd.Source build $cliProj -c Release --nologo --verbosity minimal | Out-Host
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $cliDll -PathType Leaf)) {
            throw "Failed to build PptKit.Cli (exit $LASTEXITCODE)."
        }
    }
    return [pscustomobject]@{
        Dotnet = $dotnetCmd.Source
        Dll = $cliDll
    }
}

function Invoke-PptKitNormalizeStage {
    param(
        [System.IO.FileInfo[]]$Files,
        $IdentityMap,
        [string]$NormalizedDir,
        [string]$BackupDir,
        [string]$ReportPath,
        [string]$AuditRoot,
        [string]$RepoRoot,
        [bool]$DisableAdvanceOnClick,
        [bool]$ExportPdf,
        [string]$ImageOutputDir = ''
    )
    $cli = Resolve-PptKitCliBinary -RepoRoot $RepoRoot
    if (-not (Test-Path -LiteralPath $NormalizedDir)) { New-Item -ItemType Directory -Path $NormalizedDir -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $BackupDir)) { New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $AuditRoot)) { New-Item -ItemType Directory -Path $AuditRoot -Force | Out-Null }

    $ruleList = New-Object System.Collections.Generic.List[string]
    if ($DisableAdvanceOnClick) { $ruleList.Add('SLIDE.TRANSITION.ADVANCE_ON_CLICK') | Out-Null }
    foreach ($r in @('TEXT.FONT.FAMILY', 'TEXT.FONT.SIZE_CAP', 'TEXT.BOLD.VISIBILITY', 'SLIDE.VIDEO.TEXT_STYLE', 'FORMULA.OMML.STYLE', 'STYLE.DECORATIVE.EFFECTS', 'SYMBOL.GB3102.CELSIUS_SPACE', 'SYMBOL.GB3102.UPRIGHT_UNITS')) {
        $ruleList.Add($r) | Out-Null
    }
    $rulesCsv = ($ruleList.ToArray() -join ',')
    $reportRows = New-Object System.Collections.Generic.List[object]

    foreach ($file in $Files) {
        $identity = $IdentityMap[$file.FullName]
        $safeName = [string]$identity.safeStem
        $backupTarget = Join-Path $BackupDir ($safeName + $file.Extension)
        if (-not (Test-Path -LiteralPath $backupTarget)) {
            Copy-Item -LiteralPath $file.FullName -Destination $backupTarget -Force
        }

        $outPptx = Join-Path $NormalizedDir ($safeName + '.normalized' + $file.Extension)
        $applyJson = Join-Path $AuditRoot ($safeName + '.normalize-apply.json')
        Write-Host ("  pptkit normalize -> {0}" -f (Split-Path -Leaf $outPptx))
        & $cli.Dotnet $cli.Dll apply --input $file.FullName --output $outPptx --rules $rulesCsv --repo $RepoRoot --json $applyJson | Out-Host
        $exitCode = $LASTEXITCODE
        if ($exitCode -ne 0 -or -not (Test-Path -LiteralPath $outPptx -PathType Leaf) -or -not (Test-Path -LiteralPath $applyJson -PathType Leaf)) {
            $reportRows.Add([pscustomobject]@{
                File = $file.Name
                FilePath = $file.FullName
                Slide = 0
                Shape = '(presentation)'
                Issue = 'NormalizeFailed'
                Details = "PptKit normalize stage failed (exit $exitCode)."
            }) | Out-Null
            throw "PptKit normalize stage failed for $($file.Name) (exit $exitCode)."
        }

        $applyData = Read-JsonObject -Path $applyJson
        $slideCount = [int](Get-ObjectPropertyValue -Object $applyData.PostApplyLint -PropertyName 'SlideCount' -DefaultValue 0)
        for ($s = 1; $s -le $slideCount; $s++) {
            $reportRows.Add([pscustomobject]@{
                File = $file.Name
                FilePath = $file.FullName
                Slide = $s
                Shape = '(slide)'
                Issue = 'SlideType'
                Details = 'ContentOrSpecial(PptKit)'
            }) | Out-Null
        }

        foreach ($ruleOutcome in @($applyData.PostApplyLint.Rules)) {
            $rid = [string]$ruleOutcome.RuleId
            foreach ($finding in @($ruleOutcome.Findings)) {
                $statusStr = [string]$finding.Status
                if ($statusStr -notin @('Violated', 'Indeterminate')) { continue }
                $mappedIssue = switch ($rid) {
                    'TEXT.FONT.SIZE_MIN' { 'SmallTextAfterNormalize' }
                    'FORMULA.CARRIER.NO_ACTIVE_OLE' { 'OleFormulaCarrier' }
                    default { "PptKit_$statusStr" }
                }
                $reportRows.Add([pscustomobject]@{
                    File = $file.Name
                    FilePath = $file.FullName
                    Slide = [int]$finding.SlideNumber
                    Shape = [string]$finding.ShapeName
                    Issue = $mappedIssue
                    Details = ("[{0}] {1}" -f $rid, [string](Get-ObjectPropertyValue -Object $finding -PropertyName 'Details' -DefaultValue ''))
                }) | Out-Null
            }
        }

        $reportRows.Add([pscustomobject]@{
            File = $file.Name
            FilePath = $file.FullName
            Slide = 0
            Shape = '(presentation)'
            Issue = 'NormalizedSaved'
            Details = ("{0} (PptKit OpenXML; planned={1}; applied={2})" -f $outPptx, [int]$applyData.PlannedChangeCount, [int]$applyData.AppliedChangeCount)
        }) | Out-Null

        if ($ExportPdf) {
            $pdfPath = Join-Path $NormalizedDir ($safeName + '.normalized.pdf')
            Write-Host ("  readonly pdf export -> {0}" -f (Split-Path -Leaf $pdfPath))
            Export-FinalChainPdf -PptxPath $outPptx -PdfPath $pdfPath -FileName $file.Name
            $reportRows.Add([pscustomobject]@{
                File = $file.Name
                FilePath = $file.FullName
                Slide = 0
                Shape = '(presentation)'
                Issue = 'PdfExported'
                Details = $pdfPath
            }) | Out-Null
        }

        if (-not [string]::IsNullOrWhiteSpace($ImageOutputDir)) {
            $fileImageDir = Join-Path $ImageOutputDir $safeName
            if (-not (Test-Path -LiteralPath $fileImageDir)) { New-Item -ItemType Directory -Path $fileImageDir -Force | Out-Null }
            Get-ChildItem -LiteralPath $fileImageDir -Filter 'page-*.png' -File -ErrorAction SilentlyContinue | Remove-Item -Force
            Write-Host ("  readonly slide png export -> {0}" -f $fileImageDir)
            $imgApp = New-PowerPointApplication
            try {
                $imgPres = Invoke-WithComRetry -Action {
                    $imgApp.Presentations.Open($outPptx, -1, 0, 0)
                }
                try {
                    for ($s = 1; $s -le [int]$imgPres.Slides.Count; $s++) {
                        $pngPath = Join-Path $fileImageDir ("page-{0:D3}.png" -f $s)
                        $imgPres.Slides.Item($s).Export($pngPath, 'PNG', 1920, 1080)
                    }
                } finally {
                    try { $imgPres.Close() } catch {}
                    Release-ComObjectSafe -ComObject $imgPres
                }
            } finally {
                Stop-PowerPointApplicationIfIdle -Application $imgApp
                Release-ComObjectSafe -ComObject $imgApp
            }
        }
    }

    $reportDir = Split-Path -Parent $ReportPath
    if (-not (Test-Path -LiteralPath $reportDir)) { New-Item -ItemType Directory -Path $reportDir -Force | Out-Null }
    Write-Utf8BomCsv -Rows @($reportRows.ToArray()) -Path $ReportPath
}

function Invoke-BrandStageArtifacts {
    # Full-chain stage copies (brand refresh, then highlight-box unification)
    # written in place under 01_交付物, mirroring the formula OMML stage. By
    # default both stages run zero-COM pure OpenXML via PptKit (pass
    # -LegacyComEngine to fall back to the legacy PowerPoint COM scripts).
    param(
        $Manifest,
        [string]$DeliveryDir,
        [bool]$RunBrand,
        [bool]$RunHighlight,
        [bool]$UsePptKit = $true,
        [string]$RepoRoot = '',
        [string]$AuditRoot = ''
    )

    $result = [ordered]@{
        runBrand = $RunBrand
        runHighlight = $RunHighlight
        engine = $(if ($UsePptKit) { 'PptKit.OpenXml' } else { 'LegacyCom' })
        files = @()
    }
    $cli = if ($UsePptKit) { Resolve-PptKitCliBinary -RepoRoot $RepoRoot } else { $null }
    if ($UsePptKit -and -not [string]::IsNullOrWhiteSpace($AuditRoot) -and -not (Test-Path -LiteralPath $AuditRoot)) {
        New-Item -ItemType Directory -Path $AuditRoot -Force | Out-Null
    }
    foreach ($file in @($Manifest.files)) {
        $safeName = [string]$file.outputStem
        $extension = [System.IO.Path]::GetExtension([string]$file.normalizedPptx)
        if ([string]::IsNullOrWhiteSpace($extension)) { $extension = '.pptx' }
        $sourcePptx = ''
        if ($Manifest.PSObject.Properties.Name -contains 'visualAuditArtifacts') {
            foreach ($visual in @($Manifest.visualAuditArtifacts | Where-Object {
                (Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq $file.input })) {
                $fixed = Get-ObjectPropertyValue -Object $visual -PropertyName 'fixedPptx' -DefaultValue ''
                if (-not [string]::IsNullOrWhiteSpace($fixed) -and (Test-Path -LiteralPath $fixed)) {
                    $sourcePptx = $fixed
                    break
                }
            }
        }
        if ([string]::IsNullOrWhiteSpace($sourcePptx)) {
            $sourcePptx = [string]$file.normalizedPptx
        }
        if ([string]::IsNullOrWhiteSpace($sourcePptx) -or -not (Test-Path -LiteralPath $sourcePptx)) { continue }

        $record = [ordered]@{
            file = [string]$file.input
            deckStem = $safeName
            sourcePptx = $sourcePptx
            brandSourcePptx = $sourcePptx
            brandSourcePptxSha256 = Get-FileSha256OrNull -Path $sourcePptx
            brandPptx = $null
            highlightSourcePptx = $null
            highlightSourcePptxSha256 = $null
            highlightPptx = $null
            finalPptx = $sourcePptx
            finalPdf = $null
            status = 'Skipped'
        }
        $current = $sourcePptx
        # Stage scripts run as child pwsh processes (Normalize's parallel-worker
        # pattern), not in-process ampersand calls: under pwsh 7.6 an & -invoked
        # child script can lose visibility of its own script-scope functions
        # inside scriptblocks handed to dot-sourced helpers (observed with
        # Apply-PptxBrandVisualRefresh's Invoke-WithComRetry slide loop), while
        # a fresh `pwsh -File` entry always resolves correctly and keeps the
        # workflow's COM state isolated.
        $stageHost = Resolve-PowerShellHost
        if ($RunBrand) {
            $brandPptx = Join-Path $DeliveryDir "$safeName.brand$extension"
            Write-Host "  brand refresh -> $(Split-Path -Leaf $brandPptx)"
            if ($UsePptKit) {
                $brandJson = if (-not [string]::IsNullOrWhiteSpace($AuditRoot)) { Join-Path $AuditRoot "$safeName.brand-refresh.json" } else { '' }
                $brandArgs = @($cli.Dll, 'brand-refresh', '--input', $current, '--output', $brandPptx, '--repo', $RepoRoot)
                if (-not [string]::IsNullOrWhiteSpace($brandJson)) { $brandArgs += @('--json', $brandJson) }
                & $cli.Dotnet @brandArgs | Out-Host
                if ($LASTEXITCODE -ne 0) { throw "PptKit brand-refresh stage failed with exit code $LASTEXITCODE" }
            } else {
                # Out-Host keeps the child's stdout on the console: anything left on
                # this function's output stream would pollute the returned result
                # object (pwsh unrolls function output into the caller's value).
                & $stageHost -NoLogo -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Apply-PptxBrandVisualRefresh.ps1') -PptxPath $current -OutputPath $brandPptx | Out-Host
                if ($LASTEXITCODE -ne 0) { throw "Brand refresh stage failed with exit code $LASTEXITCODE" }
            }
            if (-not (Test-Path -LiteralPath $brandPptx)) { throw "Brand refresh produced no output: $brandPptx" }
            $record.brandPptx = $brandPptx
            $current = $brandPptx
        }
        if ($RunHighlight) {
            $record.highlightSourcePptx = $current
            $record.highlightSourcePptxSha256 = Get-FileSha256OrNull -Path $current
            $highlightPptx = Join-Path $DeliveryDir "$safeName.callout$extension"
            Write-Host "  highlight box -> $(Split-Path -Leaf $highlightPptx)"
            if ($UsePptKit) {
                $highlightJson = if (-not [string]::IsNullOrWhiteSpace($AuditRoot)) { Join-Path $AuditRoot "$safeName.highlight-apply.json" } else { '' }
                $highlightArgs = @($cli.Dll, 'apply', '--rules', 'BOX.HIGHLIGHT.UNIFIED', '--input', $current, '--output', $highlightPptx, '--repo', $RepoRoot)
                if (-not [string]::IsNullOrWhiteSpace($highlightJson)) { $highlightArgs += @('--json', $highlightJson) }
                & $cli.Dotnet @highlightArgs | Out-Host
                if ($LASTEXITCODE -ne 0) { throw "PptKit highlight-box stage failed with exit code $LASTEXITCODE" }
            } else {
                & $stageHost -NoLogo -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Apply-PptxHighlightBoxStyle.ps1') -PptxPath $current -OutputPath $highlightPptx | Out-Host
                if ($LASTEXITCODE -ne 0) { throw "Highlight-box stage failed with exit code $LASTEXITCODE" }
            }
            if (-not (Test-Path -LiteralPath $highlightPptx)) { throw "Highlight-box stage produced no output: $highlightPptx" }
            $record.highlightPptx = $highlightPptx
            $current = $highlightPptx
        }
        $record.finalPptx = $current
        $record.status = 'Completed'
        $result.files += ,([pscustomobject]$record)
    }
    return [pscustomobject]$result
}

function Export-FinalChainPdf {
    # Export the PDF of the final style copy from a fresh hidden PowerPoint
    # instance. The explicit export interface avoids filename-dependent SaveAs
    # behavior and leaves the opened presentation read-only.
    param(
        [string]$PptxPath,
        [string]$PdfPath,
        [string]$FileName
    )
    $application = $null
    $presentation = $null
    try {
        # The brand/highlight-box stage runs each start and quit their own
        # PowerPoint instance right before this call — the same busy window
        # where every sibling exporter wraps application start in the shared
        # COM retry — and this is the full chain's only PDF exit, so a single
        # transient rejection here would abort the whole chain.
        $application = Invoke-WithComRetry -MaxRetries 3 -DelayMs 1500 -Action { New-PowerPointApplication }.GetNewClosure()
        $pptxFullPath = [System.IO.Path]::GetFullPath($PptxPath)
        $pdfFullPath = [System.IO.Path]::GetFullPath($PdfPath)
        if (Test-Path -LiteralPath $pdfFullPath) { throw "Final PDF target already exists; refusing to overwrite stale or unknown evidence: $pdfFullPath" }
        $sameNamePresentation = [System.IO.Path]::ChangeExtension($pdfFullPath, [System.IO.Path]::GetExtension($pptxFullPath))
        $sameNamePresentationExisted = Test-Path -LiteralPath $sameNamePresentation
        $sameNamePresentationHash = if ($sameNamePresentationExisted) { Get-FileSha256OrNull -Path $sameNamePresentation } else { '' }
        $presentation = Invoke-WithComRetry -MaxRetries 3 -DelayMs 800 -Action {
            $application.Presentations.Open($pptxFullPath, $true, $false, $false)
        }.GetNewClosure()
        try {
            $presentation.ExportAsFixedFormat($pdfFullPath, 2, 0, 0, 0, 0, 0, 0) | Out-Null # ppFixedFormatTypePDF, intent 0
        } catch {
            $fallbackError = $_.Exception.Message
            if (Test-Path -LiteralPath $pdfFullPath) { Remove-Item -LiteralPath $pdfFullPath -Force }
            $pdfFormat = 32 # ppSaveAsPDF fallback for hosts without fixed-format export
            try {
                Invoke-WithComRetry -MaxRetries 3 -DelayMs 800 -Action { $presentation.SaveAs($pdfFullPath, $pdfFormat) }.GetNewClosure()
            } catch {
                # A half-written PDF must not survive this failure: the
                # final-pdf step refuses to overwrite stale evidence, so a
                # leftover partial file would wedge the next rerun behind
                # 'refusing to overwrite' instead of surfacing the real
                # export error.
                if (Test-Path -LiteralPath $pdfFullPath) { Remove-Item -LiteralPath $pdfFullPath -Force }
                throw
            }
            if ((Test-Path -LiteralPath $sameNamePresentation) -and -not $sameNamePresentationExisted) {
                throw "PowerPoint SaveAs produced a presentation instead of a PDF. Fixed-format export error: $fallbackError"
            }
            if ($sameNamePresentationExisted -and (Get-FileSha256OrNull -Path $sameNamePresentation) -cne $sameNamePresentationHash) {
                throw "PowerPoint SaveAs changed a same-name presentation while exporting PDF. Fixed-format export error: $fallbackError"
            }
        }
        if (-not (Test-Path -LiteralPath $pdfFullPath) -or (Get-Item -LiteralPath $pdfFullPath).Length -le 0 -or -not (Test-PdfFileSignature -Path $pdfFullPath)) {
            # Same partial-output contract as the SaveAs fallback above: an
            # invalid PDF left in place wedges the next rerun behind the
            # stale-evidence guard instead of the real failure.
            if (Test-Path -LiteralPath $pdfFullPath) { Remove-Item -LiteralPath $pdfFullPath -Force }
            throw "PowerPoint did not create a non-empty final-chain PDF: $PdfPath"
        }
        Write-Host "  final PDF -> $(Split-Path -Leaf $PdfPath)"
        return $true
    } finally {
        if ($null -ne $presentation) {
            try { Invoke-WithComRetry -MaxRetries 2 -Action { $presentation.Close() }.GetNewClosure() | Out-Null } catch { }
            Release-ComObjectSafe $presentation
        }
        if ($null -ne $application) {
            try { Stop-PowerPointApplicationIfIdle -Application $application } catch { }
            Release-ComObjectSafe $application
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
function Complete-FinalDeliveryPackaging {
    # The in-memory object is authoritative: post-move checks must not rely on
    # JSON re-projection or re-serialize its numeric/bounds fields.
    param($Manifest)
    $receipt = [ordered]@{ applied = $false; stageDir = ''; renamedFinal = ''; movedCount = 0; note = ''; files = @(); restored = $true }
    $chain = Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null
    if ($null -eq $chain) { $receipt.note = 'no brand/highlight stage receipt; layout unchanged'; return [pscustomobject]@{ Manifest = $Manifest; Receipt = [pscustomobject]$receipt } }
    $moves = New-Object System.Collections.Generic.List[object]
    $planned = New-Object System.Collections.Generic.List[object]
    $deliveryDirs = New-Object System.Collections.Generic.List[string]
    try {
        foreach ($record in @((Get-ObjectPropertyValue -Object $chain -PropertyName 'files' -DefaultValue @()))) {
            if ([string](Get-ObjectPropertyValue -Object $record -PropertyName 'status' -DefaultValue '') -ne 'Completed') { continue }
            $inputPath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'file' -DefaultValue '')
            $sourcePath = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'brandSourcePptx' -DefaultValue '')
            $manifestFile = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'files' -DefaultValue @()) | Where-Object {
                        [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'input' -DefaultValue '') -eq $inputPath
                    }) | Select-Object -First 1
            $normalizedPath = [string](Get-ObjectPropertyValue -Object $manifestFile -PropertyName 'normalizedPptx' -DefaultValue '')
            $finalPptx = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'finalPptx' -DefaultValue '')
            if (-not (Test-Path -LiteralPath $finalPptx -PathType Leaf)) { throw "Final-chain PPTX is missing: $finalPptx" }
            $deliveryDir = Split-Path -Parent $finalPptx
            $stageDir = Join-Path (Split-Path -Parent $deliveryDir) '02_阶段副本'
            if (-not (Test-Path -LiteralPath $stageDir)) { New-Item -ItemType Directory -Path $stageDir -Force | Out-Null }
            $receipt.stageDir = $stageDir
            if (-not $deliveryDirs.Contains($deliveryDir)) { $deliveryDirs.Add($deliveryDir) }
            $sourceBase = [System.IO.Path]::GetFileNameWithoutExtension($inputPath)
            $extension = [System.IO.Path]::GetExtension($finalPptx)
            $sameNamePptx = Join-Path $deliveryDir ($sourceBase + $extension)
            if ($sameNamePptx -ieq $finalPptx) { throw "Final-chain PPTX is not a distinct stage copy: $finalPptx" }
            if (Test-Path -LiteralPath $sameNamePptx) { throw "Final delivery target already exists; refusing to overwrite evidence: $sameNamePptx" }
            $recordPdf = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'finalPdf' -DefaultValue '')
            $pdfHash = [string](Get-ObjectPropertyValue -Object $record -PropertyName 'finalPdfSha256' -DefaultValue '')
            $samePdf = Join-Path $deliveryDir ($sourceBase + '.pdf')
            $originalNormalizedPdf = [string](Get-ObjectPropertyValue -Object $manifestFile -PropertyName 'pdf' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($recordPdf) -or [string]::IsNullOrWhiteSpace($pdfHash) -or -not (Test-Path -LiteralPath $recordPdf -PathType Leaf)) { throw "Final-chain PDF receipt is incomplete: $recordPdf" }
            if ($recordPdf -ine $samePdf) { throw "Final-chain PDF is not the same-stem delivery PDF: $recordPdf expected $samePdf" }
            if (-not (Test-PdfFileSignature -Path $recordPdf) -or (Get-FileSha256OrNull -Path $recordPdf) -cne $pdfHash) { throw "Final-chain PDF bytes do not match its receipt: $recordPdf" }
            $stagePaths = @()
            foreach ($name in @('normalizedPptx', 'pdf')) {
                $stagePaths += [string](Get-ObjectPropertyValue -Object $manifestFile -PropertyName $name -DefaultValue '')
            }
            $stagePaths += Join-Path $deliveryDir ([IO.Path]::GetFileName($normalizedPath) + '.cache.json')
            if (-not [string]::IsNullOrWhiteSpace($originalNormalizedPdf) -and $originalNormalizedPdf -ine $recordPdf) {
                $stagePaths += $originalNormalizedPdf
            }
            foreach ($name in @('brandSourcePptx', 'brandPptx', 'highlightSourcePptx', 'highlightPptx')) {
                $stagePaths += [string](Get-ObjectPropertyValue -Object $record -PropertyName $name -DefaultValue '')
            }
            foreach ($stagePath in @($stagePaths | Select-Object -Unique)) {
                if ([string]::IsNullOrWhiteSpace($stagePath) -or $stagePath -eq $finalPptx -or $stagePath -eq $recordPdf) { continue }
                if (-not (Test-Path -LiteralPath $stagePath -PathType Leaf)) { continue }
                $stageSource = Get-Item -LiteralPath $stagePath
                $planned.Add([pscustomobject]@{ old = $stageSource.FullName; new = (Join-Path $stageDir $stageSource.Name); kind = 'Stage' }) | Out-Null
            }
            $planned.Add([pscustomobject]@{ old = $finalPptx; new = $sameNamePptx; kind = 'Final' }) | Out-Null
            $receipt.renamedFinal = $sameNamePptx
        }
        # Scan every delivery directory this batch produced (multi-deck runs
        # have one per deck); a loop variable must not leak across decks.
        foreach ($scanDir in @($deliveryDirs.ToArray())) {
            foreach ($report in @(Get-ChildItem -LiteralPath $scanDir -File -Filter 'physics-ppt-normalize-report.csv' -ErrorAction SilentlyContinue)) {
                $reportTarget = Join-Path (Split-Path -Parent $scanDir) ('00_检查报告/' + $report.Name)
                if (-not (Test-Path -LiteralPath $reportTarget) -or
                    (Get-FileSha256OrNull -Path $reportTarget) -eq (Get-FileSha256OrNull -Path $report.FullName)) {
                    $planned.Add([pscustomobject]@{ old = $report.FullName; new = $reportTarget; kind = 'Report' }) | Out-Null
                }
            }
        }
        # Two decks sharing one source basename would fight for the same final
        # filename; fail before any move with the collision named, instead of a
        # generic "target exists" after partial planning.
        $finalCollisions = @(@($planned.ToArray() | Where-Object { $_.kind -eq 'Final' } | Group-Object -Property new | Where-Object { $_.Count -gt 1 }))
        if ($finalCollisions.Count -gt 0) {
            throw ("Two decks deliver the same final filename; rename the source files or deliver them separately: " + (@($finalCollisions | ForEach-Object { [string]$_.Name }) -join '; '))
        }        foreach ($plan in $planned) {
            if (Test-Path -LiteralPath $plan.new) {
                $sameEvidence = $plan.kind -eq 'Report' -and
                    (Get-FileSha256OrNull -Path $plan.new) -eq (Get-FileSha256OrNull -Path $plan.old)
                if (-not $sameEvidence) { throw "Target exists; refusing to overwrite evidence: $($plan.new)" }
            }
        }
        foreach ($plan in $planned) {
            Write-Verbose "Packaging move: $($plan.old) -> $($plan.new) [$($plan.kind)]"
            $parentDir = Split-Path -Parent $plan.new
            if (-not (Test-Path -LiteralPath $parentDir)) { New-Item -ItemType Directory -Path $parentDir -Force | Out-Null }
            $temporary = Join-Path $parentDir ('.' + (Split-Path -Leaf $plan.new) + '.pending-' + [Guid]::NewGuid().ToString('N'))
            $moves.Add([pscustomobject]@{ old = $plan.old; temporary = $temporary; new = $plan.new; state = 'Moving'; kind = $plan.kind }) | Out-Null
            Move-Item -LiteralPath $plan.old -Destination $temporary -ErrorAction Stop
            $moves[-1].state = 'Moved'
            $receipt.movedCount++
        }
        foreach ($move in $moves) { Move-Item -LiteralPath $move.temporary -Destination $move.new -Force -ErrorAction Stop; $move.state = 'Committed' }
        $Manifest | Add-Member -NotePropertyName packagingReceipt -NotePropertyValue ([pscustomobject]@{ applied = $true; note = 'Final delivery layout committed after all gates.' }) -Force
        foreach ($movedFinal in @($moves.ToArray() | Where-Object { $_.kind -eq 'Final' })) {
            $deliveryRoot = Split-Path -Parent (Split-Path -Parent $movedFinal.new)
            $auditRoot = Join-Path -Path $deliveryRoot -ChildPath '17_全链最终审查'
            foreach ($auditManifestItem in @(Get-ChildItem -LiteralPath $auditRoot -Filter 'pptx-visual-audit-manifest.json' -File -Recurse -ErrorAction SilentlyContinue)) {
                $auditManifest = Get-Content -LiteralPath $auditManifestItem.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
                if ([string]$auditManifest.inputPath -eq $movedFinal.old) {
                    $auditManifest.inputPath = $movedFinal.new
                    [IO.File]::WriteAllText($auditManifestItem.FullName, ($auditManifest | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))
                }
            }
        }
        foreach ($movedFile in @($moves.ToArray())) {
            foreach ($file in @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'files' -DefaultValue @()))) {
                if ([string](Get-ObjectPropertyValue -Object $file -PropertyName 'normalizedPptx' -DefaultValue '') -eq $movedFile.old) {
                    $file | Add-Member -NotePropertyName normalizedPptx -NotePropertyValue $movedFile.new -Force
                }
                if ([string](Get-ObjectPropertyValue -Object $file -PropertyName 'pdf' -DefaultValue '') -eq $movedFile.old) {
                    $file | Add-Member -NotePropertyName pdf -NotePropertyValue $movedFile.new -Force
                }
            }
            foreach ($formulaItem in @((Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $Manifest -PropertyName 'formulaOmmlArtifacts' -DefaultValue $null) -PropertyName 'files' -DefaultValue @()))) {
                # A promoted formula output IS the final PPTX, so the Final move
                # relocated it; keep the stage receipt's outputPptx pointing at
                # the delivered bytes or the summary copy count and any later
                # consumer would follow a stale path.
                if ([string](Get-ObjectPropertyValue -Object $formulaItem -PropertyName 'outputPptx' -DefaultValue '') -eq $movedFile.old) {
                    $formulaItem | Add-Member -NotePropertyName outputPptx -NotePropertyValue $movedFile.new -Force
                }
            }
            foreach ($record in @((Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null) -PropertyName 'files' -DefaultValue @()))) {
                # promotedPreFormulaFinalPptx rides along so the delivery
                # validator's promoted-final contract keeps comparing the
                # highlight output at its post-move location.
                foreach ($name in @('brandSourcePptx', 'brandPptx', 'highlightSourcePptx', 'highlightPptx', 'finalPptx', 'promotedPreFormulaFinalPptx')) {
                    if ([string](Get-ObjectPropertyValue -Object $record -PropertyName $name -DefaultValue '') -eq $movedFile.old) {
                        $record | Add-Member -NotePropertyName $name -NotePropertyValue $movedFile.new -Force
                    }
                }
            }
            foreach ($visual in @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'finalVisualAuditArtifacts' -DefaultValue @()))) {
                if ([string](Get-ObjectPropertyValue -Object $visual -PropertyName 'finalPptx' -DefaultValue '') -eq $movedFile.old) {
                    $visual | Add-Member -NotePropertyName finalPptx -NotePropertyValue $movedFile.new -Force
                    $auditDir = [string](Get-ObjectPropertyValue -Object $visual -PropertyName 'finalVisualAuditDir' -DefaultValue '')
                    $auditManifestPath = if ([string]::IsNullOrWhiteSpace($auditDir)) { '' } else { Join-Path $auditDir 'pptx-visual-audit-manifest.json' }
                    if (-not [string]::IsNullOrWhiteSpace($auditManifestPath) -and (Test-Path -LiteralPath $auditManifestPath -PathType Leaf)) {
                        $auditRecord = Get-Content -LiteralPath $auditManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
                        if ([string](Get-ObjectPropertyValue -Object $auditRecord -PropertyName 'inputPath' -DefaultValue '') -eq $movedFile.old) {
                            $auditRecord | Add-Member -NotePropertyName inputPath -NotePropertyValue $movedFile.new -Force
                            [IO.File]::WriteAllText($auditManifestPath, ($auditRecord | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))
                        }
                    }
                }
            }
        }
        $receipt.applied = $true
        $receipt.note = 'Final delivery layout committed after all gates.'
        $receipt.files = @($moves.ToArray())
    } catch {
        $receipt.note = $_.Exception.Message
        foreach ($move in @($moves | Sort-Object { $_.old.Length } -Descending)) {
            try {
                if ($move.state -eq 'Moved' -and (Test-Path -LiteralPath $move.temporary)) { Move-Item -LiteralPath $move.temporary -Destination $move.old; $move.state = 'Restored' }
                elseif ($move.state -eq 'Committed' -and (Test-Path -LiteralPath $move.new) -and -not (Test-Path -LiteralPath $move.old)) { Move-Item -LiteralPath $move.new -Destination $move.old; $move.state = 'Restored' }
            } catch { Write-Warning "Could not restore $($move.old): $($_.Exception.Message)" }
        }
        # Honest receipt: any state the restore pass could not bring back to
        # the pre-packaging layout (including a stranded .pending-* temp) is
        # reported as unrestored rather than silently claimed clean.
        foreach ($move in @($moves.ToArray())) {
            if ($move.state -eq 'Restored') { continue }
            if ((Test-Path -LiteralPath $move.temporary) -or (Test-Path -LiteralPath $move.new)) { $receipt.restored = $false; break }
        }
        $receipt.files = @($moves.ToArray())
    }
    return [pscustomobject]@{ Manifest = $Manifest; Receipt = [pscustomobject]$receipt }
}

function Invoke-FinalChainVisualAudit {
    <#  The pre-chain visual audit deliberately covers the normalized copy.
        Audit the final style
        copy against the normalized audit so newly introduced clipping,
        overflow, or unreadable text blocks the chain.

        The final audit ALWAYS runs the rule audit and binds its page images
        to the exact final PPTX bytes: Get-FullChainDeliveryFailures rejects
        final pages without a rule-audit baseline, so a light path that only
        renders pages would fail every delivery. What -IncludeVisualAudit
        controls is whether the NORMALIZED baseline exists to adjudicate
        against: without it the status is NeedsReviewNoNormalizedBaseline
        (gate-accepted, flagged for review); with it, new-error/warning
        comparison blocks the chain. #>
    param(
        $Manifest,
        [string]$OutputRoot
    )
    $items = New-Object System.Collections.Generic.List[object]
    $auditRoot = Join-Path $OutputRoot '17_全链最终审查'
    if (-not (Test-Path -LiteralPath $auditRoot)) {
        New-Item -ItemType Directory -Path $auditRoot -Force | Out-Null
    }
    foreach ($file in @($Manifest.files)) {
        $record = [ordered]@{
            file = [string]$file.input
            finalPptx = $null
            finalVisualAuditDir = $null
            finalVisualAuditCsv = $null
            finalVisualAuditContactSheet = $null
            finalPptxSha256 = ''
            finalPageCount = 0
            status = 'SkippedNoFinalPptx'
            error = ''
            visualAuditStatus = 'SkippedNoRuleAudit'
            visualAuditErrorCount = 0
            visualAuditWarningCount = 0
            visualConfirmationCsv = $null
            visualConfirmationGateStatus = 'Skipped'
            newErrorCount = 0
            newWarningCount = 0
            ruleAuditEnabled = $false
        }
        $chainFile = @((Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $Manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null) -PropertyName 'files' -DefaultValue @()) | Where-Object {
            [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq [string]$file.input
        }) | Select-Object -First 1
        if ($null -eq $chainFile) { $items.Add([pscustomobject]$record) | Out-Null; continue }
        $finalPptx = [string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'finalPptx' -DefaultValue '')
        $record.finalPptx = if (-not [string]::IsNullOrWhiteSpace($finalPptx) -and (Test-Path -LiteralPath $finalPptx)) { $finalPptx } else { $null }
        if ($null -eq $record.finalPptx) {
            $record.status = 'FailedNoFinalPptx'
            $items.Add([pscustomobject]$record) | Out-Null
            continue
        }
        $safeName = [string]$file.outputStem
        $finalAuditDir = Join-Path -Path $auditRoot -ChildPath $safeName
        $finalAuditCsv = Join-Path $finalAuditDir 'pptx-visual-audit.csv'
        $finalAuditManifestPath = Join-Path $finalAuditDir 'pptx-visual-audit-manifest.json'
        $finalContactSheet = Join-Path $finalAuditDir 'pptx-visual-audit.contact-sheet.png'
        [IO.Directory]::CreateDirectory($finalAuditDir) | Out-Null
        $record.finalVisualAuditDir = $finalAuditDir
        $record.finalVisualAuditCsv = $finalAuditCsv
        $record.finalVisualAuditContactSheet = $finalContactSheet
        $visualArtifact = @((Get-ObjectPropertyValue -Object $Manifest -PropertyName 'visualAuditArtifacts' -DefaultValue @()) | Where-Object {
            [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq [string]$file.input
        }) | Select-Object -First 1
        $normalizedAuditDir = [string](Get-ObjectPropertyValue -Object $visualArtifact -PropertyName 'visualAuditDir' -DefaultValue '')
        try {
            if ([string]::IsNullOrWhiteSpace($safeName)) {
                throw "Final visual audit cannot determine the output stem for $($file.input)."
            }
            # A rule audit must bind page images to the exact final bytes.
            # A prior page set is retained only when its manifest carries
            # the matching source hash; otherwise it is regenerated.
            $finalAuditManifest = Read-JsonObject -Path ([string]$finalAuditManifestPath)
            $auditedPptx = [string](Get-ObjectPropertyValue -Object $finalAuditManifest -PropertyName 'inputPath' -DefaultValue '')
            $auditedSha256 = [string](Get-ObjectPropertyValue -Object $finalAuditManifest -PropertyName 'inputSha256' -DefaultValue '')
            $auditReusable = Test-FinalVisualAuditEvidence -AuditManifest $finalAuditManifest -FinalPptxPath $finalPptx -AuditOutputDir $finalAuditDir -AuditCsvPath $finalAuditCsv
            if (-not $auditReusable) {
                & (Join-Path $PSScriptRoot 'Export-PptxVisualAudit.ps1') -InputPath ([string]$finalPptx) -OutputDir $finalAuditDir -ContactSheet | Out-Host
                $finalAuditManifest = Read-JsonObject -Path ([string]$finalAuditManifestPath)
                $auditedPptx = [string](Get-ObjectPropertyValue -Object $finalAuditManifest -PropertyName 'inputPath' -DefaultValue '')
                $auditedSha256 = [string](Get-ObjectPropertyValue -Object $finalAuditManifest -PropertyName 'inputSha256' -DefaultValue '')
            }
            if ($null -eq $finalAuditManifest -or [string]::IsNullOrWhiteSpace($auditedPptx) -or $auditedPptx -ine $finalPptx) {
                throw 'Final visual audit is not bound to the exact final PPTX bytes.'
            }
            $currentFinalHash = Get-FileSha256OrNull -Path ([string]$finalPptx)
            if (-not [string]::IsNullOrWhiteSpace($auditedSha256) -and $auditedSha256 -cne $currentFinalHash) {
                throw 'Final visual audit input hash is inconsistent with the exact final PPTX bytes.'
            }
            $record.ruleAuditEnabled = $true
            $record.finalPageCount = [int](Get-ObjectPropertyValue -Object $finalAuditManifest -PropertyName 'exportedSlideCount' -DefaultValue 0)
            $record.visualAuditStatus = 'Completed'
            $record.visualAuditErrorCount = [int](Get-ObjectPropertyValue -Object $finalAuditManifest -PropertyName 'errorCount' -DefaultValue 0)
            $record.visualAuditWarningCount = [int](Get-ObjectPropertyValue -Object $finalAuditManifest -PropertyName 'warningCount' -DefaultValue 0)
            if (-not [string]::IsNullOrWhiteSpace($normalizedAuditDir) -and (Test-Path -LiteralPath $normalizedAuditDir)) {
                $confirmation = Invoke-VisualConfirmationArtifact -VisualAuditDir $finalAuditDir -BaselineVisualAuditDir $normalizedAuditDir
                $record.visualConfirmationCsv = $confirmation.csv
                $record.visualConfirmationGateStatus = $confirmation.gateStatus
                $record.visualAuditStatus = if ($confirmation.gateStatus -eq 'Passed') { 'Passed' } else { $confirmation.status }
                $record.newErrorCount = [int]$confirmation.newErrorCount
                $record.newWarningCount = [int]$confirmation.newWarningCount
            } else {
                $record.visualAuditStatus = 'NeedsReviewNoNormalizedBaseline'
            }
            $record.finalPptxSha256 = $currentFinalHash
            $expectedSlides = [int](Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $file -PropertyName 'validation' -DefaultValue $null) -PropertyName 'expectedSlides' -DefaultValue 0)
            if ($expectedSlides -gt 0 -and $record.finalPageCount -ne $expectedSlides) {
                $record.status = 'FailedPageCount'
                $record.error = "Rendered final pages $($record.finalPageCount), expected $expectedSlides."
            } else {
                $record.status = 'Completed'
            }
        } catch {
            $record.status = 'Failed'
            $record.error = $_.Exception.Message
        }
        $items.Add([pscustomobject]$record) | Out-Null
    }
    return [pscustomobject]@{ files = @($items.ToArray()) }
}

function Test-FinalVisualAuditEvidence {
    param(
        $AuditManifest,
        [string]$FinalPptxPath,
        [string]$AuditOutputDir,
        [string]$AuditCsvPath
    )
    if ([string]::IsNullOrWhiteSpace($FinalPptxPath) -or
        [string]::IsNullOrWhiteSpace($AuditOutputDir) -or
        [string]::IsNullOrWhiteSpace($AuditCsvPath)) {
        return $false
    }
    if ($null -eq $AuditManifest -or -not (Test-Path -LiteralPath $AuditCsvPath -PathType Leaf)) {
        return $false
    }
    $recordedPath = [string](Get-ObjectPropertyValue -Object $AuditManifest -PropertyName 'inputPath' -DefaultValue '')
    $recordedHash = [string](Get-ObjectPropertyValue -Object $AuditManifest -PropertyName 'inputSha256' -DefaultValue '')
    $recordedDir = [string](Get-ObjectPropertyValue -Object $AuditManifest -PropertyName 'outputDir' -DefaultValue '')
    $currentHash = Get-FileSha256OrNull -Path $FinalPptxPath
    return (-not [string]::IsNullOrWhiteSpace($recordedHash) -and
        $recordedPath -ieq $FinalPptxPath -and $recordedHash -ceq $currentHash -and
        $recordedDir -ieq $AuditOutputDir)
}

function Invoke-FormulaOmmlArtifacts {
    param(
        $Manifest,
        [string]$FormulaReviewIndex,
        [string]$OutputRoot,
        [int]$MaxItems,
        [bool]$RunVisualAudit
    )

    $copyRoot = Join-Path $OutputRoot '14_公式OMML副本'
    $candidateDir = Join-Path $copyRoot '_candidates'
    $reviewRoot = Join-Path $OutputRoot '15_公式OMML审查'
    foreach ($dir in @($copyRoot, $candidateDir, $reviewRoot)) {
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }

    $candidateCsv = Join-Path $candidateDir 'formula-omml-candidates.csv'
    $candidateManifestPath = Join-Path $candidateDir 'formula-omml-candidates-manifest.json'
    $result = [ordered]@{
        formulaReviewCsv = $FormulaReviewIndex
        candidateDir = $candidateDir
        candidateCsv = $null
        candidateStatus = 'Pending'
        candidateError = ''
        candidateCount = 0
        generatedCandidateCount = 0
        failedCandidateCount = 0
        visualAuditEnabled = $RunVisualAudit
        files = @()
    }

    if ([string]::IsNullOrWhiteSpace($FormulaReviewIndex) -or -not (Test-Path -LiteralPath $FormulaReviewIndex)) {
        $result.candidateStatus = 'SkippedNoFormulaReviewCsv'
        return [pscustomobject]$result
    }

    try {
        & (Join-Path $PSScriptRoot 'Export-FormulaOmmlCandidates.ps1') -FormulaReviewCsv $FormulaReviewIndex -OutputDir $candidateDir -MaxItems $MaxItems
        $candidateManifest = Read-JsonObject -Path $candidateManifestPath
        $result.candidateCsv = if (Test-Path -LiteralPath $candidateCsv) { $candidateCsv } else { $null }
        $result.candidateStatus = 'Completed'
        $result.candidateCount = [int](Get-ObjectPropertyValue -Object $candidateManifest -PropertyName 'candidateCount' -DefaultValue 0)
        $result.generatedCandidateCount = [int](Get-ObjectPropertyValue -Object $candidateManifest -PropertyName 'generatedCount' -DefaultValue 0)
        $result.failedCandidateCount = [int](Get-ObjectPropertyValue -Object $candidateManifest -PropertyName 'failedCount' -DefaultValue 0)
    } catch {
        $result.candidateStatus = 'Failed'
        $result.candidateError = $_.Exception.Message
        return [pscustomobject]$result
    }

    if (-not (Test-Path -LiteralPath $candidateCsv)) {
        $result.candidateStatus = 'FailedNoCandidateCsv'
        return [pscustomobject]$result
    }

    $dotnet = Resolve-DotNetCommand
    $validatorProject = Join-Path $PSScriptRoot 'FormulaOfficeMathValidator\FormulaOfficeMathValidator.csproj'
    $items = New-Object System.Collections.Generic.List[object]
    $formulaReviewRows = @()
    try {
        $formulaReviewRows = @(Import-Csv -LiteralPath $FormulaReviewIndex -Encoding UTF8)
    } catch {
        $formulaReviewRows = @()
    }

    foreach ($file in @($Manifest.files)) {
        $inputName = Split-Path $file.input -Leaf
        $safeName = [string]$file.outputStem
        $sourcePptx = ''
        $sourceKind = 'Normalized'

        $visualArtifacts = @()
        if ($Manifest.PSObject.Properties.Name -contains 'visualAuditArtifacts') {
            $visualArtifacts = @($Manifest.visualAuditArtifacts | Where-Object {
                (Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq $file.input
            })
        }
        foreach ($visual in $visualArtifacts) {
            $fixed = Get-ObjectPropertyValue -Object $visual -PropertyName 'fixedPptx' -DefaultValue ''
            if (-not [string]::IsNullOrWhiteSpace($fixed) -and (Test-Path -LiteralPath $fixed)) {
                $sourcePptx = $fixed
                $sourceKind = 'VisualFixed'
                break
            }
        }
        if ([string]::IsNullOrWhiteSpace($sourcePptx) -and $Manifest.PSObject.Properties.Name -contains 'brandStageArtifacts') {
            # A brand/highlight chain ran for this deck: the formula stage must
            # convert the final chain copy, or the styled callout deliverable
            # would ship without the converted formulas.
            foreach ($chainFile in @(Get-ObjectPropertyValue -Object $Manifest.brandStageArtifacts -PropertyName 'files' -DefaultValue @())) {
                if ((Get-ObjectPropertyValue -Object $chainFile -PropertyName 'file' -DefaultValue '') -ne $file.input) { continue }
                $chainCandidate = Get-ObjectPropertyValue -Object $chainFile -PropertyName 'finalPptx' -DefaultValue ''
                if (-not [string]::IsNullOrWhiteSpace($chainCandidate) -and (Test-Path -LiteralPath $chainCandidate)) {
                    $sourcePptx = $chainCandidate
                    $sourceKind = 'BrandChain'
                }
            }
        }
        if ([string]::IsNullOrWhiteSpace($sourcePptx)) {
            $sourcePptx = [string]$file.normalizedPptx
        }

        $fileCopyDir = Join-Path $copyRoot $safeName
        $fileReviewDir = Join-Path $reviewRoot $safeName
        foreach ($dir in @($fileCopyDir, $fileReviewDir)) {
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        }

        $outputPptx = $null
        $applyReport = Join-Path $fileCopyDir 'formula-omml-apply-report.csv'
        $validatorJson = Join-Path $fileReviewDir 'formula-omml-validator.json'
        $visualAuditCsv = Join-Path $fileReviewDir 'pptx-visual-audit.csv'
        $visualAuditContactSheet = Join-Path $fileReviewDir 'pptx-visual-audit.contact-sheet.png'

        $applyStatus = 'SkippedNoSourcePptx'
        $applyError = ''
        [int]$insertedCount = 0
        [int]$applyIssueCount = 0
        [int]$fileCandidateCount = 0
        $validatorStatus = 'SkippedNoOutput'
        $validatorError = ''
        [int]$openXmlErrorCount = 0
        [int]$a14MathCount = 0
        [int]$officeMathCount = 0
        $visualAuditStatus = 'SkippedNoOutput'
        $visualAuditError = ''
        [int]$visualAuditErrorCount = 0
        [int]$visualAuditWarningCount = 0
        $visualConfirmation = $null
        $baselineVisualAuditDir = ''
        [int]$baselineVisualAuditErrorCount = 0
        [int]$baselineVisualAuditWarningCount = 0
        $automationGateStatus = 'Skipped'
        $automationGateReason = ''

        $fileCandidateCount = @(
            $formulaReviewRows |
                Where-Object {
                    $_.SuggestedAction -eq 'ReviewWhitelistConversion' -and (
                        ($null -ne $_.PSObject.Properties['FilePath'] -and $_.FilePath -eq $file.input) -or
                        ($null -ne $_.PSObject.Properties['FileRelativePath'] -and $_.FileRelativePath -eq $file.inputRelativePath)
                    )
                }
        ).Count

        if ($fileCandidateCount -le 0) {
            $applyStatus = 'SkippedNoFormulaWhitelistCandidate'
        } elseif (-not [string]::IsNullOrWhiteSpace($sourcePptx) -and (Test-Path -LiteralPath $sourcePptx)) {
            $sourceBase = [System.IO.Path]::GetFileNameWithoutExtension($sourcePptx)
            $sourceExt = [System.IO.Path]::GetExtension($sourcePptx)
            $outputPptx = Join-Path $fileCopyDir ($sourceBase + '.formula-omml' + $sourceExt)
            try {
                & (Join-Path $PSScriptRoot 'Apply-FormulaOmmlWhitelist.ps1') -InputPath $sourcePptx -FormulaReviewCsv $FormulaReviewIndex -OmmlCandidateCsv $candidateCsv -OutputPath $outputPptx -ReportPath $applyReport -ReviewFileName $file.input -MaxItems $MaxItems
                $applyStatus = if (Test-Path -LiteralPath $outputPptx) { 'Completed' } else { 'FailedNoOutput' }
            } catch {
                $applyStatus = 'Failed'
                $applyError = $_.Exception.Message
            }

            if (Test-Path -LiteralPath $applyReport) {
                $applyRows = @(Import-Csv -LiteralPath $applyReport -Encoding UTF8)
                $insertedCount = @($applyRows | Where-Object { $_.Issue -eq 'FormulaOmmlInserted' }).Count
                $applyIssueCount = @($applyRows | Where-Object { $_.Issue -notin @('FormulaOmmlInserted', 'SavedAs') }).Count
            }
        }

        # --- whitelist ink guard (shrink-only) ---
        # OMML laid out inside the author's own textbox renders wider/taller
        # than the upright CJK text it replaced: 18.2 shipped R= answer chips
        # whose Cambria ink crossed into the author's 55Ω boxes, and an R=
        # row whose taller ink closed onto the P= row below (the 6pt box
        # overlap the author's small text ink had papered over). Whitelist
        # shapes are author objects, so this guard only shrinks fonts back
        # toward the author footprint — it never moves the shape.
        $inkGuardStatus = 'SkippedNoInsert'
        $inkGuardAdjustedCount = 0
        $inkGuardError = ''
        $inkGuardReport = Join-Path $fileReviewDir 'formula-omml-ink-guard.csv'
        if ($applyStatus -eq 'Completed' -and $insertedCount -gt 0 -and (Test-Path -LiteralPath $applyReport) -and (Test-Path -LiteralPath $outputPptx)) {
            try {
                $guardTargets = @(@(Import-Csv -LiteralPath $applyReport -Encoding UTF8) |
                    Where-Object { $_.Issue -eq 'FormulaOmmlInserted' } |
                    ForEach-Object {
                        $guardIdMatch = [regex]::Match([string]$_.Details, 'shapeId=(\d+)')
                        if (-not $guardIdMatch.Success -or [int]$guardIdMatch.Groups[1].Value -le 0) {
                            throw ("Whitelist apply report row carries no usable shapeId; the ink guard cannot target shapes safely: slide={0} shape={1}" -f $_.Slide, $_.Shape)
                        }
                        [pscustomobject]@{ Slide = [int]$_.Slide; ShapeId = [int]$guardIdMatch.Groups[1].Value; Name = [string]$_.Shape }
                    } |
                    Sort-Object Slide, ShapeId -Unique)
                if ($guardTargets.Count -gt 0) {
                    $guardMeasurements = Measure-FormulaShapeRenderBoundsByName -PptxPath $outputPptx -Targets $guardTargets
                    $unmeasured = @(@($guardMeasurements) | Where-Object { [double]$_.TextBoundHeightPt -lt 0 })
                    if ($unmeasured.Count -gt 0) {
                        throw ("Ink guard could not measure in PowerPoint: {0}" -f (($unmeasured | ForEach-Object { 'slide={0} {1}' -f $_.Slide, $_.Name }) -join '; '))
                    }
                    $guardSlideNumbers = @(@($guardMeasurements) | ForEach-Object { [int]$_.Slide } | Sort-Object -Unique)
                    $guardSlideW = [double]$guardMeasurements[0].SlideWidthPt
                    $guardSlideH = [double]$guardMeasurements[0].SlideHeightPt
                    $guardPartMap = $null
                    $guardPartMapZip = [System.IO.Compression.ZipFile]::Open([System.IO.Path]::GetFullPath($outputPptx), [System.IO.Compression.ZipArchiveMode]::Read)
                    try { $guardPartMap = Get-PresentationOrderSlidePartMap -Zip $guardPartMapZip } finally { $guardPartMapZip.Dispose() }
                    $guardReportRows = New-Object System.Collections.Generic.List[object]
                    $guardResolved = $false
                    foreach ($round in 1..2) {
                        $guardSiblings = Get-FormulaSlideSiblingRects -PptxPath $outputPptx -PartByPresentationOrder $guardPartMap -SlideNumbers $guardSlideNumbers
                        $guardPlan = Get-FormulaOmmlCollisionPlan -Measurements $guardMeasurements -SiblingRects $guardSiblings `
                            -SlideWidthPt $guardSlideW -SlideHeightPt $guardSlideH -ShrinkOnly -InkAnchoredLeft
                        foreach ($planRow in @($guardPlan)) {
                            $guardReportRows.Add([pscustomobject]@{
                                Round = $round
                                Slide = $planRow.Slide
                                Shape = $planRow.Shape
                                ShapeId = $planRow.ShapeId
                                Neighbor = $planRow.Neighbor
                                NeighborKind = $planRow.NeighborKind
                                OverlapPt = $planRow.OverlapPt
                                Action = $planRow.Action
                                NewSizePt = $planRow.NewSizePt
                                Status = if ([string]$planRow.Action -eq 'Unresolved') { 'Unresolved' } else { 'Planned' }
                                Reason = $planRow.Reason
                            }) | Out-Null
                        }
                        if (@($guardPlan).Count -eq 0) { $guardResolved = $true; break }
                        if (@(@($guardPlan) | Where-Object { [string]$_.Action -eq 'Unresolvable' }).Count -gt 0) { break }
                        $null = Repair-FormulaOmmlShapeGeometry -PptxPath $outputPptx -Plans @($guardPlan)
                        $guardMeasurements = Measure-FormulaShapeRenderBoundsByName -PptxPath $outputPptx -Targets $guardTargets
                    }
                    if (-not $guardResolved) {
                        $guardSiblings = Get-FormulaSlideSiblingRects -PptxPath $outputPptx -PartByPresentationOrder $guardPartMap -SlideNumbers $guardSlideNumbers
                        $guardPlan = Get-FormulaOmmlCollisionPlan -Measurements $guardMeasurements -SiblingRects $guardSiblings `
                            -SlideWidthPt $guardSlideW -SlideHeightPt $guardSlideH -ShrinkOnly -InkAnchoredLeft
                        foreach ($planRow in @($guardPlan)) {
                            $guardReportRows.Add([pscustomobject]@{
                                Round = 'final'
                                Slide = $planRow.Slide
                                Shape = $planRow.Shape
                                Neighbor = $planRow.Neighbor
                                NeighborKind = $planRow.NeighborKind
                                OverlapPt = $planRow.OverlapPt
                                Action = $planRow.Action
                                NewSizePt = $planRow.NewSizePt
                                Status = 'Unresolved'
                                Reason = $planRow.Reason
                            }) | Out-Null
                        }
                        if (@($guardPlan).Count -gt 0) {
                            throw ("Whitelist OMML ink still collides with siblings after the shrink rounds: {0}" -f (($guardPlan | ForEach-Object { 'slide={0} {1} vs {2} ({3:N1}pt)' -f $_.Slide, $_.Shape, $_.Neighbor, $_.OverlapPt }) -join '; '))
                        }
                    }
                    Write-Utf8BomCsv -InputObject $guardReportRows.ToArray() -Path $inkGuardReport
                    $inkGuardAdjustedCount = @($guardReportRows | Where-Object { [string]$_.Action -eq 'Shrink' }).Count
                    $inkGuardStatus = 'Completed'
                }
            } catch {
                $inkGuardStatus = 'Failed'
                $inkGuardError = $_.Exception.Message
                # Persist the failure itself: a lost error message (the v9
                # first run died upstream before the manifest landed) is not
                # diagnosable after the fact.
                try {
                    $guardFailureRows = @([pscustomobject]@{
                        Round = 'guard'
                        Slide = ''
                        Shape = ''
                        Neighbor = ''
                        NeighborKind = ''
                        OverlapPt = ''
                        Action = 'GuardFailed'
                        NewSizePt = ''
                        Status = 'Failed'
                        Reason = $inkGuardError
                    })
                    Write-Utf8BomCsv -InputObject $guardFailureRows -Path $inkGuardReport
                } catch { }
            }
        }

        if (-not [string]::IsNullOrWhiteSpace($outputPptx) -and (Test-Path -LiteralPath $outputPptx)) {
            if ([string]::IsNullOrWhiteSpace($dotnet)) {
                $validatorStatus = 'SkippedDotNetMissing'
            } elseif (-not (Test-Path -LiteralPath $validatorProject)) {
                $validatorStatus = 'SkippedValidatorMissing'
            } else {
                try {
                    # Lower EAP around the native call: on Windows PowerShell 5.1,
                    # build warnings on stderr would otherwise become terminating
                    # errors even when the validator itself succeeds.
                    $previousEap = $ErrorActionPreference
                    $ErrorActionPreference = 'Continue'
                    try {
                        $validatorOutput = & $dotnet run --project $validatorProject -c Release -- $outputPptx --max-errors 20 2>&1
                    } finally {
                        $ErrorActionPreference = $previousEap
                    }
                    $validatorText = ($validatorOutput | ForEach-Object { [string]$_ }) -join [Environment]::NewLine
                    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
                    [System.IO.File]::WriteAllText($validatorJson, $validatorText, $utf8Bom)
                    $jsonStart = $validatorText.IndexOf('{')
                    $jsonEnd = $validatorText.LastIndexOf('}')
                    if ($jsonStart -lt 0 -or $jsonEnd -lt $jsonStart) {
                        throw 'Validator output did not contain JSON.'
                    }
                    $validatorJsonObject = $validatorText.Substring($jsonStart, $jsonEnd - $jsonStart + 1) | ConvertFrom-Json
                    $openXmlErrorCount = [int](Get-ObjectPropertyValue -Object $validatorJsonObject -PropertyName 'OpenXmlErrorCount' -DefaultValue 0)
                    $a14MathCount = [int](Get-ObjectPropertyValue -Object $validatorJsonObject -PropertyName 'A14MathCount' -DefaultValue 0)
                    $officeMathCount = [int](Get-ObjectPropertyValue -Object $validatorJsonObject -PropertyName 'OfficeMathCount' -DefaultValue 0)
                    $validatorStatus = if ($LASTEXITCODE -eq 0) { 'Completed' } else { 'Failed' }
                } catch {
                    $validatorStatus = 'Failed'
                    $validatorError = $_.Exception.Message
                }
            }

            if ($RunVisualAudit) {
                try {
                    & (Join-Path $PSScriptRoot 'Export-PptxVisualAudit.ps1') -InputPath $outputPptx -OutputDir $fileReviewDir -ContactSheet
                    $visualManifest = Read-JsonObject -Path (Join-Path $fileReviewDir 'pptx-visual-audit-manifest.json')
                    $visualAuditErrorCount = [int](Get-ObjectPropertyValue -Object $visualManifest -PropertyName 'errorCount' -DefaultValue 0)
                    $visualAuditWarningCount = [int](Get-ObjectPropertyValue -Object $visualManifest -PropertyName 'warningCount' -DefaultValue 0)
                    $visualAuditStatus = 'Completed'
                } catch {
                    $visualAuditStatus = 'Failed'
                    $visualAuditError = $_.Exception.Message
                }
            } else {
                $visualAuditStatus = 'SkippedFastFormulaProfile'
            }
        }

        foreach ($visual in $visualArtifacts) {
            if ($sourceKind -eq 'VisualFixed') {
                $baselineVisualAuditErrorCount = [int](Get-ObjectPropertyValue -Object $visual -PropertyName 'fixedVisualAuditErrorCount' -DefaultValue 0)
                $baselineVisualAuditWarningCount = [int](Get-ObjectPropertyValue -Object $visual -PropertyName 'fixedVisualAuditWarningCount' -DefaultValue 0)
                $baselineVisualAuditDir = [string](Get-ObjectPropertyValue -Object $visual -PropertyName 'fixedVisualAuditDir' -DefaultValue '')
            } else {
                $baselineVisualAuditErrorCount = [int](Get-ObjectPropertyValue -Object $visual -PropertyName 'visualAuditErrorCount' -DefaultValue 0)
                $baselineVisualAuditWarningCount = [int](Get-ObjectPropertyValue -Object $visual -PropertyName 'visualAuditWarningCount' -DefaultValue 0)
                $baselineVisualAuditDir = [string](Get-ObjectPropertyValue -Object $visual -PropertyName 'visualAuditDir' -DefaultValue '')
            }
            break
        }

        if ($RunVisualAudit -and $visualAuditStatus -eq 'Completed') {
            $visualConfirmation = Invoke-VisualConfirmationArtifact -VisualAuditDir $fileReviewDir -BaselineVisualAuditDir $baselineVisualAuditDir
        }

        if ($fileCandidateCount -le 0) {
            $automationGateStatus = 'Skipped'
            $automationGateReason = 'No formula whitelist candidate for this file.'
        } elseif ($applyStatus -ne 'Completed') {
            $automationGateStatus = 'Failed'
            $automationGateReason = "OMML apply status is $applyStatus."
        } elseif ($insertedCount -le 0) {
            $automationGateStatus = 'Failed'
            $automationGateReason = 'No OMML formula was inserted.'
        } elseif ($applyIssueCount -gt 0) {
            $automationGateStatus = 'Failed'
            $automationGateReason = "OMML apply report has $applyIssueCount issue(s)."
        } elseif ($inkGuardStatus -eq 'Failed') {
            $automationGateStatus = 'Failed'
            $automationGateReason = "Whitelist ink guard failed: $inkGuardError"
        } elseif ($validatorStatus -ne 'Completed' -or $openXmlErrorCount -gt 0) {
            $automationGateStatus = 'Failed'
            $automationGateReason = "Open XML validator status is $validatorStatus with $openXmlErrorCount error(s)."
        } elseif (-not $RunVisualAudit) {
            $automationGateStatus = 'Passed'
            $automationGateReason = 'Fast formula profile passed: whitelist, OMML write, and Open XML validation passed; rendered visual audit was skipped.'
        } elseif ($visualAuditStatus -ne 'Completed') {
            $automationGateStatus = 'Failed'
            $automationGateReason = "Visual audit status is $visualAuditStatus."
        } elseif ($null -eq $visualConfirmation -or $visualConfirmation.gateStatus -ne 'Passed') {
            $gate = if ($null -eq $visualConfirmation) { 'Skipped' } else { $visualConfirmation.gateStatus }
            $status = if ($null -eq $visualConfirmation) { 'Skipped' } else { $visualConfirmation.status }
            $automationGateStatus = 'Failed'
            $automationGateReason = "Visual confirmation gate is $gate ($status)."
        } elseif ($visualAuditErrorCount -gt $baselineVisualAuditErrorCount) {
            $automationGateStatus = 'Failed'
            $automationGateReason = "Visual audit errors increased from $baselineVisualAuditErrorCount to $visualAuditErrorCount."
        } else {
            $automationGateStatus = 'Passed'
            $automationGateReason = 'Whitelist, Open XML validation, PowerPoint render, visual confirmation, and visual audit baseline gate passed.'
        }

        $items.Add([pscustomobject]@{
            file = $file.input
            fileRelativePath = $file.inputRelativePath
            sourcePptx = $sourcePptx
            sourceKind = $sourceKind
            outputPptx = if (-not [string]::IsNullOrWhiteSpace($outputPptx) -and (Test-Path -LiteralPath $outputPptx)) { $outputPptx } else { $null }
            applyReport = if (Test-Path -LiteralPath $applyReport) { $applyReport } else { $null }
            applyStatus = $applyStatus
            applyError = $applyError
            fileCandidateCount = $fileCandidateCount
            insertedCount = $insertedCount
            applyIssueCount = $applyIssueCount
            inkGuardStatus = $inkGuardStatus
            inkGuardAdjustedCount = $inkGuardAdjustedCount
            inkGuardReport = if (Test-Path -LiteralPath $inkGuardReport) { $inkGuardReport } else { $null }
            inkGuardError = $inkGuardError
            validatorJson = if (Test-Path -LiteralPath $validatorJson) { $validatorJson } else { $null }
            validatorStatus = $validatorStatus
            validatorError = $validatorError
            openXmlErrorCount = $openXmlErrorCount
            a14MathCount = $a14MathCount
            officeMathCount = $officeMathCount
            visualAuditDir = $fileReviewDir
            visualAuditCsv = if (Test-Path -LiteralPath $visualAuditCsv) { $visualAuditCsv } else { $null }
            visualAuditContactSheet = if (Test-Path -LiteralPath $visualAuditContactSheet) { $visualAuditContactSheet } else { $null }
            visualAuditStatus = $visualAuditStatus
            visualAuditError = $visualAuditError
            visualAuditErrorCount = $visualAuditErrorCount
            visualAuditWarningCount = $visualAuditWarningCount
            visualConfirmationStatus = if ($null -ne $visualConfirmation) { $visualConfirmation.status } else { 'SkippedNoAudit' }
            visualConfirmationGateStatus = if ($null -ne $visualConfirmation) { $visualConfirmation.gateStatus } else { 'Skipped' }
            visualConfirmationCsv = if ($null -ne $visualConfirmation) { $visualConfirmation.csv } else { $null }
            visualConfirmationManifest = if ($null -ne $visualConfirmation) { $visualConfirmation.manifest } else { $null }
            visualConfirmationContactSheet = if ($null -ne $visualConfirmation) { $visualConfirmation.contactSheet } else { $null }
            visualConfirmationError = if ($null -ne $visualConfirmation) { $visualConfirmation.error } else { '' }
            visualConfirmationNeedsReviewCount = if ($null -ne $visualConfirmation) { $visualConfirmation.needsReviewCount } else { 0 }
            visualConfirmationFailedCount = if ($null -ne $visualConfirmation) { $visualConfirmation.failedCount } else { 0 }
            visualConfirmationNewErrorCount = if ($null -ne $visualConfirmation) { $visualConfirmation.newErrorCount } else { 0 }
            visualConfirmationNewWarningCount = if ($null -ne $visualConfirmation) { $visualConfirmation.newWarningCount } else { 0 }
            baselineVisualAuditDir = $baselineVisualAuditDir
            baselineVisualAuditErrorCount = $baselineVisualAuditErrorCount
            baselineVisualAuditWarningCount = $baselineVisualAuditWarningCount
            automationGateStatus = $automationGateStatus
            automationGateReason = $automationGateReason
        }) | Out-Null
    }

    $result.files = @($items.ToArray())
    # Aggregate with a plain foreach: wrapping the List[object] in @() inside
    # an expression trips the pwsh 7.6+ binder ("Argument types do not
    # match", powershell-76-binder-gotchas) and crashed the 18.2 v9 chain.
    $failedGuardCount = 0
    $completedGuardCount = 0
    $inkGuardAdjustedSum = 0
    foreach ($item in $items) {
        $guardItemStatus = [string](Get-ObjectPropertyValue -Object $item -PropertyName 'inkGuardStatus' -DefaultValue '')
        if ($guardItemStatus -eq 'Failed') { $failedGuardCount++ }
        if ($guardItemStatus -eq 'Completed') { $completedGuardCount++ }
        $inkGuardAdjustedSum += [int](Get-ObjectPropertyValue -Object $item -PropertyName 'inkGuardAdjustedCount' -DefaultValue 0)
    }
    $result.inkGuardStatus = if ($failedGuardCount -gt 0) { 'Failed' } elseif ($completedGuardCount -gt 0) { 'Completed' } else { 'SkippedNoInsert' }
    $result.inkGuardAdjustedCount = $inkGuardAdjustedSum
    return [pscustomobject]$result
}

function Invoke-InvariantGate {
    param(
        [System.IO.FileInfo[]]$Files,
        [string]$OutputRoot,
        [string]$NormalizedDir,
        $IdentityMap,
        [string]$Mode,
        [bool]$AllowAdvanceOnClickDisable = $true
    )

    $gateRoot = Join-Path $OutputRoot '16_不可变快照'
    if (-not (Test-Path -LiteralPath $gateRoot)) { New-Item -ItemType Directory -Path $gateRoot -Force | Out-Null }
    $snapshotScript = Join-Path $PSScriptRoot 'Export-PptxInvariantSnapshot.ps1'
    $compareScript = Join-Path $PSScriptRoot 'Compare-PptxInvariantSnapshot.ps1'
    $items = New-Object System.Collections.Generic.List[object]

    if ($Mode -eq 'CheckOnly') {
        return [pscustomobject]@{ enabled = $false; status = 'SkippedCheckOnly'; root = $gateRoot; files = @() }
    }

    foreach ($file in $Files) {
        $identity = $IdentityMap[$file.FullName]
        $safeStem = [string]$identity.safeStem
        $normalized = Join-Path $NormalizedDir "$safeStem.normalized$($file.Extension)"
        $beforeSnapshot = Join-Path $gateRoot "$safeStem.before.json"
        $afterSnapshot = Join-Path $gateRoot "$safeStem.after.json"
        $compareResult = Join-Path $gateRoot "$safeStem.compare.json"
        $item = [ordered]@{ file = $file.FullName; normalized = $normalized; status = 'Pending'; passed = $false; before = $beforeSnapshot; after = $afterSnapshot; compare = $compareResult; error = '' }
        try {
            if (-not (Test-Path -LiteralPath $normalized)) {
                $item.status = 'BlockedMissingNormalizedPptx'
                $item.error = 'Expected normalized PPTX was not produced.'
            } else {
                & $snapshotScript -InputPath $file.FullName -OutputPath $beforeSnapshot | Out-Null
                & $snapshotScript -InputPath $normalized -OutputPath $afterSnapshot | Out-Null
                & $compareScript -BeforePath $beforeSnapshot -AfterPath $afterSnapshot -OutputPath $compareResult -AllowAdvanceOnClickDisable:$AllowAdvanceOnClickDisable -RequireAdvanceOnClickDisabled:$AllowAdvanceOnClickDisable | Out-Null
                $comparison = Get-Content -LiteralPath $compareResult -Raw -Encoding UTF8 | ConvertFrom-Json
                $item.passed = [bool]$comparison.passed
                $item['needsReviewCount'] = [int](Get-ObjectPropertyValue -Object $comparison -PropertyName 'needsReviewCount' -DefaultValue 0)
                $item['coverageComplete'] = [bool](Get-ObjectPropertyValue -Object $comparison -PropertyName 'coverageComplete' -DefaultValue $false)
                $item.status = if ($item.passed) { 'Passed' } else { 'BlockedInvariantDifference' }
            }
        } catch {
            $item.status = 'Failed'
            $item.error = $_.Exception.Message
        }
        $items.Add([pscustomobject]$item) | Out-Null
    }

    $itemArray = @($items.ToArray())
    $blocked = @($itemArray | Where-Object { $_.status -ne 'Passed' }).Count
    return [pscustomobject]@{ enabled = $true; status = if ($blocked -eq 0) { 'Passed' } else { 'Blocked' }; root = $gateRoot; blockedCount = $blocked; files = $itemArray }
}

function Invoke-FinalTeachingBehaviorGate {
    param($Manifest, [string]$OutputRoot, [bool]$RequireAdvanceOnClickDisabled)
    $items = New-Object System.Collections.Generic.List[object]
    $gateRoot = Join-Path $OutputRoot '16_不可变快照'
    foreach ($stageFile in @($Manifest.brandStageArtifacts.files)) {
        $item = [ordered]@{ file = [string]$stageFile.file; passed = $false; needsReviewCount = 0; error = ''; comparison = ''; finalPptxSha256 = '' }
        try {
            $normalizedEvidence = @($Manifest.invariantGate.files | Where-Object { $_.file -eq $stageFile.file })
            if ($normalizedEvidence.Count -ne 1) { throw 'Expected exactly one original invariant snapshot.' }
            $stem = [string]$stageFile.deckStem
            $finalSnapshot = Join-Path $gateRoot ($stem + '.final.json')
            $comparisonPath = Join-Path $gateRoot ($stem + '.final-behavior.compare.json')
            & (Join-Path $PSScriptRoot 'Export-PptxInvariantSnapshot.ps1') -InputPath $stageFile.finalPptx -OutputPath $finalSnapshot | Out-Null
            & (Join-Path $PSScriptRoot 'Compare-PptxInvariantSnapshot.ps1') -BeforePath $normalizedEvidence[0].before -AfterPath $finalSnapshot -OutputPath $comparisonPath -TeachingBehaviorOnly -AllowAdvanceOnClickDisable:$RequireAdvanceOnClickDisabled -RequireAdvanceOnClickDisabled:$RequireAdvanceOnClickDisabled | Out-Null
            $comparison = Read-JsonObject -Path $comparisonPath
            $item.passed = [bool]$comparison.passed
            $item.needsReviewCount = [int]$comparison.needsReviewCount
            $item.comparison = $comparisonPath
            $item.finalPptxSha256 = Get-FileSha256OrNull -Path $stageFile.finalPptx
        } catch { $item.error = $_.Exception.Message }
        $items.Add([pscustomobject]$item) | Out-Null
    }
    return [pscustomobject]@{ scope = 'TeachingBehaviorOnly'; files = @($items.ToArray()) }
}

function Invoke-PptKitFinalLint {
    param($Manifest, [string]$OutputRoot, [string]$RepoRoot, [bool]$AllowOleFormulaCarriers = $false)
    $items = New-Object System.Collections.Generic.List[object]
    $lintRoot = Join-Path $OutputRoot '17_规则合规审计'
    if (-not (Test-Path -LiteralPath $lintRoot)) { New-Item -ItemType Directory -Path $lintRoot -Force | Out-Null }

    $cliDll = Join-Path $RepoRoot 'src\PptKit.Cli\bin\Release\net10.0\pptkit.dll'
    $cliProj = Join-Path $RepoRoot 'src\PptKit.Cli\PptKit.Cli.csproj'
    $dotnetCmd = Get-Command 'dotnet' -ErrorAction SilentlyContinue

    foreach ($stageFile in @($Manifest.brandStageArtifacts.files)) {
        $item = [ordered]@{
            file = [string]$stageFile.file
            finalPptx = [string]$stageFile.finalPptx
            finalPptxSha256 = Get-FileSha256OrNull -Path $stageFile.finalPptx
            status = 'Unavailable'
            passed = $false
            strictPassed = $false
            compliantRules = 0
            violatedRules = 0
            notApplicableRules = 0
            indeterminateRules = 0
            approvedExceptionRules = 0
            blockingRuleIds = @()
            reviewRuleIds = @()
            reportJson = ''
            error = ''
        }
        try {
            if ($null -eq $dotnetCmd) { throw 'dotnet CLI not found; cannot run PptKit final lint.' }
            $stem = [string]$stageFile.deckStem
            $jsonPath = Join-Path $lintRoot ($stem + '.pptkit-lint.json')
            if (Test-Path -LiteralPath $cliDll) {
                $null = & $dotnetCmd.Source $cliDll lint --input $stageFile.finalPptx --repo $RepoRoot --json $jsonPath 2>&1
            } elseif (Test-Path -LiteralPath $cliProj) {
                $null = & $dotnetCmd.Source run --project $cliProj -c Release -- lint --input $stageFile.finalPptx --repo $RepoRoot --json $jsonPath 2>&1
            } else {
                throw "PptKit CLI project not found: $cliProj"
            }
            if (-not (Test-Path -LiteralPath $jsonPath)) {
                throw "PptKit lint exited ($LASTEXITCODE) without producing JSON report."
            }
            $parsed = Read-JsonObject -Path $jsonPath
            $blockingIds = New-Object System.Collections.Generic.List[string]
            $reviewIds = New-Object System.Collections.Generic.List[string]
            foreach ($ruleOutcome in @($parsed.Rules)) {
                if ([string]$ruleOutcome.Status -ne 'Violated') { continue }
                $ruleId = [string]$ruleOutcome.RuleId
                $hasErrorFinding = @($ruleOutcome.Findings | Where-Object { [string]$_.Severity -eq 'Error' }).Count -gt 0
                if ($hasErrorFinding -and -not ($AllowOleFormulaCarriers -and $ruleId -eq 'FORMULA.CARRIER.NO_ACTIVE_OLE')) {
                    $blockingIds.Add($ruleId) | Out-Null
                } else {
                    $reviewIds.Add($ruleId) | Out-Null
                }
            }
            $item.status = 'Completed'
            $item.passed = ($blockingIds.Count -eq 0)
            $item.strictPassed = [bool]$parsed.StrictPassed
            $item.compliantRules = [int]$parsed.CompliantRules
            $item.violatedRules = [int]$parsed.ViolatedRules
            $item.notApplicableRules = [int]$parsed.NotApplicableRules
            $item.indeterminateRules = [int]$parsed.IndeterminateRules
            $item.approvedExceptionRules = [int]$parsed.ApprovedExceptionRules
            $item.blockingRuleIds = @($blockingIds.ToArray())
            $item.reviewRuleIds = @($reviewIds.ToArray())
            $item.reportJson = $jsonPath
        } catch {
            $item.status = 'Error'
            $item.passed = $false
            $item.error = $_.Exception.Message
        }
        $items.Add([pscustomobject]$item) | Out-Null
    }
    return [pscustomobject]@{ engine = 'PptKit.OpenXml'; root = $lintRoot; files = @($items.ToArray()) }
}
# Report failure receipts use the delivery report directory. A preflight
# failure creates no version directory and therefore cannot claim a receipt.
$workflowFailurePath = $null
try {
$root = Split-Path -Parent $PSScriptRoot
$inputItem = Get-Item -LiteralPath $InputPath
$inputFullPath = $inputItem.FullName
$explicitOutputRoot = -not [string]::IsNullOrWhiteSpace($OutputRoot)
if (-not $explicitOutputRoot) {
    # Strong layout constraint: versioned delivery is the ONLY path into
    # reports/. Re-check the computed version right before adoption so two
    # concurrent runs cannot claim the same _vN directory.
    $OutputRoot = New-VersionedDeliveryRoot -InputItem $inputItem
}
$OutputRoot = [System.IO.Path]::GetFullPath($OutputRoot)
if ($explicitOutputRoot) {
    # Strong layout constraint: reports/ is reserved for <deck>_v<N> versioned
    # deliveries; an explicit OutputRoot must live somewhere else entirely.
    $reportsRoot = [System.IO.Path]::GetFullPath((Join-Path (Split-Path -Parent $PSScriptRoot) 'reports'))
    $reportsPrefix = $reportsRoot.TrimEnd('\') + '\'
    if ($OutputRoot.StartsWith($reportsPrefix, [System.StringComparison]::OrdinalIgnoreCase) -or
        $OutputRoot.TrimEnd('\').Equals($reportsRoot.TrimEnd('\'), [System.StringComparison]::OrdinalIgnoreCase)) {
        throw ("reports/ is reserved for <deck>_v<N> versioned deliveries. Drop -OutputRoot to auto-version, or point -OutputRoot outside reports/ (got: {0})" -f $OutputRoot)
    }
}
$files = @(Get-PresentationFiles -Path $inputFullPath -Pattern $FilePattern -Recurse:$Recurse -SupportedExtensions @('.pptx', '.pptm') -ExcludedRoots @($OutputRoot))
if ($files.Count -eq 0) { throw "No .pptx/.pptm files found in $inputFullPath" }
$identityMap = Get-IdentityMap -InputRoot $inputFullPath -Files $files

$reportDir = Join-Path $OutputRoot '00_检查报告'
$normalizedDir = Join-Path $OutputRoot '01_交付物'
$backupDir = Join-Path $OutputRoot '03_原始备份'
$imageDir = Join-Path $OutputRoot '04_页面图片'
$contactSheetDir = Join-Path $OutputRoot '05_页面总览'
$reviewSheetDir = Join-Path $OutputRoot '06_重点复核'
$sourceImageDir = Join-Path $OutputRoot '07_原始页面图片'
$beforeAfterDir = Join-Path $OutputRoot '08_前后对比'
$reviewPagePackageDir = Join-Path $OutputRoot '09_重点单页'
$reviewIndexDir = Join-Path $OutputRoot '10_复核索引'
$visualAuditDir = Join-Path $OutputRoot '11_视觉审查'
$visualFixDir = Join-Path $OutputRoot '12_视觉修复'
$visualFixAuditDir = Join-Path $OutputRoot '13_视觉修复审查'
$formulaOmmlDir = Join-Path $OutputRoot '14_公式OMML副本'
$formulaOmmlAuditDir = Join-Path $OutputRoot '15_公式OMML审查'
$exportsPdf = $Mode -notin @('CheckOnly', 'SafeNormalize')
$invariantDir = Join-Path $OutputRoot '16_不可变快照'
$existingManifestPath = Join-Path $OutputRoot 'review-manifest.json'
$aiReviewPacketPath = Join-Path $OutputRoot 'ai-visual-review-request.json'
$preparedAiEvidence = if (-not [string]::IsNullOrWhiteSpace($AiVisualReviewResult)) {
    Get-ExistingPreparedAiEvidence -ManifestPath $existingManifestPath -PacketPath $aiReviewPacketPath -InputFullPath $inputFullPath -OutputRoot $OutputRoot -Mode $Mode -Files $files
} else {
    [pscustomobject]@{ reusable = $false; manifest = $null; sourceImageDirs = @{} }
}
$reusePreparedAiEvidence = [bool]$preparedAiEvidence.reusable
# CheckOnly never writes deliverables, backups, or snapshots, so those
# directories are not materialized for it.
$outputDirs = @($OutputRoot, $reportDir)
if ($Mode -ne 'CheckOnly') {
    $outputDirs += @($normalizedDir, $backupDir, $invariantDir)
}
if ($IncludeReviewArtifacts) {
    $outputDirs += @($imageDir, $contactSheetDir, $reviewSheetDir, $sourceImageDir, $beforeAfterDir, $reviewPagePackageDir, $reviewIndexDir)
}
if ($IncludeVisualAudit) {
    $outputDirs += @($visualAuditDir)
    if ($ApplyVisualAuditFixes) {
        $outputDirs += @($visualFixDir, $visualFixAuditDir)
    }
}
if ($ApplyFormulaOmmlWhitelist) {
    $outputDirs += @($formulaOmmlDir, $formulaOmmlAuditDir)
}

$stepCount = 5
if ($IncludeVisualAudit) { $stepCount++ }
if ($BrandRefresh -or $HighlightBox) { $stepCount++ }
if ($ApplyFormulaOmmlWhitelist) { $stepCount++ }

Write-Host "Step 1/${stepCount}: self-check"
if ($FullSelfCheck) {
    # The full gate parses every script and runs all fixture probes; that is a
    # code-change/CI gate. A deck run relies on the startup config fail-fast
    # and on in-product error handling instead of re-proving the repository.
    & (Join-Path $PSScriptRoot 'Test-ToolkitFiles.ps1')
}
$toolchainArgs = @{}
if ($ApplyFormulaOmmlWhitelist) { $toolchainArgs.RequireFormulaValidator = $true }
& (Join-Path $PSScriptRoot 'Assert-Toolchain.ps1') @toolchainArgs
Assert-PowerPointAutomationReady

# Output directories are created only after Step 1 passes: a failed self-check
# must not leave a half-empty versioned delivery directory behind, because the
# highest _vN is treated as the newest delivery.
foreach ($dir in $outputDirs) {
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
}
$workflowFailurePath = Join-Path $reportDir 'workflow-failure.json'
if (Test-Path -LiteralPath $workflowFailurePath) {
    Remove-Item -LiteralPath $workflowFailurePath -Force
}

$reportOnlyPath = Join-Path $reportDir 'physics-ppt-report-only.csv'
$normalizeReportPath = Join-Path $normalizedDir 'physics-ppt-normalize-report.csv'
$finalReportPath = Join-Path $reportDir 'physics-ppt-normalize-report.csv'

if ($Mode -eq 'CheckOnly' -or ($Mode -ne 'ForceRebuild' -and -not $SkipPreflightReport)) {
    Write-Host "Step 2/${stepCount}: report-only inspection"
    $reportArgs = @{
        InputPath = $inputFullPath
        OutputDir = $reportDir
        Recurse = [bool]$Recurse
        ReportOnly = $true
        FilePattern = $FilePattern
    }
    # In-process `&` call (deliberate). pwsh 7.6 contract: any scriptblock
    # later handed to Normalize's Invoke-WithComRetry must touch COM members
    # only — calling script functions from inside one raises CommandNotFound
    # in this child scope. See the brand stage for the subprocess pattern.
    & (Join-Path $PSScriptRoot 'Normalize-PhysicsPpt.ps1') @reportArgs
    $generatedReport = Join-Path $reportDir 'physics-ppt-normalize-report.csv'
    if (Test-Path -LiteralPath $generatedReport) {
        Move-Item -LiteralPath $generatedReport -Destination $reportOnlyPath -Force
    }
} elseif ($Mode -eq 'ForceRebuild') {
    Write-Host "Step 2/${stepCount}: report-only inspection skipped for ForceRebuild"
} else {
    Write-Host "Step 2/${stepCount}: report-only inspection skipped for fast profile"
}

# Single write-back engine invariant: review artifact switches NEVER silently downgrade to legacy COM.
$usePptKitWriteEngine = -not $LegacyComEngine
$pptKitAuditRoot = Join-Path $OutputRoot '17_规则合规审计'

if ($Mode -eq 'CheckOnly') {
    Write-Host "Step 3/${stepCount}: normalization skipped"
    $finalReportPath = $reportOnlyPath
} else {
    Write-Host ("Step 3/{0}: normalize ({1})" -f $stepCount, $(if ($usePptKitWriteEngine) { 'PptKit.OpenXml' } else { 'LegacyCom' }))
    if ($usePptKitWriteEngine) {
        $exportStage1Pdf = -not (($Mode -eq 'SafeNormalize') -or $BrandRefresh -or $HighlightBox)
        $stage1ImageDir = if ($IncludeReviewArtifacts -and -not $reusePreparedAiEvidence) { $imageDir } else { '' }
        Invoke-PptKitNormalizeStage -Files $files -IdentityMap $identityMap -NormalizedDir $normalizedDir -BackupDir $backupDir -ReportPath $finalReportPath -AuditRoot $pptKitAuditRoot -RepoRoot $root -DisableAdvanceOnClick ([bool]$script:EffectiveDisableAdvanceOnClick) -ExportPdf $exportStage1Pdf -ImageOutputDir $stage1ImageDir
        if ($FullChain) {
            $stageDir = Join-Path $OutputRoot '02_阶段副本'
            if (-not (Test-Path -LiteralPath $stageDir)) { New-Item -ItemType Directory -Path $stageDir -Force | Out-Null }
        }
    } else {
        $normalizeArgs = @{
            InputPath = $inputFullPath
            OutputDir = $normalizedDir
            Recurse = [bool]$Recurse
            DisableAdvanceOnClick = [bool]$script:EffectiveDisableAdvanceOnClick
            NoPdf = (($Mode -eq 'SafeNormalize') -or $BrandRefresh -or $HighlightBox)
            Force = ($Mode -eq 'ForceRebuild')
            FilePattern = $FilePattern
        }
        if ($IncludeReviewArtifacts) {
            $normalizeArgs.ImageOutputDir = $imageDir
        }
        if ($IncludeReviewArtifacts -and -not $reusePreparedAiEvidence) {
            # Clear previous page images first: a deck whose slide count shrank would
            # otherwise leave stale page-NNN.png files that fail the count check.
            foreach ($file in $files) {
                $identity = $identityMap[$file.FullName]
                $fileImageDir = Join-Path $imageDir $identity.safeStem
                if (Test-Path -LiteralPath $fileImageDir) {
                    Get-ChildItem -LiteralPath $fileImageDir -Filter 'page-*.png' -File -ErrorAction SilentlyContinue | Remove-Item -Force
                }
            }
        }
        # In-process `&` call — same Invoke-WithComRetry scriptblock contract as
        # the report-only call above.
        & (Join-Path $PSScriptRoot 'Normalize-PhysicsPpt.ps1') @normalizeArgs

        if (Test-Path -LiteralPath $normalizeReportPath) {
            Copy-Item -LiteralPath $normalizeReportPath -Destination $finalReportPath -Force
        }
        if ($FullChain) {
            $stageDir = Join-Path $OutputRoot '02_阶段副本'
            if (-not (Test-Path -LiteralPath $stageDir)) { New-Item -ItemType Directory -Path $stageDir -Force | Out-Null }
            foreach ($file in $files) {
                $identity = $identityMap[$file.FullName]
                $cachePath = Join-Path $normalizedDir ('{0}.normalized{1}.cache.json' -f $identity.safeStem, $file.Extension)
                if (Test-Path -LiteralPath $cachePath -PathType Leaf) {
                    $cacheTarget = Join-Path $stageDir ([IO.Path]::GetFileName($cachePath))
                    if (Test-Path -LiteralPath $cacheTarget) {
                        $cacheHash = Get-FileSha256OrNull -Path $cachePath
                        if ($cacheHash -ne (Get-FileSha256OrNull -Path $cacheTarget)) {
                            throw "Stage cache target already exists with different evidence: $cacheTarget"
                        }
                    } else {
                        Move-Item -LiteralPath $cachePath -Destination $cacheTarget
                    }
                }
            }
        }

        $sourceBackupDir = Join-Path $normalizedDir '_backup_originals'
        if (Test-Path -LiteralPath $sourceBackupDir) {
            try {
                Get-ChildItem -LiteralPath $sourceBackupDir -File | Move-Item -Destination $backupDir -Force
                Remove-Item -LiteralPath $sourceBackupDir -Force
            } catch {
                # A locked backup must not abort the batch; the files stay in place
                # and the warning points at the directory for manual collection.
                Write-Warning "Original backup move failed — $($_.Exception.Message); files remain under $sourceBackupDir"
            }
        }
    }
}

Write-Host "Step 4/${stepCount}: build review artifacts and manifest"
$rows = Convert-ReportCsv -Path $finalReportPath
$sourceImageDirs = if ($Mode -eq 'CheckOnly' -or -not $IncludeReviewArtifacts) {
    @{}
} elseif ($reusePreparedAiEvidence) {
    $preparedAiEvidence.sourceImageDirs
} else {
    Export-SourcePageImages -Files $files -OutputRoot $OutputRoot -IdentityMap $identityMap
}
$contactSheets = if ($Mode -eq 'CheckOnly' -or -not $IncludeReviewArtifacts) { @{} } else { New-ContactSheets -Files $files -OutputRoot $OutputRoot -IdentityMap $identityMap }
$reviewSheets = if ($Mode -eq 'CheckOnly' -or -not $IncludeReviewArtifacts) { @{} } else { New-ReviewContactSheets -Files $files -OutputRoot $OutputRoot -Rows $rows -IdentityMap $identityMap }
$beforeAfterSheets = if ($Mode -eq 'CheckOnly' -or -not $IncludeReviewArtifacts) { @{} } else { New-BeforeAfterReviewSheets -Files $files -OutputRoot $OutputRoot -Rows $rows -SourceImageDirs $sourceImageDirs -IdentityMap $identityMap }
$reviewPagePackages = if ($Mode -eq 'CheckOnly' -or -not $IncludeReviewArtifacts) { @{} } else { New-ReviewPagePackages -Files $files -OutputRoot $OutputRoot -Rows $rows -IdentityMap $identityMap }
$reviewIndexes = if ($Mode -eq 'CheckOnly' -or -not $IncludeReviewArtifacts) { @{} } else { New-ReviewIndexes -Files $files -OutputRoot $OutputRoot -Rows $rows -SourceImageDirs $sourceImageDirs -IdentityMap $identityMap }
$formulaReviewIndex = New-FormulaReviewIndex -Rows $rows -OutputRoot $OutputRoot -IdentityMap $identityMap
$manifestPath = Join-Path $OutputRoot 'review-manifest.json'
$summaryPath = Join-Path $OutputRoot 'summary.md'
$manifest = New-Manifest -Files $files -InputFullPath $inputFullPath -OutputRoot $OutputRoot -ReportPath $finalReportPath -Mode $Mode -FormulaProcessingMode $script:FormulaProcessingMode -FormulaProcessingModeExplicit $script:FormulaProcessingModeExplicit -FormulaWriteBackRequested ([bool]$ApplyFormulaOmmlWhitelist) -IncludeReviewArtifacts ([bool]$IncludeReviewArtifacts) -ReportRows $rows -ContactSheets $contactSheets -ReviewSheets $reviewSheets -SourceImageDirs $sourceImageDirs -BeforeAfterSheets $beforeAfterSheets -ReviewPagePackages $reviewPagePackages -ReviewIndexes $reviewIndexes -FormulaReviewIndex $formulaReviewIndex -IdentityMap $identityMap
$manifest | Add-Member -NotePropertyName writeEngine -NotePropertyValue $(if ($usePptKitWriteEngine) { 'PptKit.OpenXml' } else { 'LegacyCom' }) -Force
$manifest | Add-Member -NotePropertyName fullChainEnabled -NotePropertyValue ([bool]$FullChain) -Force
if ($FullChain) { $manifest | Add-Member -NotePropertyName fullChainStatus -NotePropertyValue 'Pending' -Force }

$invariantGate = Invoke-InvariantGate -Files $files -OutputRoot $OutputRoot -NormalizedDir $normalizedDir -IdentityMap $identityMap -Mode $Mode -AllowAdvanceOnClickDisable ([bool]$script:EffectiveDisableAdvanceOnClick)
$manifest | Add-Member -NotePropertyName invariantGate -NotePropertyValue $invariantGate -Force
$manifest | Add-Member -NotePropertyName deliveryBlocked -NotePropertyValue ([bool]($invariantGate.enabled -and $invariantGate.status -eq 'Blocked')) -Force
$manifest | Add-Member -NotePropertyName deliveryStatus -NotePropertyValue $(if ($invariantGate.enabled -and $invariantGate.status -eq 'Blocked') { 'BlockedInvariantGate' } else { 'Pending' }) -Force

$formulaWhitelistSuggestionArtifacts = Invoke-FormulaWhitelistSuggestionArtifacts -FormulaReviewIndex $formulaReviewIndex -OutputRoot $OutputRoot -MaxSuggestions 120
$manifest | Add-Member -NotePropertyName formulaWhitelistSuggestionArtifacts -NotePropertyValue $formulaWhitelistSuggestionArtifacts -Force

# The prepared packet binds itself to the exact bytes of review-manifest.json.
# Populate the packet metadata before the first manifest write so the packet
# hash remains valid for the rest of this workflow turn.
if ($PrepareAiVisualReview -or -not [string]::IsNullOrWhiteSpace($AiVisualReviewResult)) {
    $manifest | Add-Member -NotePropertyName aiVisualReviewPrepared -NotePropertyValue $true -Force
    $manifest | Add-Member -NotePropertyName aiVisualReviewPacket -NotePropertyValue $aiReviewPacketPath -Force
} else {
    $manifest | Add-Member -NotePropertyName aiVisualReviewPrepared -NotePropertyValue $false -Force
    $manifest | Add-Member -NotePropertyName aiVisualReviewPacket -NotePropertyValue $null -Force
}

# Optional stages all share one convention: increment first, then print, so
# enabled stages number consecutively from 5 regardless of the combination.
$currentStep = 4
if ($IncludeVisualAudit) {
    $currentStep++
    Write-Host "Step ${currentStep}/${stepCount}: visual audit and low-risk fixes"
    $visualAuditArtifacts = @(Invoke-VisualAuditArtifacts -Manifest $manifest -OutputRoot $OutputRoot -ApplyFixes ([bool]$ApplyVisualAuditFixes) -Mode $Mode)
    $manifest | Add-Member -NotePropertyName visualAuditEnabled -NotePropertyValue ([bool]$IncludeVisualAudit) -Force
    $manifest | Add-Member -NotePropertyName visualAuditFixesEnabled -NotePropertyValue ([bool]$ApplyVisualAuditFixes) -Force
    $manifest | Add-Member -NotePropertyName visualAuditArtifacts -NotePropertyValue $visualAuditArtifacts -Force
} else {
    $manifest | Add-Member -NotePropertyName visualAuditEnabled -NotePropertyValue $false -Force
    $manifest | Add-Member -NotePropertyName visualAuditFixesEnabled -NotePropertyValue $false -Force
    $manifest | Add-Member -NotePropertyName visualAuditArtifacts -NotePropertyValue @() -Force
}

if ($BrandRefresh -or $HighlightBox) {
    $currentStep++
    Write-Host ("Step {0}/{1}: brand refresh and highlight-box copies ({2})" -f $currentStep, $stepCount, $(if ($usePptKitWriteEngine) { 'PptKit.OpenXml' } else { 'LegacyCom' }))
    $brandStageArtifacts = Invoke-BrandStageArtifacts -Manifest $manifest -DeliveryDir $normalizedDir -RunBrand ([bool]$BrandRefresh) -RunHighlight ([bool]$HighlightBox) -UsePptKit ([bool]$usePptKitWriteEngine) -RepoRoot $root -AuditRoot $pptKitAuditRoot
    $manifest | Add-Member -NotePropertyName brandStageEnabled -NotePropertyValue $true -Force
    $manifest | Add-Member -NotePropertyName brandStageArtifacts -NotePropertyValue $brandStageArtifacts -Force
    if ($ApplyFormulaOmmlWhitelist) {
        # The formula stage runs BEFORE the final-chain PDF export and the
        # final visual audit so both bind to the converted bytes.
        $currentStep++
        Write-Host "Step ${currentStep}/${stepCount}: formula OMML whitelist copies"
        $formulaOmmlArtifacts = Invoke-FormulaOmmlArtifacts -Manifest $manifest -FormulaReviewIndex $formulaReviewIndex -OutputRoot $OutputRoot -MaxItems $FormulaOmmlMaxItems -RunVisualAudit ([bool]$FormulaOmmlVisualAudit)
        $manifest | Add-Member -NotePropertyName formulaOmmlEnabled -NotePropertyValue $true -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlMaxItems -NotePropertyValue $FormulaOmmlMaxItems -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlVisualAuditEnabled -NotePropertyValue ([bool]$FormulaOmmlVisualAudit) -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlArtifacts -NotePropertyValue $formulaOmmlArtifacts -Force
        # Promotion: a Passed formula stage output becomes the chain final so
        # the same-name deliverable, its final-chain PDF, and the final visual
        # audit below all bind to the converted bytes. Without this rebind the
        # conversion lands only in 14_公式OMML副本 while packaging still moves
        # the unconverted callout copy into 01_交付物 (18.2 v2 shipped exactly
        # that gap: the summary reported 9 written formulas and the delivered
        # PPTX contained none). The pre-formula callout copy keeps its
        # provenance role among the stage copies; 14_/15_ artifacts stay as
        # batch evidence. Non-Passed or missing outputs keep the callout
        # final, and the promotion receipt records why.
        $formulaPromotion = [ordered]@{ enabled = $true; considered = 0; promoted = 0; skipped = 0; reasons = @() }
        foreach ($formulaItem in @((Get-ObjectPropertyValue -Object $formulaOmmlArtifacts -PropertyName 'files' -DefaultValue @()))) {
            if ([string](Get-ObjectPropertyValue -Object $formulaItem -PropertyName 'sourceKind' -DefaultValue '') -ne 'BrandChain') { continue }
            $promotionReason = ''
            $convertedPptx = [string](Get-ObjectPropertyValue -Object $formulaItem -PropertyName 'outputPptx' -DefaultValue '')
            $gateStatus = [string](Get-ObjectPropertyValue -Object $formulaItem -PropertyName 'automationGateStatus' -DefaultValue '')
            $chainRecord = @((Get-ObjectPropertyValue -Object $brandStageArtifacts -PropertyName 'files' -DefaultValue @()) | Where-Object {
                [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'file' -DefaultValue '') -eq [string](Get-ObjectPropertyValue -Object $formulaItem -PropertyName 'file' -DefaultValue '')
            }) | Select-Object -First 1
            if ($null -eq $chainRecord) {
                $promotionReason = 'no brand-chain record for this file'
            } elseif ($gateStatus -ne 'Passed') {
                $promotionReason = "automation gate is $gateStatus"
            } elseif ([string]::IsNullOrWhiteSpace($convertedPptx) -or -not (Test-Path -LiteralPath $convertedPptx -PathType Leaf)) {
                $promotionReason = 'converted PPTX is missing'
            } elseif ((Get-FileSha256OrNull -Path $convertedPptx) -ceq (Get-FileSha256OrNull -Path ([string](Get-ObjectPropertyValue -Object $chainRecord -PropertyName 'finalPptx' -DefaultValue '')))) {
                # Nothing was actually rewritten relative to the chain final
                # (e.g. an identity re-run); rebinding would be a no-op move.
                $promotionReason = 'converted PPTX is byte-identical to the chain final'
            }
            $formulaPromotion.considered++
            if ([string]::IsNullOrWhiteSpace($promotionReason)) {
                # The converted copy must live beside the other stage copies:
                # Complete-FinalDeliveryPackaging derives the delivery directory
                # and the same-name final target from record.finalPptx's current
                # location, so leaving it under 14_公式OMML副本 would make
                # packaging treat that subdirectory as the delivery root and
                # abort on the same-stem PDF receipt check (v4 rerun evidence).
                $promotedPath = Join-Path $normalizedDir (Split-Path -Leaf $convertedPptx)
                if (Test-Path -LiteralPath $promotedPath) { throw "Promotion target already exists: $promotedPath" }
                Move-Item -LiteralPath $convertedPptx -Destination $promotedPath -ErrorAction Stop
                $chainRecord | Add-Member -NotePropertyName promotedPreFormulaFinalPptx -NotePropertyValue ([string](Get-ObjectPropertyValue -Object $chainRecord -PropertyName 'finalPptx' -DefaultValue '')) -Force
                $chainRecord | Add-Member -NotePropertyName finalPptx -NotePropertyValue $promotedPath -Force
                $formulaItem | Add-Member -NotePropertyName promotedToChainFinal -NotePropertyValue $true -Force
                $formulaItem | Add-Member -NotePropertyName outputPptx -NotePropertyValue $promotedPath -Force
                $formulaPromotion.promoted++
                Write-Host ("  formula OMML promoted to chain final: {0}" -f (Split-Path -Leaf $promotedPath))
            } else {
                $formulaItem | Add-Member -NotePropertyName promotedToChainFinal -NotePropertyValue $false -Force
                $formulaItem | Add-Member -NotePropertyName promotionSkippedReason -NotePropertyValue $promotionReason -Force
                $formulaPromotion.skipped++
                $formulaPromotion.reasons += ("{0}: {1}" -f ([string](Get-ObjectPropertyValue -Object $formulaItem -PropertyName 'file' -DefaultValue '')), $promotionReason)
                Write-Host ("  formula OMML promotion skipped: {0} ({1})" -f (Split-Path -Leaf ([string](Get-ObjectPropertyValue -Object $formulaItem -PropertyName 'file' -DefaultValue ''))), $promotionReason)
            }
        }
        $manifest | Add-Member -NotePropertyName formulaOmmlPromotion -NotePropertyValue ([pscustomobject]$formulaPromotion) -Force
    } else {
        $manifest | Add-Member -NotePropertyName formulaOmmlEnabled -NotePropertyValue $false -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlMaxItems -NotePropertyValue $FormulaOmmlMaxItems -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlVisualAuditEnabled -NotePropertyValue ([bool]$FormulaOmmlVisualAudit) -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlArtifacts -NotePropertyValue $null -Force
    }
    # The stage copies supersede the normalized copy as the classroom
    # deliverable, so the final-chain PDF is exported from the last stage copy
    # instead of the .normalized PDF Normalize skipped in this mode, and the
    # manifest's PDF validation is rebound to the delivered bytes.
    if ($Mode -ne 'SafeNormalize') {
        # Same-named source decks (recursive multi-deck batches are a designed
        # scenario, per Get-RelativePathSafeStem) would collide on the delivery
        # PDF '<source stem>.pdf' mid-loop: the second export hits the
        # stale-evidence guard with a misleading message and the dedicated
        # packaging collision guidance below is never reached. Fail before any
        # export work with the same disposition advice instead.
        $seenChainStems = @{}
        foreach ($chainFile in @($brandStageArtifacts.files)) {
            if ((Get-ObjectPropertyValue -Object $chainFile -PropertyName 'status' -DefaultValue '') -ne 'Completed') { continue }
            $chainInputStem = [System.IO.Path]::GetFileNameWithoutExtension([string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'file' -DefaultValue ''))
            if ($seenChainStems.ContainsKey($chainInputStem)) {
                throw ("Two same-named source decks in this batch would collide on the delivery PDF '{0}.pdf'. Rename one of the source files before running the full chain (same disposition as Complete-FinalDeliveryPackaging)." -f $chainInputStem)
            }
            $seenChainStems[$chainInputStem] = $true
        }
        foreach ($chainFile in @($brandStageArtifacts.files)) {
            if ((Get-ObjectPropertyValue -Object $chainFile -PropertyName 'status' -DefaultValue '') -ne 'Completed') { continue }
            $finalPptx = [string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'finalPptx' -DefaultValue '')
            # The delivery PDF must be named after the SOURCE deck (same-name
            # contract enforced by Complete-FinalDeliveryPackaging and
            # Get-FullChainDeliveryFailures). deckStem is the normalize output
            # stem and carries the content-hash infix (__<hash10>), which would
            # strand the PDF under a stage name and abort packaging.
            $chainInputStem = [System.IO.Path]::GetFileNameWithoutExtension([string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'file' -DefaultValue ''))
            $finalPdf = Join-Path $normalizedDir ($chainInputStem + '.pdf')
            $exported = Export-FinalChainPdf -PptxPath $finalPptx -PdfPath $finalPdf -FileName (Split-Path -Leaf $finalPptx)
            if (-not $exported) { continue }
            $chainFile.finalPdf = $finalPdf
            $chainFile | Add-Member -NotePropertyName brandPptxSha256 -NotePropertyValue (Get-FileSha256OrNull -Path ([string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'brandPptx' -DefaultValue ''))) -Force
            $chainFile | Add-Member -NotePropertyName highlightPptxSha256 -NotePropertyValue (Get-FileSha256OrNull -Path ([string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'highlightPptx' -DefaultValue ''))) -Force
            $chainFile | Add-Member -NotePropertyName finalPptxSha256 -NotePropertyValue (Get-FileSha256OrNull -Path $finalPptx) -Force
            $chainFile | Add-Member -NotePropertyName finalPdfSha256 -NotePropertyValue (Get-FileSha256OrNull -Path $finalPdf) -Force
            $deckStem = [string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'deckStem' -DefaultValue '')
            foreach ($mf in @($manifest.files)) {
                if ([string]$mf.input -ne [string](Get-ObjectPropertyValue -Object $chainFile -PropertyName 'file' -DefaultValue '')) { continue }
                $finalPdfPageCount = Get-PdfPageCount -PdfPath $finalPdf
                $chainFile | Add-Member -NotePropertyName finalPdfPageCount -NotePropertyValue $finalPdfPageCount -Force
                $expectedSlides = Get-ObjectPropertyValue -Object (Get-ObjectPropertyValue -Object $mf -PropertyName 'validation' -DefaultValue $null) -PropertyName 'expectedSlides' -DefaultValue $null
                $mf.pdf = $finalPdf
                $mf.pdfBytes = Get-FileLength -Path $finalPdf
                $mf.pdfSha256 = Get-FileSha256OrNull -Path $finalPdf
                $validation = Get-ObjectPropertyValue -Object $mf -PropertyName 'validation' -DefaultValue $null
                if ($null -ne $validation) {
                    $validation.pdfPageCount = $finalPdfPageCount
                    $validation.pdfPagesMatchExpected = ($null -ne $expectedSlides -and $null -ne $finalPdfPageCount -and [int]$finalPdfPageCount -eq [int]$expectedSlides)
                }
            }
        }
    }
        # The final style copy is a different document from the normalized
        # copy audited in step 5. Render every final page after the PDF export
        # so a later stage cannot introduce a clipped title or overflowing
        # conclusion box while the workflow still reports Completed.
        $finalTeachingBehaviorGate = Invoke-FinalTeachingBehaviorGate -Manifest $manifest -OutputRoot $OutputRoot -RequireAdvanceOnClickDisabled ([bool]$script:EffectiveDisableAdvanceOnClick)
        $manifest | Add-Member -NotePropertyName finalTeachingBehaviorGate -NotePropertyValue $finalTeachingBehaviorGate -Force
        $pptKitFinalLint = Invoke-PptKitFinalLint -Manifest $manifest -OutputRoot $OutputRoot -RepoRoot $root -AllowOleFormulaCarriers ([bool]$AllowOleFormulaCarriers)
        $manifest | Add-Member -NotePropertyName pptKitFinalLint -NotePropertyValue $pptKitFinalLint -Force
        $finalVisualAuditArtifacts = Invoke-FinalChainVisualAudit -Manifest $manifest -OutputRoot $OutputRoot
        $manifest | Add-Member -NotePropertyName finalVisualAuditArtifacts -NotePropertyValue $finalVisualAuditArtifacts.files -Force
} else {
    $manifest | Add-Member -NotePropertyName brandStageEnabled -NotePropertyValue $false -Force
    $manifest | Add-Member -NotePropertyName brandStageArtifacts -NotePropertyValue $null -Force
    if ($ApplyFormulaOmmlWhitelist) {
        # No brand chain ran, so there is no chain final to promote into: the
        # conversion stays a 14_/15_ side artifact and the delivery layout is
        # unchanged. The summary states this explicitly (公式写回进入交付件).
        $currentStep++
        Write-Host "Step ${currentStep}/${stepCount}: formula OMML whitelist copies"
        $formulaOmmlArtifacts = Invoke-FormulaOmmlArtifacts -Manifest $manifest -FormulaReviewIndex $formulaReviewIndex -OutputRoot $OutputRoot -MaxItems $FormulaOmmlMaxItems -RunVisualAudit ([bool]$FormulaOmmlVisualAudit)
        $manifest | Add-Member -NotePropertyName formulaOmmlEnabled -NotePropertyValue $true -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlMaxItems -NotePropertyValue $FormulaOmmlMaxItems -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlVisualAuditEnabled -NotePropertyValue ([bool]$FormulaOmmlVisualAudit) -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlArtifacts -NotePropertyValue $formulaOmmlArtifacts -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlPromotion -NotePropertyValue ([pscustomobject][ordered]@{ enabled = $false; considered = 0; promoted = 0; skipped = 0; reasons = @('no brand/highlight chain ran; deliverable layout unchanged') }) -Force
    } else {
        $manifest | Add-Member -NotePropertyName formulaOmmlEnabled -NotePropertyValue $false -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlMaxItems -NotePropertyValue $FormulaOmmlMaxItems -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlVisualAuditEnabled -NotePropertyValue ([bool]$FormulaOmmlVisualAudit) -Force
        $manifest | Add-Member -NotePropertyName formulaOmmlArtifacts -NotePropertyValue $null -Force
    }
        $manifest | Add-Member -NotePropertyName finalVisualAuditArtifacts -NotePropertyValue @() -Force
}

$actualFormulaWriteCount = 0
if ($ApplyFormulaOmmlWhitelist -and $null -ne $manifest.formulaOmmlArtifacts) {
    foreach ($formulaFile in @(Get-FormulaOmmlFiles -FormulaOmmlArtifacts $manifest.formulaOmmlArtifacts)) {
        $actualFormulaWriteCount += [int](Get-ObjectPropertyValue -Object $formulaFile -PropertyName 'insertedCount' -DefaultValue 0)
    }
}
$manifest.formulaProcessing.actualWriteBack = ($actualFormulaWriteCount -gt 0)
$manifest.formulaProcessing.actualWriteCount = $actualFormulaWriteCount

# Delivery packaging runs after every gate and before the receipt checks:
# stage copies move to 02_阶段副本 and the final style copy takes the
# source-same-name, so the failure/hash checks below validate the layout
# the user actually sees.
$deliveryPackaging = Complete-FinalDeliveryPackaging -Manifest $manifest
$manifest = $deliveryPackaging.Manifest
$manifest | Add-Member -NotePropertyName deliveryPackaging -NotePropertyValue $deliveryPackaging.Receipt -Force

# Carrier audit on the delivered bytes: the counter-mechanism for silent
# coverage gaps (2026-11-26 18.2 retro — 18 OLE equations shipped with
# "公式写回进入交付件 1/1" because no delivery metric counted what was NOT
# converted). Pure XML, runs in seconds, never opens PowerPoint.
$formulaCarrierAuditFiles = New-Object System.Collections.Generic.List[object]
foreach ($auditFile in @((Get-ObjectPropertyValue -Object $manifest -PropertyName 'files' -DefaultValue @()))) {
    $auditInput = [string](Get-ObjectPropertyValue -Object $auditFile -PropertyName 'input' -DefaultValue '')
    $auditName = if (-not [string]::IsNullOrWhiteSpace($auditInput)) { [System.IO.Path]::GetFileNameWithoutExtension($auditInput) } else { 'unknown' }
    $auditFinalPptx = ''
    $chainForAudit = Get-ObjectPropertyValue -Object $manifest -PropertyName 'brandStageArtifacts' -DefaultValue $null
    if ($null -ne $chainForAudit) {
        foreach ($auditRecord in @((Get-ObjectPropertyValue -Object $chainForAudit -PropertyName 'files' -DefaultValue @()))) {
            if ([string](Get-ObjectPropertyValue -Object $auditRecord -PropertyName 'file' -DefaultValue '') -eq $auditInput) {
                $auditFinalPptx = [string](Get-ObjectPropertyValue -Object $auditRecord -PropertyName 'finalPptx' -DefaultValue '')
            }
        }
    }
    if ([string]::IsNullOrWhiteSpace($auditFinalPptx)) {
        $auditFinalPptx = [string](Get-ObjectPropertyValue -Object $auditFile -PropertyName 'normalizedPptx' -DefaultValue '')
    }
    $auditRecord2 = [ordered]@{
        file = $auditInput
        finalPptx = $auditFinalPptx
        status = 'SkippedNoFinalPptx'
        error = ''
        slideCount = 0
        nativeOfficeMath = 0
        oleEquation = 0
        pictureShapes = 0
        slidesWithOle = @()
        oleBySlide = @{}
    }
    if (-not [string]::IsNullOrWhiteSpace($auditFinalPptx) -and (Test-Path -LiteralPath $auditFinalPptx -PathType Leaf)) {
        $auditInventory = Get-PptxFormulaCarrierInventory -PptxPath $auditFinalPptx
        $auditRecord2.status = [string]$auditInventory.status
        $auditRecord2.error = [string]$auditInventory.error
        $auditRecord2.slideCount = [int]$auditInventory.slideCount
        $auditRecord2.nativeOfficeMath = [int]$auditInventory.nativeOfficeMath
        $auditRecord2.oleEquation = [int]$auditInventory.oleEquation
        $auditRecord2.pictureShapes = [int]$auditInventory.pictureShapes
        $auditRecord2.slidesWithOle = @($auditInventory.slidesWithOle.ToArray())
        $auditRecord2.oleBySlide = $auditInventory.oleBySlide
    }
    $formulaCarrierAuditFiles.Add([pscustomobject]$auditRecord2) | Out-Null
}
$manifest | Add-Member -NotePropertyName formulaCarrierAudit -NotePropertyValue $formulaCarrierAuditFiles.ToArray() -Force
$carrierAuditFailures = New-Object System.Collections.Generic.List[string]
foreach ($auditItem in @($formulaCarrierAuditFiles.ToArray())) {
    $auditLabel = if (-not [string]::IsNullOrWhiteSpace([string](Get-ObjectPropertyValue -Object $auditItem -PropertyName 'file' -DefaultValue ''))) {
        [System.IO.Path]::GetFileNameWithoutExtension([string](Get-ObjectPropertyValue -Object $auditItem -PropertyName 'file' -DefaultValue ''))
    } else { 'unknown' }
    if ([string](Get-ObjectPropertyValue -Object $auditItem -PropertyName 'status' -DefaultValue '') -eq 'Failed') {
        $carrierAuditFailures.Add("${auditLabel}: carrier audit failed: $([string](Get-ObjectPropertyValue -Object $auditItem -PropertyName 'error' -DefaultValue ''))") | Out-Null
        continue
    }
    if ([string](Get-ObjectPropertyValue -Object $auditItem -PropertyName 'status' -DefaultValue '') -ne 'Completed') { continue }
    # A user decision to ship OLE carriers is legitimate; an undeclared one is
    # not. The gate only fails the chain when OLE carriers reach delivery
    # without the explicit acknowledgment switch below.
    if ([int](Get-ObjectPropertyValue -Object $auditItem -PropertyName 'oleEquation' -DefaultValue 0) -gt 0 -and -not $AllowOleFormulaCarriers) {
        $carrierAuditFailures.Add("${auditLabel}: delivery still ships $([int](Get-ObjectPropertyValue -Object $auditItem -PropertyName 'oleEquation' -DefaultValue 0)) OLE equation carrier(s) on page(s) $((@(Get-ObjectPropertyValue -Object $auditItem -PropertyName 'slidesWithOle' -DefaultValue @()) | ForEach-Object { [string]$_ }) -join ','); run the OLE formula batch or pass -AllowOleFormulaCarriers to acknowledge.") | Out-Null
    }
}

Write-Host "Step ${stepCount}/${stepCount}: write summary and manifest"
$currentManifest = $manifest
# Both deep comparisons bind a *previously prepared* AI packet to the current
# run; they are consumed only when -AiVisualReviewResult was supplied.
$preparedManifestMatchesCurrent = $false
$preparedPacketMatchesCurrent = $false
if (-not [string]::IsNullOrWhiteSpace($AiVisualReviewResult)) {
    $preparedManifest = if (Test-Path -LiteralPath $manifestPath) { Read-JsonObject -Path $manifestPath } else { $null }
    $preparedManifestMatchesCurrent = Test-PreparedManifestMatchesCurrent -Prepared $preparedManifest -Current $manifest
    $preparedPacket = if (Test-Path -LiteralPath $aiReviewPacketPath) { Read-JsonObject -Path $aiReviewPacketPath } else { $null }
    $preparedPacketMatchesCurrent = Test-PreparedPacketMatchesCurrent -Packet $preparedPacket -Current $manifest
}
$reusePreparedManifest = (-not [string]::IsNullOrWhiteSpace($AiVisualReviewResult) -and
    (Test-Path -LiteralPath $manifestPath) -and (Test-Path -LiteralPath $aiReviewPacketPath) -and $preparedManifestMatchesCurrent -and $preparedPacketMatchesCurrent)
if (-not [string]::IsNullOrWhiteSpace($AiVisualReviewResult) -and
    (Test-Path -LiteralPath $manifestPath) -and (Test-Path -LiteralPath $aiReviewPacketPath) -and
    (-not $preparedManifestMatchesCurrent -or -not $preparedPacketMatchesCurrent)) {
    throw 'The existing prepared AI packet does not match the current input/output or page-image evidence; generate a new packet and review result for this delivery.'
}
if (-not $reusePreparedManifest) {
    Write-Utf8BomText -Text ($manifest | ConvertTo-Json -Depth 8) -Path $manifestPath
}
if (-not [string]::IsNullOrWhiteSpace($AiVisualReviewResult)) {
    if (-not (Test-Path -LiteralPath $aiReviewPacketPath)) {
        & (Join-Path $PSScriptRoot 'Export-PptxAiReviewPacket.ps1') -ManifestPath $manifestPath -OutputPath $aiReviewPacketPath | Out-Null
    }
    & (Join-Path $PSScriptRoot 'Import-PptxAiReviewResult.ps1') -ManifestPath $manifestPath -ResultPath $AiVisualReviewResult -PacketPath $aiReviewPacketPath | Out-Null
    $importedManifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $manifest = $currentManifest
    $manifest | Add-Member -NotePropertyName aiVisualReview -NotePropertyValue (Get-ObjectPropertyValue -Object $importedManifest -PropertyName 'aiVisualReview' -DefaultValue $null) -Force
}
$fullChainFailures = @(Get-FullChainDeliveryFailures -Manifest $manifest)
# Undeclared OLE carriers found by the packaging-time audit fail the full
# chain; declared ones (-AllowOleFormulaCarriers) are summarized honestly
# without failing the run.
foreach ($carrierFailure in @($carrierAuditFailures.ToArray())) { $fullChainFailures += [string]$carrierFailure }
$manifest | Add-Member -NotePropertyName fullChainFailures -NotePropertyValue $fullChainFailures -Force
$manifest | Add-Member -NotePropertyName fullChainStatus -NotePropertyValue $(if (-not $FullChain) { 'NotRequested' } elseif ($fullChainFailures.Count -eq 0) { 'Completed' } else { 'Failed' }) -Force
$aiVisualReviewGate = Get-ObjectPropertyValue -Object $manifest -PropertyName 'aiVisualReview' -DefaultValue $null
$invariantDeliveryBlocked = [bool]((Get-ObjectPropertyValue -Object $manifest -PropertyName 'invariantGate' -DefaultValue $null).status -eq 'Blocked')
$aiDeliveryBlocked = [bool](Get-ObjectPropertyValue -Object $aiVisualReviewGate -PropertyName 'deliveryBlocked' -DefaultValue $false)
$aiVisualReviewStatus = [string](Get-ObjectPropertyValue -Object $aiVisualReviewGate -PropertyName 'status' -DefaultValue 'NotPrepared')
# The production final gate runs the post-packaging assessment, not just the
# pre-packaging delivery gate: it re-derives Get-DeliveryGateAssessment AND
# additionally proves the committed layout (packaging receipt applied, delivery
# directory cleanliness, per-move Committed state). Keeping the fixture-only
# call surface here without the production wiring left those checks unenforced.
$deliveryAssessment = Get-PostPackagingFailureAssessment -Manifest $manifest -Mode $Mode -IncludeReviewArtifacts ([bool]$IncludeReviewArtifacts) -IncludeVisualAudit ([bool]$IncludeVisualAudit)
$manifest | Add-Member -NotePropertyName deliveryFailures -NotePropertyValue $deliveryAssessment.blocked -Force
$manifest | Add-Member -NotePropertyName deliveryReviews -NotePropertyValue $deliveryAssessment.review -Force
$deliveryStatus = if ($invariantDeliveryBlocked) {
    'BlockedInvariantGate'
} elseif ($aiDeliveryBlocked) {
    'BlockedAiVisualReview'
} elseif ($deliveryAssessment.blocked.Count -gt 0) {
    'BlockedDeliveryArtifacts'
} elseif ($aiVisualReviewStatus -eq 'Passed') {
    if ($deliveryAssessment.review.Count -gt 0) { 'Pending' } else { 'Ready' }
} else {
    'Pending'
}
$manifest | Add-Member -NotePropertyName deliveryBlocked -NotePropertyValue ([bool]($invariantDeliveryBlocked -or $aiDeliveryBlocked -or $deliveryAssessment.blocked.Count -gt 0)) -Force
$manifest | Add-Member -NotePropertyName deliveryStatus -NotePropertyValue $deliveryStatus -Force
Write-Utf8BomText -Text ($manifest | ConvertTo-Json -Depth 8) -Path $manifestPath
Write-Summary -Path $summaryPath -Mode $Mode -InputFullPath $inputFullPath -OutputRoot $OutputRoot -ReportPath $finalReportPath -ManifestPath $manifestPath -Files $files -IncludeReviewArtifacts ([bool]$IncludeReviewArtifacts) -Rows $rows -Manifest $manifest

# With no supplied result, create the packet only after the final manifest
# write. This keeps its manifestSha256 bound to the immutable final metadata.
if ($PrepareAiVisualReview -and [string]::IsNullOrWhiteSpace($AiVisualReviewResult)) {
    & (Join-Path $PSScriptRoot 'Export-PptxAiReviewPacket.ps1') -ManifestPath $manifestPath -OutputPath $aiReviewPacketPath | Out-Null
}

if ($invariantDeliveryBlocked -or $aiDeliveryBlocked -or $deliveryAssessment.blocked.Count -gt 0) {
$blockReason = if ($invariantDeliveryBlocked) {
    'Invariant gate is Blocked.'
} else {
    if ($aiDeliveryBlocked) {
        "Host-AI visual review is Blocked. Result: {0}" -f (Get-ObjectPropertyValue -Object $aiVisualReviewGate -PropertyName 'result' -DefaultValue 'unknown')
    } else {
        "Required delivery artifact validation failed: {0}" -f (($deliveryAssessment.blocked) -join '; ')
    }
}
    # Carry the concrete blockReason into the failure receipt's error field;
    # without it the receipt fell back to the generic "stopped before
    # producing final receipts" wording.
    $gateFailure = [System.Management.Automation.ErrorRecord]::new([System.Exception]::new($blockReason), 'FinalDeliveryGateBlocked', [System.Management.Automation.ErrorCategory]::InvalidOperation, $null)
    Write-WorkflowFailureReceipt -Path $workflowFailurePath -Phase 'FinalDeliveryGate' -ErrorRecord $gateFailure
    throw "$blockReason Keep the generated files for investigation; do not deliver the normalized PPTX."
}

if ($Mode -eq 'CheckOnly') {
    # Check-only still owns a truthful exit code: the one-key .cmd surface
    # treats exit 0 as "every deck inspected cleanly". The reports stay on
    # disk either way for review.
    $failedChecks = @(@($Manifest.files) | Where-Object { [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'status' -DefaultValue '') -eq 'failed' })
    if ($failedChecks.Count -gt 0) {
        $failedNames = @($failedChecks | ForEach-Object {
            $name = [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'displayName' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($name)) { $name = [string](Get-ObjectPropertyValue -Object $_ -PropertyName 'input' -DefaultValue '?') }
            $name
        }) -join '; '
        throw ("CheckOnly inspection failed for {0} file(s): {1}. Reports remain in {2} for review." -f $failedChecks.Count, $failedNames, $OutputRoot)
    }
}

Write-Host "Done"
Write-Host "Output: $OutputRoot"
Write-Host "Summary: $summaryPath"
Write-Host "Manifest: $manifestPath"

if ($OpenGeneratedPptx) {
    Open-GeneratedPptxResult -Manifest $manifest -NormalizedDir $normalizedDir -VisualFixDir $visualFixDir -OutputRoot $OutputRoot
}

if ($OpenOutput) {
    Open-PathForReview -Path $OutputRoot
}
} catch {
    if (-not [string]::IsNullOrWhiteSpace($workflowFailurePath)) { Write-WorkflowFailureReceipt -Path $workflowFailurePath -Phase 'Workflow' -ErrorRecord $_ }
    throw
}
