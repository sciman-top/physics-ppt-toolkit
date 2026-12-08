<#
.SYNOPSIS
  Basic toolkit self-check. This does not require PowerPoint.

.DESCRIPTION
  Validates file existence, JSON config schema, PowerShell syntax,
  VBA Option Explicit presence, and color format correctness.

.EXAMPLE
  .\Test-ToolkitFiles.ps1

.NOTES
  Run from any directory. It resolves paths relative to the script location.
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot

if (-not ($PSVersionTable.PSEdition -eq 'Core' -and $PSVersionTable.PSVersion.Major -ge 7)) {
    Write-Warning 'Toolkit self-check is running under Windows PowerShell 5.1; use pwsh for the primary workflow. The legacy host remains supported as a fallback.'
}

# --- 1. Required files existence check ---
$required = @(
    'AGENTS.md',
    '.gitattributes',
    '.github\workflows\windows-self-check.yml',
    'README.md',
    'docs\初中物理PPT统一排版规范.md',
    'docs\使用方法.md',
    'docs\GitHub远端迁移说明.md',
    'docs\PPT母版制作说明.md',
    'docs\自动化边界与风险控制.md',
    'docs\公式处理说明.md',
    'docs\公式GoldSet编制SOP.md',
    'docs\编码与兼容性规范.md',
    'docs\产品需求与工程路线图.md',
    'docs\架构审查与规范落实重构.md',
    'docs\规范规则覆盖索引.md',
    'docs\MTEF公式解析可行性评估.md',
    'docs\工程经验教训与反模式库.md',
    'docs\规范体系与引擎重构蓝图.md',
    'manual\physics-ppt-visual-review\SKILL.md',
    'manual\physics-ppt-visual-review\references\review-result.schema.json',
    '.agents\skills\physics-ppt-lint-and-fix\SKILL.md',
    '.agents\skills\physics-ppt-rule-dev\SKILL.md',
    '.agents\skills\physics-ppt-visual-review\SKILL.md',
    '.agents\skills\physics-ppt-workflow\SKILL.md',
    'config\physics-ppt-style.config.json',
    'config\physics-symbols.json',
    'config\physics-ppt-rules.json',
    'config\corpus\slide-roles.json',
    'tools\Normalize-PhysicsPpt.ps1',
    'tools\Measure-PptxHostLayout.ps1',
    'tools\Invoke-PptKitLayoutGuardedApply.ps1',
    'tools\Invoke-CorpusRegression.ps1',
    'tools\Export-FormulaOmmlCandidates.ps1',
    'tools\PhysicsPpt.Formula.ps1',
    'tools\Test-FormulaIr.ps1',
    'tools\Test-FormulaOfficeMathValidator.ps1',
    'tools\Test-FormulaPowerPointRepairHandling.ps1',
    'tools\Apply-FormulaOmmlWhitelist.ps1',
    'tools\Apply-FormulaOmmlForOle.ps1',
    'tools\Export-FormulaGoldSet.ps1',
    'tools\Invoke-FormulaOleBatch.ps1',
    'tools\Export-FormulaWhitelistSuggestions.ps1',
    'tools\Export-FormulaImageCandidates.ps1',
    'tools\Compare-FormulaConverters.ps1',
    'tools\Export-FormulaCarrierInventory.ps1',
    'tools\Export-FormulaOleMapping.ps1',
    'tools\Export-FormulaOleCrops.ps1',
    'tools\Export-FormulaOleVisualAdjudication.ps1',
    'tools\Test-FormulaOleVisualAdjudication.ps1',
    'tools\PhysicsPpt.Common.ps1',
    'tools\PhysicsPpt.ReviewArtifacts.ps1',
    'tools\PhysicsPpt.Geometry.ps1',
    'tools\Export-PptxVisualAudit.ps1',
    'tools\Export-PptxVisualConfirmation.ps1',
    'tools\Apply-PptxVisualAuditFixes.ps1',
    'tools\FormulaOfficeMathValidator\FormulaOfficeMathValidator.csproj',
    'tools\FormulaOfficeMathValidator\Program.cs',
    'tools\Report-PhysicsPptStyle.ps1',
    'tools\Test-ToolkitFiles.ps1',
    'tools\Assert-Toolchain.ps1',
    'tools\Invoke-PhysicsPptWorkflow.ps1',
    'tools\Export-PptxImageCandidates.ps1',
    'tools\Export-PptxInvariantSnapshot.ps1',
    'tools\Compare-PptxInvariantSnapshot.ps1',
    'tools\Export-PptxAiReviewPacket.ps1',
    'tools\Import-PptxAiReviewResult.ps1',
    'tools\Record-PhysicsPptManualReview.ps1',
    'tools\Test-PhysicsPptManualReview.ps1',
    'tools\Test-PhysicsPptPolicy.ps1',
    'tools\Test-PhysicsPptPlayback.ps1',
    'tools\Test-PhysicsPptPlaybackShow.ps1',
    'tools\Test-PageTypeClassification.ps1',
    'tools\Apply-PptxBrandVisualRefresh.ps1',
    'tools\Apply-PptxHighlightBoxStyle.ps1',
    'tools\Set-PptxTextBold.ps1',
    'tools\generate_brand_assets.py',
    'assets\brand\sciman-icon.png',
    'assets\brand\sciman-icon-shadow.png',
    'assets\brand\sciman-icon-watermark.png',
    'assets\brand\bg-16x9.jpg',
    'vba\PhysicsPptCommon.bas',
    'vba\PhysicsPptNormalize.bas',
    'vba\PhysicsPptReportOnly.bas',
    'vba\ApplyPhysicsPptMasterStyle.bas',
    'examples\fixtures\minimal-physics-sample.pptx',
    'examples\fixtures\regression-mixed-failures.pptx',
    'templates\physics-16x9.potx',
    'examples\fixtures\formula-ir.valid.json',
    'examples\fixtures\formula-ir.invalid.json',
    'examples\fixtures\formula-unicodemath.valid.json',
    'examples\fixtures\formula-unicodemath.invalid.json',
    'examples\fixtures\formula-goldset.sample.csv',
    'examples\sample-run-commands.ps1',
    '一键规范化并导出PDF.cmd',
    '一键全链规范化并导出PDF.cmd',
    '一键规范化导出并转换可编辑公式.cmd',
    '一键检查PPT.cmd',
    '一键五态合规体检.cmd'
)

foreach ($rel in $required) {
    $path = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $path)) { throw "Missing required file: $rel" }
}

# --- 1b. Required-list completeness: a newly added script, doc, fixture or
# launcher must be registered in $required, or it silently loses existence
# coverage. The syntax/BOM scans below are directory-wide and would still run,
# so an unregistered file would look healthy while vanishing from the gate's
# contract surface. The reverse direction (stale list entries) is already
# caught by the existence loop above. vendor\ holds third-party payloads and
# stays out of scope on purpose.
$unregistered = @()
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'tools') -Filter '*.ps1' -Recurse -File |
    Where-Object { $_.FullName -notmatch '\\vendor\\' } |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'examples') -File -Recurse |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'docs') -Filter '*.md' -File |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath $root -Filter '*.cmd' -File |
    ForEach-Object { $_.Name } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'tools') -Recurse -File |
    Where-Object { $_.Extension -in @('.js', '.py', '.cs', '.csproj') } |
    Where-Object { $_.FullName -notmatch '\\vendor\\|\\obj\\|\\bin\\' } |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'vba') -Filter '*.bas' -File |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'config') -File |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'manual') -Recurse -File |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'assets\brand') -File |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root '.agents\skills') -Recurse -File |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
$unregistered += @(Get-ChildItem -LiteralPath (Join-Path $root 'templates') -File |
    ForEach-Object { $_.FullName.Substring($root.Length + 1) } |
    Where-Object { $_ -notin $required })
if ($unregistered.Count -gt 0) {
    throw ("Files present but not registered in the required list (add them or archive them): " + ($unregistered -join ', '))
}

# --- 2. JSON config schema validation ---
$configPath = Join-Path $root 'config\physics-ppt-style.config.json'
$config = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json

if ($config.schemaVersion -ne 1) { throw "Unsupported config schemaVersion: $($config.schemaVersion)" }

$requiredSections = @('fonts', 'fontSizes', 'colors', 'styleRules', 'formulaWhitelist', 'rules')
foreach ($section in $requiredSections) {
    if ($null -eq $config.$section) { throw "Config missing required section: $section" }
}

$formulaProcessing = $config.PSObject.Properties['formulaProcessing']
if ($null -eq $formulaProcessing -or $null -eq $formulaProcessing.Value) {
    throw 'Config formulaProcessing section is missing.'
}
$formulaProcessingValue = $formulaProcessing.Value
if ([int]$formulaProcessingValue.schemaVersion -ne 1) {
    throw "Unsupported formulaProcessing schemaVersion: $($formulaProcessingValue.schemaVersion)"
}
$allowedFormulaModes = @('ReportOnly', 'CandidateOnly', 'ReviewRequired', 'ExplicitMigration')
if ([string]$formulaProcessingValue.defaultMode -notin $allowedFormulaModes) {
    throw "Config formulaProcessing.defaultMode is invalid: $($formulaProcessingValue.defaultMode)"
}
if ([string]$formulaProcessingValue.defaultMode -ne 'ReportOnly') {
    throw 'Config formulaProcessing.defaultMode must remain ReportOnly for the safe default mainline.'
}
foreach ($mode in @($formulaProcessingValue.allowedModes)) {
    if ([string]$mode -notin $allowedFormulaModes) { throw "Config formulaProcessing.allowedModes contains an invalid mode: $mode" }
}
foreach ($safeDefault in @('writeBackEnabled', 'imageFormulaWriteBackEnabled', 'modelInferenceEnabled')) {
    $safeDefaultProperty = $formulaProcessingValue.PSObject.Properties[$safeDefault]
    if ($null -eq $safeDefaultProperty -or $safeDefaultProperty.Value -isnot [bool]) {
        throw "Config formulaProcessing.$safeDefault must be boolean"
    }
    if ([bool]$safeDefaultProperty.Value) {
        throw "Config formulaProcessing.$safeDefault must remain false by default"
    }
}

function Test-FormulaIrFixtureContract {
    param([Parameter(Mandatory = $true)]$Record)
    $issues = New-Object System.Collections.Generic.List[string]
    if ([int]$Record.schemaVersion -ne 1) { $issues.Add('schemaVersion') | Out-Null }
    if ([string]::IsNullOrWhiteSpace([string]$Record.recordId)) { $issues.Add('recordId') | Out-Null }
    $source = $Record.source
    foreach ($field in @('filePath', 'fileSha256', 'sourceSha256', 'carrier', 'slide', 'shapeId', 'shapeName', 'bbox')) {
        if ($null -eq $source -or $null -eq $source.PSObject.Properties[$field]) { $issues.Add("source.$field") | Out-Null }
    }
    if ($null -ne $source -and $null -ne $source.PSObject.Properties['fileSha256'] -and [string]$source.fileSha256 -notmatch '^[A-Fa-f0-9]{64}$') { $issues.Add('source.fileSha256') | Out-Null }
    if ($null -ne $source -and $null -ne $source.PSObject.Properties['sourceSha256'] -and [string]$source.sourceSha256 -notmatch '^[A-Fa-f0-9]{64}$') { $issues.Add('source.sourceSha256') | Out-Null }
    $detection = $Record.detection
    foreach ($field in @('method', 'status', 'confidence', 'rawCandidates')) {
        if ($null -eq $detection -or $null -eq $detection.PSObject.Properties[$field]) { $issues.Add("detection.$field") | Out-Null }
    }
    $canonical = $Record.canonical
    foreach ($field in @('status', 'source', 'unicodeMath', 'tex', 'mathml', 'tokens')) {
        if ($null -eq $canonical -or $null -eq $canonical.PSObject.Properties[$field]) { $issues.Add("canonical.$field") | Out-Null }
    }
    $decision = $Record.decision
    foreach ($field in @('mode', 'status', 'targetCarrier', 'reason')) {
        if ($null -eq $decision -or $null -eq $decision.PSObject.Properties[$field]) { $issues.Add("decision.$field") | Out-Null }
    }
    $evidence = $Record.evidence
    if ($null -eq $evidence -or $null -eq $evidence.PSObject.Properties['paths'] -or @($evidence.paths).Count -lt 1) { $issues.Add('evidence.paths') | Out-Null }
    if ($null -eq $evidence -or [string]::IsNullOrWhiteSpace([string]$evidence.rollbackPath)) { $issues.Add('evidence.rollbackPath') | Out-Null }
    if ($null -ne $decision -and $null -ne $decision.PSObject.Properties['status'] -and [string]$decision.status -in @('Converted', 'FallbackSvg')) {
        if ($null -eq $canonical -or [string]$canonical.status -ne 'Resolved') { $issues.Add('converted-without-resolved-canonical') | Out-Null }
        if ($null -eq $canonical -or $null -eq $canonical.PSObject.Properties['source'] -or $null -eq $canonical.source -or [string]$canonical.source.kind -in @('', 'None')) { $issues.Add('converted-without-canonical-source') | Out-Null }
    }
    return @($issues.ToArray())
}

$validFormulaIr = Get-Content -LiteralPath (Join-Path $root 'examples\fixtures\formula-ir.valid.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$validFormulaIrIssues = @(Test-FormulaIrFixtureContract -Record $validFormulaIr)
if ($validFormulaIrIssues.Count -gt 0) { throw "Valid FormulaIR fixture failed: $($validFormulaIrIssues -join ', ')" }
$invalidFormulaIr = Get-Content -LiteralPath (Join-Path $root 'examples\fixtures\formula-ir.invalid.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$invalidFormulaIrIssues = @(Test-FormulaIrFixtureContract -Record $invalidFormulaIr)
if ($invalidFormulaIrIssues.Count -eq 0) { throw 'Invalid FormulaIR fixture was accepted.' }

# --- 2b. UnicodeMath parser fixture contract (executes the exporter's own parser) ---
# Common is dotted early because the extracted parser functions call shared
# classifiers (Get-PhysicsTokenRole); section 8 re-dots it harmlessly.
. (Join-Path $root 'tools\PhysicsPpt.Common.ps1')
$unicodeMathValidPath = Join-Path $root 'examples\fixtures\formula-unicodemath.valid.json'
$unicodeMathInvalidPath = Join-Path $root 'examples\fixtures\formula-unicodemath.invalid.json'
$unicodeMathValid = Get-Content -LiteralPath $unicodeMathValidPath -Raw -Encoding UTF8 | ConvertFrom-Json
$unicodeMathInvalid = Get-Content -LiteralPath $unicodeMathInvalidPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ([int]$unicodeMathValid.schemaVersion -ne 1 -or [int]$unicodeMathInvalid.schemaVersion -ne 1) {
    throw 'UnicodeMath fixtures must use schemaVersion 1.'
}
$ommlCandidatesParserPath = Join-Path $root 'tools\PhysicsPpt.Formula.ps1'
$parserTokens = $null
$parserParseErrors = $null
$ommlCandidatesParserAst = [System.Management.Automation.Language.Parser]::ParseFile($ommlCandidatesParserPath, [ref]$parserTokens, [ref]$parserParseErrors)
if (@($parserParseErrors).Count -gt 0) { throw "OMML candidate exporter failed to parse: $($ommlCandidatesParserPath)" }
$requiredParserFunctions = @(
    'Convert-SuperscriptSubscriptCharsToAscii', 'Get-FormulaTokens', 'Parse-FormulaAtom',
    'Parse-FormulaSequence', 'Parse-FormulaExpression', 'Parse-FormulaAst', 'Find-FormulaStructureIssue',
    'Get-FormulaTokenRole', 'Convert-FormulaTokenToTex', 'Convert-AstToUnicodeMath',
    'New-OmmlFragment', 'New-Element', 'Add-TextElement', 'Add-OmmlRun', 'New-RunProperties', 'Add-OmmlNode'
)
$parserFunctions = @{}
foreach ($functionAst in @($ommlCandidatesParserAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))) {
    if ($functionAst.Name -in $requiredParserFunctions -and -not $parserFunctions.ContainsKey($functionAst.Name)) {
        $parserFunctions[$functionAst.Name] = $functionAst
    }
}
$missingParserFunctions = @($requiredParserFunctions | Where-Object { -not $parserFunctions.ContainsKey($_) })
if ($missingParserFunctions.Count -gt 0) {
    throw "OMML candidate exporter is missing UnicodeMath parser functions: $($missingParserFunctions -join ', ')"
}
foreach ($parserName in $requiredParserFunctions) {
    # Invoke-Expression of the full definition text is the reliable way to load
    # these functions for execution; Set-Item Function: with a body scriptblock
    # misbinds under pwsh 7.6 (calls emit the body text instead of executing it).
    Invoke-Expression $parserFunctions[$parserName].Extent.Text
}
function Test-UnicodeMathRoundTrip {
    param([string]$Text)
    $mathAst = Parse-FormulaAst -UnicodeMath $Text
    $canonical = Convert-AstToUnicodeMath -Node $mathAst
    $reparseAst = Parse-FormulaAst -UnicodeMath $canonical
    $recanonical = Convert-AstToUnicodeMath -Node $reparseAst
    return @{ Canonical = $canonical; RoundTripStable = ($canonical -ceq $recanonical) }
}
foreach ($validCase in @($unicodeMathValid.cases)) {
    $caseResult = Test-UnicodeMathRoundTrip -Text ([string]$validCase.unicodeMath)
    if (-not $caseResult.RoundTripStable) { throw "UnicodeMath valid case is not round-trip stable: $($validCase.name)" }
    $expectedProperty = $validCase.PSObject.Properties['expectedCanonicalUnicodeMath']
    if ($null -ne $expectedProperty -and $caseResult.Canonical -cne [string]$expectedProperty.Value) {
        throw ("UnicodeMath valid case canonical mismatch: {0}; expected '{1}', actual '{2}'" -f $validCase.name, $expectedProperty.Value, $caseResult.Canonical)
    }
}
foreach ($invalidCase in @($unicodeMathInvalid.cases)) {
    $threw = $false
    try { $null = Test-UnicodeMathRoundTrip -Text ([string]$invalidCase.unicodeMath) } catch { $threw = $true }
    if (-not $threw) { throw "UnicodeMath invalid case was accepted: $($invalidCase.name)" }
}

# Structural OMML regression guard: superscript groups must render as raised
# scripts without visible parentheses, and the escaped linear slash must stay
# a division run instead of becoming a stacked fraction.
# The parser functions are Invoke-Expression'd into THIS scope (section 2b),
# so their bodies resolve $script: constants here. Instead of hand-mirroring
# the values, replay the exporter's own literal assignments: a renamed or
# removed constant fails the gate below instead of silently keeping a stale
# mirrored copy.
$replayedConstants = @()
foreach ($assignmentAst in $ommlCandidatesParserAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -like '$script:*' }, $true)) {
    $rhsText = $assignmentAst.Right.Extent.Text
    if ($rhsText -match "^'[^']*'$" -or $rhsText -match '^\d+$') {
        Invoke-Expression $assignmentAst.Extent.Text
        $replayedConstants += $assignmentAst.Left.Extent.Text
    }
}
foreach ($requiredConstant in @('$script:NsA14', '$script:NsA', '$script:NsM', '$script:FormulaColorHex', '$script:FormulaSizeHundredths', '$script:FormulaEastAsianFontName')) {
    if ($requiredConstant -notin $replayedConstants) { throw "OMML candidate exporter no longer defines literal constant: $requiredConstant" }
}
$supFragmentXml = (New-OmmlFragment -UnicodeMath '10^(-3)').OuterXml
if ($supFragmentXml -notmatch ':sSup') { throw 'Superscript OMML regression: 10^(-3) no longer produces m:sSup.' }
if ($supFragmentXml -match '\(|\)') { throw 'Superscript OMML regression: parentheses leaked into the m:sup script runs.' }
$slashFragmentXml = (New-OmmlFragment -UnicodeMath 'J\/(kg·℃)').OuterXml
if ($slashFragmentXml -match '<m:f>') { throw 'Linear slash OMML regression: J\/(kg·℃) produced a stacked fraction.' }
if ($slashFragmentXml -notmatch '>/<') { throw 'Linear slash OMML regression: escaped slash run text is missing.' }

# --- 2c. Formula recognition gold set contract ---

# The exporter covers both parameter sets: GoldSet construction and the
# evidence-availability verification mode (former standalone availability
# exporter). Evidence-availability receipts keep their schema above.
$goldSetSampleRows = @(Import-Csv -LiteralPath (Join-Path $root 'examples\fixtures\formula-goldset.sample.csv'))
if ($goldSetSampleRows.Count -lt 1) { throw 'Formula gold set sample fixture must contain at least one row.' }
$goldSetSampleHeader = @($goldSetSampleRows[0].PSObject.Properties.Name)
foreach ($goldSetColumn in @('ReviewStatus', 'Slide', 'ShapeIds', 'WhitelistName', 'SourceFormulaText', 'SizePt', 'MainColorHex', 'SubColorHex', 'Note', 'EvidencePath')) {
    if ($goldSetColumn -notin $goldSetSampleHeader) { throw "Formula gold set sample fixture is missing column: $goldSetColumn" }
}
foreach ($goldSetSampleRow in $goldSetSampleRows) {
    if ([string]$goldSetSampleRow.ReviewStatus -notin @('Draft', 'Approved')) { throw 'Formula gold set sample fixture has invalid ReviewStatus.' }
}
# WhitelistName is the live join key the OLE apply chain resolves against
# config; a drifted name would only surface mid-batch as a failed conversion.
$whitelistNames = @($config.formulaWhitelist | ForEach-Object { [string]$_.name })
foreach ($goldSetSampleRow in $goldSetSampleRows) {
    $goldSetWhitelistName = [string]$goldSetSampleRow.WhitelistName
    if (-not [string]::IsNullOrWhiteSpace($goldSetWhitelistName) -and $goldSetWhitelistName -notin $whitelistNames) {
        throw ("Formula gold set sample references unknown whitelist name: {0}" -f $goldSetWhitelistName)
    }
}

& (Join-Path $root 'tools\Test-FormulaOleVisualAdjudication.ps1')
if (-not $?) { throw 'Formula OLE visual adjudication fixture test failed.' }
& (Join-Path $root 'tools\Test-FormulaOfficeMathValidator.ps1')
if (-not $?) { throw 'FormulaOfficeMathValidator fault-injection test failed.' }
& (Join-Path $root 'tools\Test-PageTypeClassification.ps1')
if (-not $?) { throw 'Page-type classification probe failed.' }
# Registering a fixture in $required only proves the file exists; it must run
# here like every other fixture, or regressions in the tool stay gate-green.
& (Join-Path $root 'tools\Test-PhysicsPptManualReview.ps1')
if (-not $?) { throw 'Manual-review receipt fixture test failed.' }
$validPptxIntegrity = Test-PptxPackageIntegrity -Path (Join-Path $root 'examples\fixtures\minimal-physics-sample.pptx')
if (-not $validPptxIntegrity) { throw 'Valid PPTX fixture failed package integrity validation.' }
$invalidPptxPath = Join-Path ([System.IO.Path]::GetTempPath()) ('physics-ppt-invalid-' + [Guid]::NewGuid().ToString('N') + '.pptx')
[System.IO.File]::WriteAllBytes($invalidPptxPath, [byte[]]@(0x50, 0x4b))
try {
    if (Test-PptxPackageIntegrity -Path $invalidPptxPath) { throw 'Damaged PPTX package passed integrity validation.' }
} finally {
    if (Test-Path -LiteralPath $invalidPptxPath) { Remove-Item -LiteralPath $invalidPptxPath -Force }
}

$requiredFontFields = @('chinese', 'compactChinese', 'latin', 'math')
foreach ($field in $requiredFontFields) {
    if ([string]::IsNullOrWhiteSpace($config.fonts.$field)) { throw "Config fonts.$field is missing or empty" }
}

function Test-StyleConfigSizeColorContract {
    # Size/color contract for the style config. Extracted as a function so
    # the mutation controls below can prove the validator still rejects a
    # broken config: live-config-only assertions pass vacuously once the
    # validator itself decays (a weakened throw or a broken comparison is
    # invisible without a positive control).
    param($Config)
    $requiredSizeFields = @('title1', 'sectionTitle', 'title2', 'body', 'bodyMax', 'displayTitleMin', 'auxiliary', 'minimum', 'tableHeader', 'tableBody', 'formulaInline', 'formulaStandalone', 'formulaCore', 'footer')
    foreach ($field in $requiredSizeFields) {
        if ($null -eq $Config.fontSizes.$field -or $Config.fontSizes.$field -isnot [ValueType] -or [double]$Config.fontSizes.$field -ne [math]::Floor([double]$Config.fontSizes.$field) -or $Config.fontSizes.$field -lt 8 -or $Config.fontSizes.$field -gt 96) { throw "Config fontSizes.$field must be an integer between 8 and 96" }
    }
    if ($Config.fontSizes.minimum -gt $Config.fontSizes.body) { throw 'Config fontSizes.minimum must not exceed body.' }
    if ($Config.fontSizes.bodyMax -lt $Config.fontSizes.body) { throw 'Config fontSizes.bodyMax must not be smaller than body.' }
    if ($Config.fontSizes.displayTitleMin -lt $Config.fontSizes.bodyMax) { throw 'Config fontSizes.displayTitleMin must not be smaller than bodyMax.' }
    # Validate color values are hex strings
    $requiredColorFields = @('white', 'black', 'body', 'darkGray', 'emphasisRed', 'sectionTitle', 'extensionTitle', 'formulaBlue', 'experimentGreen', 'yellowFill', 'yellowBorder', 'blueFill', 'grayFill', 'videoYellow', 'videoBlue', 'videoRed', 'videoGreen')
    foreach ($field in $requiredColorFields) {
        $val = $Config.colors.$field
        if ([string]::IsNullOrWhiteSpace($val)) { throw "Config colors.$field is missing or empty" }
        if ($val -notmatch '^#[0-9A-Fa-f]{6}$') { throw "Config colors.$field is not a valid hex color: $val" }
    }
    # Apply-PptxHighlightBoxStyle writes MediaTag chips with colors.videoYellow
    # but re-classifies existing chips against a hard-coded twin constant; if
    # the two drift, chips written by an older run are never classified
    # MediaTag again (no AlreadyApplied rows, idempotency silently broken)
    # while the hex-format checks above stay green. The tool's own comment
    # declares this invariant; lock it like the VBA constant syncs.
    if ([string]$Config.colors.videoYellow -ne '#FFD966') { throw "Config colors.videoYellow must equal the MediaTag classification constant '#FFD966' hard-coded in Apply-PptxHighlightBoxStyle.ps1; a drift silently breaks chip re-classification and idempotency." }
}
Test-StyleConfigSizeColorContract -Config $config

# Positive controls: mutate deep clones and require every mutation to be
# rejected. Zero-blocking fixtures are immune to their own decay, so the
# validator must prove it can still say no.
foreach ($mutationControl in @(
    @{ Name = 'missing fontSizes.body'; Mutate = { param($c) $c.fontSizes.PSObject.Properties.Remove('body') } },
    @{ Name = 'non-numeric fontSizes.body'; Mutate = { param($c) $c.fontSizes.body = 'thirty-two' } },
    @{ Name = 'out-of-range fontSizes.title1'; Mutate = { param($c) $c.fontSizes.title1 = 200 } },
    @{ Name = 'empty colors.body'; Mutate = { param($c) $c.colors.body = '' } },
    @{ Name = 'videoYellow drifting from classification constant'; Mutate = { param($c) $c.colors.videoYellow = '#FFC000' } }
)) {
    $mutatedConfig = $config | ConvertTo-Json -Depth 24 | ConvertFrom-Json
    & $mutationControl.Mutate $mutatedConfig
    $mutationRejected = $false
    try { Test-StyleConfigSizeColorContract -Config $mutatedConfig } catch { $mutationRejected = $true }
    if (-not $mutationRejected) { throw ("Config validator mutation control failed: a '{0}' config must be rejected but passed every check." -f $mutationControl.Name) }
}

function Get-RelativeLuminance {
    param([Parameter(Mandatory = $true)][string]$Hex)
    $value = $Hex.TrimStart('#')
    $channels = @(
        [Convert]::ToInt32($value.Substring(0, 2), 16),
        [Convert]::ToInt32($value.Substring(2, 2), 16),
        [Convert]::ToInt32($value.Substring(4, 2), 16)
    )
    $linear = New-Object double[] 3
    for ($i = 0; $i -lt 3; $i++) {
        $channel = $channels[$i] / 255.0
        $linear[$i] = if ($channel -le 0.04045) { $channel / 12.92 } else { [Math]::Pow(($channel + 0.055) / 1.055, 2.4) }
    }
    return (0.2126 * $linear[0]) + (0.7152 * $linear[1]) + (0.0722 * $linear[2])
}

function Get-ContrastRatio {
    param([string]$Foreground, [string]$Background)
    $foregroundLuminance = Get-RelativeLuminance $Foreground
    $backgroundLuminance = Get-RelativeLuminance $Background
    $lighter = [Math]::Max($foregroundLuminance, $backgroundLuminance)
    $darker = [Math]::Min($foregroundLuminance, $backgroundLuminance)
    return (($lighter + 0.05) / ($darker + 0.05))
}

$contrastChecks = @(
    @{ Name = 'body on white'; Foreground = $config.colors.body; Background = $config.colors.white; Minimum = 7.0 },
    @{ Name = 'darkGray on white'; Foreground = $config.colors.darkGray; Background = $config.colors.white; Minimum = 7.0 },
    @{ Name = 'emphasisRed on white'; Foreground = $config.colors.emphasisRed; Background = $config.colors.white; Minimum = 4.5 },
    @{ Name = 'sectionTitle on white'; Foreground = $config.colors.sectionTitle; Background = $config.colors.white; Minimum = 7.0 },
    @{ Name = 'extensionTitle on white'; Foreground = $config.colors.extensionTitle; Background = $config.colors.white; Minimum = 7.0 },
    @{ Name = 'formulaBlue on white'; Foreground = $config.colors.formulaBlue; Background = $config.colors.white; Minimum = 7.0 },
    @{ Name = 'experimentGreen on white'; Foreground = $config.colors.experimentGreen; Background = $config.colors.white; Minimum = 6.0 },
    @{ Name = 'formulaBlue on blueFill'; Foreground = $config.colors.formulaBlue; Background = $config.colors.blueFill; Minimum = 4.5 },
    @{ Name = 'black on yellowFill'; Foreground = $config.colors.black; Background = $config.colors.yellowFill; Minimum = 4.5 },
    @{ Name = 'emphasisRed on yellowFill'; Foreground = $config.colors.emphasisRed; Background = $config.colors.yellowFill; Minimum = 4.5 },
    @{ Name = 'videoYellow on black'; Foreground = $config.colors.videoYellow; Background = $config.colors.black; Minimum = 4.5 },
    @{ Name = 'videoBlue on black'; Foreground = $config.colors.videoBlue; Background = $config.colors.black; Minimum = 4.5 },
    @{ Name = 'videoRed on black'; Foreground = $config.colors.videoRed; Background = $config.colors.black; Minimum = 4.5 },
    @{ Name = 'videoGreen on black'; Foreground = $config.colors.videoGreen; Background = $config.colors.black; Minimum = 4.5 }
)
foreach ($contrastCheck in $contrastChecks) {
    $ratio = Get-ContrastRatio -Foreground $contrastCheck.Foreground -Background $contrastCheck.Background
    if ($ratio -lt [double]$contrastCheck.Minimum) {
        throw "Color contrast is below the classroom threshold for $($contrastCheck.Name): $([Math]::Round($ratio, 2)):1 < $($contrastCheck.Minimum):1"
    }
}

if ($null -eq $config.rules.formulaTextStyleDefault) {
    throw "Config rules.formulaTextStyleDefault is missing"
}
foreach ($safetyRule in @('doNotMoveShapes', 'doNotResizeShapes', 'doNotModifyAnimations', 'doNotModifySlideTransitions', 'allowTextBoxWidthExpansion', 'disableAdvanceOnClick')) {
    $safetyProp = $config.rules.PSObject.Properties[$safetyRule]
    if ($null -eq $safetyProp -or $safetyProp.Value -isnot [bool]) {
        throw "Config rules.$safetyRule must be a boolean"
    }
}
if (-not $config.rules.disableAdvanceOnClick) { throw 'Config rules.disableAdvanceOnClick must default to true for classroom interaction misclick protection.' }
if ($config.rules.allowTextBoxWidthExpansion) { throw 'Config must disable text-box width expansion by default.' }
foreach ($requiredTrueRule in @('doNotMoveShapes', 'doNotResizeShapes', 'doNotModifyAnimations', 'doNotModifySlideTransitions')) {
    if (-not $config.rules.$requiredTrueRule) { throw "Config safety rule must default to true: $requiredTrueRule" }
}

$styleRules = @($config.styleRules)
if ($styleRules.Count -lt 3) { throw 'Config styleRules must define the supported low-risk rules.' }
$ruleIds = @{}
foreach ($styleRule in $styleRules) {
    foreach ($field in @('id', 'scope', 'riskLevel')) {
        if ([string]::IsNullOrWhiteSpace([string]$styleRule.$field)) { throw "Config styleRules entry missing $field" }
    }
    if ($styleRule.id -notmatch '^[A-Z]+(\.[A-Z_]+)+$') { throw "Config styleRules id is invalid: $($styleRule.id)" }
    if ($ruleIds.ContainsKey([string]$styleRule.id)) { throw "Config styleRules contains duplicate id: $($styleRule.id)" }
    $ruleIds[[string]$styleRule.id] = $true
    if ($styleRule.enabled -isnot [bool]) { throw "Config styleRules.$($styleRule.id).enabled must be boolean" }
    if ($styleRule.riskLevel -notin @('R1', 'R2')) { throw "Config styleRules.$($styleRule.id).riskLevel must be R1 or R2" }
    if (@($styleRule.allowedProperties).Count -eq 0) { throw "Config styleRules.$($styleRule.id).allowedProperties must not be empty" }
}
foreach ($requiredStyleRule in @('STYLE.TEXT.FONT', 'STYLE.FORMULA.TEXT', 'STYLE.HIGHLIGHT.TEXT_COLOR', 'STYLE.SECTION_TITLE.EMPHASIS', 'STYLE.DECORATIVE.EFFECTS', 'SLIDE.BACKGROUND', 'SLIDE.TRANSITION.ADVANCE_ON_CLICK')) {
    if (-not $ruleIds.ContainsKey($requiredStyleRule)) { throw "Config styleRules is missing required rule: $requiredStyleRule" }
}
if (($config.styleRules | Where-Object { $_.id -eq 'SLIDE.BACKGROUND' }).enabled) {
    throw 'Slide background normalization must remain disabled by default until a real visual baseline authorizes it.'
}

$formulaWhitelist = @($config.formulaWhitelist)
if ($formulaWhitelist.Count -eq 0) {
    throw "Config formulaWhitelist must contain at least one formula rule"
}

foreach ($rule in $formulaWhitelist) {
    foreach ($field in @('name', 'sourcePattern', 'targetUnicodeMath', 'targetTex')) {
        if ([string]::IsNullOrWhiteSpace([string]$rule.$field)) {
            throw "Config formulaWhitelist entry missing field: $field"
        }
    }
    try {
        [regex]$rule.sourcePattern | Out-Null
    } catch {
        throw "Config formulaWhitelist sourcePattern is invalid: $($rule.sourcePattern)"
    }
    # Every target must render through the canonical parser: a config typo
    # would otherwise only fail closed mid-production batch.
    $renderThrew = $false
    $ommlFragment = $null
    try { $ommlFragment = New-OmmlFragment -UnicodeMath ([string]$rule.targetUnicodeMath) } catch { $renderThrew = $true }
    if ($renderThrew -or $null -eq $ommlFragment -or $ommlFragment.OuterXml -notmatch ':oMath') {
        throw ("Config formulaWhitelist targetUnicodeMath is not renderable by the canonical parser: {0} => {1}" -f $rule.name, $rule.targetUnicodeMath)
    }
    # GB/T 3102 static gate: physics units in targetTex must be wrapped in
    # \text{} or \mathrm{} so Pandoc/OMML never renders units in italic, and
    # Celsius symbols must never contain an internal space ("° C").
    $texVal = [string]$rule.targetTex
    if ($texVal -match '°\s+C' -or [string]$rule.targetUnicodeMath -match '°\s+C') {
        throw ("Config formulaWhitelist contains forbidden space inside Celsius symbol: {0}" -f $rule.name)
    }
    $texStripped = [regex]::Replace($texVal, '\\(?:text|mathrm)\{[^}]*\}', '')
    if ($texStripped -cmatch '(?<!\\)\d+(?:\.\d+)?(?:kg|kW|kV|mV|mA|kJ|MJ|Pa|kPa|Hz|V|A|W|J|N|g)(?![A-Za-z])') {
        throw ("Config formulaWhitelist targetTex has bare (italic) physics unit '{0}' in '{1}': wrap units with \text{{}} or \mathrm{{}}." -f $Matches[0], $rule.name)
    }
}

# Validate physics-symbols.json (GB/T 3102 machine-readable source of truth).
$symbolsConfigPath = Join-Path $root 'config\physics-symbols.json'
$symbolsConfig = Get-Content -LiteralPath $symbolsConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ([int]$symbolsConfig.schemaVersion -ne 1) {
    throw "Unsupported physics-symbols.json schemaVersion: $($symbolsConfig.schemaVersion)"
}
foreach ($symSec in @('italicRequired', 'uprightRequired', 'formattingRules')) {
    if ($null -eq $symbolsConfig.$symSec) { throw "physics-symbols.json missing section: $symSec" }
}
if (-not [bool]$symbolsConfig.formattingRules.forbidSpaceInsideCelsius) {
    throw 'physics-symbols.json must keep formattingRules.forbidSpaceInsideCelsius = true.'
}

# Strong layout constraint for reports/: the root may only contain versioned
# delivery directories (<deck>_v<N>) and _archive, plus the known ad-hoc
# run_* scratch family. The legacy dotted-naming fingerprint is judged by the
# STAGE vocabulary attached before the _v<N> suffix (normalized_v1, brand_v2,
# __pptx_v1) — NOT by "an ASCII letter anywhere before _v<N>": that older rule
# also rejected legitimate ASCII-stem decks (Review_v1) that the versioned
# delivery root itself creates, permanently reddening the gate for legal
# main-chain output.
$reportsRoot = Join-Path $root 'reports'
if (Test-Path -LiteralPath $reportsRoot) {
    $layoutViolations = @()
    foreach ($entry in @(Get-ChildItem -LiteralPath $reportsRoot -Force)) {
        if (-not $entry.PSIsContainer) { continue }
        if ($entry.Name -eq '_archive') { continue }
        if ($entry.Name -match '_v(\d+)$') {
            if (Test-StageWordVersionSuffixName -Name $entry.Name) {
                # Stage-suffix vocabulary directly before _v<N>: the legacy
                # dotted-naming fingerprint (normalized_v1, brand_v2, __pptx_v1).
                # Judged through the shared Common predicate so the delivery
                # root naming guard and this gate can never drift apart.
                $layoutViolations += $entry.Name
            } elseif ($entry.Name -like 'run_*') {
                # Reserved ad-hoc scratch prefix stays rejected even with a
                # version-looking suffix.
                $layoutViolations += $entry.Name
            }
            continue
        }
        # Anything without the versioned suffix is ad-hoc (run_* and friends).
        $layoutViolations += $entry.Name
    }
    if ($layoutViolations.Count -gt 0) {
        throw ("reports/ root layout violation: only <deck>_v<N> delivery dirs and _archive are allowed; move offenders into reports/_archive first (offenders: " + ($layoutViolations -join ', ') + ")")
    }
}

$visualSkillPath = Join-Path $root 'manual\physics-ppt-visual-review\SKILL.md'
$visualSkill = Get-Content -LiteralPath $visualSkillPath -Raw -Encoding UTF8
if ($visualSkill -notmatch '(?s)^---\s*\r?\nname:\s*physics-ppt-visual-review\s*\r?\ndescription:\s*.+?\r?\n---') {
    throw 'physics-ppt-visual-review SKILL.md frontmatter is invalid.'
}
if ($visualSkill -match 'TODO|PLACEHOLDER') { throw 'physics-ppt-visual-review contains unfinished scaffold text.' }
foreach ($agentSkillName in @('physics-ppt-lint-and-fix', 'physics-ppt-visual-review', 'physics-ppt-workflow')) {
    $agentSkillPath = Join-Path $root (".agents\skills\$agentSkillName\SKILL.md")
    $agentSkillText = Get-Content -LiteralPath $agentSkillPath -Raw -Encoding UTF8
    if ($agentSkillText -notmatch ("(?s)^---\s*\r?\nname:\s*" + [regex]::Escape($agentSkillName) + "\s*\r?\ndescription:\s*.+?\r?\n---")) {
        throw ".agents/skills/$agentSkillName/SKILL.md frontmatter is invalid."
    }
    if ($agentSkillText -match 'TODO|PLACEHOLDER') {
        throw ".agents/skills/$agentSkillName/SKILL.md contains unfinished scaffold text."
    }
}
$visualReviewSchemaPath = Join-Path $root 'manual\physics-ppt-visual-review\references\review-result.schema.json'
$visualReviewSchema = Get-Content -LiteralPath $visualReviewSchemaPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ($visualReviewSchema.title -ne 'Physics PPT visual review result') { throw 'Visual review result schema is invalid.' }
$visualReviewPageSchema = $visualReviewSchema.properties.files.items.properties.pages.items
foreach ($bindingContract in @(
    @{ Schema = $visualReviewSchema; Field = 'packetPath'; Format = 'string' },
    @{ Schema = $visualReviewSchema; Field = 'packetSha256'; Format = 'sha256' },
    @{ Schema = $visualReviewPageSchema; Field = 'sourceSha256'; Format = 'sha256' },
    @{ Schema = $visualReviewPageSchema; Field = 'normalizedSha256'; Format = 'sha256' }
)) {
    if ($bindingContract.Field -notin @($bindingContract.Schema.required)) {
        throw "Visual review result schema must require the importer binding field '$($bindingContract.Field)'."
    }
    $bindingProperty = $bindingContract.Schema.properties.PSObject.Properties[$bindingContract.Field]
    if ($null -eq $bindingProperty) { throw "Visual review result schema is missing importer binding field '$($bindingContract.Field)'." }
    if ($bindingContract.Format -eq 'string' -and $bindingProperty.Value.type -ne 'string') {
        throw "Visual review result schema binding field '$($bindingContract.Field)' must be a string."
    }
    if ($bindingContract.Format -eq 'sha256' -and ($bindingProperty.Value.type -ne 'string' -or $bindingProperty.Value.pattern -ne '^[a-f0-9]{64}$')) {
        throw "Visual review result schema binding field '$($bindingContract.Field)' must be a lowercase SHA-256 string."
    }
}

# --- 3. PowerShell syntax check ---
$psFiles = @(
    Get-ChildItem -LiteralPath (Join-Path $root 'tools') -Filter '*.ps1' -Recurse -File
    Get-ChildItem -LiteralPath (Join-Path $root 'examples') -Filter '*.ps1' -Recurse -File
)
foreach ($file in $psFiles) {
    $tokens = $null
    $errors = $null
    $fileAst = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) {
        $msg = ($errors | ForEach-Object { $_.Message }) -join '; '
        throw "PowerShell parse errors in $($file.Name): $msg"
    }

    $content = Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8
    # Parameter defaults must not depend on PSScriptRoot. The old regex only
    # matched the direct typed form; interpolation, concatenation, and
    # untyped defaults slipped past, so walk every parameter default subtree
    # for the variable instead (same rule, semantic-level detection).
    foreach ($paramBlock in @($fileAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.ParamBlockAst] }, $true))) {
        foreach ($paramAst in @($paramBlock.Parameters)) {
            if ($null -eq $paramAst.DefaultValue) { continue }
            $defaultUsesPsscriptRoot = @($paramAst.DefaultValue.FindAll({ param($node) $node -is [System.Management.Automation.Language.VariableExpressionAst] -and $node.VariablePath.UserPath -eq 'PSScriptRoot' }, $true)).Count -gt 0
            if ($defaultUsesPsscriptRoot) { throw "PowerShell parameter defaults must not depend on PSScriptRoot; resolve after param binding: $($file.Name)" }
        }
    }
    if ($content -match '\}function\s+[A-Za-z_][A-Za-z0-9_-]*') {
        throw "PowerShell function declarations must be separated by whitespace: $($file.Name)"
    }
    if ($content -match '(?s)Export-Csv.{0,160}-Encoding\s+UTF8') {
        throw "Excel-facing CSV must use Write-Utf8BomCsv for host-independent BOM output: $($file.Name)"
    }
    if ($content -match 'ExtractToDirectory\s*\(') {
        throw "PPTX extraction must use Expand-PptxPackageSafely: $($file.Name)"
    }
    if ($file.Name -ne 'PhysicsPpt.Common.ps1' -and $content -match 'Marshal\]::(Final)?ReleaseComObject') {
        throw "COM cleanup must use Release-ComObjectSafe: $($file.Name)"
    }
}

# --- 4. Encoding guard for Windows PowerShell 5.1 ---
foreach ($file in $psFiles) {
    $bytes = [System.IO.File]::ReadAllBytes($file.FullName)
    if ($bytes.Length -lt 3 -or $bytes[0] -ne 0xEF -or $bytes[1] -ne 0xBB -or $bytes[2] -ne 0xBF) {
        throw "PowerShell file must be UTF-8 with BOM for Windows PowerShell 5.1 compatibility: $($file.Name)"
    }
}

# --- 5. VBA Option Explicit check ---
$vbaFiles = Get-ChildItem -LiteralPath (Join-Path $root 'vba') -Filter '*.bas'
foreach ($file in $vbaFiles) {
    $content = Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8
    if ($content -notmatch '(?m)^\s*Option\s+Explicit\s*$') {
        throw "VBA file missing 'Option Explicit': $($file.Name)"
    }
}

# --- 6. Minimal PPTX fixture structure check ---
$samplePptx = Join-Path $root 'examples\fixtures\minimal-physics-sample.pptx'
$zip = $null
try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($samplePptx)
    $entries = @($zip.Entries | ForEach-Object { $_.FullName })
    $requiredEntries = @(
        '[Content_Types].xml',
        '_rels/.rels',
        'ppt/presentation.xml',
        'ppt/slides/slide1.xml',
        'ppt/slides/slide2.xml'
    )
    foreach ($entry in $requiredEntries) {
        if ($entry -notin $entries) { throw "Sample PPTX missing required entry: $entry" }
    }
} finally {
    if ($null -ne $zip) { $zip.Dispose() }
}

# --- 7. JSON <-> VBA constants sync check ---
$vbaCommonPath = Join-Path $root 'vba\PhysicsPptCommon.bas'
$vbaContent = Get-Content -LiteralPath $vbaCommonPath -Raw -Encoding UTF8
if ($vbaContent -notmatch '(?m)^Public\s+Const\s+NORMALIZE_SLIDE_BACKGROUND\s+As\s+Boolean\s*=\s*False\s*$') {
    throw 'VBA fallback must preserve slide backgrounds by default.'
}
# Same safety-switch family as NORMALIZE_SLIDE_BACKGROUND: table styling is
# report-only in the mainline, so flipping the VBA fallback on silently
# diverges the offline behavior and must redden the gate too.
if ($vbaContent -notmatch '(?m)^Public\s+Const\s+NORMALIZE_TABLE_STYLE\s+As\s+Boolean\s*=\s*False\s*$') {
    throw 'VBA fallback must keep table styling report-only by default (NORMALIZE_TABLE_STYLE = False).'
}
# Video-slide keywords: the VBA IsVideoSlide fallback hardcodes its matches as
# string literals; every configured keyword must exist there, or the offline
# path silently classifies video slides differently from the mainline.
$vbaNormalizeContent = Get-Content -LiteralPath (Join-Path $root 'vba\PhysicsPptNormalize.bas') -Raw -Encoding UTF8
$configVideoKeywords = @(@($config.rules.videoSlideKeywords) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
if ($configVideoKeywords.Count -eq 0) { throw 'rules.videoSlideKeywords must not be empty; an empty array passes the per-entry loop vacuously and silently changes mainline video-slide classification.' }
foreach ($videoKeyword in $configVideoKeywords) {
    if ($vbaNormalizeContent -notmatch ('"' + [regex]::Escape($videoKeyword) + '"')) {
        throw ("JSON <-> VBA mismatch: rules.videoSlideKeywords entry '{0}' has no matching string literal in PhysicsPptNormalize.bas IsVideoSlide." -f $videoKeyword)
    }
}
# Reverse direction of the check above: a keyword kept only in the VBA
# fallback (or dropped from config after an incident) silently diverges the
# offline classification from the mainline. IsVideoSlide carries no other
# string literals, so its quoted literals must equal the config set exactly.
$vbaIsVideoSlideBody = ''
if ($vbaNormalizeContent -match '(?s)Function\s+IsVideoSlide\b.*?\r?\nEnd\s+Function') { $vbaIsVideoSlideBody = $Matches[0] }
if ([string]::IsNullOrWhiteSpace($vbaIsVideoSlideBody)) { throw 'PhysicsPptNormalize.bas IsVideoSlide function body not found for the keyword sync check.' }
$vbaVideoLiterals = @()
foreach ($literalMatch in [regex]::Matches($vbaIsVideoSlideBody, '"([^"]*)"')) {
    $literalValue = $literalMatch.Groups[1].Value
    if (-not [string]::IsNullOrWhiteSpace($literalValue)) { $vbaVideoLiterals += $literalValue }
}
foreach ($vbaLiteral in $vbaVideoLiterals) {
    if ($configVideoKeywords -cnotcontains $vbaLiteral) {
        throw ("JSON <-> VBA mismatch: IsVideoSlide string literal '{0}' has no rules.videoSlideKeywords entry; the offline fallback would classify video slides differently from the mainline." -f $vbaLiteral)
    }
}
# The OLE formula chain hard-codes the latin math font in three places
# (Apply-FormulaOmmlForOle -MathFontName default, PhysicsPpt.Formula candidate
# generation, Test-FormulaOmmlFragment identity rebuild) while the normalize
# mainline reads fonts.math from this config. Until those three read the
# config, changing fonts.math here would silently split the normalize-text
# formula font from the OLE-batch formula font, and the fragment identity
# check cannot catch it because it is rebuilt with the same hard-coded value.
if ([string]$config.fonts.math -ne 'Cambria Math') { throw "Config fonts.math must stay 'Cambria Math' until the OLE formula chain reads it from config (Apply-FormulaOmmlForOle/PhysicsPpt.Formula/Test-FormulaOmmlFragment); changing it here silently splits the two formula font paths." }

# Mapping: VBA constant -> JSON path -> expected value
$syncChecks = @(
    @{ VbaConst = 'FONT_CN';              JsonCat = 'fonts';     JsonKey = 'chinese';    Type = 'String' },
    @{ VbaConst = 'FONT_LATIN';           JsonCat = 'fonts';     JsonKey = 'latin';      Type = 'String' },
    @{ VbaConst = 'FONT_MATH';            JsonCat = 'fonts';     JsonKey = 'math';       Type = 'String' },
    @{ VbaConst = 'SIZE_TITLE';           JsonCat = 'fontSizes'; JsonKey = 'title1';     Type = 'Numeric' },
    @{ VbaConst = 'SIZE_BODY';            JsonCat = 'fontSizes'; JsonKey = 'body';       Type = 'Numeric' },
    @{ VbaConst = 'SIZE_BODY_MAX';        JsonCat = 'fontSizes'; JsonKey = 'bodyMax';    Type = 'Numeric' },
    @{ VbaConst = 'SIZE_TABLE_HEADER';    JsonCat = 'fontSizes'; JsonKey = 'tableHeader'; Type = 'Numeric' },
    @{ VbaConst = 'SIZE_TABLE_BODY';      JsonCat = 'fontSizes'; JsonKey = 'tableBody';  Type = 'Numeric' },
    @{ VbaConst = 'SIZE_MINIMUM';         JsonCat = 'fontSizes'; JsonKey = 'minimum';    Type = 'Numeric' }
)

foreach ($check in $syncChecks) {
    $jsonVal = $config.($check.JsonCat).($check.JsonKey)

    # Extract VBA constant value
    $pattern = '(?m)Public\s+Const\s+' + [regex]::Escape($check.VbaConst) + '\s+As\s+\w+\s*=\s*(.+?)\s*$'
    if ($vbaContent -match $pattern) {
        $vbaRaw = $Matches[1].Trim()
        if ($check.Type -eq 'String') {
            # VBA strings are quoted: "微软雅黑"
            $vbaVal = $vbaRaw.Trim('"')
        } else {
            # VBA numeric: 46, 32 etc. (may have type suffix like 46@)
            if ($vbaRaw -match '^(\d+)') { $vbaVal = $Matches[1] } else { $vbaVal = $vbaRaw }
        }

        if ("$vbaVal" -ne "$jsonVal") {
            throw "JSON <-> VBA mismatch: $($check.VbaConst) = $vbaRaw in VBA but config $($check.JsonCat).$($check.JsonKey) = $jsonVal"
        }
    } else {
        # A renamed or deleted constant must fail the gate, not silently drop
        # the sync guarantee.
        throw "Sync check: could not find VBA constant $($check.VbaConst) in PhysicsPptCommon.bas"
    }
}

# Highlight-box colors: the VBA constants carry precomputed RGB Long values
# (R + G*256 + B*65536). Verify them against the configured hex values.
$colorSyncChecks = @(
    @{ VbaConst = 'COLOR_WHITE';         JsonKey = 'white' },
    @{ VbaConst = 'COLOR_BODY';          JsonKey = 'body' },
    @{ VbaConst = 'COLOR_YELLOW_FILL';   JsonKey = 'yellowFill' },
    @{ VbaConst = 'COLOR_YELLOW_BORDER'; JsonKey = 'yellowBorder' }
)
foreach ($colorCheck in $colorSyncChecks) {
    $jsonHex = [string]$config.colors.($colorCheck.JsonKey)
    if ($jsonHex -notmatch '^#[0-9A-Fa-f]{6}$') { throw "Config color colors.$($colorCheck.JsonKey) is not a six-digit #RRGGBB value." }
    $hexDigits = $jsonHex.TrimStart('#')
    # VBA RGB Long layout: R + G*256 + B*65536 (e.g. #FFF2CC -> 0x00CCF2FF).
    $expected = ([int]::Parse($hexDigits.Substring(0, 2), [System.Globalization.NumberStyles]::HexNumber)) +
        ([int]::Parse($hexDigits.Substring(2, 2), [System.Globalization.NumberStyles]::HexNumber) * 256) +
        ([int]::Parse($hexDigits.Substring(4, 2), [System.Globalization.NumberStyles]::HexNumber) * 65536)
    $pattern = '(?m)Public\s+Const\s+' + [regex]::Escape($colorCheck.VbaConst) + '\s+As\s+Long\s*=\s*(\d+)'
    if ($vbaContent -match $pattern) {
        if ([int64]$Matches[1] -ne [int64]$expected) {
            throw "JSON <-> VBA color mismatch: $($colorCheck.VbaConst) = $($Matches[1]) in VBA but config colors.$($colorCheck.JsonKey) ($jsonHex) = $expected"
        }
    } else {
        throw "Sync check: could not find VBA color constant $($colorCheck.VbaConst) in PhysicsPptCommon.bas"
    }
}

# --- 8. Shared helper behavior check (Windows PowerShell 5.1 compatible) ---
. (Join-Path $root 'tools\PhysicsPpt.Common.ps1')
$powerShellHostInfo = Get-PowerShellHostInfo
if ($null -eq $powerShellHostInfo -or [string]::IsNullOrWhiteSpace([string]$powerShellHostInfo.Path)) {
    throw 'No PowerShell host is available for child workflow processes.'
}
if (-not $powerShellHostInfo.IsPrimary) {
    Write-Warning 'PowerShell host resolver selected the Windows PowerShell 5.1 compatibility fallback; install/use pwsh for the primary path.'
}
if ([string]::IsNullOrWhiteSpace((Resolve-PowerShellHost))) {
    throw 'Resolve-PowerShellHost returned an empty executable path.'
}
$tempBase = [System.IO.Path]::GetFullPath([System.IO.Path]::GetTempPath())
$selfCheckRoot = Join-Path $tempBase ('physics-ppt-toolkit-selfcheck-' + [Guid]::NewGuid().ToString('N'))
try {
    $inputDir = Join-Path $selfCheckRoot 'input'
    $excludedDir = Join-Path $inputDir 'custom-output'
    $historicalDir = Join-Path $inputDir '_physics_ppt_output_20260101_010101'
    New-Item -ItemType Directory -Path $excludedDir -Force | Out-Null
    New-Item -ItemType Directory -Path $historicalDir -Force | Out-Null
    [System.IO.File]::WriteAllBytes((Join-Path $inputDir 'lesson.pptx'), [byte[]]@(1))
    [System.IO.File]::WriteAllBytes((Join-Path $excludedDir 'generated.pptx'), [byte[]]@(1))
    [System.IO.File]::WriteAllBytes((Join-Path $historicalDir 'historical.pptx'), [byte[]]@(1))
    [System.IO.File]::WriteAllBytes((Join-Path $inputDir '~$lesson.pptx'), [byte[]]@(1))

    $discovered = @(Get-PresentationFiles -Path $inputDir -Recurse -SupportedExtensions @('.pptx') -ExcludedRoots @($excludedDir))
    if ($discovered.Count -ne 1 -or $discovered[0].Name -ne 'lesson.pptx') {
        throw 'Get-PresentationFiles failed to exclude temporary or generated presentations.'
    }

    $csvPath = Join-Path $selfCheckRoot 'utf8-bom.csv'
    $csvRows = New-Object System.Collections.Generic.List[object]
    $csvRows.Add([pscustomobject]@{ Text = '中文' }) | Out-Null
    Write-Utf8BomCsv -InputObject $csvRows -Path $csvPath
    $csvBytes = [System.IO.File]::ReadAllBytes($csvPath)
    if ($csvBytes.Length -lt 3 -or $csvBytes[0] -ne 0xEF -or $csvBytes[1] -ne 0xBB -or $csvBytes[2] -ne 0xBF) {
        throw 'Write-Utf8BomCsv did not write a UTF-8 BOM.'
    }
    if (@(Import-Csv -LiteralPath $csvPath -Encoding UTF8).Count -ne 1) {
        throw 'Write-Utf8BomCsv did not preserve the input row.'
    }

    $extractDir = Join-Path $selfCheckRoot 'package'
    $roundTripPptx = Join-Path $selfCheckRoot 'roundtrip.pptx'
    Expand-PptxPackageSafely -PptxPath $samplePptx -DestinationDir $extractDir
    New-PptxPackageFromDirectory -SourceDir $extractDir -DestinationPath $roundTripPptx
    $roundTripZip = $null
    try {
        $roundTripZip = [System.IO.Compression.ZipFile]::OpenRead($roundTripPptx)
        $roundTripEntries = @($roundTripZip.Entries | ForEach-Object { $_.FullName })
        foreach ($entry in $requiredEntries) {
            if ($entry -notin $roundTripEntries) { throw "Round-trip PPTX missing required entry: $entry" }
        }
    } finally {
        if ($null -ne $roundTripZip) { $roundTripZip.Dispose() }
    }
} finally {
    $resolvedSelfCheckRoot = [System.IO.Path]::GetFullPath($selfCheckRoot)
    if ((Test-Path -LiteralPath $resolvedSelfCheckRoot) -and
        (Test-PathInsideDirectory -ChildPath $resolvedSelfCheckRoot -ParentPath $tempBase) -and
        ([System.IO.Path]::GetFileName($resolvedSelfCheckRoot) -like 'physics-ppt-toolkit-selfcheck-*')) {
        Remove-Item -LiteralPath $resolvedSelfCheckRoot -Recurse -Force
    }
}

$normalizeContent = Get-Content -LiteralPath (Join-Path $root 'tools\Normalize-PhysicsPpt.ps1') -Raw -Encoding UTF8
if ($normalizeContent -match '&\s+powershell\.exe') { throw 'Parallel PowerShell workers must resolve the PS7-first host instead of hard-coding powershell.exe.' }
if ($normalizeContent -notmatch 'Resolve-PowerShellHost') { throw 'Normalize script must use Resolve-PowerShellHost for child workers.' }
if ($normalizeContent -notmatch 'Test-PptxPackageIntegrity') { throw 'Normalize cache must validate the complete PPTX package before reuse.' }

foreach ($launcher in @('一键规范化并导出PDF.cmd', '一键全链规范化并导出PDF.cmd', '一键检查PPT.cmd', '一键规范化导出并转换可编辑公式.cmd')) {
    $launcherPath = Join-Path $root $launcher
    # cmd.exe does not strip a UTF-8 BOM: the first line turns into garbage
    # before @echo off and the launcher prints an error on every run.
    $launcherBytes = [System.IO.File]::ReadAllBytes($launcherPath)
    if ($launcherBytes.Length -ge 3 -and $launcherBytes[0] -eq 0xEF -and $launcherBytes[1] -eq 0xBB -and $launcherBytes[2] -eq 0xBF) { throw "Launcher must not carry a UTF-8 BOM: $launcher" }
    $launcherContent = Get-Content -LiteralPath $launcherPath -Raw -Encoding UTF8
    # The Chinese echo lines are UTF-8 bytes; without the code-page switch
    # they render as mojibake on the default GBK console. New launchers are
    # added to the required list over time, so this must be asserted, not
    # assumed.
    if ($launcherContent -notmatch '(?m)^chcp 65001') { throw "Launcher must switch the console to UTF-8 (chcp 65001) before printing Chinese text: $launcher" }
    if ($launcherContent -notmatch '(?im)where\s+pwsh\.exe') { throw "Launcher must probe pwsh first: $launcher" }
    if ($launcherContent -notmatch '(?im)set\s+"PS_HOST=pwsh\.exe"') { throw "Launcher must default to pwsh.exe: $launcher" }
    if ($launcherContent -notmatch '(?im)powershell\.exe') { throw "Launcher must retain the explicit Windows PowerShell fallback: $launcher" }
    if ($launcher -in @('一键全链规范化并导出PDF.cmd', '一键规范化导出并转换可编辑公式.cmd') -and $launcherContent -notmatch '(?i)-FullChain') {
        throw "Full-chain launcher must explicitly use -FullChain: $launcher"
    }
}
foreach ($automationScript in @(Get-ChildItem -LiteralPath (Join-Path $root 'tools') -Filter '*.ps1' -Recurse -File | Where-Object { $_.FullName -notmatch '\\vendor\\' } | ForEach-Object FullName)) {
    $automationContent = Get-Content -LiteralPath $automationScript -Raw -Encoding UTF8
    if ($automationScript -notlike '*\PhysicsPpt.Common.ps1' -and $automationContent -match 'New-Object\s+-ComObject\s+PowerPoint\.Application') {
        throw "PowerPoint automation script must use New-PowerPointApplication: $automationScript"
    }
}
# Explicit output paths are supported by the standalone visual stages. They
# must retain the same backup and failure-receipt guarantees as auto-versioned
# delivery runs, otherwise a failed COM save can leave an untracked artifact.
foreach ($stageScript in @('tools\Apply-PptxBrandVisualRefresh.ps1', 'tools\Apply-PptxHighlightBoxStyle.ps1')) {
    $stageContent = Get-Content -LiteralPath (Join-Path $root $stageScript) -Raw -Encoding UTF8
    # Standalone visual stages must receive an explicit input. A stale
    # repository sample used to be injected when -PptxPath was omitted, so a
    # removed sample silently turned every no-argument invocation into a
    # confusing file-not-found error. The workflow caller already passes the
    # path explicitly; keep the standalone contract equally explicit.
    if ($stageContent -notmatch '(?s)\[Parameter\(Mandatory\s*=\s*\$true\)\].*?\[string\]\$PptxPath') {
        throw "Standalone visual stage must make -PptxPath mandatory: $stageScript"
    }
    if ($stageContent -match '\$PptxPath\s*=\s*Join-Path\s+\$root') {
        throw "Standalone visual stage must not inject a repository sample as -PptxPath: $stageScript"
    }
    if ($stageContent -notmatch '(?s)if \(-not \[string\]::IsNullOrWhiteSpace\(\$OutputPath\)\).*?foreach \(\$dir in @\([^\)]*\$backupDir') {
        throw "Explicit output path must create the original backup directory: $stageScript"
    }
    if ($stageContent -notmatch '(?s)\$backupDir.*?Copy-Item -LiteralPath \$PptxPath -Destination \(Join-Path \$backupDir') {
        throw "Explicit output path must copy the source into the original backup directory: $stageScript"
    }
}

# Retry-wrapper liveness probe: Get-HighlightBoxClass catch clauses must
# rethrow or consult the retryability filter. A blanket catch returning
# ClassifyFailed directly never lets the exception reach the call site's
# Invoke-WithComRetry wrapper, so transient COM rejections fail the whole
# stage with zero retries attempted (9b78dce intent defeated by the very
# catch added alongside it).
$highlightBoxAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Apply-PptxHighlightBoxStyle.ps1'), [ref]$null, [ref]$null)
$classifyFunctionAst = $highlightBoxAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-HighlightBoxClass' }, $true) | Select-Object -First 1
if ($null -eq $classifyFunctionAst) { throw 'Get-HighlightBoxClass function definition not found for the retry-liveness probe.' }
foreach ($classifyCatch in @($classifyFunctionAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.CatchClauseAst] }, $true))) {
    $catchRethrows = $classifyCatch.Body.FindAll({ param($node) $node -is [System.Management.Automation.Language.ThrowStatementAst] }, $true).Count -gt 0
    $catchFiltersRetryable = @($classifyCatch.Body.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Test-IsRetryablePresentationFailure' }, $true)).Count -gt 0
    # AND, not OR: a catch that consults the filter but then swallows the
    # exception anyway ("consult without rethrow") defeats the retry wrapper
    # exactly like the original blanket swallow this probe exists to lock.
    if (-not ($catchRethrows -and $catchFiltersRetryable)) { throw 'Get-HighlightBoxClass catch must consult Test-IsRetryablePresentationFailure AND rethrow retryable failures; a consult-without-rethrow or blanket ClassifyFailed swallow defeats the call-site COM retry wrapper.' }

# Lying-scalar guard wiring probe (17.1 slide13 flattening class): every
# whole-range font-size write path must consult
# Test-TextRangeFontSizeEffectivelyMixed, and the probe itself must treat an
# unresolvable per-run snapshot as mixed. Parsing and BOM checks cannot see
# these wirings, and removing any of them re-allows the scalar
# write/rollback pair that flattens mixed 36/32 ranges while the gate stays
# green — the incident class that motivated the per-run snapshot.
$normalizeFontSizeAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Normalize-PhysicsPpt.ps1'), [ref]$null, [ref]$null)
foreach ($fontSizeFnName in @('Set-TextRangeStyle', 'Set-FormulaTextStyle', 'Set-AutoSizeFontSizeCapSafely', 'Set-AutoSizeTextFontSafely')) {
    $fontSizeFnAst = $normalizeFontSizeAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $fontSizeFnName }, $true) | Select-Object -First 1
    if ($null -eq $fontSizeFnAst) { throw "$fontSizeFnName function definition not found for the lying-scalar wiring probe." }
    $consultsMixedProbe = @($fontSizeFnAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Test-TextRangeFontSizeEffectivelyMixed' }, $true)).Count -gt 0
    if (-not $consultsMixedProbe) { throw "$fontSizeFnName must consult Test-TextRangeFontSizeEffectivelyMixed before whole-range font-size writes; removing the wiring re-allows the lying-scalar flattening (17.1 slide13 class)." }
}
$mixedProbeFnAst = $normalizeFontSizeAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Test-TextRangeFontSizeEffectivelyMixed' }, $true) | Select-Object -First 1
if ($null -eq $mixedProbeFnAst) { throw 'Test-TextRangeFontSizeEffectivelyMixed function definition not found for the snapshot-failure probe.' }
if ($mixedProbeFnAst.Extent.Text -notmatch [regex]::Escape('if ($null -eq $entries) { return $true }')) {
    throw 'Test-TextRangeFontSizeEffectivelyMixed must treat an unresolvable per-run snapshot as mixed (return $true); returning $false lets a transient COM failure in the busy window open the lying-scalar flattening window again.'
}

# Mixed-family name write wiring probe (18.2 slide23 font-mosaic class): the
# whole-range Font.Name + NameFarEast write pair on a mixed-family range
# leaves the East-Asian family in the LATIN slot of letter/digit runs and is
# nondeterministic per shape (COM probe evidence), while the layout guard and
# the Applied report row cannot detect either. Both whole-range family write
# paths must therefore route mixed ranges through the per-run
# Get-TextRangeFontNameRunSnapshot snapshot, and the snapshot itself must
# treat an unresolvable run as unresolved. Removing either wiring re-allows
# the mosaic while the gate stays green.
foreach ($fontFamilyFnName in @('Set-TextRangeStyle', 'Set-FormulaTextStyle', 'Set-AutoSizeTextFontSafely')) {
    $fontFamilyFnAst = $normalizeFontSizeAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $fontFamilyFnName }, $true) | Select-Object -First 1
    if ($null -eq $fontFamilyFnAst) { throw "$fontFamilyFnName function definition not found for the mixed-family wiring probe." }
    $consultsFamilyHelper = @($fontFamilyFnAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Set-TextRangeFontFamilyCom' }, $true)).Count -gt 0
    if (-not $consultsFamilyHelper) { throw "$fontFamilyFnName must write families through Set-TextRangeFontFamilyCom; removing the wiring re-allows the 18.2 slide23 font-mosaic (East-Asian family landing in the latin slot of letter/digit runs)." }
}
$familyHelperFnAst = $normalizeFontSizeAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Set-TextRangeFontFamilyCom' }, $true) | Select-Object -First 1
if ($null -eq $familyHelperFnAst) { throw 'Set-TextRangeFontFamilyCom function definition not found for the write-order probe.' }
$farEastWriteIndex = $familyHelperFnAst.Extent.Text.IndexOf('$Range.Font.NameFarEast')
$nameWriteIndex = $familyHelperFnAst.Extent.Text.IndexOf('$Range.Font.Name =')
if ($farEastWriteIndex -lt 0 -or $nameWriteIndex -lt 0 -or $farEastWriteIndex -gt $nameWriteIndex) {
    throw 'Set-TextRangeFontFamilyCom must write Font.NameFarEast BEFORE Font.Name; the reverse order lands the East-Asian family in the latin slot of letter/digit runs (18.2 slide23 probe class).'
}
$nameSnapshotFnAst = $normalizeFontSizeAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-TextRangeFontNameRunSnapshot' }, $true) | Select-Object -First 1
if ($null -eq $nameSnapshotFnAst) { throw 'Get-TextRangeFontNameRunSnapshot function definition not found for the unresolved-run probe.' }
if ($nameSnapshotFnAst.Extent.Text -notmatch [regex]::Escape('if ([string]::IsNullOrWhiteSpace($runName) -or [string]::IsNullOrWhiteSpace($runFarEast)) { return $null }')) {
    throw 'Get-TextRangeFontNameRunSnapshot must treat an unresolvable per-run name pair as unresolved (return $null); returning partial entries opens a partial family write with no lossless rollback.'
}

# Brand slide-level retry liveness: the divider/special-page write functions
# run inside the slide-level Invoke-WithComRetry wrapper, so their per-shape
# catch clauses must consult the retryability filter and rethrow retryable
# failures (5a547ad family). A wiring-removal regression here silently
# strands half-styled dividers below the retry boundary again.
$brandRefreshAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Apply-PptxBrandVisualRefresh.ps1'), [ref]$null, [ref]$null)
foreach ($brandFnName in @('Get-SlidePlainText', 'Test-DividerSlide', 'Update-DividerSlide', 'Update-SpecialSlideText')) {
    $brandFnAst = $brandRefreshAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $brandFnName }, $true) | Select-Object -First 1
    if ($null -eq $brandFnAst) { throw "$brandFnName function definition not found for the brand retry-liveness probe." }
    $consultsRetryFilter = @($brandFnAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Test-IsRetryablePresentationFailure' }, $true)).Count -gt 0
    if (-not $consultsRetryFilter) { throw "$brandFnName must consult Test-IsRetryablePresentationFailure so transient COM rejections reach the slide-level retry wrapper; a blanket per-shape swallow strands half-styled slides." }
}

# Mechanism probe for the Write-ZipEntryText Update-mode fix: reverting to
# Delete+Create produces byte-identical happy-path output, so the behavioral
# zip probe cannot see it — forbid the Delete call inside the function body.
$commonZipAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\PhysicsPpt.Common.ps1'), [ref]$null, [ref]$null)
$zipTextFnAst = $commonZipAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Write-ZipEntryText' }, $true) | Select-Object -First 1
if ($null -eq $zipTextFnAst) { throw 'Write-ZipEntryText function definition not found for the Update-mode mechanism probe.' }
if ($zipTextFnAst.Extent.Text -match '\.Delete\(') {
    throw 'Write-ZipEntryText must keep Update-mode in-place overwrite (entry.Open + write + SetLength); an entry.Delete() reintroduces the mid-failure corrupt-package window that the behavioral probe cannot detect.'
}
}

# COM-collection-through-retry-wrapper probe (2026-11-05 17.1 v4 / 18.1 v1
# incident class): `return & $Action` inside Invoke-WithComRetry unrolls an
# enumerable COM collection into a 0-based object[], so a bare .Slides /
# .Shapes / .Presentations / .GroupItems / .Runs() as the action's output
# silently shifts every 1-based .Item(i) read off-by-one and dies with
# "Index was outside the bounds of the array" on the last iteration. The
# output must be wrapped: @(...) for intended array semantics, ,(...) to keep
# the COM collection identity. Byte-identical happy paths hide this from
# behavioral probes, so it is locked at the AST level. Validated against the
# pre-fix highlight-box snapshot (flags exactly the bare $slide.Shapes site).
$comCollectionMembers = 'Shapes|Slides|Presentations|GroupItems|Runs|ListParagraphs|Items'
foreach ($probedTool in @(Get-ChildItem (Join-Path $root 'tools') -Filter '*.ps1')) {
    $toolAst = [System.Management.Automation.Language.Parser]::ParseFile($probedTool.FullName, [ref]$null, [ref]$null)
    $retryCalls = $toolAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.CommandElements.Count -ge 1 -and $node.CommandElements[0].Extent.Text -eq 'Invoke-WithComRetry' }, $true)
    foreach ($retryCall in $retryCalls) {
        for ($elemIndex = 1; $elemIndex -lt $retryCall.CommandElements.Count - 1; $elemIndex++) {
            if ($retryCall.CommandElements[$elemIndex].Extent.Text -ne '-Action') { continue }
            $actionArg = $retryCall.CommandElements[$elemIndex + 1]
            $actionBlock = $null
            if ($actionArg -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) {
                $actionBlock = $actionArg.ScriptBlock
            } elseif ($actionArg -is [System.Management.Automation.Language.MemberExpressionAst]) {
                $innerExpr = $actionArg.Expression
                if ($innerExpr -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $actionBlock = $innerExpr.ScriptBlock }
            }
            if ($null -eq $actionBlock) { break }
            $blockText = $actionBlock.Extent.Text.Trim()
            if ($blockText.EndsWith('.GetNewClosure()')) {
                $blockText = $blockText.Substring(0, $blockText.Length - '.GetNewClosure()'.Length).Trim()
            }
            if (-not ($blockText.StartsWith('{') -and $blockText.EndsWith('}'))) { break }
            $bodyText = $blockText.Substring(1, $blockText.Length - 2).Trim()
            # Explicit arrays: a single-element pipeline result collapses to a
            # scalar string and [-1] indexing would yield its last CHARACTER.
            $allSegments = @($bodyText -split "(\r?\n|;)")
            $segments = @($allSegments | Where-Object { $_ -notmatch '^(\r?\n|;)$' -and $_.Trim() -ne '' })
            if ($segments.Count -eq 0) { break }
            $tailSegment = ([string]$segments[$segments.Count - 1]).Trim()
            $isBareCollectionOutput = $tailSegment -match ('\.\s*(' + $comCollectionMembers + ')\s*(\(\s*\))?\s*$') -and
                $tailSegment -notmatch '^\s*@' -and
                $tailSegment -notmatch '^\s*,' -and
                $tailSegment -notmatch '\.\s*(Count|Item|GetEnumerator)\s*\(' -and
                $tailSegment -notmatch '\|\s*(Where-Object|ForEach-Object|Select-Object|Out-Null)'
            if ($isBareCollectionOutput) {
                throw ("{0}:{1}: Invoke-WithComRetry -Action outputs a bare COM collection ('{2}'); the retry wrapper unrolls it into a 0-based object[]. Wrap in @(...) (intended array) or ,(...) (preserve collection) — see the 2026-11-05 highlight-box Shapes fix." -f $probedTool.Name, $actionBlock.Extent.StartLineNumber, $tailSegment)
            }
            break
        }
    }
}

# Intentional-geometry bucketing probe: the per-file table starts empty, so
# the recorder must create its scope bucket lazily. A missing-bucket index
# throw would fail every candidate once width-expansion/move features are
# enabled (latent only because those config switches default off), and the
# per-scope buckets are what keep deck A's keys from leaking into deck B's
# deferred restore.
$intentionalGeometryAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\PhysicsPpt.Geometry.ps1'), [ref]$null, [ref]$null)
$intentionalFunctionAst = $intentionalGeometryAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Add-IntentionalGeometryChange' }, $true) | Select-Object -First 1
if ($null -eq $intentionalFunctionAst) { throw 'Add-IntentionalGeometryChange function definition not found for the bucketing probe.' }
Invoke-Expression $intentionalFunctionAst.Extent.Text
$script:IntentionalGeometryShapesByFile = @{}
$script:CurrentIntentionalGeometryScope = ''
$script:PresentationSlidePartMap = @{ 1 = 'ppt/slides/slide1.xml' }
Add-IntentionalGeometryChange -SlideNumber 1 -ShapeId 42 -Reason 'probe-a' -ScopeKey 'deck-a'
Add-IntentionalGeometryChange -SlideNumber 1 -ShapeId 7 -Reason 'probe-b' -ScopeKey 'deck-b'
if ($script:IntentionalGeometryShapesByFile['deck-a']['ppt/slides/slide1.xml|42'] -ne 'probe-a') { throw 'Add-IntentionalGeometryChange did not record into the lazily created deck-a bucket.' }
if ($script:IntentionalGeometryShapesByFile['deck-b']['ppt/slides/slide1.xml|7'] -ne 'probe-b') { throw 'Add-IntentionalGeometryChange did not create the second scope bucket.' }

# Failure-shape predicate probe: the informational retry marker must not be
# failure-shaped. The parallel parent scans the whole child CSV while the
# sequential per-attempt slice starts after the marker — without the
# exemption the same recovered run means success in one mode and failure in
# the other.
$normalizeAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Normalize-PhysicsPpt.ps1'), [ref]$null, [ref]$null)
$failureIssuesAssignment = $normalizeAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$script:FileFailureShapedIssues' }, $true) | Select-Object -First 1
if ($null -eq $failureIssuesAssignment) { throw 'FileFailureShapedIssues assignment not found for the failure-shape predicate probe.' }
Invoke-Expression $failureIssuesAssignment.Extent.Text
$failureShapedFunction = $normalizeAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Test-FileFailureShapedRow' }, $true) | Select-Object -First 1
if ($null -eq $failureShapedFunction) { throw 'Test-FileFailureShapedRow function definition not found for the predicate probe.' }
Invoke-Expression $failureShapedFunction.Extent.Text
$failureShapeCases = @(
    @('explicit failed result', [pscustomobject]@{ Result = 'Failed'; Issue = 'TextStyleApplied' }, $true),
    @('informational retry marker', [pscustomobject]@{ Result = ''; Issue = 'RetryAfterFailure' }, $false),
    @('explicit issue list hit', [pscustomobject]@{ Result = ''; Issue = [string]$script:FileFailureShapedIssues[0] }, $true),
    @('catch-all failure suffix', [pscustomobject]@{ Result = ''; Issue = 'GeometryRestoreFailed' }, $true),
    @('benign informational row', [pscustomobject]@{ Result = ''; Issue = 'RetrySucceeded' }, $false)
)
foreach ($failureShapeCase in $failureShapeCases) {
    $failureShapeActual = Test-FileFailureShapedRow -Row $failureShapeCase[1]
    if ($failureShapeActual -ne [bool]$failureShapeCase[2]) { throw ("Failure-shape predicate probe failed for {0}: expected {1}, got {2}." -f $failureShapeCase[0], $failureShapeCase[2], $failureShapeActual) }
}

# Zip in-place overwrite probe: Write-ZipEntryText must replace an existing
# entry via Update-mode stream overwrite (write + SetLength), not the
# Delete->Create dance that stranded part-less packages on mid-write
# failures. Overwriting with shorter text must not leave a stale tail, a
# missing entry must fail loud without -CreateIfMissing, and the switch must
# still create.
Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
$zipCommonAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\PhysicsPpt.Common.ps1'), [ref]$null, [ref]$null)
$zipEntryTextFunction = $zipCommonAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Write-ZipEntryText' }, $true) | Select-Object -First 1
if ($null -eq $zipEntryTextFunction) { throw 'Write-ZipEntryText function definition not found for the in-place overwrite probe.' }
Invoke-Expression $zipEntryTextFunction.Extent.Text
$zipProbePath = Join-Path $env:TEMP ("zip-entry-probe-" + [guid]::NewGuid().ToString('N') + '.zip')
try {
    $zipCreateStream = [System.IO.File]::Create($zipProbePath)
    $zipCreate = New-Object System.IO.Compression.ZipArchive($zipCreateStream, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $seedStream = $zipCreate.CreateEntry('ppt/slides/slide1.xml').Open()
        try { $seedBytes = [System.Text.Encoding]::UTF8.GetBytes(('x' * 500)); $seedStream.Write($seedBytes, 0, $seedBytes.Length) } finally { $seedStream.Dispose() }
    } finally { $zipCreate.Dispose(); $zipCreateStream.Dispose() }
    $zipUpdateStream = [System.IO.File]::Open($zipProbePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
    $zipUpdate = New-Object System.IO.Compression.ZipArchive($zipUpdateStream, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        Write-ZipEntryText -Zip $zipUpdate -EntryName 'ppt/slides/slide1.xml' -Text '<short/>'
        $replaceThrew = $false
        try { Write-ZipEntryText -Zip $zipUpdate -EntryName 'ppt/slides/absent.xml' -Text '<x/>' } catch { $replaceThrew = $true }
        if (-not $replaceThrew) { throw 'Write-ZipEntryText must fail loud for a missing entry without -CreateIfMissing.' }
        Write-ZipEntryText -Zip $zipUpdate -EntryName 'ppt/slides/created.xml' -Text '<created/>' -CreateIfMissing
    } finally { $zipUpdate.Dispose(); $zipUpdateStream.Dispose() }
    $zipReadStream = [System.IO.File]::OpenRead($zipProbePath)
    $zipRead = New-Object System.IO.Compression.ZipArchive($zipReadStream, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        $expectedBytes = [System.Text.Encoding]::UTF8.GetBytes('<short/>')
        $probeEntry = $zipRead.GetEntry('ppt/slides/slide1.xml')
        if ($null -eq $probeEntry) { throw 'In-place zip overwrite lost the entry.' }
        $probeStream = $probeEntry.Open()
        try {
            $probeBytes = New-Object byte[] $probeEntry.Length
            $readTotal = 0
            while ($readTotal -lt $probeBytes.Length) { $readTotal += $probeStream.Read($probeBytes, $readTotal, $probeBytes.Length - $readTotal) }
        } finally { $probeStream.Dispose() }
        if ($readTotal -ne $expectedBytes.Length -or [System.Text.Encoding]::UTF8.GetString($probeBytes) -ne '<short/>') { throw 'In-place zip overwrite left stale tail bytes or wrong content.' }
        if ($null -eq $zipRead.GetEntry('ppt/slides/created.xml')) { throw 'Write-ZipEntryText -CreateIfMissing did not create the entry.' }
    } finally { $zipRead.Dispose(); $zipReadStream.Dispose() }
} finally {
    Remove-Item -LiteralPath $zipProbePath -Force -ErrorAction SilentlyContinue
}

# Formula carrier audit probe: the inventory is the delivery-facing counter
# for silent OLE coverage gaps (2026-11-26 18.2 retro). A minimal in-memory
# pptx fixture proves the counter says "no" before it is trusted to say how
# many: 0/2/1 across three slides must be counted exactly (2 = the
# AlternateContent Choice/Fallback twin case, deduplicated by r:id; the
# non-Equation progId OLE rel must be excluded), and the workflow wiring
# must surface the summary line the retro required.
$carrierCommonAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\PhysicsPpt.Common.ps1'), [ref]$null, [ref]$null)
foreach ($carrierFnName in @('Get-PptxFormulaCarrierInventory', 'Get-PresentationOrderSlidePartMap', 'Resolve-PackageTarget')) {
    $carrierFn = $carrierCommonAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $carrierFnName }, $true) | Select-Object -First 1
    if ($null -eq $carrierFn) { throw "Carrier audit function definition not found: $carrierFnName" }
    Invoke-Expression $carrierFn.Extent.Text
}
$carrierFixturePath = Join-Path $env:TEMP ("carrier-audit-probe-" + [guid]::NewGuid().ToString('N') + '.pptx')
try {
    $fixtureStream = [System.IO.File]::Create($carrierFixturePath)
    $fixtureZip = New-Object System.IO.Compression.ZipArchive($fixtureStream, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $slideXmls = [ordered]@{
            'ppt/slides/slide1.xml' = '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>text only</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
            'ppt/slides/slide2.xml' = '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><p:cSld><p:spTree><p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><mc:AlternateContent><mc:Choice Requires="v"><p:oleObj name="E1" r:id="rId1" progId="Equation.DSMT4"><p:embed/></p:oleObj></mc:Choice><mc:Fallback><p:oleObj name="E1" r:id="rId1" progId="Equation.DSMT4"><p:embed/><p:pic><a:blip r:embed="rId2"/></p:pic></p:oleObj></mc:Fallback></mc:AlternateContent></a:graphicData></a:graphic></p:graphicFrame><p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="E2" r:id="rId3" progId="Equation.DSMT4"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame><p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="N" r:id="rId4" progId="Excel.Sheet.12"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>'
            'ppt/slides/slide3.xml' = '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><p:cSld><p:spTree><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></p:spTree></p:cSld></p:sld>'
        }
        foreach ($slideEntryName in @($slideXmls.Keys)) {
            $slideStream = $fixtureZip.CreateEntry($slideEntryName).Open()
            try { $slideBytes = [System.Text.Encoding]::UTF8.GetBytes([string]$slideXmls[$slideEntryName]); $slideStream.Write($slideBytes, 0, $slideBytes.Length) } finally { $slideStream.Dispose() }
        }
        $presStream = $fixtureZip.CreateEntry('ppt/presentation.xml').Open()
        try { $presBytes = [System.Text.Encoding]::UTF8.GetBytes('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdS1"/><p:sldId id="257" r:id="rIdS2"/><p:sldId id="258" r:id="rIdS3"/></p:sldIdLst></p:presentation>'); $presStream.Write($presBytes, 0, $presBytes.Length) } finally { $presStream.Dispose() }
        $presRelsStream = $fixtureZip.CreateEntry('ppt/_rels/presentation.xml.rels').Open()
        try { $presRelsBytes = [System.Text.Encoding]::UTF8.GetBytes('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rIdS2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/><Relationship Id="rIdS3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/></Relationships>'); $presRelsStream.Write($presRelsBytes, 0, $presRelsBytes.Length) } finally { $presRelsStream.Dispose() }
        $s2RelsStream = $fixtureZip.CreateEntry('ppt/slides/_rels/slide2.xml.rels').Open()
        try { $s2RelsBytes = [System.Text.Encoding]::UTF8.GetBytes('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/e1.bin"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img1.png"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/e2.bin"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/n.bin"/></Relationships>'); $s2RelsStream.Write($s2RelsBytes, 0, $s2RelsBytes.Length) } finally { $s2RelsStream.Dispose() }
    } finally { $fixtureZip.Dispose(); $fixtureStream.Dispose() }
    $carrierInventory = Get-PptxFormulaCarrierInventory -PptxPath $carrierFixturePath
    if ([string]$carrierInventory.status -ne 'Completed') { throw ("Carrier audit fixture probe failed: status=$($carrierInventory.status) error=$($carrierInventory.error)") }
    if ([int]$carrierInventory.slideCount -ne 3) { throw ("Carrier audit fixture slide count: expected 3, got $($carrierInventory.slideCount)") }
    if ([int]$carrierInventory.nativeOfficeMath -ne 2) { throw ("Carrier audit fixture native oMath: expected 2, got $($carrierInventory.nativeOfficeMath)") }
    if ([int]$carrierInventory.oleEquation -ne 2) { throw ("Carrier audit fixture OLE equations: expected 2 (twin deduplicated, non-Equation progId excluded), got $($carrierInventory.oleEquation)") }
    if ((@($carrierInventory.slidesWithOle) -join ',') -ne '2') { throw ("Carrier audit fixture OLE pages: expected '2', got '$(@($carrierInventory.slidesWithOle) -join ',')'") }
    if ([string]$carrierInventory.oleBySlide['2'] -ne '2') { throw ("Carrier audit fixture per-slide OLE map: expected slide 2 -> 2, got $($carrierInventory.oleBySlide['2'])") }

    # Fallback retention positive control: a converted FormulaOmml ships its
    # original OLE inside mc:Fallback (the OLE batch's retention contract).
    # Those retained twins must NOT count as unconverted carriers, or every
    # post-batch delivery would permanently report an OLE gap (v8 probe:
    # s37 showed 12 oleObj, all inside Fallback, 0 in Choice).
    $fixtureStream2 = [System.IO.File]::Create($carrierFixturePath)
    $fixtureZip2 = New-Object System.IO.Compression.ZipArchive($fixtureStream2, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $convSlide = '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><p:cSld><p:spTree><mc:AlternateContent><mc:Choice Requires="a14"><p:sp><p:txBody><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:txBody><a:p><a:r><a:t>fallback</a:t></a:r></a:p></p:txBody></p:sp><p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="E" r:id="rId1" progId="Equation.DSMT4"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>'
        $slideStream2 = $fixtureZip2.CreateEntry('ppt/slides/slide1.xml').Open()
        try { $sb2 = [System.Text.Encoding]::UTF8.GetBytes($convSlide); $slideStream2.Write($sb2, 0, $sb2.Length) } finally { $slideStream2.Dispose() }
        $presStream2 = $fixtureZip2.CreateEntry('ppt/presentation.xml').Open()
        try { $pb2 = [System.Text.Encoding]::UTF8.GetBytes('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdS1"/></p:sldIdLst></p:presentation>'); $presStream2.Write($pb2, 0, $pb2.Length) } finally { $presStream2.Dispose() }
        $presRelsStream2 = $fixtureZip2.CreateEntry('ppt/_rels/presentation.xml.rels').Open()
        try { $prb2 = [System.Text.Encoding]::UTF8.GetBytes('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>'); $presRelsStream2.Write($prb2, 0, $prb2.Length) } finally { $presRelsStream2.Dispose() }
        $s1RelsStream2 = $fixtureZip2.CreateEntry('ppt/slides/_rels/slide1.xml.rels').Open()
        try { $srb2 = [System.Text.Encoding]::UTF8.GetBytes('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/e.bin"/></Relationships>'); $s1RelsStream2.Write($srb2, 0, $srb2.Length) } finally { $s1RelsStream2.Dispose() }
    } finally { $fixtureZip2.Dispose(); $fixtureStream2.Dispose() }
    $carrierInventory2 = Get-PptxFormulaCarrierInventory -PptxPath $carrierFixturePath
    if ([int]$carrierInventory2.oleEquation -ne 0) { throw ("Carrier audit Fallback retention control: expected oleEquation=0 (retained Fallback OLE is not an unconverted carrier), got $($carrierInventory2.oleEquation)") }
    if ([int]$carrierInventory2.nativeOfficeMath -ne 1) { throw ("Carrier audit Fallback retention control: expected native oMath=1 (Choice-side a14:m counts), got $($carrierInventory2.nativeOfficeMath)") }
} finally {
    Remove-Item -LiteralPath $carrierFixturePath -Force -ErrorAction SilentlyContinue
}
$carrierWiringText = Get-Content -LiteralPath (Join-Path $root 'tools\Invoke-PhysicsPptWorkflow.ps1') -Raw -Encoding UTF8
if ($carrierWiringText -notmatch [regex]::Escape('公式载体审计（交付件）')) { throw 'Workflow summary must surface the carrier audit line (公式载体审计（交付件）).' }
if ($carrierWiringText -notmatch [regex]::Escape('$manifest | Add-Member -NotePropertyName formulaCarrierAudit')) { throw 'Workflow must record formulaCarrierAudit into the manifest.' }
if ($carrierWiringText -notmatch '\[switch\]\$AllowOleFormulaCarriers') { throw 'Workflow must expose the explicit -AllowOleFormulaCarriers acknowledgment switch.' }
if ($carrierWiringText -notmatch [regex]::Escape('Get-PptxFormulaCarrierInventory -PptxPath $auditFinalPptx')) { throw 'Workflow carrier audit must call the inventory helper.' }

# Size-fit terminal gate probe: the display-fit step must end with a
# PowerPoint re-measurement and a post-check throw naming the still-
# overflowing shapes. The 2026-11-06 rewrite (measure-unwrapped → relocate/
# grow the box → fit) replaced the old measurementsClean shrink loop, but the
# structural lock below keeps a regression from quietly shipping clipped
# formulas again: the step must still measure after fitting and must still
# carry a terminal throw.
$batchAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Invoke-FormulaOleBatch.ps1'), [ref]$null, [ref]$null)
$finalCheckCount = @($batchAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and ([string]$node.GetCommandName()) -eq 'Measure-FormulaOmmlRenderBounds' }, $true))
if ($finalCheckCount.Count -lt 2) { throw ("Size-fit step must measure before fit and re-measure as the final guard; found only {0} Measure-FormulaOmmlRenderBounds invocation(s)." -f $finalCheckCount.Count) }
function Get-EnclosingActionScriptBlock($Node) {
    $current = $Node.Parent
    while ($null -ne $current -and $current -isnot [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $current = $current.Parent }
    return $current
}
$sizeFitText = [string]$batchAst.Extent.Text
if ($sizeFitText -notmatch 'FormulaOmml shapes still overflow (their box )?after (size|display) fit') { throw 'Size-fit terminal throw (still-overflow batch failure) text is missing from the fit step.' }
if ($sizeFitText -notmatch 'FormulaOmml shapes could not be measured in PowerPoint') { throw 'Size-fit unmeasured-shape guard text is missing.' }
$brandContent = Get-Content -LiteralPath (Join-Path $root 'tools\Apply-PptxBrandVisualRefresh.ps1') -Raw -Encoding UTF8
if ($brandContent -notmatch '(?s)\$presentationToPublish\s*=.*?Copy-Item -LiteralPath \$PptxPath -Destination \$presentationToPublish.*?Presentations\.Open\(\$presentationToPublish.*?if \(-not \(Test-PptxPackageIntegrity -Path \$presentationToPublish\)\).*?Move-Item -LiteralPath \$presentationToPublish -Destination \$workingPptx') {
    throw 'Brand refresh must write a verified temporary copy and publish it only on success.'
}
if ($brandContent -match '\.brand\.pdf|SaveAs\(\$pdfPath') { throw 'Brand refresh must not create a stage PDF that could be mistaken for final delivery.' }
$workflowContent = Get-Content -LiteralPath (Join-Path $root 'tools\Invoke-PhysicsPptWorkflow.ps1') -Raw -Encoding UTF8
if ($workflowContent -notmatch '(?s)try\s*\{\s*\$root\s*=\s*Split-Path -Parent \$PSScriptRoot.*?\}\s*catch\s*\{\s*if \(-not \[string\]::IsNullOrWhiteSpace\(\$workflowFailurePath\)\).*?Write-WorkflowFailureReceipt.*?throw\s*\}') {
    throw 'Workflow must persist a failure receipt for failures after the report directory exists.'
}
$manualReviewContent = Get-Content -LiteralPath (Join-Path $root 'tools\Record-PhysicsPptManualReview.ps1') -Raw -Encoding UTF8
if ($manualReviewContent -notmatch 'Source = ''UserConfirmedBothFormats''') {
    throw 'Human final review must be recorded separately from automatic page-pair evidence.'
}
$visualFixContent = Get-Content -LiteralPath (Join-Path $root 'tools\Apply-PptxVisualAuditFixes.ps1') -Raw -Encoding UTF8
if ($visualFixContent -notmatch '(?s)Copy-Item -LiteralPath \$InputPath -Destination \$OutputPath.*?catch \{.*?Remove-Item -LiteralPath \$OutputPath') {
    throw 'Visual audit fixes must remove incomplete output after a presentation-level failure.'
}
if ($normalizeContent -match [regex]::Escape('$font.Fill.ForeColor.RGB = $Color')) { throw 'Normalize body path must never write author text colors.' }
if ($normalizeContent -match [regex]::Escape('$font.Bold = $(if ($Bold) { $script:MsoTrue } else { $script:MsoFalse })')) { throw 'Normalize body path must never write Bold=false over author bold runs.' }

# Geometry heal write-back re-serializes slide XML verbatim; a
# PreserveWhitespace=$false Load drops whitespace-only <a:t> runs and the
# normalized copy silently loses formula spacing (regression: 14.1 slide9
# 'Q放 = qm' arrived as 'Q放= qm' in the v39 invariant gate).
$geometryContent = Get-Content -LiteralPath (Join-Path $root 'tools\PhysicsPpt.Geometry.ps1') -Raw -Encoding UTF8
if ($geometryContent -notmatch '(?s)function Read-GeometrySlideXmlDocument \{.*?PreserveWhitespace\s*=\s*\$true') {
    throw 'Geometry slide XML loader must set PreserveWhitespace=$true before Load to keep whitespace-only a:t runs.'
}
$whitespaceRunDoc = New-Object System.Xml.XmlDocument
$whitespaceRunDoc.PreserveWhitespace = $true
$whitespaceRunDoc.LoadXml('<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:txBody><a:p><a:r><a:t> </a:t></a:r><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>')
$whitespaceRunSettings = New-Object System.Xml.XmlWriterSettings
$whitespaceRunSettings.Indent = $false
$whitespaceRunStream = New-Object System.IO.MemoryStream
try {
    $whitespaceRunWriter = [System.Xml.XmlWriter]::Create($whitespaceRunStream, $whitespaceRunSettings)
    try {
        $whitespaceRunDoc.Save($whitespaceRunWriter)
        $whitespaceRunWriter.Flush()
    } finally {
        $whitespaceRunWriter.Dispose()
    }
    $whitespaceRunXml = [System.Text.Encoding]::UTF8.GetString($whitespaceRunStream.ToArray())
} finally {
    $whitespaceRunStream.Dispose()
}
if ($whitespaceRunXml -notmatch '<a:t> </a:t>') { throw 'Whitespace-only a:t round trip failed; geometry heal write-back would erase formula spacing.' }

# OLE content-fingerprint guard: GoldSet SourceFormulaText must agree with
# the MathType embedding's actual CJK characters. The v37-era goldset
# attributed slide16 sh13/sh16 to each other's formulas (Q吸=cmΔt vs Q放=qm)
# and passed every schema check — only the embedding bytes know what the OLE
# really holds, so the mapping must verify the fingerprint.
$fingerprintCommonAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\PhysicsPpt.Common.ps1'), [ref]$null, [ref]$null)

# Deck-stem canonicalization probe: stage-suffix stripping must fully resolve
# compound lineage names (X.brand.callout) to the clean stem. A half-stripped
# stem (X.brand) yields reports/X.brand_v<N>, a layout-gate violation
# (a letter directly before _vN).
$stemFunctionAst = $fingerprintCommonAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-CanonicalDeckStem' }, $true) | Select-Object -First 1
if ($null -eq $stemFunctionAst) { throw 'Get-CanonicalDeckStem function definition not found for the behavioral probe.' }
Invoke-Expression $stemFunctionAst.Extent.Text
$stemProbeCases = @(
    @('plain deck stem', '13.3比热容（王耀强）.pptx', '13.3比热容（王耀强）'),
    @('normalized input', 'X.normalized.pptx', 'X'),
    @('brand input', 'X.brand.pptx', 'X'),
    @('callout input', 'X.callout.pptx', 'X'),
    @('compound lineage input', 'X.brand.callout.pptx', 'X'),
    @('full lineage input', 'X.normalized.brand.callout.pptx', 'X')
)
foreach ($stemCase in $stemProbeCases) {
    $stemActual = Get-CanonicalDeckStem -FileName ([string]$stemCase[1])
    if ([string]$stemActual -cne [string]$stemCase[2]) {
        throw ("Deck-stem probe failed for {0}: expected '{1}', got '{2}'." -f $stemCase[0], $stemCase[2], $stemActual)
    }
}

# Delivery-root naming guard probe: the version-root creator must refuse
# stems whose <stem>_v<N> name carries a stage word directly before the
# suffix (directory input "PPTX" used to silently yield PPTX_v1, a layout
# the gate below rejects), while legal deck stems keep claiming roots.
$stageWordFnAst = $fingerprintCommonAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Test-StageWordVersionSuffixName' }, $true) | Select-Object -First 1
if ($null -eq $stageWordFnAst) { throw 'Test-StageWordVersionSuffixName function definition not found for the behavioral probe.' }
Invoke-Expression $stageWordFnAst.Extent.Text
$stageWordProbeCases = @(
    @('directory stem PPTX', 'PPTX_v1', $true),
    @('legacy dotted name', 'X.normalized_v1', $true),
    @('underscore-prefixed stage word', '__pptx_v1', $true),
    @('legal ASCII deck stem', 'Review_v1', $false),
    @('repo-root stem', 'physics-ppt-toolkit_v1', $false),
    @('CJK deck stem', '17.1电流与电压、电阻的关系（王耀强）_v1', $false)
)
foreach ($stageWordCase in $stageWordProbeCases) {
    $stageWordActual = Test-StageWordVersionSuffixName -Name ([string]$stageWordCase[1])
    if ($stageWordActual -ne [bool]$stageWordCase[2]) {
        throw ("Stage-word suffix probe failed for {0}: expected {1}, got {2}." -f $stageWordCase[0], $stageWordCase[2], $stageWordActual)
    }
}
$versionRootFnAst = $fingerprintCommonAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'New-VersionedDeliveryRoot' }, $true) | Select-Object -First 1
if ($null -eq $versionRootFnAst) { throw 'New-VersionedDeliveryRoot function definition not found for the behavioral probe.' }
Invoke-Expression $versionRootFnAst.Extent.Text
$versionRootProbeRoot = Join-Path $env:TEMP ("version-root-probe-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $versionRootProbeRoot -Force | Out-Null
try {
    $guardThrew = $false
    try { New-VersionedDeliveryRoot -Stem 'PPTX' -ReportsRoot $versionRootProbeRoot | Out-Null } catch { $guardThrew = $true }
    if (-not $guardThrew) { throw 'Delivery-root guard probe failed: stem PPTX must be refused at creation time.' }
    if (Test-Path -LiteralPath (Join-Path $versionRootProbeRoot 'PPTX_v1')) { throw 'Delivery-root guard probe failed: violating directory was created anyway.' }
    $legalRoot = New-VersionedDeliveryRoot -Stem 'Review' -ReportsRoot $versionRootProbeRoot
    if (-not (Test-Path -LiteralPath (Join-Path $legalRoot -ChildPath '.'))) { throw 'Delivery-root guard probe failed: legal stem could not claim a root.' }
} finally {
    Remove-Item -LiteralPath $versionRootProbeRoot -Recurse -Force -ErrorAction SilentlyContinue
}

$fingerprintFunctionAst = $fingerprintCommonAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-OleEquationCjkFingerprint' }, $true) | Select-Object -First 1
if ($null -eq $fingerprintFunctionAst) { throw 'Get-OleEquationCjkFingerprint function definition not found for the behavioral probe.' }
Invoke-Expression $fingerprintFunctionAst.Extent.Text
$fingerprintProbeDir = Join-Path $env:TEMP ("fingerprint-probe-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $fingerprintProbeDir -Force | Out-Null
try {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $fingerprintProbeZip = Join-Path $fingerprintProbeDir 'probe.pptx'
    $probeArchive = [System.IO.Compression.ZipFile]::Open($fingerprintProbeZip, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $probeUtf8 = New-Object System.Text.UTF8Encoding($false)
        $probeSlideEntry = $probeArchive.CreateEntry('ppt/slides/slide1.xml')
        $probeSlideWriter = New-Object System.IO.StreamWriter($probeSlideEntry.Open(), $probeUtf8)
        try {
            $probeSlideWriter.Write('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="probe"/></p:nvGraphicFramePr><p:graphicData><oleObj r:id="rId5"/></p:graphicData></p:graphicFrame>')
        } finally { $probeSlideWriter.Dispose() }
        $probeRelsEntry = $probeArchive.CreateEntry('ppt/slides/_rels/slide1.xml.rels')
        $probeRelsWriter = New-Object System.IO.StreamWriter($probeRelsEntry.Open(), $probeUtf8)
        try {
            $probeRelsWriter.Write('<Relationships><Relationship Id="rId5" Type="http://p.invalid/ole" Target="../embeddings/ole1.bin"/></Relationships>')
        } finally { $probeRelsWriter.Dispose() }
        $probeBinEntry = $probeArchive.CreateEntry('ppt/embeddings/ole1.bin')
        $probeBinStream = $probeBinEntry.Open()
        try {
            $probePayload = [System.Text.Encoding]::Unicode.GetBytes('Q放=qm')
            $probeBinStream.Write($probePayload, 0, $probePayload.Length)
        } finally { $probeBinStream.Dispose() }
        $probePresEntry = $probeArchive.CreateEntry('ppt/presentation.xml')
        $probePresWriter = New-Object System.IO.StreamWriter($probePresEntry.Open(), $probeUtf8)
        try {
            $probePresWriter.Write('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>')
        } finally { $probePresWriter.Dispose() }
        $probePresRelsEntry = $probeArchive.CreateEntry('ppt/_rels/presentation.xml.rels')
        $probePresRelsWriter = New-Object System.IO.StreamWriter($probePresRelsEntry.Open(), $probeUtf8)
        try {
            $probePresRelsWriter.Write('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>')
        } finally { $probePresRelsWriter.Dispose() }
    } finally { $probeArchive.Dispose() }
    $probeFingerprint = Get-OleEquationCjkFingerprint -PptxPath $fingerprintProbeZip -SlideNumber 1 -ShapeId 7
    if ($probeFingerprint -cne '放') { throw "OLE fingerprint probe failed: expected 放, got '$probeFingerprint'." }
    $probeMissing = @(@('放', '吸') | Where-Object { -not $probeFingerprint.Contains($_) })
    if ($probeMissing.Count -ne 1 -or $probeMissing[0] -cne '吸') { throw 'OLE fingerprint subset probe failed: 吸 must be reported missing from a Q放=qm embedding.' }
} finally {
    if (Test-Path -LiteralPath $fingerprintProbeDir) { Remove-Item -LiteralPath $fingerprintProbeDir -Recurse -Force }
}

# Slide-order domain probe: slideN.xml names are creation order and drift
# from the presentation order once a deck is reordered in PowerPoint. Every
# slide-locating helper must resolve through the sldIdLst map, or guards
# silently miss on reordered decks (18.2 blipFill re-bake class).
$normalizeReorderAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Normalize-PhysicsPpt.ps1'), [ref]$null, [ref]$null)
$geometryReorderAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\PhysicsPpt.Geometry.ps1'), [ref]$null, [ref]$null)
$reorderNormalizeFunctions = @('Read-GeometrySlideXmlDocument', 'Get-PictureFillShapeIds')
$reorderFunctionText = ''
foreach ($fnName in $reorderNormalizeFunctions) {
    # Read-GeometrySlideXmlDocument lives in the geometry module; search both ASTs.
    $fnAst = @(
        $normalizeReorderAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $fnName }, $true)
        $geometryReorderAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $fnName }, $true)
    ) | Select-Object -First 1
    if ($null -eq $fnAst) { throw "Normalize slide-order function not found for the behavioral probe: $fnName" }
    $reorderFunctionText += "`n" + $fnAst.Extent.Text
}
Invoke-Expression $reorderFunctionText
$reorderProbeDir = Join-Path $env:TEMP ("reorder-probe-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $reorderProbeDir -Force | Out-Null
try {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $reorderProbeZip = Join-Path $reorderProbeDir 'reordered.pptx'
    $reorderArchive = [System.IO.Compression.ZipFile]::Open($reorderProbeZip, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $reorderUtf8 = New-Object System.Text.UTF8Encoding($false)
        # Physical slide1.xml holds the OLE (id=7); physical slide2.xml holds
        # the picture-filled text box (id=9). Presentation order swaps them:
        # presentation page 1 = slide2.xml, page 2 = slide1.xml.
        $r1Entry = $reorderArchive.CreateEntry('ppt/slides/slide1.xml')
        $r1Writer = New-Object System.IO.StreamWriter($r1Entry.Open(), $reorderUtf8)
        try {
            $r1Writer.Write('<p:spTree xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="probe"/></p:nvGraphicFramePr><p:graphicData><oleObj r:id="rId5"/></p:graphicData></p:graphicFrame></p:spTree>')
        } finally { $r1Writer.Dispose() }
        $r2Entry = $reorderArchive.CreateEntry('ppt/slides/slide2.xml')
        $r2Writer = New-Object System.IO.StreamWriter($r2Entry.Open(), $reorderUtf8)
        try {
            $r2Writer.Write('<p:spTree xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sp><p:nvSpPr><p:cNvPr id="9" name="probe-fill"/></p:nvSpPr><p:spPr><a:blipFill><a:blip r:embed="rId3"/></a:blipFill></p:spPr></p:sp></p:spTree>')
        } finally { $r2Writer.Dispose() }
        $rPresEntry = $reorderArchive.CreateEntry('ppt/presentation.xml')
        $rPresWriter = New-Object System.IO.StreamWriter($rPresEntry.Open(), $reorderUtf8)
        try {
            $rPresWriter.Write('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdB"/><p:sldId id="257" r:id="rIdA"/></p:sldIdLst></p:presentation>')
        } finally { $rPresWriter.Dispose() }
        $rPresRelsEntry = $reorderArchive.CreateEntry('ppt/_rels/presentation.xml.rels')
        $rPresRelsWriter = New-Object System.IO.StreamWriter($rPresRelsEntry.Open(), $reorderUtf8)
        try {
            $rPresRelsWriter.Write('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdA" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rIdB" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>')
        } finally { $rPresRelsWriter.Dispose() }
        $rS1RelsEntry = $reorderArchive.CreateEntry('ppt/slides/_rels/slide1.xml.rels')
        $rS1RelsWriter = New-Object System.IO.StreamWriter($rS1RelsEntry.Open(), $reorderUtf8)
        try {
            $rS1RelsWriter.Write('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://p.invalid/ole" Target="../embeddings/ole1.bin"/></Relationships>')
        } finally { $rS1RelsWriter.Dispose() }
        $rBinEntry = $reorderArchive.CreateEntry('ppt/embeddings/ole1.bin')
        $rBinStream = $rBinEntry.Open()
        try {
            $rBinPayload = [System.Text.Encoding]::Unicode.GetBytes('Q放=qm')
            $rBinStream.Write($rBinPayload, 0, $rBinPayload.Length)
        } finally { $rBinStream.Dispose() }
    } finally { $reorderArchive.Dispose() }
    # The OLE lives on presentation page 2 (physical slide1.xml). A physical-
    # name implementation would look inside slide2.xml and fail.
    $reorderFingerprint = Get-OleEquationCjkFingerprint -PptxPath $reorderProbeZip -SlideNumber 2 -ShapeId 7
    if ($reorderFingerprint -cne '放') { throw "Reordered-deck fingerprint probe failed: expected 放 via presentation order, got '$reorderFingerprint'." }
    # The picture-fill map must key by presentation order: the fill shape is
    # on presentation page 1 (physical slide2.xml), shape id 9.
    $reorderFillMap = Get-PictureFillShapeIds -SourcePath $reorderProbeZip
    if (-not $reorderFillMap.ContainsKey(1) -or @($reorderFillMap[1]) -notcontains 9) {
        throw "Reordered-deck picture-fill probe failed: expected shape 9 under presentation page 1, got keys [$(@($reorderFillMap.Keys) -join ',')]."
    }
    if ($reorderFillMap.ContainsKey(2)) { throw 'Reordered-deck picture-fill probe failed: presentation page 2 must not carry picture-fill ids.' }
} finally {
    if (Test-Path -LiteralPath $reorderProbeDir) { Remove-Item -LiteralPath $reorderProbeDir -Recurse -Force }
}

# OLE block id probe: the apply step resolves slide+shapeId as the primary
# mapping identity, and the reused cNvPr id keeps animation spids valid. The
# id extractor must cover every authoring layout — before the 15.4电流的测量
# fix, a bare p:graphicFrame with mc:AlternateContent inside a:graphicData
# (legacy authoring) returned 0 and failed mapping with OleIndexOutOfRange.
$oleApplyAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Apply-FormulaOmmlForOle.ps1'), [ref]$null, [ref]$null)
$oleBlockIdFn = $oleApplyAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-OleBlockShapeId' }, $true) | Select-Object -First 1
if ($null -eq $oleBlockIdFn) { throw 'OLE apply function Get-OleBlockShapeId not found for the behavioral probe.' }
Invoke-Expression $oleBlockIdFn.Extent.Text
$oleIdProbeNs = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
$oleIdXmlLegacy = '<p:graphicFrame ' + $oleIdProbeNs + '><p:nvGraphicFramePr><p:cNvPr id="8" name="legacy"/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="ole"><mc:AlternateContent><mc:Choice Requires="v"><p:oleObj progId="Equation.DSMT4"/></mc:Choice><mc:Fallback><p:oleObj progId="Equation.DSMT4"><p:pic><p:nvPicPr><p:cNvPr id="8" name="legacy"/></p:nvPicPr></p:pic></p:oleObj></mc:Fallback></mc:AlternateContent></a:graphicData></a:graphic></p:graphicFrame>'
$oleIdXmlAcFrameChild = '<mc:AlternateContent ' + $oleIdProbeNs + '><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="13" name="ac-frame"/></p:nvGraphicFramePr></p:graphicFrame><mc:Fallback/></mc:AlternateContent>'
$oleIdXmlAcChoice = '<mc:AlternateContent ' + $oleIdProbeNs + '><mc:Choice Requires="v"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="11" name="modern"/></p:nvGraphicFramePr></p:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent>'
$oleIdXmlFallbackOnly = '<mc:AlternateContent ' + $oleIdProbeNs + '><mc:Choice Requires="v"><p:oleObj progId="Equation.DSMT4"/></mc:Choice><mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="21" name="fallback-only"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent>'
$oleIdProbeCases = @(
    @('legacy bare graphicFrame (AC inside a:graphicData)', $oleIdXmlLegacy, 8),
    @('top-level AC with bare graphicFrame child', $oleIdXmlAcFrameChild, 13),
    @('top-level AC with graphicFrame inside Choice (PowerPoint 2016+)', $oleIdXmlAcChoice, 11),
    @('AC without a resolvable frame id must stay 0 (Fallback pic is never used)', $oleIdXmlFallbackOnly, 0)
)
foreach ($oleIdCase in $oleIdProbeCases) {
    $oleIdDoc = New-Object System.Xml.XmlDocument
    $oleIdDoc.LoadXml([string]$oleIdCase[1])
    $oleIdActual = Get-OleBlockShapeId -Block $oleIdDoc.DocumentElement -NsManager $null
    if ([int]$oleIdActual -ne [int]$oleIdCase[2]) {
        throw ("OLE block id probe failed for {0}: expected id {1}, got {2}." -f $oleIdCase[0], $oleIdCase[2], $oleIdActual)
    }
}

# Line-layout guard probe: text-only comparisons miss same-text glyph shifts
# that can overlap a sibling answer shape. Verify indexed line capture,
# geometry, text changes, and overlap-triggered rollback.
$layoutDecisionText = ''
foreach ($layoutFnName in @('Get-TextRangeLineLayout', 'Get-TextRangeLayoutLineText', 'Test-TextRangeHasOverlappingSiblingText', 'Get-TextRangeSiblingOverlapIds', 'Test-TextRangeIntroducesNewSiblingOverlap', 'Test-TextRangeLayoutUnchanged', 'Get-TextRangeLayoutChangeText', 'Get-AutoSizeGeometryDrift')) {
    # Get-AutoSizeGeometryDrift lives in the geometry module; search both ASTs.
    $layoutFnAst = @(
        $normalizeReorderAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $layoutFnName }, $true)
        $geometryReorderAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $layoutFnName }, $true)
    ) | Select-Object -First 1
    if ($null -eq $layoutFnAst) { throw "Normalize guard function not found for the behavioral probe: $layoutFnName" }
    $layoutDecisionText += "`n" + $layoutFnAst.Extent.Text
}
Invoke-Expression $layoutDecisionText
$layoutBefore = @('答：', 'A', 'B')
if (-not (Test-TextRangeLayoutUnchanged -Before $layoutBefore -After @('答：', 'A', 'B'))) { throw 'Line-layout probe: identical layouts must be unchanged.' }
if (-not (Test-TextRangeLayoutUnchanged -Before $null -After $null)) { throw 'Line-layout probe: an unavailable capture must stay inert (unchanged).' }
if (Test-TextRangeLayoutUnchanged -Before $layoutBefore -After @('答：', 'A')) { throw 'Line-layout probe: line-count change must be detected as a relayout.' }
if (Test-TextRangeLayoutUnchanged -Before $layoutBefore -After @('答：', 'A、', 'B')) { throw 'Line-layout probe: same-count per-line text change must be detected as a relayout.' }
$layoutCountChangeText = Get-TextRangeLayoutChangeText -Before $layoutBefore -After @('答：', 'A')
if ($layoutCountChangeText -notmatch 'rendered lines 3 -> 2; first changed line 3') { throw "Line-layout probe: unexpected count-change report: $layoutCountChangeText" }
$layoutTextChangeReport = Get-TextRangeLayoutChangeText -Before $layoutBefore -After @('答：', 'A、', 'B')
if ($layoutTextChangeReport -notmatch 'first changed line 2') { throw "Line-layout probe: unexpected same-count change report: $layoutTextChangeReport" }
# The mock only accepts Lines(start,length), matching PowerPoint's indexed
# API; it also exposes COM-style bound properties for overlap checks.
$mockLayoutLines = @(
    [pscustomobject]@{ Text = '答： '; BoundLeft = 10.0; BoundTop = 20.0; BoundWidth = 30.0; BoundHeight = 15.0 },
    [pscustomobject]@{ Text = 'B'; BoundLeft = 10.0; BoundTop = 35.0; BoundWidth = 12.0; BoundHeight = 15.0 }
)
$mockTextRange = New-Object PSObject
$mockTextRange | Add-Member -MemberType NoteProperty -Name MockLayoutLines -Value $mockLayoutLines
$mockTextRange | Add-Member -MemberType ScriptMethod -Name Lines -Value {
    param([int]$Start, [int]$Length)
    if ($Length -ne 1 -or $Start -lt 1 -or $Start -gt $this.MockLayoutLines.Count) { throw 'line index out of range' }
    return $this.MockLayoutLines[$Start - 1]
}
$mockCapturedLayout = Get-TextRangeLineLayout -TextRange $mockTextRange
if ($null -eq $mockCapturedLayout -or @($mockCapturedLayout).Count -ne 2 -or [string]$mockCapturedLayout[0].Text -cne '答：' -or [string]$mockCapturedLayout[1].Text -cne 'B' -or [double]$mockCapturedLayout[0].Width -ne 30.0) {
    throw ("Line-layout probe: capture must request indexed lines and retain their bounds (mock captured: '{0}')." -f (($mockCapturedLayout | ForEach-Object { [string]$_.Text }) -join '|'))
}

$overlapSlide = New-Object PSObject
$overlapShape = New-Object PSObject
$overlapShape | Add-Member -MemberType NoteProperty -Name Id -Value 1
$overlapShape | Add-Member -MemberType NoteProperty -Name Parent -Value $overlapSlide
$overlapTextShape = [pscustomobject]@{ Id = 2; Left = 25.0; Top = 22.0; Width = 12.0; Height = 12.0; TextFrame2 = [pscustomobject]@{ HasText = -1 } }
$overlapSlide | Add-Member -MemberType NoteProperty -Name Shapes -Value @($overlapShape, $overlapTextShape)
$metricBefore = @([pscustomobject]@{ Text = 'U = U1'; Left = 10.0; Top = 20.0; Width = 50.0; Height = 16.0 })
$metricAfter = @([pscustomobject]@{ Text = 'U = U1'; Left = 10.0; Top = 20.0; Width = 55.0; Height = 16.0 })
# A metric wiggle inside a statically overlapping layout (the line shared
# bounds with the sibling before and after the font write) must stay
# eligible — 16.4 slide36's 示数 answer box kept its original 宋体 because
# even a 37.5 pt shrink was rejected under the previous any-overlap rule.
$overlapSlide.Shapes = @($overlapShape, $overlapTextShape)
if (-not (Test-TextRangeLayoutUnchanged -Before $metricBefore -After $metricAfter -Shape $overlapShape)) {
    throw 'Line-layout probe: a metric change inside a statically overlapping layout must stay eligible for normalization.'
}
# Glyphs growing into a sibling text shape they did not share bounds with
# before must still be rejected — that is the relayout the guard exists for.
$overlapNewTextShape = [pscustomobject]@{ Id = 3; Left = 62.0; Top = 22.0; Width = 12.0; Height = 12.0; TextFrame2 = [pscustomobject]@{ HasText = -1 } }
$overlapSlide.Shapes = @($overlapShape, $overlapNewTextShape)
if (Test-TextRangeLayoutUnchanged -Before $metricBefore -After $metricAfter -Shape $overlapShape) {
    throw 'Line-layout probe: a glyph bound growing into a new sibling text shape must be rejected.'
}
# Unreadable line bounds must fall back to the conservative any-overlap rule.
if (-not (Test-TextRangeIntroducesNewSiblingOverlap -Shape $overlapShape -Before @([pscustomobject]@{ Text = 'U = U1' }) -After $metricAfter)) {
    throw 'Line-layout probe: unreadable before-bounds must fall back to the conservative overlap rule.'
}
$overlapSlide.Shapes = @($overlapShape)
if (-not (Test-TextRangeLayoutUnchanged -Before $metricBefore -After $metricAfter -Shape $overlapShape)) {
    throw 'Line-layout probe: a font metric change without a sibling overlap must remain eligible for normalization.'
}

# Slide-kind probe: an appendix text page is text-only. 16.4 slide27 (dense
# 楷体 usage list plus two small circuit pictures, both under the 120000 pt^2
# large-visual threshold) was styled as an appendix and kept its original
# fonts; any visible picture/media/group must classify the page as content.
$slideKindFnText = ''
foreach ($slideKindFnName in @('Get-SlideTextSummary', 'Test-FactsHaveLargeVisual', 'Test-FactsHaveAnyVisual', 'Test-IsSectionTitleSlide', 'Test-IsExtensionSectionText', 'Test-IsExerciseOrQuestionText', 'Get-SlideKind')) {
    $slideKindFnAst = $normalizeReorderAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $slideKindFnName }, $true) | Select-Object -First 1
    if ($null -eq $slideKindFnAst) { throw "Slide-kind guard function not found for the behavioral probe: $slideKindFnName" }
    $slideKindFnText += "`n" + $slideKindFnAst.Extent.Text
}
$script:MsoPicture = 13
$script:MsoMedia = 16
$script:MsoGroup = 6
$script:MsoTrue = -1
$script:MsoFalse = 0
Invoke-Expression $slideKindFnText
$s27UsageText = '滑动变阻器的使用：1、连接“一上一下”的接线柱；2、金属杆的两端是等效的。 关键是看接了电阻线圈的哪一端？ 有效电阻是哪一段？ 3、闭合开关前，阻值调至最大。滑片移到电阻线圈的另一端。'
$s27Facts = @(
    [pscustomobject]@{ Type = 13; Visible = -1; Width = 370.0; Height = 193.0; HasText = 0; Text = '' },
    [pscustomobject]@{ Type = 13; Visible = -1; Width = 301.0; Height = 166.0; HasText = 0; Text = '' },
    [pscustomobject]@{ Type = 17; Visible = -1; Width = 615.0; Height = 373.0; HasText = -1; Text = $s27UsageText }
)
$kindWithPictures = Get-SlideKind -Slide $null -SlideNumber 27 -Facts $s27Facts
if ($kindWithPictures -cne 'Normal') {
    throw "Slide-kind probe: a dense text page carrying small pictures must normalize as content, got '$kindWithPictures' (16.4 slide27 regression)."
}
$kindTextOnly = Get-SlideKind -Slide $null -SlideNumber 27 -Facts @($s27Facts[2])
if ($kindTextOnly -cne 'AppendixText') {
    throw "Slide-kind probe: a text-only dense page must stay a preserved appendix page, got '$kindTextOnly'."
}
$kindLargeVisual = Get-SlideKind -Slide $null -SlideNumber 5 -Facts @(
    [pscustomobject]@{ Type = 13; Visible = -1; Width = 400.0; Height = 400.0; HasText = 0; Text = '' },
    $s27Facts[2]
)
if ($kindLargeVisual -cne 'Normal') {
    throw "Slide-kind probe: a dense text page with a large visual must normalize as content, got '$kindLargeVisual'."
}

# AutoSize geometry drift probe: the rollback trigger measures the max
# per-axis delta across Left/Top/Width/Height. A partial-axis rewrite or an
# average would silently let an AutoSize reflow through (18.2 AutoSize class).
$driftShape = [pscustomobject]@{ Left = 100.0; Top = 50.0; Width = 300.0; Height = 80.0 }
$zeroDrift = Get-AutoSizeGeometryDrift -Shape $driftShape -Left 100.0 -Top 50.0 -Width 300.0 -Height 80.0
if ([Math]::Abs([double]$zeroDrift) -gt 0.0) { throw 'Geometry drift probe: identical geometry must yield zero drift.' }
$axisDrift = Get-AutoSizeGeometryDrift -Shape $driftShape -Left 100.06 -Top 50.0 -Width 300.0 -Height 80.0
if ([Math]::Abs([double]$axisDrift - 0.06) -gt 0.000001) { throw "Geometry drift probe: single-axis drift mismatch: $axisDrift" }
$maxAxisDrift = Get-AutoSizeGeometryDrift -Shape $driftShape -Left 99.0 -Top 50.0 -Width 300.5 -Height 80.0
if ([Math]::Abs([double]$maxAxisDrift - 1.0) -gt 0.000001) { throw "Geometry drift probe: max-across-axes semantics violated: $maxAxisDrift" }

# Formula latin-family decision probe: formula-like text must resolve to the
# math family so serif italic letterforms keep I distinct from lowercase l
# (15.5 slide18 shipped Arial and read as "l"); body text and URL-like text
# stay on the latin UI family. The decider is IEX'd into THIS scope, so the
# $script:Style swap below is its execution environment and is restored after.
foreach ($familyFnName in @('Test-IsFormulaCandidateText', 'Test-IsFormulaFragmentText', 'Get-NormalizeLatinFontFamily', 'Get-FittedOverflowFontSize')) {
    $familyFnAst = $normalizeReorderAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $familyFnName }, $true) | Select-Object -First 1
    if ($null -eq $familyFnAst) { throw "Normalize font-family function not found for the behavioral probe: $familyFnName" }
    Invoke-Expression $familyFnAst.Extent.Text
}
$probeStyleBackup = Get-Variable -Name Style -Scope Script -ValueOnly -ErrorAction SilentlyContinue
$script:Style = [pscustomobject]@{ FontMath = 'Cambria Math'; FontLatin = 'Arial' }
try {
    if ((Get-NormalizeLatinFontFamily -Text 'I = I1 = I2') -ne 'Cambria Math') { throw 'Formula family probe: I = I1 = I2 must resolve to the math font.' }
    if ((Get-NormalizeLatinFontFamily -Text 'IA =IB =IC？') -ne 'Cambria Math') { throw 'Formula family probe: subscripted quantity symbols must resolve to the math font.' }
    if ((Get-NormalizeLatinFontFamily -Text '电源电压 U ___ U灯') -ne 'Cambria Math') { throw 'Formula family probe: a fill-in-blank fragment with CJK subscripts must resolve to the math font.' }
    if ((Get-NormalizeLatinFontFamily -Text '∴  UCE ___UAD') -ne 'Cambria Math') { throw 'Formula family probe: a fill-in-blank fragment with uppercase subscripts must resolve to the math font.' }
    if ((Get-NormalizeLatinFontFamily -Text 'kV ___ mV') -ne 'Arial') { throw 'Formula family probe: unit conversion blanks must stay on the latin UI font.' }
    if ((Get-NormalizeLatinFontFamily -Text '答：______') -ne 'Arial') { throw 'Formula family probe: a CJK-only answer blank must stay on the latin UI font.' }
    if ((Get-NormalizeLatinFontFamily -Text '一、教学目标') -ne 'Arial') { throw 'Formula family probe: body text must stay on the latin UI font.' }
    if ((Get-NormalizeLatinFontFamily -Text 'https://example.com/I=1') -ne 'Arial') { throw 'Formula family probe: URL-like text must stay on the latin UI font.' }
    $fittedProbe = Get-FittedOverflowFontSize -CurrentSize 28 -TargetWidth 586 -TargetHeight 99.2 -ShapeWidth 570.2 -ShapeHeight 105 -MinimumSize 24
    if ([double]$fittedProbe -ne 26.5) { throw "Fit-size probe: expected the 16.1 slide12 class overflow to fit at 26.5 pt, got $fittedProbe." }
    if ($null -ne (Get-FittedOverflowFontSize -CurrentSize 20 -TargetWidth 586 -TargetHeight 99.2 -ShapeWidth 570.2 -ShapeHeight 105 -MinimumSize 24)) { throw 'Fit-size probe: a below-minimum fitted size must be rejected.' }
    if ($null -ne (Get-FittedOverflowFontSize -CurrentSize 28 -TargetWidth 100 -TargetHeight 99.2 -ShapeWidth 570.2 -ShapeHeight 105 -MinimumSize 24)) { throw 'Fit-size probe: a non-overflowing target must not be fitted.' }
    if ($null -ne (Get-FittedOverflowFontSize -CurrentSize 0 -TargetWidth 586 -TargetHeight 99.2 -ShapeWidth 570.2 -ShapeHeight 105 -MinimumSize 24)) { throw 'Fit-size probe: an unavailable author size must be rejected.' }
} finally {
    Set-Variable -Name Style -Scope Script -Value $probeStyleBackup -ErrorAction SilentlyContinue
}

# OMML size-fit decision probe: the OLE batch must shrink renderer-laid-out
# formula stacks back into the original OLE box (16.3 slide17 shipped with the
# fraction numerator clipped at the slide top because OMML display fractions
# render ~2.24x the base size while the MathType bitmap packed the same glyphs
# far tighter). The decider is IEX'd from the batch AST into THIS scope; it
# must stay a pure function for that to be safe.
$oleBatchAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\Invoke-FormulaOleBatch.ps1'), [ref]$null, [ref]$null)
$fitFnAst = $oleBatchAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-OmmlFormulaFitSizePt' }, $true) | Select-Object -First 1
if ($null -eq $fitFnAst) { throw 'OMML size-fit function not found in the batch script for the behavioral probe.' }
Invoke-Expression $fitFnAst.Extent.Text
$fitProbe = Get-OmmlFormulaFitSizePt -CurrentSizePt 68 -TextBoundHeightPt 152.2 -BoxHeightPt 124.0
if ([double]$fitProbe -ne 55.0) { throw "OMML size-fit probe: the 16.3 slide17 class overflow must fit at 55 pt, got $fitProbe." }
if ([double](Get-OmmlFormulaFitSizePt -CurrentSizePt 53 -TextBoundHeightPt 118.7 -BoxHeightPt 96.2) -ne 42.5) { throw 'OMML size-fit probe: expected the 53pt/118.7pt/96.2pt overflow to fit at 42.5 pt.' }
if ($null -ne (Get-OmmlFormulaFitSizePt -CurrentSizePt 68 -TextBoundHeightPt 152.2 -BoxHeightPt 200.0)) { throw 'OMML size-fit probe: a fitting stack must not be shrunk.' }
if ($null -ne (Get-OmmlFormulaFitSizePt -CurrentSizePt 9 -TextBoundHeightPt 100.0 -BoxHeightPt 20.0)) { throw 'OMML size-fit probe: a below-8pt fitted size must be rejected.' }
if ($null -ne (Get-OmmlFormulaFitSizePt -CurrentSizePt 0 -TextBoundHeightPt 100.0 -BoxHeightPt 96.0)) { throw 'OMML size-fit probe: an unknown current size must be rejected.' }

# Inline-vs-fraction size guards: the 18.2 v8 batch shipped six fraction-free
# formulas at ~0.47x the glyph-derived size (W=Pt/UI/P=UI at 18-19pt for ~36pt
# originals) because the draft applied the fraction stack ratio (2.24x) to
# inline runs, whose cap glyphs are only ~0.66x the base size. Both deciders
# and the collision planner are IEX'd from Common's AST into THIS scope; they
# must stay pure for that to be safe.
$commonAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'tools\PhysicsPpt.Common.ps1'), [ref]$null, [ref]$null)
foreach ($guardFnName in @('Test-FormulaOmmlFragmentHasFraction', 'Get-FormulaOmmlInlineCalibrationSizePt', 'Test-FormulaOleMappingSizePlausible', 'Get-FormulaOmmlInkRect', 'Get-FormulaOmmlCollisionPlan')) {
    $guardFnAst = $commonAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $guardFnName }, $true) | Select-Object -First 1
    if ($null -eq $guardFnAst) { throw "Formula guard function not found in Common for the behavioral probe: $guardFnName" }
    Invoke-Expression $guardFnAst.Extent.Text
}
$fractionProbeDir = Join-Path ([System.IO.Path]::GetTempPath()) ("gate-fragment-probe-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $fractionProbeDir | Out-Null
try {
    $fractionProbePath = Join-Path $fractionProbeDir 'fraction.omml.xml'
    [System.IO.File]::WriteAllText($fractionProbePath, '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:f><m:num><m:r><m:t>W</m:t></m:r></m:num><m:den><m:r><m:t>t</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>')
    if (-not (Test-FormulaOmmlFragmentHasFraction -FragmentPath $fractionProbePath)) { throw 'Fraction probe: an m:f fragment must be detected as a fraction.' }
    $inlineProbePath = Join-Path $fractionProbeDir 'inline.omml.xml'
    [System.IO.File]::WriteAllText($inlineProbePath, '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>W=Pt</m:t></m:r></m:oMath></m:oMathPara>')
    if (Test-FormulaOmmlFragmentHasFraction -FragmentPath $inlineProbePath) { throw 'Fraction probe: a plain-run fragment must not be detected as a fraction.' }
    $missingProbeThrow = $false
    try { Test-FormulaOmmlFragmentHasFraction -FragmentPath (Join-Path $fractionProbeDir 'missing.omml.xml') } catch { $missingProbeThrow = $true }
    if (-not $missingProbeThrow) { throw 'Fraction probe: a missing fragment file must fail loudly.' }
} finally {
    Remove-Item -LiteralPath $fractionProbeDir -Recurse -Force -ErrorAction SilentlyContinue
}
$inlineProbe = Get-FormulaOmmlInlineCalibrationSizePt -MappedSizePt 18 -SuggestedSizePt 25 -BoxHeightPt 41.88
if ([double]$inlineProbe -ne 34.5) { throw "Inline calibration probe: the 18.2 v8 'UI' case (mapped 18, glyphs 25, box 41.88) must calibrate to 34.5pt, got $inlineProbe." }
if ([double](Get-FormulaOmmlInlineCalibrationSizePt -MappedSizePt 19 -SuggestedSizePt 26 -BoxHeightPt 43.43) -ne 36.0) { throw 'Inline calibration probe: the W=Pt case must calibrate to 36pt.' }
if ($null -ne (Get-FormulaOmmlInlineCalibrationSizePt -MappedSizePt 42 -SuggestedSizePt 27.7 -BoxHeightPt 96.0)) { throw 'Inline calibration probe: a mapped size within 1pt of calibration must be kept.' }
if ($null -ne (Get-FormulaOmmlInlineCalibrationSizePt -MappedSizePt 18 -SuggestedSizePt 25 -BoxHeightPt 9.0)) { throw 'Inline calibration probe: a below-8pt box-bound calibration must be rejected.' }
if ($null -ne (Get-FormulaOmmlInlineCalibrationSizePt -MappedSizePt 0 -SuggestedSizePt 25 -BoxHeightPt 41.88)) { throw 'Inline calibration probe: an unknown mapped size must be rejected.' }
if (-not (Test-FormulaOleMappingSizePlausible -MappedSizePt 42 -SuggestedSizePt 94.36 -HasFraction $true).Plausible) { throw 'Mapping size gate probe: a fraction row at suggested/2.24 must pass.' }
if ((Test-FormulaOleMappingSizePlausible -MappedSizePt 20 -SuggestedSizePt 94.36 -HasFraction $true).Plausible) { throw 'Mapping size gate probe: a fraction row at half the expected size must be rejected.' }
if ((Test-FormulaOleMappingSizePlausible -MappedSizePt 18 -SuggestedSizePt 25 -HasFraction $false).Plausible) { throw 'Mapping size gate probe: the 18.2 v8 halving class (inline 18pt vs glyph 25pt) must be rejected.' }
if (-not (Test-FormulaOleMappingSizePlausible -MappedSizePt 34.5 -SuggestedSizePt 25 -HasFraction $false).Plausible) { throw 'Mapping size gate probe: a glyph-anchored inline row must pass.' }
if ((Test-FormulaOleMappingSizePlausible -MappedSizePt 60 -SuggestedSizePt 25 -HasFraction $false).Plausible) { throw 'Mapping size gate probe: an oversized inline row must be rejected.' }
if ((Test-FormulaOleMappingSizePlausible -MappedSizePt 0 -SuggestedSizePt 25 -HasFraction $true).Plausible) { throw 'Mapping size gate probe: an unknown mapped size must be rejected.' }
$planM15A = [pscustomobject]@{ Slide = 15; Name = 'FormulaOmml 电功率定义代入段'; LeftPt = 342.0; TopPt = 70.0; BoxWidthPt = 144.0; BoxHeightPt = 96.0; TextBoundWidthPt = 141.0; TextBoundHeightPt = 94.36; MaxRunSizePt = 42.0; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planM15B = [pscustomobject]@{ Slide = 15; Name = 'FormulaOmml 电功率代换代入段'; LeftPt = 482.0; TopPt = 70.0; BoxWidthPt = 96.0; BoxHeightPt = 96.0; TextBoundWidthPt = 96.0; TextBoundHeightPt = 94.36; MaxRunSizePt = 42.0; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planSiblings15 = @(
    [pscustomobject]@{ Slide = 15; Name = 'FormulaOmml 电功率定义代入段'; Left = 342.0; Top = 70.0; Width = 144.0; Height = 96.0; IsFormulaShape = $true; HasText = $true },
    [pscustomobject]@{ Slide = 15; Name = 'FormulaOmml 电功率代换代入段'; Left = 482.0; Top = 70.0; Width = 96.0; Height = 96.0; IsFormulaShape = $true; HasText = $true }
)
$plan15 = Get-FormulaOmmlCollisionPlan -Measurements @($planM15A, $planM15B) -SiblingRects $planSiblings15 -SlideWidthPt 960.0 -SlideHeightPt 540.0
if (@($plan15).Count -ne 1) { throw "Collision plan probe: the 18.2 s15 frame overlap must yield exactly one yielding-side row, got $(@($plan15).Count)." }
if ([string]$plan15[0].Shape -ne 'FormulaOmml 电功率代换代入段' -or [string]$plan15[0].Action -ne 'ShiftX') { throw "Collision plan probe: the right-hand frame must be the one shifted, got $($plan15[0].Shape) / $($plan15[0].Action)." }
if ([double]$plan15[0].ShiftXPt -lt 4.0 -or [double]$plan15[0].ShiftXPt -gt 6.0) { throw "Collision plan probe: the s15 shift must clear the 4pt ink overlap, got $($plan15[0].ShiftXPt)pt." }
$planM37 = [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 额定电流代入链'; LeftPt = 177.0; TopPt = 143.0; BoxWidthPt = 307.0; BoxHeightPt = 95.0; TextBoundWidthPt = 307.0; TextBoundHeightPt = 95.0; MaxRunSizePt = 37.5; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planSiblings37 = @(
    [pscustomobject]@{ Slide = 37; Name = '解:'; Left = 128.0; Top = 166.0; Width = 63.0; Height = 40.0; IsFormulaShape = $false; HasText = $true },
    [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 额定电流代入链'; Left = 177.0; Top = 143.0; Width = 307.0; Height = 95.0; IsFormulaShape = $true; HasText = $true }
)
$plan37 = Get-FormulaOmmlCollisionPlan -Measurements @($planM37) -SiblingRects $planSiblings37 -SlideWidthPt 960.0 -SlideHeightPt 540.0
if (@($plan37).Count -ne 0) { throw 'Collision plan probe: OLE-batch mode blocks only formula-vs-formula pairs — the s37 解: author rect is judge information, never a blocker.' }
$planM24 = [pscustomobject]@{ Slide = 24; Name = 'R 行'; LeftPt = 516.0; TopPt = 124.5; BoxWidthPt = 173.0; BoxHeightPt = 41.0; TextBoundWidthPt = 160.0; TextBoundHeightPt = 36.0; MaxRunSizePt = 30.0; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planSiblings24 = @(
    [pscustomobject]@{ Slide = 24; Name = 'P 行'; Left = 516.0; Top = 159.4; Width = 167.0; Height = 41.0; IsFormulaShape = $false; HasText = $true },
    [pscustomobject]@{ Slide = 24; Name = '组合 33'; Left = 540.0; Top = 138.0; Width = 29.0; Height = 36.0; IsFormulaShape = $false; HasText = $false }
)
$plan24 = Get-FormulaOmmlCollisionPlan -Measurements @($planM24) -SiblingRects $planSiblings24 -SlideWidthPt 960.0 -SlideHeightPt 540.0 -ShrinkOnly -InkAnchoredLeft
if (@($plan24).Count -ne 0) { throw 'Collision plan probe: a Y-bound ink overhang must stay at the accepted v7 footprint (no shrink), got a shrink row.' }
# Chip class (18.2 s37): X-bound ink width growth into the author's 55Ω answer
# box is the real whitelist defect and must shrink.
$planMChip = [pscustomobject]@{ Slide = 37; Name = 'R= 芯片'; LeftPt = 531.0; TopPt = 203.0; BoxWidthPt = 81.0; BoxHeightPt = 40.0; TextBoundWidthPt = 70.0; TextBoundHeightPt = 36.0; MaxRunSizePt = 36.0; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planSiblingsChip = @(
    [pscustomobject]@{ Slide = 37; Name = '55Ω'; Left = 585.0; Top = 206.0; Width = 60.0; Height = 36.0; IsFormulaShape = $false; HasText = $true }
)
$planChip = Get-FormulaOmmlCollisionPlan -Measurements @($planMChip) -SiblingRects $planSiblingsChip -SlideWidthPt 960.0 -SlideHeightPt 540.0 -ShrinkOnly -InkAnchoredLeft
if (@($planChip).Count -ne 1 -or [string]$planChip[0].Action -ne 'Shrink' -or [string]$planChip[0].Neighbor -ne '55Ω') { throw 'Collision plan probe: the X-bound chip width growth must shrink.' }
if ([double]$planChip[0].NewSizePt -ne 26.0) { throw "Collision plan probe: the chip shrink must size 26pt (36pt scaled to clear the 16pt width overlap), got $($planChip[0].NewSizePt)." }
# Markup-overlay exemption: an author ✗/underline/picture with no text sits ON
# the formula by intent (18.2 s27 marks R=R1+R2 wrong for parallel); shrink
# mode must never treat it as a blocker.
$planM27 = [pscustomobject]@{ Slide = 27; Name = 'R 行'; LeftPt = 516.0; TopPt = 134.0; BoxWidthPt = 173.0; BoxHeightPt = 41.0; TextBoundWidthPt = 170.0; TextBoundHeightPt = 36.0; MaxRunSizePt = 30.0; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planSiblings27 = @(
    [pscustomobject]@{ Slide = 27; Name = '组合 33'; Left = 540.0; Top = 138.0; Width = 29.0; Height = 36.0; IsFormulaShape = $false; HasText = $false }
)
$plan27 = Get-FormulaOmmlCollisionPlan -Measurements @($planM27) -SiblingRects $planSiblings27 -SlideWidthPt 960.0 -SlideHeightPt 540.0 -ShrinkOnly -InkAnchoredLeft
if (@($plan27).Count -ne 0) { throw 'Collision plan probe: a text-free author markup overlay must never be a shrink blocker.' }
# Composed-column exemption: the s37 solution chains were stacked by the
# author with x-interleaved OLE inks; the native render's few pt of vertical
# bleed between rows is the accepted v8 footprint (judge-passed), never a
# blocker. Only an X-merge TRANSITION (OLE inks x-separated, native merged)
# blocks — the s15 probe above locks that side.
$planMChainA = [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 链A'; LeftPt = 177.3; TopPt = 143.3; BoxWidthPt = 306.9; BoxHeightPt = 95.2; TextBoundWidthPt = 443.7; TextBoundHeightPt = 95.0; MaxRunSizePt = 37.5; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planMChainB = [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 链B'; LeftPt = 192.5; TopPt = 233.5; BoxWidthPt = 301.8; BoxHeightPt = 94.6; TextBoundWidthPt = 435.7; TextBoundHeightPt = 94.6; MaxRunSizePt = 37.5; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planPriorChains = @(
    [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 链A'; Rect = [pscustomobject]@{ Left = 181.8; Top = 152.3; Width = 294.9; Height = 79.5 } },
    [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 链B'; Rect = [pscustomobject]@{ Left = 197.5; Top = 242.3; Width = 291.0; Height = 79.4 } }
)
$planChains = Get-FormulaOmmlCollisionPlan -Measurements @($planMChainA, $planMChainB) -SiblingRects @(
    [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 链A'; Left = 177.3; Top = 143.3; Width = 306.9; Height = 95.2; IsFormulaShape = $true; HasText = $true },
    [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 链B'; Left = 192.5; Top = 233.5; Width = 301.8; Height = 94.6; IsFormulaShape = $true; HasText = $true }
) -SlideWidthPt 960.0 -SlideHeightPt 540.0 -PriorInkRects $planPriorChains
if (@($planChains).Count -ne 0) { throw "Collision plan probe: the composed x-interleaved chain rows must stay at the accepted footprint, got $(@($planChains).Count) row(s)." }
# Prior-ink attribution probes: composed authors (the CJK label inside the
# 18.2 s4 definition-fraction footprint) are exempt when the conversion did
# not push ink deeper than the OLE already was; deeper intrusions (the s37
# 解: case, where the native fraction crept 4.8pt further into the label's
# rect) are flagged.
$planMLabel = [pscustomobject]@{ Slide = 4; Name = 'FormulaOmml 功率'; LeftPt = 298.0; TopPt = 68.0; BoxWidthPt = 127.0; BoxHeightPt = 104.0; TextBoundWidthPt = 90.0; TextBoundHeightPt = 103.0; MaxRunSizePt = 46.0; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planSiblingsLabel = @(
    [pscustomobject]@{ Slide = 4; Name = '电功'; Left = 418.0; Top = 71.0; Width = 85.0; Height = 46.0; IsFormulaShape = $false; HasText = $true }
)
$planPriorLabel = @(
    [pscustomobject]@{ Slide = 4; Name = 'FormulaOmml 功率'; Rect = [pscustomobject]@{ Left = 305.2; Top = 81.7; Width = 112.2; Height = 80.9 } }
)
$planLabel = Get-FormulaOmmlCollisionPlan -Measurements @($planMLabel) -SiblingRects $planSiblingsLabel -SlideWidthPt 960.0 -SlideHeightPt 540.0 -PriorInkRects $planPriorLabel
if (@($planLabel).Count -ne 0) { throw "Collision plan probe: a composed label (no deeper than the OLE ink) must be exempt, got $(@($planLabel).Count) row(s)." }
$planMDeep = [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 额定电流代入链'; LeftPt = 177.0; TopPt = 143.0; BoxWidthPt = 307.0; BoxHeightPt = 95.0; TextBoundWidthPt = 307.0; TextBoundHeightPt = 95.0; MaxRunSizePt = 37.5; SlideWidthPt = 960.0; SlideHeightPt = 540.0 }
$planSiblingsDeep = @(
    [pscustomobject]@{ Slide = 37; Name = '解:'; Left = 128.0; Top = 166.0; Width = 63.0; Height = 40.0; IsFormulaShape = $false; HasText = $true }
)
$planPriorDeep = @(
    [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 额定电流代入链'; Rect = [pscustomobject]@{ Left = 181.8; Top = 152.3; Width = 294.9; Height = 79.5 } }
)
$planDeep = Get-FormulaOmmlCollisionPlan -Measurements @($planMDeep) -SiblingRects $planSiblingsDeep -SlideWidthPt 960.0 -SlideHeightPt 540.0 -PriorInkRects $planPriorDeep
if (@($planDeep).Count -ne 0) { throw 'Collision plan probe: OLE-batch mode must not block on author rect overlaps — the 解: depth-delta case is judge information, never an automatic shrink.' }
$planPriorComposed = @(
    [pscustomobject]@{ Slide = 37; Name = 'FormulaOmml 额定电流代入链'; Rect = [pscustomobject]@{ Left = 160.0; Top = 160.0; Width = 310.0; Height = 75.0 } }
)
$planComposed = Get-FormulaOmmlCollisionPlan -Measurements @($planMDeep) -SiblingRects $planSiblingsDeep -SlideWidthPt 960.0 -SlideHeightPt 540.0 -PriorInkRects $planPriorComposed
if (@($planComposed).Count -ne 0) { throw 'Collision plan probe: ink already inside the sibling in the OLE state must stay exempt.' }
$planClean = Get-FormulaOmmlCollisionPlan -Measurements @($planM37) -SiblingRects @() -SlideWidthPt 960.0 -SlideHeightPt 540.0
if (@($planClean).Count -ne 0) { throw 'Collision plan probe: clean measurements must plan nothing.' }

# Wiring probes: the batch must run the size gate, the inline calibration and
# the collision guard; the workflow formula stage must run the shrink-only
# whitelist ink guard. Deleting any wiring must turn the gate red.
$batchWiringText = Get-Content (Join-Path $root 'tools\Invoke-FormulaOleBatch.ps1') -Raw
foreach ($needle in @("'mapping-size-gate'", "'collision-guard'", 'Get-FormulaOmmlInlineCalibrationSizePt', 'Test-FormulaOleMappingSizePlausible', 'Repair-FormulaOmmlShapeGeometry', 'Get-FormulaSlideSiblingRects', 'Get-OleFallbackInkRects')) {
    if ($batchWiringText -notlike "*$needle*") { throw "OLE batch wiring probe: '$needle' missing from Invoke-FormulaOleBatch.ps1." }
}
$workflowWiringText = Get-Content (Join-Path $root 'tools\Invoke-PhysicsPptWorkflow.ps1') -Raw
foreach ($needle in @('Measure-FormulaShapeRenderBoundsByName', '-ShrinkOnly', 'formula-omml-ink-guard.csv', 'inkGuardStatus', 'shapeId=', 'Invoke-PptKitFinalLint', 'blockingRuleIds', 'PptKit final lint blocked on error-level rules', 'Invoke-PptKitNormalizeStage', 'brand-refresh', 'BOX.HIGHLIGHT.UNIFIED')) {
    if ($workflowWiringText -notlike "*$needle*") { throw "Workflow wiring probe: '$needle' missing from Invoke-PhysicsPptWorkflow.ps1." }
}
$whitelistApplierText = Get-Content (Join-Path $root 'tools\Apply-FormulaOmmlWhitelist.ps1') -Raw
foreach ($needle in @('shapeId={0}', 'FormulaOmmlInserted')) {
    if ($whitelistApplierText -notlike "*$needle*") { throw "Whitelist applier wiring probe: '$needle' missing from Apply-FormulaOmmlWhitelist.ps1." }
}

# Geometry-restore lock probe: retry gating must classify lock conflicts by
# HRESULT (0x80070020/21) with the bilingual phrases as fallback — the 5.1
# fallback host throws localized IO messages (zh-CN: 正由另一进程使用), which
# the English-only match previously failed on the first attempt, leaving
# SaveAs-relaid geometry unrestored in the delivered copy.
$lockTestFnAst = $geometryReorderAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Test-GeometryRestoreLockConflict' }, $true) | Select-Object -First 1
if ($null -eq $lockTestFnAst) { throw 'Test-GeometryRestoreLockConflict function definition not found for the behavioral probe.' }
Invoke-Expression $lockTestFnAst.Extent.Text
$lockProbeCases = @(
    @('sharing violation HRESULT', (New-Object System.IO.IOException('x', -2147024864)), $true),
    @('lock violation HRESULT', (New-Object System.IO.IOException('x', -2147024863)), $true),
    @('english lock message', (New-Object Exception('The process cannot access the file because it is being used by another process.')), $true),
    @('chinese lock message', (New-Object Exception('文件“x.pptx”正由另一进程使用，因此该进程无法访问此文件。')), $true),
    @('wrapped inner conflict', (New-Object Exception('wrapper', (New-Object System.IO.IOException('inner', -2147024864)))), $true),
    @('unrelated io failure', (New-Object System.IO.FileNotFoundException('File not found: x.pptx')), $false)
)
foreach ($lockCase in $lockProbeCases) {
    $lockActual = Test-GeometryRestoreLockConflict -Exception $lockCase[1]
    if ([bool]$lockActual -ne [bool]$lockCase[2]) {
        throw ("Geometry lock probe failed for {0}: expected {1}, got {2}." -f $lockCase[0], $lockCase[2], $lockActual)
    }
}

$aiImportContent = Get-Content -LiteralPath (Join-Path $root 'tools\Import-PptxAiReviewResult.ps1') -Raw -Encoding UTF8
if ($aiImportContent -match 'PowerPoint\.Application|Presentations\.Open|SaveAs|Normalize-PhysicsPpt') { throw 'AI review import must remain read-only and must not access PPTX automation.' }

& (Join-Path $root 'tools\Test-PhysicsPptPolicy.ps1')

# --- PptKit (.NET 10 OpenXML core) CLI build & xUnit negative/slice regression gate ---
$pptKitCliProj = Join-Path $root 'src\PptKit.Cli\PptKit.Cli.csproj'
if (-not (Test-Path -LiteralPath $pptKitCliProj)) { throw "Missing PptKit CLI project: $pptKitCliProj" }
& dotnet build $pptKitCliProj -c Release --nologo --verbosity minimal
if ($LASTEXITCODE -ne 0) { throw "PptKit CLI Release build failed (exit $LASTEXITCODE)." }
$pptKitTestsProj = Join-Path $root 'src\PptKit.Tests\PptKit.Tests.csproj'
if (-not (Test-Path -LiteralPath $pptKitTestsProj)) { throw "Missing PptKit tests project: $pptKitTestsProj" }
& dotnet test $pptKitTestsProj -c Release --nologo --verbosity minimal
if ($LASTEXITCODE -ne 0) { throw "PptKit xUnit regression gate failed (exit $LASTEXITCODE)." }

Write-Host 'Toolkit self-check passed.'
