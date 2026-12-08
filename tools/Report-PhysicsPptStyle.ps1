#Requires -Version 5.1
<#
.SYNOPSIS
  Report style and compliance issues in PowerPoint files without modifying them (zero-COM via PptKit).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputDir,

    [switch]$Recurse
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$cliProj = Join-Path $repoRoot 'src\PptKit.Cli\PptKit.Cli.csproj'
$cliDll = Join-Path $repoRoot 'src\PptKit.Cli\bin\Release\net10.0\pptkit.dll'
if (-not (Test-Path -LiteralPath $cliDll)) {
    & dotnet build $cliProj -c Release --nologo | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Failed to build PptKit.Cli (exit $LASTEXITCODE)." }
}

if (-not (Test-Path -LiteralPath $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

$item = Get-Item -LiteralPath $InputPath
$files = if ($item.PSIsContainer) {
    @(Get-ChildItem -LiteralPath $item.FullName -Filter '*.ppt*' -File -Recurse:$Recurse | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -in @('.pptx', '.pptm') } | Sort-Object FullName)
} else {
    @($item)
}

$rows = New-Object System.Collections.Generic.List[object]
foreach ($file in $files) {
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
    $jsonPath = Join-Path $OutputDir ($stem + '.pptkit-lint.json')
    & dotnet $cliDll lint --input $file.FullName --repo $repoRoot --json $jsonPath | Out-Host
    if (-not (Test-Path -LiteralPath $jsonPath)) {
        throw "PptKit lint failed to produce report for $($file.Name)"
    }
    $data = Get-Content -LiteralPath $jsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($rule in @($data.Rules)) {
        foreach ($finding in @($rule.Findings)) {
            if ([string]$finding.Status -notin @('Violated', 'Indeterminate')) { continue }
            $rows.Add([pscustomobject]@{
                File = $file.Name
                FilePath = $file.FullName
                Slide = [int]$finding.SlideNumber
                Shape = [string]$finding.ShapeName
                Issue = "PptKit_$($finding.Status)"
                Details = ("[{0}] {1}" -f $rule.RuleId, [string]$finding.Details)
            }) | Out-Null
        }
    }
}

$csvPath = Join-Path $OutputDir 'physics-ppt-normalize-report.csv'
$csvLines = New-Object System.Collections.Generic.List[string]
$csvLines.Add('"File","FilePath","Slide","Shape","Issue","Details"') | Out-Null
foreach ($r in $rows) {
    $csvLines.Add(($r | ConvertTo-Csv -NoTypeInformation | Select-Object -Skip 1)) | Out-Null
}
[System.IO.File]::WriteAllText($csvPath, ($csvLines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
Write-Host "Report-only lint complete: $csvPath ($($files.Count) file(s))"
