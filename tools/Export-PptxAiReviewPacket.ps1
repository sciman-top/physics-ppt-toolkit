<##
.SYNOPSIS
  Build a read-only page-pair packet for host-AI visual review.
##>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$ManifestPath,
    [Parameter(Mandatory = $true)][string]$OutputPath,
    [switch]$EnableOdiff,
    [ValidateRange(0.0, 1.0)][double]$OdiffThreshold = 0.1,
    [ValidateRange(0.0, 100.0)][double]$MinDiffPercentForAi = 0.01,
    [string]$HtmlReportPath = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'PhysicsPpt.Common.ps1')

function Get-PageNumber {
    param([System.IO.FileInfo]$File)
    if ($File.BaseName -match '^(?:page|slide)[-_]?(\d+)$') { return [int]$Matches[1] }
    return 0
}

# Test-UsablePageImage is shared and comes from PhysicsPpt.Common.ps1
# (dot-sourced above) — do not re-declare it here.

function Get-PageImageInventory {
    param([string]$Directory)
    $files = @(Get-ChildItem -LiteralPath $Directory -Filter '*.png' -File | Sort-Object Name)
    $byPage = @{}
    $invalid = New-Object System.Collections.Generic.List[string]
    $duplicates = New-Object System.Collections.Generic.List[int]
    foreach ($file in $files) {
        $page = Get-PageNumber $file
        if ($page -le 0) {
            $invalid.Add($file.Name) | Out-Null
            continue
        }
        if ($byPage.ContainsKey([string]$page)) {
            $duplicates.Add($page) | Out-Null
            continue
        }
        $byPage[[string]$page] = $file
    }
    [pscustomobject]@{
        Files = $files
        ByPage = $byPage
        Pages = @($byPage.Keys | ForEach-Object { [int]$_ } | Sort-Object)
        Invalid = @($invalid.ToArray())
        DuplicatePages = @($duplicates.ToArray() | Sort-Object -Unique)
    }
}

function Get-ManifestExpectedSlideCount {
    param($ManifestFile)
    $validationProperty = $ManifestFile.PSObject.Properties['validation']
    if ($null -eq $validationProperty) { return $null }
    $expectedProperty = $validationProperty.Value.PSObject.Properties['expectedSlides']
    if ($null -eq $expectedProperty) { return $null }
    $expected = 0
    if (-not [int]::TryParse([string]$expectedProperty.Value, [ref]$expected) -or $expected -le 0) { return -1 }
    return $expected
}

$manifestFullPath = [System.IO.Path]::GetFullPath($ManifestPath)
$outputFullPath = [System.IO.Path]::GetFullPath($OutputPath)
if ([string]::Equals($manifestFullPath, $outputFullPath, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'OutputPath must differ from ManifestPath; the prepared manifest must be preserved.'
}
$manifest = Get-Content -LiteralPath $manifestFullPath -Raw -Encoding UTF8 | ConvertFrom-Json
$manifestSha256 = Get-FileSha256Hex -Path $manifestFullPath
$filePackets = New-Object System.Collections.Generic.List[object]

$odiffExe = ''
if ($EnableOdiff) {
    $vendoredOdiff = Join-Path (Split-Path -Parent $PSScriptRoot) 'tools\vendor\odiff\odiff.exe'
    if (Test-Path -LiteralPath $vendoredOdiff) {
        $odiffExe = $vendoredOdiff
    } else {
        $cmdOdiff = Get-Command 'odiff' -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($null -ne $cmdOdiff -and -not [string]::IsNullOrWhiteSpace([string]$cmdOdiff.Source)) {
            $odiffExe = [string]$cmdOdiff.Source
        }
    }
}

function Invoke-OdiffPair {
    param(
        [string]$OdiffPath,
        [string]$BaseImage,
        [string]$CompImage,
        [string]$DiffImage,
        [double]$Threshold,
        [double]$MinDiffPct
    )
    if ([string]::IsNullOrWhiteSpace($OdiffPath)) {
        return [pscustomobject]@{
            status = 'OdiffUnavailable'
            diffPixels = $null
            diffPercent = $null
            diffImage = ''
            needsAiReview = $true
        }
    }
    $diffParent = Split-Path -Parent $DiffImage
    if (-not (Test-Path -LiteralPath $diffParent)) { New-Item -ItemType Directory -Path $diffParent -Force | Out-Null }
    $rawOut = @(& $OdiffPath $BaseImage $CompImage $DiffImage '--antialiasing' '--parsable-stdout' '-t' ([string]$Threshold) 2>&1)
    $code = $LASTEXITCODE
    $line = (($rawOut | ForEach-Object { [string]$_ }) -join ' ').Trim()
    if ($code -eq 0) {
        if (Test-Path -LiteralPath $DiffImage) { Remove-Item -LiteralPath $DiffImage -Force -ErrorAction SilentlyContinue }
        return [pscustomobject]@{
            status = 'Identical'
            diffPixels = 0
            diffPercent = 0.0
            diffImage = ''
            needsAiReview = $false
        }
    }
    if ($code -eq 21) {
        return [pscustomobject]@{
            status = 'LayoutDiff'
            diffPixels = -1
            diffPercent = 100.0
            diffImage = if (Test-Path -LiteralPath $DiffImage) { $DiffImage } else { '' }
            needsAiReview = $true
        }
    }
    $pixels = 0
    $pct = 100.0
    if ($line -match '(\d+)\s*;\s*([0-9]+(?:\.[0-9]+)?)') {
        $pixels = [int]$Matches[1]
        $pct = [math]::Round([double]$Matches[2], 4)
    }
    return [pscustomobject]@{
        status = 'PixelDiff'
        diffPixels = $pixels
        diffPercent = $pct
        diffImage = if (Test-Path -LiteralPath $DiffImage) { $DiffImage } else { '' }
        needsAiReview = ($pct -ge $MinDiffPct)
    }
}

function Write-VisualReviewHtmlReport {
    param(
        [string]$Path,
        $Packet
    )
    $cards = New-Object System.Text.StringBuilder
    foreach ($f in @($Packet.files)) {
        $fileLabel = [System.Net.WebUtility]::HtmlEncode([IO.Path]::GetFileName([string]$f.input))
        foreach ($p in @($f.pages)) {
            $srcUri = ([uri]$p.sourceImage).AbsoluteUri
            $normUri = ([uri]$p.normalizedImage).AbsoluteUri
            $diffUri = if ($p.PSObject.Properties['diffImage'] -and -not [string]::IsNullOrWhiteSpace([string]$p.diffImage) -and (Test-Path -LiteralPath $p.diffImage)) { ([uri]$p.diffImage).AbsoluteUri } else { '' }
            $diffPct = if ($p.PSObject.Properties['diffPercent'] -and $null -ne $p.diffPercent) { [double]$p.diffPercent } else { -1 }
            $diffStatus = if ($p.PSObject.Properties['diffStatus']) { [string]$p.diffStatus } else { 'Unchecked' }
            $needsAi = if ($p.PSObject.Properties['needsAiReview']) { [bool]$p.needsAiReview } else { $true }
            $changedAttr = if ($needsAi) { '1' } else { '0' }
            $badgeClass = if ($diffStatus -eq 'Identical') { 'ok' } elseif ($diffStatus -eq 'LayoutDiff') { 'err' } else { 'warn' }
            $pctText = if ($diffPct -ge 0) { ('{0:N3}%' -f $diffPct) } else { 'N/A' }
            $diffCol = if (-not [string]::IsNullOrWhiteSpace($diffUri)) { "<div class='col'><div class='lbl'>odiff 差异高亮</div><img src='$diffUri' loading='lazy'/></div>" } else { "<div class='col empty'><div class='lbl'>odiff 差异高亮</div><div class='none'>无像素差异</div></div>" }
            [void]$cards.AppendLine("<section class='card' data-changed='$changedAttr'><header><strong>$fileLabel · 第 $($p.slide) 页</strong><span class='badge $badgeClass'>$diffStatus ($pctText)</span></header><div class='grid'><div class='col'><div class='lbl'>原件</div><img src='$srcUri' loading='lazy'/></div><div class='col'><div class='lbl'>规范化副本</div><img src='$normUri' loading='lazy'/></div>$diffCol</div></section>")
        }
    }
    $html = @"
<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8"/>
<title>Physics PPT 视觉回归审查报告</title>
<style>
body{font-family:"Microsoft YaHei",Arial,sans-serif;background:#f5f7fa;color:#1f2937;margin:0;padding:16px}
.bar{position:sticky;top:0;background:#fff;padding:12px 16px;border-radius:8px;box-shadow:0 2px 8px rgba(0,0,0,.08);display:flex;gap:16px;align-items:center;z-index:10;margin-bottom:16px}
.card{background:#fff;border-radius:8px;padding:12px;margin-bottom:16px;box-shadow:0 1px 4px rgba(0,0,0,.06)}
.card header{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px}
.badge{padding:2px 10px;border-radius:12px;font-size:12px;font-weight:700}
.badge.ok{background:#dcfce7;color:#166534}.badge.warn{background:#fef3c7;color:#92400e}.badge.err{background:#fee2e2;color:#991b1b}
.grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
.col{border:1px solid #e5e7eb;border-radius:6px;overflow:hidden;background:#fafafa}
.col .lbl{font-size:12px;padding:4px 8px;background:#f3f4f6;border-bottom:1px solid #e5e7eb;font-weight:700}
.col img{width:100%;display:block;cursor:zoom-in}
.col.empty .none{padding:40px 8px;text-align:center;color:#6b7280;font-size:13px}
.hidden{display:none}
</style>
</head>
<body>
<div class="bar">
  <strong>Physics PPT 离线视觉回归审查</strong>
  <label><input type="checkbox" id="onlyChanged" checked/> 仅显示存在像素差异的页面</label>
  <span id="counter"></span>
</div>
$($cards.ToString())
<script>
const cb=document.getElementById('onlyChanged'),cards=[...document.querySelectorAll('.card')],counter=document.getElementById('counter');
function sync(){let shown=0;cards.forEach(c=>{const keep=!cb.checked||c.dataset.changed==='1';c.classList.toggle('hidden',!keep);if(keep)shown++;});counter.textContent='显示 '+shown+' / '+cards.length+' 页';}
cb.addEventListener('change',sync);sync();
</script>
</body>
</html>
"@
    $htmlParent = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $htmlParent)) { New-Item -ItemType Directory -Path $htmlParent -Force | Out-Null }
    [System.IO.File]::WriteAllText($Path, $html, (New-Object System.Text.UTF8Encoding -ArgumentList $false))
}

foreach ($file in @($manifest.files)) {
    $sourceDir = [string]$file.sourcePageImages
    $normalizedDir = [string]$file.pageImages
    $pages = New-Object System.Collections.Generic.List[object]
    $status = 'Ready'
    $reason = ''
    if ([string]::IsNullOrWhiteSpace($sourceDir) -or [string]::IsNullOrWhiteSpace($normalizedDir) -or -not (Test-Path -LiteralPath $sourceDir) -or -not (Test-Path -LiteralPath $normalizedDir)) {
        $status = 'ReviewUnavailable'
        $reason = 'Original or normalized page-image directory is missing. Re-run with -IncludeReviewArtifacts.'
    } else {
        $sourceInventory = Get-PageImageInventory -Directory $sourceDir
        $normalizedInventory = Get-PageImageInventory -Directory $normalizedDir
        $expectedSlides = Get-ManifestExpectedSlideCount -ManifestFile $file
        if ($null -eq $expectedSlides) { $expectedSlides = $sourceInventory.Pages.Count }
        $expectedKey = if ($expectedSlides -gt 0) { ((1..$expectedSlides) -join ',') } else { '' }
        $sourceKey = (($sourceInventory.Pages | ForEach-Object { [string]$_ }) -join ',')
        $normalizedKey = (($normalizedInventory.Pages | ForEach-Object { [string]$_ }) -join ',')
        if ($expectedSlides -le 0 -or $sourceInventory.Invalid.Count -gt 0 -or $normalizedInventory.Invalid.Count -gt 0 -or
            $sourceInventory.DuplicatePages.Count -gt 0 -or $normalizedInventory.DuplicatePages.Count -gt 0 -or
            $sourceKey -ne $expectedKey -or $normalizedKey -ne $expectedKey) {
            $status = 'ReviewUnavailable'
            $reason = "Page-image set is incomplete or ambiguous: expected=$expectedKey; source=$sourceKey; normalized=$normalizedKey."
        } elseif (@($sourceInventory.Pages | Where-Object { -not (Test-UsablePageImage -Path $sourceInventory.ByPage[[string]$_].FullName) }).Count -gt 0 -or
            @($normalizedInventory.Pages | Where-Object { -not (Test-UsablePageImage -Path $normalizedInventory.ByPage[[string]$_].FullName) }).Count -gt 0) {
            $status = 'ReviewUnavailable'
            $reason = 'One or more page images are empty or cannot be decoded.'
        } else {
            $odiffDir = Join-Path (Split-Path -Parent $outputFullPath) ('odiff\' + [IO.Path]::GetFileNameWithoutExtension([string]$file.input))
            foreach ($slide in $sourceInventory.Pages) {
                $source = $sourceInventory.ByPage[[string]$slide]
                $normalized = $normalizedInventory.ByPage[[string]$slide]
                $pageEntry = [ordered]@{
                    slide = $slide
                    sourceImage = $source.FullName
                    normalizedImage = $normalized.FullName
                    sourceSha256 = Get-FileSha256Hex -Path $source.FullName
                    normalizedSha256 = Get-FileSha256Hex -Path $normalized.FullName
                }
                if ($EnableOdiff) {
                    $diffImgPath = Join-Path $odiffDir ('slide-{0:D3}.diff.png' -f $slide)
                    $odiffRes = Invoke-OdiffPair -OdiffPath $odiffExe -BaseImage $source.FullName -CompImage $normalized.FullName -DiffImage $diffImgPath -Threshold $OdiffThreshold -MinDiffPct $MinDiffPercentForAi
                    $pageEntry['diffStatus'] = $odiffRes.status
                    $pageEntry['diffPixels'] = $odiffRes.diffPixels
                    $pageEntry['diffPercent'] = $odiffRes.diffPercent
                    $pageEntry['diffImage'] = $odiffRes.diffImage
                    $pageEntry['needsAiReview'] = $odiffRes.needsAiReview
                }
                $pages.Add([pscustomobject]$pageEntry) | Out-Null
            }
        }
    }
    $filePackets.Add([pscustomobject]@{
        input = [string]$file.input
        status = $status
        reason = $reason
        expectedSlideCount = if ($pages.Count -gt 0) { $pages.Count } else { 0 }
        pages = @($pages.ToArray())
    }) | Out-Null
}

$packetArray = @($filePackets.ToArray())
$packet = [pscustomobject]@{
    protocolVersion = 1
    generatedAt = (Get-Date).ToUniversalTime().ToString('o')
    sourceManifest = $manifestFullPath
    skill = '.agents/skills/physics-ppt-visual-review/SKILL.md'
    resultSchema = 'manual/physics-ppt-visual-review/references/review-result.schema.json'
    manifestSha256 = $manifestSha256
    status = if ($packetArray.Count -gt 0 -and @($packetArray | Where-Object { $_.status -ne 'Ready' }).Count -eq 0) { 'Ready' } else { 'ReviewUnavailable' }
    files = $packetArray
}
$parent = Split-Path -Parent $outputFullPath
if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
$json = $packet | ConvertTo-Json -Depth 12
[System.IO.File]::WriteAllText($outputFullPath, $json, (New-Object System.Text.UTF8Encoding -ArgumentList $false))
if ($EnableOdiff -or -not [string]::IsNullOrWhiteSpace($HtmlReportPath)) {
    $resolvedHtml = if ([string]::IsNullOrWhiteSpace($HtmlReportPath)) { Join-Path $parent 'visual-review.html' } else { [System.IO.Path]::GetFullPath($HtmlReportPath) }
    Write-VisualReviewHtmlReport -Path $resolvedHtml -Packet $packet
}
Write-Output $outputFullPath
