<#
.SYNOPSIS
  Apply the sciman brand visual refresh to a physics PPTX lesson.

.DESCRIPTION
  Only the cover, end, resource and link-hub pages carry the brand
  background image (top-right icon baked in).  Content pages keep their
  original white background and carry no brand icon at all, by design:
  brand coverage lives on the special and divider pages only (dividers
  may downgrade to the 45%-opacity watermark variant when their own
  text occupies the icon corner).

  Restyles the special pages with a gold/white/light-blue palette, unifies
  divider titles (same font, same size, semantic red/blue colour, centred
  in the text box and centred on the slide) and removes the legacy
  top-right channel icon.  All output goes to a fresh versioned delivery
  folder; the input PPTX is never modified.

  Page roles are detected from slide text, not hard-coded indexes:
    Cover     text contains 知乎主页
    End       text contains END
    Resource  text contains 课件下载地址
    LinkHub   text contains 网盘群
    Divider   one text shape with one paragraph matches the divider pattern
              and the slide has no pictures (第N课时 / 比热容（N）/ 比热容公式 / 拓展)
    Blank     no shapes at all (left untouched)

.EXAMPLE
  $inputPptx = 'D:\课件\待处理课件.pptx'
  .\Apply-PptxBrandVisualRefresh.ps1 -PptxPath $inputPptx
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$PptxPath,
    [string]$OutputRoot = '',
    [string]$AssetsDir = '',
    # Chain-in-place mode (workflow -BrandRefresh): write the branded copy to
    # this exact path inside the caller's delivery tree instead of claiming a
    # new reports/<stem>_v<N> generation; the caller owns backup and report dirs.
    [string]$OutputPath = '',
    [int]$IconDiameterPt = 48
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'tools\PhysicsPpt.Common.ps1')

if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $OutputRoot = Join-Path $root 'reports'
}
# PowerPoint COM resolves relative paths against its own process CWD, never
# the caller's — every path handed to Presentations.Open must be absolute.
$OutputRoot = [System.IO.Path]::GetFullPath($OutputRoot)
if ([string]::IsNullOrWhiteSpace($AssetsDir)) {
    $AssetsDir = Join-Path $root 'assets\brand'
}

$bgPath = Join-Path $AssetsDir 'bg-16x9.jpg'
$iconShadowPath = Join-Path $AssetsDir 'sciman-icon-shadow.png'
$iconWatermarkPath = Join-Path $AssetsDir 'sciman-icon-watermark.png'
foreach ($asset in @($bgPath, $iconShadowPath, $iconWatermarkPath)) {
    if (-not (Test-Path -LiteralPath $asset)) {
        throw "Brand asset missing: $asset — the shipped assets are tracked under assets\brand; full regeneration via tools\generate_brand_assets.py additionally requires PPTX\背景图.png, which is not tracked in the repository."
    }
}
$PptxPath = [System.IO.Path]::GetFullPath($PptxPath)
# 2026-09-15 用户定版：分隔页统一 80pt（华文行楷）。单一真源同时供分隔页
# 写入与 review-manifest.json 记录，避免证据文件与交付物漂移。
$script:DividerFontSizePt = 80
$script:DividerMinimumFontSizePt = 56
$script:DividerSideMarginPt = 24
if (-not (Test-Path -LiteralPath $PptxPath)) {
    throw "Input PPTX not found: $PptxPath"
}

$PptxPath = [IO.Path]::GetFullPath($PptxPath)
$sourceExtension = [IO.Path]::GetExtension($PptxPath)
if ($sourceExtension -notin @('.pptx', '.pptm')) { throw 'Input must be .pptx or .pptm.' }
$stem = Get-CanonicalDeckStem -FileName $PptxPath
# Re-running on an already branded file keeps the canonical output name and
# the same version lineage instead of compounding '.brand.brand'; compound
# lineage names (X.brand.callout) resolve fully so the delivery directory
# stays in the reports/<deck>_v<N> layout (a letter directly before _v<N> is
# a layout-gate violation).
if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
    if ($OutputPath -ieq $PptxPath -or [IO.Path]::GetExtension($OutputPath) -ine $sourceExtension) { throw 'Output must be a distinct path retaining the source format.' }
    $deliveryRoot = Split-Path -Parent (Split-Path -Parent $OutputPath)
    $deliveryDir = Split-Path -Parent $OutputPath
    $pageImageDir = Join-Path $deliveryRoot '04_品牌页面图片'
    $reportDir = Join-Path $deliveryRoot '00_检查报告'
    $backupDir = Join-Path $deliveryRoot '03_原始备份'
    foreach ($dir in @($deliveryDir, $pageImageDir, $reportDir, $backupDir)) {
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }
    Copy-Item -LiteralPath $PptxPath -Destination (Join-Path $backupDir ([System.IO.Path]::GetFileName($PptxPath))) -Force
    $workingPptx = $OutputPath
    if (Test-Path -LiteralPath $workingPptx) { throw "OutputPath already exists; refusing to overwrite evidence: $workingPptx" }
    $presentationToPublish = Join-Path $deliveryDir ('.' + (Split-Path -Leaf $OutputPath) + '.pending-' + [Guid]::NewGuid().ToString('N'))
} else {
    $deliveryRoot = New-VersionedDeliveryRoot -Stem $stem -ReportsRoot $OutputRoot
    $deliveryDir = Join-Path $deliveryRoot '01_交付物'
    $pageImageDir = Join-Path $deliveryRoot '04_品牌页面图片'
    $reportDir = Join-Path $deliveryRoot '00_检查报告'
    $backupDir = Join-Path $deliveryRoot '03_原始备份'
    foreach ($dir in @($deliveryDir, $pageImageDir, $reportDir, $backupDir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    Copy-Item -LiteralPath $PptxPath -Destination (Join-Path $backupDir "$stem$sourceExtension") -Force

    $workingPptx = Join-Path $deliveryDir "$stem.brand$sourceExtension"
    $presentationToPublish = Join-Path $deliveryDir ('.' + $stem + '.brand.pending-' + [Guid]::NewGuid().ToString('N') + $sourceExtension)
}
if (Test-Path -LiteralPath $presentationToPublish) { throw "Brand staging path already exists; refusing to overwrite evidence: $presentationToPublish" }
Copy-Item -LiteralPath $PptxPath -Destination $presentationToPublish

# --- palette: named roles resolved to hex by Resolve-ColorSpecToRgbLong ----------
# DividerRed/DividerBlue ARE the sanctioned config palette (emphasisRed /
# sectionTitle) read live from config so dividers stay consistent with the
# normalization toolkit; the remaining roles are brand-specific design
# constants unique to the decorated divider/resource pages.
$brandConfigPath = Join-Path $root 'config\physics-ppt-style.config.json'
if (-not (Test-Path -LiteralPath $brandConfigPath)) { throw "Style config not found: $brandConfigPath" }
$brandConfig = Get-Content -LiteralPath $brandConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
foreach ($requiredColor in @('emphasisRed', 'sectionTitle')) {
    $colorProp = $brandConfig.colors.PSObject.Properties[$requiredColor]
    if ($null -eq $colorProp -or [string]::IsNullOrWhiteSpace([string]$colorProp.Value)) {
        throw "Config colors.$requiredColor is required for divider styling."
    }
}
$script:Palette = @{
    Title      = '#FFFFFF'
    Subtitle   = '#EAF2FB'
    Body       = '#F2F7FC'
    Secondary  = '#D6E4F0'
    Link       = '#9DC3E6'
    KeepYellow = '#FFD966'
    Gold       = '#FFD966'
    InfoValue  = '#F2F7FC'
    DividerRed   = [string]$brandConfig.colors.emphasisRed
    DividerBlue  = [string]$brandConfig.colors.sectionTitle
}

function Resolve-ColorSpecToRgbLong {
    param([Parameter(Mandatory = $true)][string]$ColorSpec)
    if ($script:Palette.ContainsKey($ColorSpec)) {
        $ColorSpec = $script:Palette[$ColorSpec]
    }
    return Convert-HexToRgbLong -ColorSpec $ColorSpec
}

function Get-SlidePlainText {
    param($Slide)
    $parts = @()
    foreach ($shape in @($Slide.Shapes)) {
        try {
            if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
                $parts += [string]$shape.TextFrame.TextRange.Text
            }
        } catch {
            # Transient COM rejections must reach the slide-level
            # Invoke-WithComRetry wrapper instead of silently corrupting role
            # detection (a skipped shape here can flip a divider to Content or
            # misread a special page). Deterministic read failures still skip
            # the single shape quietly.
            if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
        }
    }
    return ($parts -join "`n")
}

function Test-DividerSlide {
    # Conservative divider detection: a divider may contain ONLY text shapes
    # and empty autoshapes. Any picture (13), media (16), OLE (7), group (6),
    # table (19) or chart (3) disqualifies the slide — content can never sit
    # on a divider, and Update-DividerSlide never deletes shapes, so content
    # loss by misclassification is structurally impossible.
    # Series dividers are ONE bare title (every 13.3/14.x divider carries
    # exactly one text shape). Multi-shape symbol diagrams built purely from
    # autoshapes (15.1 slide 34 charge circles "+ - +3 -3") and symbol-only
    # text must never restyle: require exactly one text shape. The title may
    # span up to three paragraphs inside that single shape — 18.2 slide28
    # ("额定功率、实际功率" / "伏安法测电功率"), 19 slide10 ("过载（总功率过大）" /
    # "导致电流过大") and 20.3 slide25 ("拓展" / "磁悬浮列车") are real
    # two-line divider titles that the one-paragraph rule silently pushed to
    # Content, stranding them without the divider brand treatment. Bullet or
    # auto-numbered paragraphs still disqualify: 16.4 slide37 is a content
    # page whose first visible paragraph is "小结" and whose second is a
    # numbered list. PowerPoint auto-numbering makes TextRange.Text report
    # that first paragraph as "3、", so checking only text length would
    # mistake it for a divider title.
    # The divider must also carry a title
    # that is either a CJK headline (>=2 CJK chars, up to 20 chars — 18.2
    # slide28 is 16) or a short formula
    # divider like "P=UI" (18.2 slide14, <=6 chars with an '=' sign).
    param($Slide, [string]$SlideText)
    if ([string]::IsNullOrWhiteSpace($SlideText) -or $SlideText.Length -gt 20) { return $false }
    $cjkCount = 0
    foreach ($character in $SlideText.ToCharArray()) {
        if ($character -ge [char]0x4E00 -and $character -le [char]0x9FFF) { $cjkCount++ }
    }
    $isCjkHeadline = ($cjkCount -ge 2)
    # Short symbol dividers: "P=UI" (18.2 slide14) and "kW·h" (18.2 slide11)
    # are section-transition pages with no CJK at all; a bare formula or unit
    # (equal sign / dot / multiplication sign) within 6 characters is a
    # divider, never body content.
    $isFormulaDivider = ($SlideText.Length -le 6 -and $SlideText -match '[=·•×]')
    if (-not ($isCjkHeadline -or $isFormulaDivider)) { return $false }
    $hasTitle = $false
    $textShapeCount = 0
    $paragraphCount = 0
    $hasAutoNumberedOrBulletedParagraph = $false
    foreach ($shape in @($Slide.Shapes)) {
        try {
            if ($shape.Name -eq 'sciman-brand-icon') { continue }
            if ($shape.Type -in @(3, 6, 7, 13, 16, 19)) { return $false }
        } catch {
            # A transient read must not answer the disqualification probe:
            # silently continuing can leave a two-text-shape page classified
            # as a Divider and force-refreshed at 80pt. Retryable failures
            # propagate to the slide-level Invoke-WithComRetry wrapper.
            if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
        }
        try {
            if ($shape.HasTextFrame -ne -1 -or $shape.TextFrame.HasText -ne -1) { continue }
            if (([string]$shape.TextFrame.TextRange.Text).Trim().Length -gt 0) {
                $hasTitle = $true
                $textShapeCount++
                $textRange = $shape.TextFrame.TextRange
                $paragraphCount = [int]$textRange.Paragraphs().Count
                if ($paragraphCount -gt 3) { return $false }
                try {
                    $bulletVisible = [double]$textRange.ParagraphFormat.Bullet.Visible
                    $hasAutoNumberedOrBulletedParagraph = ($bulletVisible -ne 0)
                } catch { }
            }
        } catch {
            # Same transient rule as the disqualification probe above: a
            # swallowed read here can leave a two-text-shape page classified
            # as a Divider and force-refreshed at 80pt. Retryable failures
            # propagate to the slide-level Invoke-WithComRetry wrapper;
            # deterministic failures keep the conservative non-divider path.
            if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
        }
    }
    return ($hasTitle -and $textShapeCount -eq 1 -and $paragraphCount -le 3 -and -not $hasAutoNumberedOrBulletedParagraph)
}

function Get-SlideRole {
    param($Slide, [string]$SlideText)
    if ($SlideText -match '知乎主页') { return 'Cover' }
    if ($SlideText -match '\bEND\b') { return 'End' }
    if ($SlideText -match '课件下载地址') { return 'Resource' }
    if ($SlideText -match '网盘群') { return 'LinkHub' }
    if (@($Slide.Shapes).Count -eq 0) { return 'Blank' }
    if (Test-DividerSlide -Slide $Slide -SlideText $SlideText) { return 'Divider' }
    return 'Content'
}

function Remove-LegacyIconShapes {
    # Only shapes that carry a legacy brand marker may be deleted. Text-less
    # shapes (QR codes, partner logos, video poster frames) in the corner are
    # real content: without a name/type whitelist this geometric rule deleted
    # them silently. Deletions are logged per shape, not as a bare count.
    param($Slide, [System.Collections.Generic.List[string]]$Actions)
    $slideWidth = $Slide.Parent.PageSetup.SlideWidth
    $removed = 0
    $shapes = @($Slide.Shapes)
    for ($index = $shapes.Count - 1; $index -ge 0; $index--) {
        $shape = $shapes[$index]
        try {
            $shapeName = ''
            try { $shapeName = [string]$shape.Name } catch { }
            $hasLegacyText = $false
            if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
                $text = [string]$shape.TextFrame.TextRange.Text
                $hasLegacyText = ($text -match 'sciman|逸居')
            }
            $isNamedBrandShape = ($shapeName -eq 'sciman-brand-icon' -or $shapeName -match 'sciman|逸居')
            if (-not $hasLegacyText -and -not $isNamedBrandShape) { continue }
            if ($shape.Left -gt ($slideWidth - 110) -and $shape.Top -lt 95 -and
                $shape.Width -lt 150 -and $shape.Height -lt 150) {
                $shapeType = -1
                try { $shapeType = [int]$shape.Type } catch { }
                $shape.Delete()
                $removed++
                $Actions.Add("RemovedLegacyIcon '{0}' (type {1})" -f $shapeName, $shapeType) | Out-Null
            }
        } catch { }
    }
}

function Set-BackgroundImage {
    param($Slide, [string]$ImagePath, [System.Collections.Generic.List[string]]$Actions)
    Invoke-WithComRetry -Action {
        try {
            $Slide.FollowMasterBackground = 0
            $Slide.Background.Fill.UserPicture($ImagePath)
        } catch {
            # Some layouts reject background fills; fall back to a full-bleed
            # picture sent behind every other shape.
            $slideWidth = $Slide.Parent.PageSetup.SlideWidth
            $slideHeight = $Slide.Parent.PageSetup.SlideHeight
            $picture = $Slide.Shapes.AddPicture($ImagePath, 0, -1, 0, 0, $slideWidth, $slideHeight)
            $picture.ZOrder(1)  # msoSendToBack
        }
    }.GetNewClosure() | Out-Null
    $Actions.Add('BackgroundImage') | Out-Null
}

function Set-ParagraphLook {
    param(
        $Paragraph,
        [string]$ColorSpec,
        [int]$Size = 0,
        [string]$FarEastFont = '微软雅黑',
        [string]$LatinFont = '微软雅黑',
        [int]$Bold = -2
    )
    $Paragraph.Font.Color.RGB = Resolve-ColorSpecToRgbLong $ColorSpec
    if ($Size -gt 0) { $Paragraph.Font.Size = $Size }
    if (-not [string]::IsNullOrWhiteSpace($FarEastFont)) { $Paragraph.Font.NameFarEast = $FarEastFont }
    if (-not [string]::IsNullOrWhiteSpace($LatinFont)) { $Paragraph.Font.Name = $LatinFont }
    if ($Bold -ne -2) { $Paragraph.Font.Bold = $Bold }
}

function Protect-KeptRuns {
    <#  Re-apply the keep-yellow emphasis to the 禁止 characters after a
        paragraph-level recolor.  Character-range targeting keeps the
        highlight even when 禁止 is not an isolated run.  #>
    param($Paragraph, [string]$ExactText, [string]$ColorSpec)
    try {
        $text = [string]$Paragraph.Text
        $index = $text.IndexOf($ExactText)
        if ($index -ge 0) {
            $characters = $Paragraph.Characters($index + 1, $ExactText.Length)
            $characters.Font.Color.RGB = Resolve-ColorSpecToRgbLong $ColorSpec
            $characters.Font.Bold = -1
        }
    } catch { }
}

function Set-InfoLabelSplit {
    <#  Colour the "label：" prefix of a contact-info paragraph in gold and
        the value in light blue, giving the cover info block a two-tone
        pairing instead of flat white.  #>
    param($Paragraph, [string]$LabelColor, [string]$ValueColor)
    try {
        $text = [string]$Paragraph.Text
        $separator = $text.IndexOf('：')
        if ($separator -lt 0) { $separator = $text.IndexOf(':') }
        if ($separator -ge 0) {
            $label = $Paragraph.Characters(1, $separator + 1)
            $label.Font.Color.RGB = Resolve-ColorSpecToRgbLong $LabelColor
            $label.Font.Bold = -1
            if ($text.Length -gt $separator + 1) {
                $value = $Paragraph.Characters($separator + 2, $text.Length - $separator - 1)
                $value.Font.Color.RGB = Resolve-ColorSpecToRgbLong $ValueColor
                $value.Font.Bold = 0
            }
        } else {
            $Paragraph.Font.Color.RGB = Resolve-ColorSpecToRgbLong $ValueColor
        }
    } catch { }
}

function Update-SpecialSlideText {
    param(
        $Slide,
        [string]$Role,
        [System.Collections.Generic.List[string]]$Actions
    )
    $styled = 0
    $slideWidth = $Slide.Parent.PageSetup.SlideWidth
    $slideHeight = $Slide.Parent.PageSetup.SlideHeight
    $coverTitleShapes = New-Object System.Collections.Generic.List[object]
    $styledBlocks = New-Object System.Collections.Generic.List[object]
    foreach ($shape in @($Slide.Shapes)) {
        try {
            if ($shape.HasTextFrame -ne -1 -or $shape.TextFrame.HasText -ne -1) { continue }
            $textRange = $shape.TextFrame.TextRange
            $paragraphCount = $textRange.Paragraphs().Count
            for ($p = 1; $p -le $paragraphCount; $p++) {
                $paragraph = $textRange.Paragraphs($p, 1)
                $trimmed = ([string]$paragraph.Text).Trim()
                if ($trimmed.Length -eq 0) { continue }

                switch ($Role) {
                    'Cover' {
                        if ($trimmed -eq '比热容') {
                            # Calligraphy title keeps its font; gold recolour only.
                            Set-ParagraphLook $paragraph 'Gold' -FarEastFont '' -LatinFont ''
                            $styled++
                        } elseif ($trimmed -eq '广州番禺王耀强') {
                            Set-ParagraphLook $paragraph 'Subtitle' -FarEastFont '' -LatinFont ''
                            $styled++
                        } elseif ($trimmed.Length -le 16 -and $trimmed -notmatch '知乎|公众号|Q群|http|群号') {
                            # Generic cover title (e.g. 燃料的热值、效率): gold,
                            # enlarged and bold; fonts are kept so a calligraphy
                            # title survives.  The shape is centred near the top
                            # right after the switch.  The size adapts to the
                            # character count so short titles keep the same top
                            # band presence as long ones (8+ chars stay at the
                            # series-standard 52pt).
                            $titleSize = [Math]::Min(68, [Math]::Max(52, [Math]::Round(0.36 * $slideWidth / [Math]::Max(1, $trimmed.Length))))
                            Set-ParagraphLook $paragraph 'Gold' $titleSize -Bold -1 -FarEastFont '' -LatinFont ''
                            $coverTitleShapes.Add($shape) | Out-Null
                            $styled++
                        } else {
                            # A leading fullwidth opening quote (U+201C)
                            # renders with a half-character side bearing that
                            # breaks the block's left edge, and the COM Ruler
                            # cannot reliably compensate.  Swap the decorative
                            # quotes to halfwidth (punctuation glyphs only)
                            # BEFORE the label/value split, then re-acquire the
                            # paragraph: assigning Text resets run formatting to
                            # the first character's, which would otherwise wipe
                            # the two-tone split.
                            if ($trimmed.Length -gt 0 -and $trimmed[0] -eq [char]0x201C) {
                                try {
                                    $parText = [string]$paragraph.Text
                                    $fixed = $parText.Replace([char]0x201C, '"').Replace([char]0x201D, '"')
                                    if ($fixed -ne $parText) {
                                        $paragraph.Text = $fixed
                                        $paragraph = $textRange.Paragraphs($p, 1)
                                    }
                                } catch { }
                            }
                            # Contact lines: 华文行楷 labels/values with the
                            # monospace Latin kept for URLs and numbers — the
                            # elegant special-page voice, distinct from body.
                            Set-ParagraphLook $paragraph 'Secondary' 24 '华文行楷' 'Consolas'
                            Set-InfoLabelSplit $paragraph 'Gold' 'InfoValue'
                            # LineRuleAfter must be off, otherwise SpaceAfter is
                            # counted in LINES and pushes the next paragraphs
                            # below the slide edge.  Lines stay LEFT aligned;
                            # the block itself is centred on the slide below.
                            try {
                                $paragraph.ParagraphFormat.LineRuleAfter = 0
                                $paragraph.ParagraphFormat.SpaceAfter = 6
                                $paragraph.ParagraphFormat.Alignment = 1  # ppAlignLeft
                            } catch { }
                            $styled++
                        }
                    }
                    'End' {
                        if ($trimmed -eq 'END') {
                            # Display serif for the show-title Latin word; the
                            # ea slot is cleared of legacy 等线 Light.
                            Set-ParagraphLook $paragraph 'Gold' -Bold -1 -FarEastFont 'Georgia' -LatinFont 'Georgia'
                        } elseif ($trimmed -match '^http') {
                            # Lines stay LEFT-aligned; the whole block is hugged
                            # to its longest line and centred as one unit by
                            # the SpecialBlocksCentred pass (same as the
                            # resource page). 24/18pt matches the resource
                            # page's declaration/link family so the centred
                            # block reads the same.
                            Set-ParagraphLook $paragraph 'Link' 18 -Bold 0 -FarEastFont '楷体' -LatinFont 'Consolas'
                            try { $paragraph.ParagraphFormat.Alignment = 1 } catch { }  # ppAlignLeft
                        } else {
                            # Declaration lines use 楷体 for the elegant
                            # special-page voice (body stays 微软雅黑).
                            Set-ParagraphLook $paragraph 'Body' 24 -FarEastFont '楷体' -Bold -1
                            Protect-KeptRuns $paragraph '禁止' 'KeepYellow'
                            try { $paragraph.ParagraphFormat.Alignment = 1 } catch { }  # ppAlignLeft
                        }
                        $styled++
                    }
                    'Resource' {
                        if ($trimmed -match '^课件下载地址') {
                            Set-ParagraphLook $paragraph 'Gold' -Bold -1 -FarEastFont '华文行楷' -LatinFont ''
                        } elseif ($trimmed -match '^(百度网盘|阿里云盘|夸克网盘)') {
                            Set-ParagraphLook $paragraph 'Title' 28 -Bold -1 -FarEastFont '华文行楷' -LatinFont ''
                        } elseif ($trimmed -match '^http') {
                            Set-ParagraphLook $paragraph 'Link' 18 -Bold 0 -FarEastFont '' -LatinFont 'Consolas'
                        } elseif ($trimmed -match '【|加群方法|知乎') {
                            Set-ParagraphLook $paragraph 'Secondary' 24 '楷体' -Bold 0
                        } else {
                            Set-ParagraphLook $paragraph 'Body' -Bold 0 -FarEastFont '楷体'
                        }
                        $styled++
                    }
                    'LinkHub' {
                        if ($trimmed -match '^网盘群') {
                            Set-ParagraphLook $paragraph 'Gold' -Bold -1 -FarEastFont '华文行楷' -LatinFont ''
                        } elseif ($trimmed -match '^[0-9０-９]{5,}') {
                            # Pure group-number lines go light blue for contrast
                            # against the white instruction lines.
                            Set-ParagraphLook $paragraph 'Link' -Bold 0 -LatinFont 'Consolas'
                        } else {
                            Set-ParagraphLook $paragraph 'Body' -FarEastFont '楷体' -Bold 0
                        }
                        $styled++
                    }
                }
                if ($Role -in @('End', 'Resource') -and ([string]$textRange.Text).Trim().Length -gt 40) {
                    # Multi-line declaration/download blocks: hug their longest
                    # line and centre horizontally (post-loop pass below).
                    $styledBlocks.Add([pscustomobject]@{ Shape = $shape }) | Out-Null
                }
            }
            if ($Role -eq 'Cover' -and $shape.HasTextFrame -eq -1 -and
                    $shape.TextFrame.HasText -eq -1 -and
                    ([string]$shape.TextFrame.TextRange.Text) -match '知乎主页') {
                # Centre the contact-info BLOCK on the slide while its lines
                # stay left-aligned: shrink the box to hug the longest line,
                # then centre that box.
                $infoFrame = $shape.TextFrame
                $infoFrame.WordWrap = 0
                $infoFrame.AutoSize = 0  # ppAutoSizeNone: manual hug sizing
                $hugHeight = $textRange.BoundHeight + $infoFrame.MarginTop + $infoFrame.MarginBottom
                # BoundWidth counts the trailing paragraph-break advance of the
                # last line (~one Consolas cell at 24pt); trim it so the ink,
                # not the phantom cell, is what gets centred.
                $hugWidth = [Math]::Max(100, $textRange.BoundWidth - 12 + $infoFrame.MarginLeft + $infoFrame.MarginRight)
                $shape.Width = [Math]::Round($hugWidth, 1)
                $shape.Height = [Math]::Round($hugHeight, 1)
                $shape.Left = [Math]::Round(($slideWidth - $shape.Width) / 2, 1)
                $Actions.Add('InfoBlockCentred(left-aligned)') | Out-Null
            }
        } catch {
            # Transient COM rejections must propagate to the slide-level
            # Invoke-WithComRetry wrapper (whole-slide retries are idempotent);
            # swallowing them here would strand half-styled special pages.
            # Deterministic failures keep the recorded skip.
            if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
            $Actions.Add("ShapeSkipped: $($_.Exception.Message)") | Out-Null
        }
    }
    if ($coverTitleShapes.Count -gt 0) {
        # Cover titles are centred near the top of the slide, hugging their
        # own ink so the brand background carries the composition.
        foreach ($titleShape in $coverTitleShapes) {
            try {
                $titleFrame = $titleShape.TextFrame
                $titleFrame.WordWrap = 0
                $titleFrame.AutoSize = 0  # ppAutoSizeNone
                $titleFrame.VerticalAnchor = 3  # msoAnchorMiddle
                $titleRange = $titleShape.TextFrame.TextRange
                $titleWidth = [Math]::Max(100.0, [double]$titleRange.BoundWidth + $titleFrame.MarginLeft + $titleFrame.MarginRight)
                $titleHeight = [Math]::Max(40.0, [double]$titleRange.BoundHeight + $titleFrame.MarginTop + $titleFrame.MarginBottom)
                # COM geometry puts must marshal as VT_R4: always [single].
                $titleShape.Width = [single][Math]::Round([double]$titleWidth, 1)
                $titleShape.Height = [single][Math]::Round([double]$titleHeight, 1)
                $titleShape.Left = [single][Math]::Round(([double]$slideWidth - [double]$titleShape.Width) / 2, 1)
                $titleShape.Top = [single][Math]::Round([double]$slideHeight * 0.16, 1)
            } catch {
                # Transient rejections retry at the slide-level wrapper;
                # deterministic failures stay a recorded skip.
                if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
                $Actions.Add("CoverTitlePlaced: failed - $($_.Exception.Message)") | Out-Null
            }
        }
        $Actions.Add('CoverTitleCentred(gold bold, adaptive 52-68pt by title length, top-centred)') | Out-Null
    }
    if ($styledBlocks.Count -gt 0) {
        # END/Resource text blocks hug their longest line and are centred
        # horizontally on the brand background (vertical position kept).
        # Uses the whole-range BoundWidth: the legacy TextRange has no
        # Count/Item members, so per-line iteration is not available here —
        # with the 24pt END declaration the measured width is the true block
        # ink width and centres visibly.
        foreach ($block in $styledBlocks) {
            try {
                $blockShape = $block.Shape
                $blockRange = $blockShape.TextFrame.TextRange
                $blockFrame = $blockShape.TextFrame
                $blockFrame.WordWrap = 0
                $blockFrame.AutoSize = 0  # ppAutoSizeNone
                $blockWidth = [Math]::Max(100.0, [double]$blockRange.BoundWidth + $blockFrame.MarginLeft + $blockFrame.MarginRight)
                $blockHeight = [Math]::Max(40.0, [double]$blockRange.BoundHeight + $blockFrame.MarginTop + $blockFrame.MarginBottom)
                $blockShape.Width = [single][Math]::Round([double]$blockWidth, 1)
                $blockShape.Height = [single][Math]::Round([double]$blockHeight, 1)
                $blockShape.Left = [single][Math]::Round(([double]$slideWidth - [double]$blockShape.Width) / 2, 1)
            } catch {
                # Transient rejections retry at the slide-level wrapper;
                # deterministic failures stay a recorded skip.
                if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
                $Actions.Add("BlockCentred: failed - $($_.Exception.Message)") | Out-Null
            }
        }
        $Actions.Add('SpecialBlocksCentred') | Out-Null
    }
    if ($Role -eq 'LinkHub') {
        # The 网盘群 text block is long: confine it to the slide safe area and
        # shrink the font just enough that everything fits with margins.
        foreach ($shape in @($Slide.Shapes)) {
            try {
                if ($shape.HasTextFrame -ne -1 -or $shape.TextFrame.HasText -ne -1) { continue }
                $textRange = $shape.TextFrame.TextRange
                if (([string]$textRange.Text).Trim().Length -le 40) { continue }
                $margin = 26.0
                $shape.TextFrame.WordWrap = -1  # msoTrue: wrap inside the safe width
                $shape.TextFrame.AutoSize = 0  # ppAutoSizeNone
                try {
                    # Some text frames reject anchor changes; non-fatal.
                    $shape.TextFrame.VerticalAnchor = 2  # msoAnchorTop
                } catch {
                    $Actions.Add('LinkHubAnchorSkipped') | Out-Null
                }
                $shape.Left = [single]$margin
                $shape.Width = [single]([double]$slideWidth - 2 * $margin)
                $shape.Top = [single]16
                $shape.Height = [single]([double]$slideHeight - 32)
                $available = [double]$slideHeight - 32
                $fitSize = 20.0
                try { $fitSize = [double]([string]$textRange.Font.Size) } catch { }
                if ($fitSize -lt 12 -or $fitSize -gt 44) { $fitSize = 20.0 }
                $shrunk = 0
                for ($attemptFit = 0; $attemptFit -lt 8; $attemptFit++) {
                    if ([double]$textRange.BoundHeight -le $available) { break }
                    $fitSize = [Math]::Max(12.0, $fitSize - 2.0)
                    try {
                        $textRange.Font.Size = [single]$fitSize
                        $shrunk++
                    } catch {
                        $Actions.Add("LinkHubFit: size $([string]$fitSize) rejected - $($_.Exception.Message)") | Out-Null
                        break
                    }
                }
                # Hug the widest wrapped line and centre the block horizontally:
                # full-safe-area width makes the text visually left-stranded.
                $hugWidth = [Math]::Max(200.0, [double]$textRange.BoundWidth + [double]$shape.TextFrame.MarginLeft + [double]$shape.TextFrame.MarginRight)
                $shape.Width = [single][Math]::Round($hugWidth, 1)
                $shape.Left = [single][Math]::Round(([double]$slideWidth - [double]$shape.Width) / 2, 1)
                $Actions.Add("LinkHubFitted(centred, width $([int]$hugWidth)pt, font $([string]$fitSize)pt, shrink steps: $shrunk)") | Out-Null
            } catch {
                # Transient rejections retry at the slide-level wrapper;
                # deterministic failures stay a recorded skip.
                if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
                $Actions.Add("LinkHubFit: failed - $($_.Exception.Message)") | Out-Null
            }
        }
    }
    if ($styled -gt 0) {
        $Actions.Add("TextRestyled($Role) x$styled") | Out-Null
    }
}

function Update-DividerSlide {
    <#  Dividers stay on their original white background (only the four
        special pages carry the brand image).  They get a unified font/size
        with double centring plus a sanctioned semantic colour: emphasis red
        for 课时/拓展 section marks, section-title navy for topic titles.  #>
    param(
        $Slide,
        [System.Collections.Generic.List[string]]$Actions
    )
    $pageSetup = $Slide.Parent.PageSetup
    $slideWidth = [double]$pageSetup.SlideWidth
    $slideHeight = [double]$pageSetup.SlideHeight
    $centered = 0
    foreach ($shape in @($Slide.Shapes)) {
        try {
            if ($shape.Name -eq 'sciman-brand-icon') { continue }
            if ($shape.HasTextFrame -ne -1 -or $shape.TextFrame.HasText -ne -1) { continue }
            $trimmed = ([string]$shape.TextFrame.TextRange.Text).Trim()
            if ($trimmed.Length -eq 0) { continue }
            $textRange = $shape.TextFrame.TextRange
            $originalState = [pscustomobject]@{
                Left = [double]$shape.Left
                Top = [double]$shape.Top
                Width = [double]$shape.Width
                Height = [double]$shape.Height
                AutoSize = [int]$shape.TextFrame.AutoSize
                WordWrap = [int]$shape.TextFrame.WordWrap
                VerticalAnchor = [int]$shape.TextFrame.VerticalAnchor
                ParagraphAlignment = [int]$textRange.ParagraphFormat.Alignment
                FontName = [string]$textRange.Font.Name
                FontNameFarEast = [string]$textRange.Font.NameFarEast
                FontBold = [int]$textRange.Font.Bold
                FontSize = [single]$textRange.Font.Size
                FontColorRgb = [int]$textRange.Font.Color.RGB
            }
            # Per-paragraph semantic colour: multi-paragraph divider titles
            # ("拓展" / "磁悬浮列车", 20.3 slide25) carry a section-mark line
            # followed by the topic line — the whole-range match below would
            # paint both lines blue. Single-paragraph titles keep the original
            # whole-range decision.
            $dividerParagraphCount = 0
            try { $dividerParagraphCount = [int]$textRange.Paragraphs().Count } catch { }
            if ($dividerParagraphCount -gt 1) {
                for ($dividerParaIndex = 1; $dividerParaIndex -le $dividerParagraphCount; $dividerParaIndex++) {
                    $dividerParagraph = $textRange.Paragraphs($dividerParaIndex, 1)
                    $dividerParaText = ([string]$dividerParagraph.Text).Trim()
                    $dividerColorSpec = if ($dividerParaText -match '^(第[0-9０-９]+课时|拓展)$') { 'DividerRed' } else { 'DividerBlue' }
                    $dividerParagraph.Font.Color.RGB = Resolve-ColorSpecToRgbLong $dividerColorSpec
                }
            } else {
                $isSectionMark = ($trimmed -match '^(第[0-9０-９]+课时|拓展)$')
                if ($isSectionMark) {
                    $textRange.Font.Color.RGB = Resolve-ColorSpecToRgbLong 'DividerRed'
                } else {
                    $textRange.Font.Color.RGB = Resolve-ColorSpecToRgbLong 'DividerBlue'
                }
            }
            # Decorative voice matching the special pages: 华文行楷 for the
            # big standalone title, sized up from the old 54pt 雅黑 baseline.
            $textRange.Font.NameFarEast = '华文行楷'
            $textRange.Font.Name = '华文行楷'
            $textRange.Font.Bold = -1
            # 2026-09-15 用户定版：分隔页统一 80pt（课时/拓展红、课题名蓝，
            # 拓展页与其他分隔页同字号，仅颜色按类型区分）。
            $textRange.Font.Size = [single]$script:DividerFontSizePt
            $shape.TextFrame.AutoSize = 0  # ppAutoSizeNone
            $shape.TextFrame.WordWrap = 0  # msoFalse so the box hugs the text
            $shape.TextFrame.VerticalAnchor = 3  # msoAnchorMiddle
            $textRange.ParagraphFormat.Alignment = 2  # ppAlignCenter
            $boundWidth = [double]$textRange.BoundWidth + 20
            $boundHeight = [double]$textRange.BoundHeight + 12
            # BoundWidth arrives as a COM Single; the +offset makes these
            # Doubles.  Assign [single] so the put marshals as VT_R4 —
            # assigning the raw Double can hit an IDispatch conversion path
            # that throws InvalidCastException Double->Decimal.
            # Long CJK divider titles reach the usable width before the 80pt
            # title reaches its intended height. Reduce only the font just
            # enough to keep the complete title inside the slide; geometry is
            # derived from the measured text bounds after that fit.
            $availableWidth = $slideWidth - 2 * $script:DividerSideMarginPt
            $fontSize = [double]$script:DividerFontSizePt
            $fitSteps = 0
            $maxFitSteps = [int][Math]::Ceiling(($script:DividerFontSizePt - $script:DividerMinimumFontSizePt) / 2.0)
            while ($boundWidth -gt $availableWidth -and
                   $fontSize -gt [double]$script:DividerMinimumFontSizePt -and
                   $fitSteps -lt $maxFitSteps) {
                $fontSize = [Math]::Max([double]$script:DividerMinimumFontSizePt, $fontSize - 2.0)
                $textRange.Font.Size = [single]$fontSize
                $boundWidth = [double]$textRange.BoundWidth + 20
                $boundHeight = [double]$textRange.BoundHeight + 12
                $fitSteps++
            }
            # The page title must keep its full ink inside the layout grid. A
            # centered box that merely fits the requested 80pt size but has
            # its left edge outside the slide is still a delivery failure.
            if ($boundWidth -gt $availableWidth) {
                # Do not leave a failed fit with a widened, off-slide box or
                # partially applied divider styling. Restore the original
                # shape and text formatting before recording the skip.
                $shape.Left = [single]$originalState.Left
                $shape.Top = [single]$originalState.Top
                $shape.Width = [single]$originalState.Width
                $shape.Height = [single]$originalState.Height
                $shape.TextFrame.AutoSize = $originalState.AutoSize
                $shape.TextFrame.WordWrap = $originalState.WordWrap
                $shape.TextFrame.VerticalAnchor = $originalState.VerticalAnchor
                $textRange.ParagraphFormat.Alignment = $originalState.ParagraphAlignment
                $textRange.Font.Name = $originalState.FontName
                $textRange.Font.NameFarEast = $originalState.FontNameFarEast
                $textRange.Font.Bold = $originalState.FontBold
                $textRange.Font.Size = $originalState.FontSize
                $textRange.Font.Color.RGB = $originalState.FontColorRgb
                throw ('Divider title exceeds usable width ({0:N1} > {1:N1} pt).' -f $boundWidth, $availableWidth)
            }
            # Audited grid range: this is deliberately stricter than legal
            # title length (the 20-char boundary probe remains valid) while
            # ensuring long titles are centered and reachable, not clipped.
            $shape.Width = [single]$boundWidth
            $shape.Height = [single]$boundHeight
            $shape.Left = [single][Math]::Round(($slideWidth - $boundWidth) / 2, 1)
            $shape.Top = [single][Math]::Round(($slideHeight - $boundHeight) / 2, 1)
            $centered++
            if ($fitSteps -gt 0) {
                $Actions.Add("DividerFitted(font $([string]$fontSize)pt, steps $fitSteps)") | Out-Null
            }
        } catch {
            # Transient COM rejections must propagate to the slide-level
            # Invoke-WithComRetry wrapper (whole-slide retries are idempotent):
            # swallowing them here would leave a half-styled divider stranded
            # below the unified 80pt voice. Deterministic failures keep the
            # recorded DividerShapeSkipped row.
            if (Test-IsRetryablePresentationFailure -Category (Get-ComFailureCategory -ErrorRecord $_) -Message $_.Exception.Message) { throw }
            $Actions.Add("DividerShapeSkipped: $($_.Exception.Message) << $($_.ScriptStackTrace)") | Out-Null
        }
    }
    if ($centered -gt 0) {
        $Actions.Add("DividerUnified x$centered (行楷 80pt 规范色 双居中，超宽时缩字号)") | Out-Null
    }
}

function Test-IconZoneOccupied {
    param($Slide, [double]$ZoneLeft, [double]$ZoneTop, [double]$ZoneRight, [double]$ZoneBottom)
    $pageSetup = $Slide.Parent.PageSetup
    $slideArea = $pageSetup.SlideWidth * $pageSetup.SlideHeight
    foreach ($shape in @($Slide.Shapes)) {
        try {
            # The brand's own icon is decoration, not content: on idempotent
            # re-runs the stale icon from the previous generation must not
            # count as a zone occupant (it is deleted and re-added below).
            if ($shape.Name -eq 'sciman-brand-icon') { continue }
            if (($shape.Width * $shape.Height) -gt 0.7 * $slideArea) { continue }  # full-bleed media
            if ($shape.Left -ge $ZoneRight -or ($shape.Left + $shape.Width) -le $ZoneLeft) { continue }
            if ($shape.Top -ge $ZoneBottom -or ($shape.Top + $shape.Height) -le $ZoneTop) { continue }
            return $true
        } catch { }
    }
    return $false
}

function Add-BrandIcon {
    param(
        $Slide,
        [string]$IconPath,
        [int]$Diameter,
        [System.Collections.Generic.List[string]]$Actions,
        [string]$WatermarkPath = '',
        [switch]$Force
    )
    $slideWidth = $Slide.Parent.PageSetup.SlideWidth
    # The icon asset carries a baked 10% shadow padding on each side.
    $pictureSize = [Math]::Round($Diameter * 1280 / 1024)
    $edgePadding = [Math]::Round($pictureSize * 0.1)
    $left = [Math]::Round($slideWidth - 14 - $pictureSize + $edgePadding)
    $top = 14 - $edgePadding
    $resolvedIconPath = $IconPath
    if (-not $Force) {
        if (Test-IconZoneOccupied -Slide $Slide -ZoneLeft $left -ZoneTop $top `
                -ZoneRight $slideWidth -ZoneBottom ($top + $pictureSize)) {
            if ([string]::IsNullOrWhiteSpace($WatermarkPath)) {
                $Actions.Add('IconSkipped(zone occupied)') | Out-Null
                return
            }
            # Pages whose own text reaches the corner still get brand coverage
            # through the 45%-opacity watermark variant at the same position.
            $resolvedIconPath = $WatermarkPath
        }
    }
    Invoke-WithComRetry -Action {
        # Remove same-name icons first so COM retries and re-runs stay
        # idempotent (never two stacked icons).
        $stale = @($Slide.Shapes | Where-Object { $_.Name -eq 'sciman-brand-icon' })
        for ($i = $stale.Count - 1; $i -ge 0; $i--) { $stale[$i].Delete() }
        $picture = $Slide.Shapes.AddPicture($resolvedIconPath, 0, -1, $left, $top, $pictureSize, $pictureSize)
        try {
            $picture.Name = 'sciman-brand-icon'
        } catch {
            # AddPicture + rename is not atomic: if the rename is refused, the
            # closure retry would add ANOTHER picture while the first remains
            # behind as an unnamed orphan the name-matched stale sweep cannot
            # see. Delete the just-added picture so the outer retry starts
            # from a clean slide.
            try { $picture.Delete() } catch { }
            throw
        }
    }.GetNewClosure() | Out-Null
    if ($Force) {
        $Actions.Add('IconAdded(watermark, uniform)') | Out-Null
    } elseif ($resolvedIconPath -eq $WatermarkPath) {
        $Actions.Add('IconAdded(watermark, zone occupied)') | Out-Null
    } else {
        $Actions.Add('IconAdded') | Out-Null
    }
}

$application = New-PowerPointApplication
$presentation = $null
$slideCount = 0
$slideRecords = New-Object System.Collections.Generic.List[object]
try {
    $presentation = Invoke-WithComRetry -Action {
        $application.Presentations.Open($presentationToPublish, $false, $false, $false)
    }
    $slideCount = Invoke-WithComRetry -Action { $presentation.Slides.Count }
    Write-Host "Opened $workingPptx with $slideCount slides."

    for ($index = 1; $index -le $slideCount; $index++) {
        # Whole-slide processing is retried as one unit: PowerPoint COM
        # occasionally rejects calls transiently (RPC_E_CALL_REJECTED) while
        # it is busy.  Every operation inside is idempotent, so a retry can
        # safely re-apply the same slide.
        $record = Invoke-WithComRetry -MaxRetries 5 -DelayMs 800 -Action {
            $slide = $presentation.Slides.Item($index)
            $slideText = Get-SlidePlainText -Slide $slide
            $role = Get-SlideRole -Slide $slide -SlideText $slideText
            $actions = New-Object System.Collections.Generic.List[string]

            switch ($role) {
                'Content' {
                    # By design content pages carry no brand icon at all;
                    # brand coverage lives on the special and divider pages
                    # only. Remove any icon left by an earlier generation so
                    # re-runs stay idempotent.
                    Invoke-WithComRetry -Action {
                        $stale = @($Slide.Shapes | Where-Object { $_.Name -eq 'sciman-brand-icon' })
                        for ($i = $stale.Count - 1; $i -ge 0; $i--) { $stale[$i].Delete() }
                        if ($stale.Count -gt 0) { $actions.Add('IconRemoved(stale)') | Out-Null }
                        else { $actions.Add('NoIcon (content page, by design)') | Out-Null }
                    }.GetNewClosure() | Out-Null
                }
                'Blank' {
                    # Original blank page: left untouched by design.
                    $actions.Add('Unchanged (original blank page)') | Out-Null
                }
                'Divider' {
                    Add-BrandIcon -Slide $slide -IconPath $iconShadowPath -Diameter $IconDiameterPt -Actions $actions -WatermarkPath $iconWatermarkPath
                    Update-DividerSlide -Slide $slide -Actions $actions
                }
                default {
                    Set-BackgroundImage -Slide $slide -ImagePath $bgPath -Actions $actions
                    Remove-LegacyIconShapes -Slide $slide -Actions $actions
                    Update-SpecialSlideText -Slide $slide -Role $role -Actions $actions
                }
            }

            [pscustomobject]@{
                Slide   = $index
                Role    = $role
                Actions = ($actions -join '; ')
                Status  = 'Ok'
            }
        }.GetNewClosure()
        $slideRecords.Add($record) | Out-Null
        Write-Host ("slide {0,2} {1,-8} {2}" -f $record.Slide, $record.Role, $record.Actions)
    }

    Invoke-WithComRetry -Action { $presentation.Save() } | Out-Null

    $renderedSlides = @($slideRecords | Where-Object { $_.Status -eq 'Ok' })
    foreach ($record in $renderedSlides) {
        $pngPath = Join-Path $pageImageDir ('slide-{0:d2}.png' -f $record.Slide)
        Invoke-WithComRetry -Action {
            $presentation.Slides.Item($record.Slide).Export($pngPath, 'PNG', 1536, 864)
        }.GetNewClosure() | Out-Null
    }

    # Brand is an intermediate style stage. Its PDF is neither the final
    # highlighted deliverable nor needed to export the final copy later.
} catch {
    $slideRecords.Add([pscustomobject]@{ Slide = 0; Role = '(presentation)'; Actions = $_.Exception.Message; Status = 'Failed' }) | Out-Null
} finally {
    if ($null -ne $presentation) {
        try { $presentation.Close() } catch { }
        Release-ComObjectSafe $presentation
    }
    if ($null -ne $application) {
        try { Stop-PowerPointApplicationIfIdle -Application $application } catch { }
        Release-ComObjectSafe $application
    }
    $brandStageFailed = @($slideRecords | Where-Object { $_.Status -eq 'Failed' }).Count -gt 0
    if ($brandStageFailed -and (Test-Path -LiteralPath $presentationToPublish)) {
        # Keep failed work only in the explicit diagnostic copy while a
        # downstream consumer can never mistake it for a completed stage.
        $diagnosticCopy = Join-Path $reportDir ('brand-failed-' + [IO.Path]::GetFileName($presentationToPublish))
        Move-Item -LiteralPath $presentationToPublish -Destination $diagnosticCopy -Force
    } elseif ($brandStageFailed -and (Test-Path -LiteralPath $workingPptx) -and
        (Get-FileSha256Hex -Path $workingPptx) -eq (Get-FileSha256Hex -Path $PptxPath)) {
        # Explicit -OutputPath failed before a usable stage was published.
        # Remove only the exact byte copy created by this invocation; no
        # downstream consumer may mistake it for a completed brand stage.
        Remove-Item -LiteralPath $workingPptx -Force
    } elseif ((Test-Path -LiteralPath $presentationToPublish) -and $presentationToPublish -ne $workingPptx) {
        if (Test-Path -LiteralPath $workingPptx) { throw "Brand output target already exists; refusing to overwrite evidence: $workingPptx" }
        if (-not (Test-PptxPackageIntegrity -Path $presentationToPublish)) {
            $diagnosticCopy = Join-Path $reportDir ('brand-failed-' + [IO.Path]::GetFileName($presentationToPublish))
            Move-Item -LiteralPath $presentationToPublish -Destination $diagnosticCopy -Force
            throw "Brand refresh produced an incomplete PPTX: $diagnosticCopy"
        }
        Move-Item -LiteralPath $presentationToPublish -Destination $workingPptx
    }
}

# --- delivery reports -------------------------------------------------------
$inputHash = (Get-FileHash -LiteralPath $PptxPath -Algorithm SHA256).Hash
$outputHash = if (Test-Path -LiteralPath $workingPptx) { (Get-FileHash -LiteralPath $workingPptx -Algorithm SHA256).Hash } else { '' }

$csvRows = foreach ($record in $slideRecords) {
    [pscustomobject]@{
        页码 = $record.Slide
        角色 = $record.Role
        动作 = $record.Actions
        状态 = $record.Status
    }
}
Write-Utf8BomCsv -InputObject @($csvRows) -Path (Join-Path $reportDir 'brand-visual-refresh-report.csv')

function Get-AssetFingerprint {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $item = Get-Item -LiteralPath $Path
    return [pscustomobject]@{
        path   = $Path
        bytes  = $item.Length
        sha256 = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    }
}

$manifest = [pscustomobject]@{
    generatedAt   = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    mode          = 'BrandVisualRefresh'
    source        = $PptxPath
    sourceSha256  = $inputHash
    output        = $workingPptx
    outputSha256  = $outputHash
    pdf           = $null
    deliveryRoot  = $deliveryRoot
    deliveryStatus = if (@($slideRecords | Where-Object { $_.Status -eq 'Failed' }).Count -gt 0) { 'Failed' } else { 'PendingManualVisualReview' }
    assets        = [pscustomobject]@{
        background      = Get-AssetFingerprint $bgPath
        iconShadow      = Get-AssetFingerprint $iconShadowPath
        iconWatermark   = Get-AssetFingerprint $iconWatermarkPath
        generatorScript = 'tools/generate_brand_assets.py'
        applyScript     = 'tools/Apply-PptxBrandVisualRefresh.ps1'
    }
    dividerFontSize = $script:DividerFontSizePt
    iconDiameterPt  = $IconDiameterPt
    slides        = @($slideRecords | ForEach-Object {
        [pscustomobject]@{ slide = $_.Slide; role = $_.Role; actions = $_.Actions; status = $_.Status }
    })
}
$manifestPath = Join-Path $deliveryRoot 'review-manifest.json'
$manifestJson = $manifest | ConvertTo-Json -Depth 6
Write-Utf8BomText -Text $manifestJson -Path $manifestPath

$roleSummary = $slideRecords | Group-Object Role | ForEach-Object { "$($_.Name) x$($_.Count)" }
$summaryLines = @(
    '# 品牌视觉刷新结果总览',
    '',
    "- 生成时间：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
    "- 输入：$PptxPath",
    "- 交付物：$workingPptx",
    "- 页面图片：$pageImageDir",
    "- 版本目录：$deliveryRoot（本次交付：$(Split-Path -Leaf $deliveryRoot)）",
    "- 页面角色：$($roleSummary -join '，')",
    '',
    '## 本次动作',
    '- 仅封面/END/资源页/网盘群页替换品牌背景图（右上角已合成新公众号图标），其余页面保持白底',
    '- 删除蓝底特殊页上的旧公众号图标，避免与新背景重复',
    '- 封面：标题浅金（保留行楷）、副标题近白；三行联系信息 24pt 左对齐、文本块随最长行收窄后整体水平居中，"标签："浅金加粗 + 内容浅蓝灰，华文行楷+Consolas',
    '- END：END 浅金加粗 Georgia 居中、声明行 24pt/链接 18pt 左对齐且整块贴最长行后水平居中（楷体/Consolas）、"禁止"金色加粗（按字符定位保留高亮）',
    '- 资源页：页标题浅金加粗、网盘名白色加粗、链接天蓝 18pt 单行、说明文字浅蓝灰',
    '- 网盘群页：标题浅金加粗、群号数字行天蓝、说明行白色（说明文本块收进安全区并按最长行紧宽后水平居中，超出时按 2pt 步进缩号至可容纳）',
    '- 分隔页（第N课时/课题名/拓展等短标题页）：不加背景图，白底 + 华文行楷加粗 80pt（课题名标题蓝、课时/拓展强调红），双居中，右上角不透明图标',
    '- 正文等其余页面：不加背景图、不加图标（内容页按设计无品牌元素），并移除历史遗留的旧公众号图标，避免与正文抢读',
    '- 原空白页保持原样（不加背景、不加图标）',
    '',
    '## 复核方式',
    '- 逐页 PNG（1536x864）已生成；品牌阶段不生成 PDF，正式 PDF 由全链最终副本导出',
    '- review-manifest.json 记录输入/输出 SHA256、素材指纹与每页动作清单',
    ''
)
Write-Utf8BomText -Text ($summaryLines -join "`r`n") -Path (Join-Path $deliveryRoot 'summary.md')

Write-Host "Delivery folder: $deliveryRoot"
if (@($slideRecords | Where-Object { $_.Status -eq 'Failed' }).Count -gt 0) {
    throw 'Brand visual refresh failed; inspect brand-visual-refresh-report.csv and review-manifest.json.'
}
Write-Host 'Brand visual refresh completed.'
