<#
.SYNOPSIS
  Shared low-level helpers for PPTX package scripts.

.DESCRIPTION
  Keep this file limited to deterministic helpers with no top-level side
  effects. Production scripts dot-source it to share encoding, file discovery,
  COM cleanup, ZIP, and Open XML relationship handling.
#>

function Read-ZipEntryText {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$EntryName
    )
    $entry = $Zip.GetEntry($EntryName)
    if ($null -eq $entry) { return '' }
    $stream = $null
    $reader = $null
    try {
        $stream = $entry.Open()
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8, $true)
        return $reader.ReadToEnd()
    } finally {
        if ($null -ne $reader) { $reader.Dispose() }
        if ($null -ne $stream) { $stream.Dispose() }
    }
}

function Write-Utf8BomCsv {
    <#
      Export-Csv's UTF8 behavior differs between Windows PowerShell and
      PowerShell 7.  Writing through an explicit BOM keeps Chinese reports
      stable for Excel and downstream tooling on both hosts.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [Alias('Rows')]
        [AllowNull()]
        [object]$InputObject,
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $parent = Split-Path -Parent ([System.IO.Path]::GetFullPath($Path))
    if (-not [string]::IsNullOrWhiteSpace($parent) -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $csvLines = @($InputObject | ConvertTo-Csv -NoTypeInformation)
    [System.IO.File]::WriteAllLines([System.IO.Path]::GetFullPath($Path), $csvLines, $utf8Bom)
}

function Write-Utf8BomText {
    param(
        [AllowEmptyString()]
        [string]$Text,
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $parent = Split-Path -Parent ([System.IO.Path]::GetFullPath($Path))
    if (-not [string]::IsNullOrWhiteSpace($parent) -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText([System.IO.Path]::GetFullPath($Path), $Text, $utf8Bom)
}

function Write-Utf8BomCsvWithHeader {
    # Empty row sets still emit the header line so downstream Import-Csv
    # consumers never need an existence special-case for empty artifacts.
    param(
        [AllowNull()]
        [object[]]$Rows,
        [Parameter(Mandatory = $true)]
        [string[]]$Columns,
        [Parameter(Mandatory = $true)]
        [string]$Path
    )
    if (@($Rows).Count -gt 0) {
        Write-Utf8BomCsv -InputObject @($Rows | Select-Object $Columns) -Path $Path
    } else {
        Write-Utf8BomText -Text (($Columns -join ',') + "`r`n") -Path $Path
    }
}

function Test-XmlInProtectedScope {
    # Ancestors only: shapes inside groups (groups are never modified) and
    # inside mc:Fallback branches (writing there would corrupt fallback
    # content) must never become modification targets.
    param([System.Xml.XmlElement]$Node)
    $ancestor = $Node.ParentNode
    while ($null -ne $ancestor) {
        if ($ancestor.LocalName -eq 'grpSp' -or $ancestor.LocalName -eq 'Fallback') { return $true }
        $ancestor = $ancestor.ParentNode
    }
    return $false
}

function Convert-HexToRgbLong {
    # #RRGGBB -> COM OLE COLOR (BGR order) shared by the brand and
    # highlight-box stylers.
    param([Parameter(Mandatory = $true)][string]$ColorSpec)
    $digits = $ColorSpec.TrimStart('#')
    if ($digits -notmatch '^[0-9A-Fa-f]{6}$') { throw "Invalid colour spec: $ColorSpec" }
    return ([Convert]::ToInt32($digits.Substring(0, 2), 16) +
        ([Convert]::ToInt32($digits.Substring(2, 2), 16) -shl 8) +
        ([Convert]::ToInt32($digits.Substring(4, 2), 16) -shl 16))
}

function Get-NormalizedFormulaText {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    return (($Text -replace '\s+', '') -replace '＝', '=').Trim()
}

function Get-PhysicsTokenRole {
    # Single source of truth for formula token classification (tokenizer §4.1
    # roles). The parser's Get-FormulaTokenRole wrapper (PhysicsPpt.Formula.ps1)
    # and the toolkit gate both delegate here; the unit and operator tables
    # below must not be forked.
    param([string]$Token)
    if ($Token -cmatch '^[0-9]+(?:\.[0-9]+)?$') { return 'Number' }
    if ($Token -cmatch '^[\u3400-\u9FFF]$') { return 'Chinese' }
    if ($Token -cmatch '^[A-Za-z]+$' -or $Token -cmatch '^[\u0370-\u03FF]$') {
        # Unit table is evidence-based and deliberately minimal: a token here
        # renders upright everywhere, so it must never collide with a quantity
        # symbol in the in-registry whitelist targets. Excluded by evidence:
        # 'V' (volume in ρ=m/V), 's' (path in v=s/t), 't' (time in t=W/P),
        # 'g' (gravity in G=mg), 'm' (mass everywhere), 'cm' (the c·m product
        # in Q=cmΔt), 'F'/'S' (force/area in p=F/S).
        if ($Token -in @('J', 'kg', 'Pa', 'N', 'W', 'Hz', '℃', 'Ω', 'A')) { return 'Unit' }
        return 'Variable'
    }
    if ($Token -in @('+', '-', '−', '×', '·', '⋅', '∙', '*', '=', ',', '.', '(', ')', '<', '>', '≤', '≥', '\/')) { return 'Operator' }
    return 'Text'
}

function Get-FormulaDetailValue {
    param([string]$Details, [string]$Key)
    if ([string]::IsNullOrWhiteSpace($Details)) { return '' }
    $pattern = '(?:^|;\s*)' + [regex]::Escape($Key) + '=(.*?)(?=;\s*\w+=|$)'
    $match = [regex]::Match($Details, $pattern)
    if (-not $match.Success) { return '' }
    return $match.Groups[1].Value.Trim()
}

function Get-FormulaRuleValue {
    param($Rule, [string]$Name, [string]$Default = '')
    if ($null -eq $Rule) { return $Default }
    $property = $Rule.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    return [string]$property.Value
}

function Get-PhysicsPptFormulaWhitelist {
    <#
      Load the configured formula whitelist from the repo style config.
      Write-back scripts must re-validate every candidate against this at
      apply time; an empty result means nothing may be written.
    #>
    $configPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'config\physics-ppt-style.config.json'
    if (-not (Test-Path -LiteralPath $configPath)) {
        Write-Warning "Formula whitelist config not found: $configPath"
        return @()
    }
    try {
        $config = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($null -eq $config.formulaWhitelist) { return @() }
        return @($config.formulaWhitelist)
    } catch {
        Write-Warning "Formula config could not be loaded: $($_.Exception.Message)"
        return @()
    }
}

# Case-sensitive regexes for whitelist patterns, compiled once per pattern.
# The .NET static regex cache holds only 15 entries while the sanctioned
# whitelist carries 53 rules, so -cmatch re-parsed most patterns on every
# candidate; [regex]::new() with default options is the same engine -cmatch
# uses (case-sensitive, RegexOptions.None), just without the cache thrash.
$script:CaseSensitiveRegexCache = @{}

function Get-CachedCaseSensitiveRegex {
    param([string]$Pattern)

    if ([string]::IsNullOrWhiteSpace($Pattern)) { return $null }
    $compiled = $script:CaseSensitiveRegexCache[$Pattern]
    if ($null -eq $compiled) {
        try {
            $compiled = [regex]::new($Pattern)
        } catch {
            $compiled = $false
        }
        $script:CaseSensitiveRegexCache[$Pattern] = $compiled
    }
    if ($compiled -is [regex]) { return $compiled }
    return $null
}

function Test-FormulaWhitelistMatch {
    <#
      Case-sensitive whitelist resolution. Physics formulas carry meaning in
      letter case (P=W/t is power, p=F/S is pressure), so this must never use
      PowerShell's case-insensitive -match. Returns the matched rule or $null.
    #>
    param(
        [string]$Text,
        [AllowNull()]
        [object[]]$Whitelist
    )
    $normalized = Get-NormalizedFormulaText -Text $Text
    if ([string]::IsNullOrWhiteSpace($normalized)) { return $null }
    if ($null -eq $Whitelist -or @($Whitelist).Count -eq 0) { return $null }
    foreach ($rule in @($Whitelist)) {
        $pattern = Get-FormulaRuleValue -Rule $rule -Name 'sourcePattern'
        if ([string]::IsNullOrWhiteSpace($pattern)) { continue }
        $regex = Get-CachedCaseSensitiveRegex -Pattern $pattern
        if ($null -eq $regex) {
            Write-Warning "Invalid formula whitelist pattern skipped: $pattern"
            continue
        }
        if ($regex.IsMatch($normalized)) { return $rule }
    }
    return $null
}

function Release-ComObjectSafe {
    param($ComObject)
    if ($null -eq $ComObject) { return }
    try {
        if ([System.Runtime.InteropServices.Marshal]::IsComObject($ComObject)) {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject) | Out-Null
        }
    } catch {
        # Cleanup must not hide the processing error that led to this boundary.
    }
}

function Get-ComFailureCategory {
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)
    $exception = $ErrorRecord.Exception
    $hresult = if ($null -ne $exception) { $exception.HResult } else { 0 }

    switch ($hresult) {
        -2147418111 { return 'PowerPointBusyOrRejectedCall' } # 0x80010001 RPC_E_CALL_REJECTED
        -2147417846 { return 'PowerPointBusyOrRejectedCall' } # 0x8001010A RPC_E_SERVERCALL_RETRYLATER
        -2146822854 { return 'PowerPointBusyOrRejectedCall' } # 0x800AC472 VBA_E_IGNORE
        -2147024864 { return 'FileInUseOrSharingViolation' } # 0x80070020
        -2147221164 { return 'PowerPointComNotRegistered' }  # 0x80040154
        -2147287038 { return 'FileNotFoundOrUnavailable' }   # 0x80030002
        -2147417842 { return 'PowerPointDisconnected' }      # 0x80010108 RPC_E_DISCONNECTED
        -2147023174 { return 'PowerPointDisconnected' }      # 0x800706BA RPC_S_SERVER_UNAVAILABLE
        -2147023179 { return 'PowerPointDisconnected' }      # 0x800706B5 RPC_S_UNKNOWN_IF (instance teardown transient)
        -2147023170 { return 'PowerPointDisconnected' }      # 0x800706BE RPC_S_CALL_FAILED
        default {
            if ($null -ne $exception -and $exception.Message -match 'PowerPoint|COM|RPC|rejected|busy') {
                return 'PowerPointComFailure'
            }
            return 'UnhandledFailure'
        }
    }
}

function Format-ComFailureDetails {
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)
    $category = Get-ComFailureCategory -ErrorRecord $ErrorRecord
    $hresult = if ($null -ne $ErrorRecord.Exception) { ('0x{0:X8}' -f ($ErrorRecord.Exception.HResult -band 0xFFFFFFFF)) } else { 'n/a' }
    return "$category [$hresult]: $($ErrorRecord.Exception.Message)"
}

function Test-IsRetryablePresentationFailure {
    param(
        [string]$Category,
        [string]$Message
    )

    if ($Category -in @('PowerPointBusyOrRejectedCall', 'PowerPointComFailure', 'FileInUseOrSharingViolation')) {
        return $true
    }

    # A dead PowerPoint RPC channel is "retryable" only in the sense that the
    # caller must recreate the application object; one immediate retry keeps
    # the failure visible while giving transient teardowns a chance to clear.
    if ($Category -eq 'PowerPointDisconnected') {
        return $true
    }

    # zh-CN hosts localize both the COM message and the PowerShell null-
    # expression error, so match the localized phrasing as well.
    if ($Category -eq 'UnhandledFailure' -and $Message -match 'null-valued expression|RPC|COM|PowerPoint|busy|rejected|不能对值为 Null|消息筛选器|正在使用') {
        return $true
    }

    return $false
}

function Invoke-WithComRetry {
    <#
      Retry wrapper for Office COM operations that fail transiently while
      another automation instance is starting or releasing (RPC_E_CALL_REJECTED
      0x80010001, RPC_E_SERVERCALL_RETRYLATER 0x8001010A, VBA_E_IGNORE
      0x800AC472), when the target file is briefly locked (0x80070020), or
      when the PowerPoint RPC channel just died (0x80010108/0x800706BA/
      0x800706BE — retry once, then recreate the application object).
      MaxRetries is the total number of attempts.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [scriptblock]$Action,
        [ValidateRange(1, 10)]
        [int]$MaxRetries = 3,
        [int]$DelayMs = 500
    )
    $lastError = $null
    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        try {
            return & $Action
        } catch {
            $lastError = $_
            $category = Get-ComFailureCategory -ErrorRecord $_
            $message = if ($null -ne $_.Exception) { $_.Exception.Message } else { '' }
            if ($attempt -ge $MaxRetries -or -not (Test-IsRetryablePresentationFailure -Category $category -Message $message)) {
                throw
            }
            Start-Sleep -Milliseconds $DelayMs
        }
    }
    throw $lastError
}

function Get-PowerShellHostInfo {
    <#
      Resolve the host used for child PowerShell processes.  PowerShell 7 is
      the primary runtime; Windows PowerShell 5.1 is retained only as an
      explicit compatibility fallback for older managed desktops.
    #>
    $pwshCommand = Get-Command -Name 'pwsh.exe' -CommandType Application -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($null -eq $pwshCommand) {
        $pwshCommand = Get-Command -Name 'pwsh' -CommandType Application -ErrorAction SilentlyContinue |
            Select-Object -First 1
    }
    if ($null -ne $pwshCommand) {
        $path = [string]$pwshCommand.Source
        if ($pwshCommand.PSObject.Properties['Path'] -and -not [string]::IsNullOrWhiteSpace([string]$pwshCommand.Path)) {
            $path = [string]$pwshCommand.Path
        }
        if (-not [string]::IsNullOrWhiteSpace($path)) {
            return [pscustomobject]@{
                Path = $path
                Name = 'PowerShell 7'
                IsPrimary = $true
            }
        }
    }

    $legacyCommand = Get-Command -Name 'powershell.exe' -CommandType Application -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($null -ne $legacyCommand) {
        $path = [string]$legacyCommand.Source
        if ($legacyCommand.PSObject.Properties['Path'] -and -not [string]::IsNullOrWhiteSpace([string]$legacyCommand.Path)) {
            $path = [string]$legacyCommand.Path
        }
        if (-not [string]::IsNullOrWhiteSpace($path)) {
            return [pscustomobject]@{
                Path = $path
                Name = 'Windows PowerShell 5.1 (fallback)'
                IsPrimary = $false
            }
        }
    }

    return $null
}

function Resolve-PowerShellHost {
    <#
      Return an executable path for a child PowerShell process.  The fallback
      is deliberately kept here, at one boundary, so all callers use the same
      PS7-first policy and no worker silently regresses to powershell.exe.
    #>
    $hostInfo = Get-PowerShellHostInfo
    if ($null -eq $hostInfo) {
        throw "No PowerShell host was found. Install PowerShell 7 (pwsh) or enable the Windows PowerShell 5.1 compatibility host."
    }
    return [string]$hostInfo.Path
}

function Get-DotNetCommandCandidates {
    # Shared dotnet resolution order for the validator gate (Assert-Toolchain)
    # and the workflow formula stage: per-user install first, then PATH, deduped.
    $candidates = New-Object System.Collections.Generic.List[string]
    $userDotnet = Join-Path $env:USERPROFILE '.dotnet\dotnet.exe'
    if (Test-Path -LiteralPath $userDotnet) { $candidates.Add($userDotnet) | Out-Null }

    $pathDotnet = Get-Command dotnet -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($null -ne $pathDotnet) {
        $dotnetPath = if (-not [string]::IsNullOrWhiteSpace([string]$pathDotnet.Source)) { [string]$pathDotnet.Source } else { [string]$pathDotnet.Path }
        if (-not [string]::IsNullOrWhiteSpace($dotnetPath) -and $dotnetPath -notin $candidates) {
            $candidates.Add($dotnetPath) | Out-Null
        }
    }
    return $candidates.ToArray()
}

function Invoke-NativeCommandWithEapGuard {
    # Lowered EAP around native calls: on Windows PowerShell 5.1, stderr from
    # `2>&1` would otherwise become a terminating NativeCommandError before
    # $LASTEXITCODE could be judged. The output is wrapped in a one-element
    # array so single-line output is not unrolled by the pipeline.
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [string[]]$Arguments
    )
    $previousEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        return ,(& $FilePath @Arguments 2>&1)
    } finally {
        $ErrorActionPreference = $previousEap
    }
}

function New-PowerPointApplication {
    <#
      Start PowerPoint for automation without showing an interactive window.
      Callers can still explicitly open the generated result after the workflow
      completes when a human review is wanted.  DisplayAlerts=1 is the
      PowerPoint ppAlertsNone value; the guarded assignment keeps compatibility
      with installations that expose a reduced COM surface.
    #>
    param([switch]$Visible)

    $application = New-Object -ComObject PowerPoint.Application
    # Attached-busy contract (2026-11-06 user report: decks the user had open
    # were hidden/parked by automation). COM activation attaches to the user's
    # running instance; when it holds open presentations or protected-view
    # decks, the automation must not touch window state, position, or
    # visibility at all — the user keeps their exact window layout. Only a
    # FRESH automation-only instance is hidden/minimized/offscreen-parked.
    # User-session refusal (2026-11-09 user report: an automation batch
    # sharing the interactively used instance kept flashing the taskbar and
    # the decks the user was editing ended up closed). Preserving window
    # state is not enough: a VISIBLE instance is a human session by
    # definition, and every Open/Close below would still flash their taskbar
    # and run inside their process. Fail loud instead — the chain stages each
    # quit their own instance before returning, so any pre-existing instance
    # with a visible window or open decks belongs to the user. Hidden
    # zero-deck leftovers stay adoptable (previous automation runs leave
    # exactly that behind), which keeps crash recovery self-healing.
    $preExistingPowerPoint = @((Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)).Count -gt 0
    if ($preExistingPowerPoint) {
        $guardVisible = $false
        $guardBusy = $false
        try { $guardVisible = ([int]$application.Visible -ne 0) } catch { }
        # COM transient rejects (RPC_E_CALL_REJECTED family) on Presentations/
        # ProtectedViewWindows reads must NOT count as busy: right after a large
        # deck closes, the activation re-entering during PowerPoint's teardown
        # window can reject the count probe while the instance is actually
        # empty and hidden (18.2 v8 five-run evidence: size-fit passed on its
        # 3rd internal retry, final-pdf failed all 3 — pure timing). Fail-closed
        # on probe errors turned those transient rejects into session-refusals.
        # The retry below re-probes; a genuinely busy user session stays busy
        # on every probe and still refuses, so fail-closed is only needed when
        # the probes persistently fail, not on a single rejection.
        $probeErrors = 0
        for ($guardProbe = 1; $guardProbe -le 5; $guardProbe++) {
            $probeRejected = $false
            $probeBusy = $false
            try { $probeBusy = ($application.Presentations.Count -gt 0 -or $application.ProtectedViewWindows.Count -gt 0) } catch { $probeRejected = $true }
            if ($probeRejected) {
                $probeErrors++
                Start-Sleep -Milliseconds 800
                continue
            }
            $guardBusy = $probeBusy
            $probeErrors = 0
            break
        }
        if ($probeErrors -gt 0) { $guardBusy = $true }
        if ($guardVisible -or $guardBusy) {
            # A visible instance holding ZERO decks is never a user session
            # (a human session by definition has an open deck — that is the
            # guard's own busy evidence line). It is this or a prior
            # automation run's leftover whose Quit() teardown is still in
            # flight (race probe: the dying process lingers seconds with
            # Visible left non-zero). Reclaim it: graceful quit + bounded
            # teardown wait, then re-probe. A instance with decks/PVW still
            # refuses untouched, so the user-session contract is unchanged.
            if (-not $guardBusy) {
                try { $application.Quit() | Out-Null } catch { }
                $teardownDeadline = (Get-Date).AddSeconds(25)
                while ((Get-Date) -lt $teardownDeadline) {
                    if (@((Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)).Count -eq 0) { break }
                    Start-Sleep -Milliseconds 500
                }
                Release-ComObjectSafe -ComObject $application
                $retryApplication = $null
                $reclaimed = $false
                try {
                    $retryApplication = New-Object -ComObject PowerPoint.Application
                    $retryVisible = $true
                    try { $retryVisible = ([int]$retryApplication.Visible -ne 0) } catch { }
                    $retryBusy = $false
                    try { $retryBusy = ($retryApplication.Presentations.Count -gt 0 -or $retryApplication.ProtectedViewWindows.Count -gt 0) } catch { $retryBusy = $true }
                    $reclaimed = (-not $retryVisible -and -not $retryBusy)
                    if ($reclaimed) { return $retryApplication }
                } catch { }
                if ($null -ne $retryApplication) {
                    Release-ComObjectSafe -ComObject $retryApplication
                }
            }
            $evidenceVisible = ''
            try { $evidenceVisible = [string][int]$application.Visible } catch { $evidenceVisible = 'unreadable' }
            $evidenceDecks = ''
            try { $evidenceDecks = [string]$application.Presentations.Count } catch { $evidenceDecks = 'unreadable' }
            $evidencePvw = ''
            try { $evidencePvw = [string]$application.ProtectedViewWindows.Count } catch { $evidencePvw = 'unreadable' }
            Release-ComObjectSafe -ComObject $application
            throw ('PowerPoint is currently in use (a visible window or open presentations already exist). Close PowerPoint and rerun, or wait until editing is done: automation must not share an interactive session. [guard evidence: Visible={0}; Presentations={1}; ProtectedViewWindows={2}; probeErrors={3}; zeroDeckReclaim={4}]' -f $evidenceVisible, $evidenceDecks, $evidencePvw, $probeErrors, $reclaimed)
        }
    }
    $attachedBusy = $true
    try { $attachedBusy = ($application.Presentations.Count -gt 0 -or $application.ProtectedViewWindows.Count -gt 0) } catch { }
    if (-not $attachedBusy) {
        # PowerPoint's standard window layer may reject Visible=0 while it is
        # held in another process context. Preserve the hidden-window contract
        # on supported hosts; minimize+offscreen placement is a deterministic
        # fallback for the same freshly activated automation instance.
        try { $application.Visible = $(if ($Visible) { -1 } else { 0 }) } catch {
            if (-not $Visible) {
                try {
                    $application.Visible = -1
                    $application.WindowState = 2
                    $application.Left = -32000
                    $application.Top = -32000
                } catch {
                    # A host that exposes neither window state nor placement
                    # still gets a reported downstream COM failure, never an
                    # assertion that hidden operation succeeded.
                    try { $application.DisplayAlerts = 1 } catch { }
                }
            }
        }
        if (-not $Visible) {
            # Belt-and-braces silent run for the automation-owned instance:
            # minimized (taskbar only) and parked offscreen.
            try { $application.WindowState = 2 } catch { }
            try { $application.Left = -32000; $application.Top = -32000 } catch { }
            try { $application.DisplayAlerts = 1 } catch { }
        }
    }
    return $application
}

function Stop-PowerPointApplicationIfIdle {
    param($Application, [long]$ApplicationHandle = 0)
    if ($null -eq $Application) { return }
    # COM activation can return the user's running instance. Unknown counts
    # also fail closed; never close presentations owned by another caller.
    try {
        if ($Application.Presentations.Count -eq 0 -and $Application.ProtectedViewWindows.Count -eq 0) {
            $Application.Quit() | Out-Null
            # Quit() is asynchronous: the exiting process lingers for seconds and
            # a back-to-back New-PowerPointApplication re-attaches to the dying
            # instance (Visible left non-zero), which the user-session guard then
            # correctly refuses — an automation self-race, not a user session
            # (18.2 v8 final-pdf retry, race probe reproduced). Wait the process
            # out so the next activation sees a clean slate. The handle bound is
            # best-effort: a timeout just proceeds, the guard still fails loud.
            $deadline = (Get-Date).AddSeconds(20)
            while ((Get-Date) -lt $deadline) {
                if (@((Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)).Count -eq 0) { break }
                Start-Sleep -Milliseconds 500
            }
        }
    } catch { }
}

function Restart-PowerPointApplicationInternal {
    <#
      Tear down a (possibly wedged) PowerPoint automation instance, wait out
      the async teardown that keeps package handles alive for minutes, and
      start a fresh one. Callers wrap this in their own thin function to bind
      their own retry-delay parameter.
    #>
    param($Current, [int]$DelayMs = 2000)

    if ($null -ne $Current) {
        if ($Current.Presentations.Count -gt 0 -or $Current.ProtectedViewWindows.Count -gt 0) {
            throw 'Cannot restart PowerPoint while presentations remain open. Close only the automation-owned presentation before retrying.'
        }
        Stop-PowerPointApplicationIfIdle -Application $Current
        Release-ComObjectSafe -ComObject $Current
    }

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    if ($DelayMs -gt 0) { Start-Sleep -Milliseconds $DelayMs }

    return (New-PowerPointApplication)
}

function Convert-ToSafeFormulaPathSegment {
    param([string]$Name)
    $safe = [string]$Name
    foreach ($character in [System.IO.Path]::GetInvalidFileNameChars()) {
        $safe = $safe.Replace([string]$character, '_')
    }
    $safe = $safe -replace '\s+', '_'
    $safe = $safe -replace '[^\p{L}\p{Nd}_-]+', '_'
    $safe = $safe.Trim('_')
    if ([string]::IsNullOrWhiteSpace($safe)) { return 'formula' }
    return $safe
}

function Get-BasicImageInfo {
    param([string]$Path)
    Add-Type -AssemblyName System.Drawing
    $image = $null
    try {
        $image = [System.Drawing.Image]::FromFile($Path)
        return [pscustomobject]@{
            Width = [int]$image.Width
            Height = [int]$image.Height
            Bytes = [int64](Get-Item -LiteralPath $Path).Length
        }
    } finally {
        if ($null -ne $image) { $image.Dispose() }
    }
}

function Get-ShapeTextCom {
    # COM shape text via TextFrame2. The XML-level counterpart
    # (Get-ShapeTextXml in Apply-FormulaOmmlWhitelist.ps1) reads a:t nodes
    # instead; the two are deliberately distinct — never merge them.
    param($Shape)
    try {
        if ($null -ne $Shape.TextFrame2 -and $Shape.TextFrame2.HasText -eq -1) {
            return [string]$Shape.TextFrame2.TextRange.Text
        }
    } catch { }
    return ''
}

function Get-ShapeName {
    param($Shape)
    try {
        if ($null -ne $Shape -and -not [string]::IsNullOrWhiteSpace([string]$Shape.Name)) {
            return [string]$Shape.Name
        }
    } catch { }
    return '(unknown)'
}

# Positive Test-UsablePageImage results, keyed by content identity
# (path|size|UTC write time); rewritten files invalidate their own entry.
$script:UsablePageImageCache = @{}

function Test-UsablePageImage {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    try {
        $item = Get-Item -LiteralPath $Path -ErrorAction Stop
    } catch {
        return $false
    }
    if ($item.PSIsContainer) { return $false }
    # The same exported image set is validated several times per file (cache
    # reuse checks and manifest validation); a full decode per check is wasted
    # work. Only usable results are cached so a transient decode failure (e.g.
    # a lock during export) is retried on the next call.
    $key = '{0}|{1}|{2}' -f $item.FullName.ToLowerInvariant(), $item.Length, $item.LastWriteTimeUtc.Ticks
    $cached = $script:UsablePageImageCache[$key]
    if ($null -ne $cached) { return [bool]$cached }
    try {
        if ($item.Length -le 0) { return $false }
        $info = Get-BasicImageInfo -Path $Path
        $usable = ($info.Width -gt 0 -and $info.Height -gt 0)
    } catch {
        return $false
    }
    if ($usable) { $script:UsablePageImageCache[$key] = $true }
    return $usable
}

function Test-PageImageSet {
    # Strict page-N.png completeness check: exactly one usable image per slide
    # number 1..ExpectedCount. Guards reuse caches and review packets.
    param([string]$ImageDir, [int]$ExpectedCount)

    if ($ExpectedCount -le 0 -or [string]::IsNullOrWhiteSpace($ImageDir) -or -not (Test-Path -LiteralPath $ImageDir -PathType Container)) { return $false }
    $files = @(Get-ChildItem -LiteralPath $ImageDir -Filter '*.png' -File)
    $numbers = New-Object System.Collections.Generic.List[int]
    foreach ($file in $files) {
        if ($file.BaseName -notmatch '^page-(\d+)$') { return $false }
        if (-not (Test-UsablePageImage -Path $file.FullName)) { return $false }
        $numbers.Add([int]$Matches[1]) | Out-Null
    }
    # The exact 1..ExpectedCount comparison below already rejects duplicates
    # and gaps, so no separate uniqueness pass is needed.
    if ($numbers.Count -ne $ExpectedCount) { return $false }
    $numbers = @($numbers | Sort-Object)
    return (($numbers | ForEach-Object { [string]$_ }) -join ',') -eq ((1..$ExpectedCount) -join ',')
}

function Initialize-SystemDrawing {
    # Add-Type re-resolves the assembly on every call; hot image-metric paths
    # call this instead so the resolution cost is paid once per process.
    if (-not ('System.Drawing.Bitmap' -as [type])) { Add-Type -AssemblyName System.Drawing }
}

function Copy-BitmapPixelsToBytes {
    # One LockBits + Marshal.Copy replaces tens of thousands of GetPixel calls
    # (each of which natively locks/unlocks the bitmap). Format32bppArgb keeps
    # the per-pixel byte order B,G,R,A identical to what GetPixel reported, so
    # callers preserve bit-identical metrics.
    param([System.Drawing.Bitmap]$Bitmap)

    $rect = New-Object System.Drawing.Rectangle 0, 0, $Bitmap.Width, $Bitmap.Height
    $data = $Bitmap.LockBits($rect, [System.Drawing.Imaging.ImageLockMode]::ReadOnly, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    try {
        $bytes = New-Object byte[] ($data.Stride * $Bitmap.Height)
        [System.Runtime.InteropServices.Marshal]::Copy($data.Scan0, $bytes, 0, $bytes.Length)
        return [pscustomobject]@{ Bytes = $bytes; Stride = $data.Stride }
    } finally {
        $Bitmap.UnlockBits($data)
    }
}

function Get-ImageDeltaPercent {
    <#
      Single shared metric for before/after page-image deltas. The thumbnail
      resolution must stay identical everywhere this is used (the visual
      confirmation gate compares against MaxAllowedVisualDeltaPercent with the
      same resolution), so scripts must consume this helper instead of keeping
      private copies.
    #>
    param(
        [string]$BeforePath,
        [string]$AfterPath
    )

    if ([string]::IsNullOrWhiteSpace($BeforePath) -or [string]::IsNullOrWhiteSpace($AfterPath)) { return $null }
    if (-not (Test-Path -LiteralPath $BeforePath) -or -not (Test-Path -LiteralPath $AfterPath)) { return $null }

    Initialize-SystemDrawing
    $before = $null
    $after = $null
    $beforeThumb = $null
    $afterThumb = $null
    try {
        $before = [System.Drawing.Image]::FromFile($BeforePath)
        $after = [System.Drawing.Image]::FromFile($AfterPath)
        $width = 160
        $height = 90
        $beforeThumb = New-Object System.Drawing.Bitmap $before, $width, $height
        $afterThumb = New-Object System.Drawing.Bitmap $after, $width, $height
        $beforePixels = Copy-BitmapPixelsToBytes -Bitmap $beforeThumb
        $afterPixels = Copy-BitmapPixelsToBytes -Bitmap $afterThumb
        $beforeBytes = $beforePixels.Bytes
        $afterBytes = $afterPixels.Bytes
        [double]$sum = 0
        for ($y = 0; $y -lt $height; $y++) {
            $rowBase = $y * $beforePixels.Stride
            for ($x = 0; $x -lt $width; $x++) {
                $offset = $rowBase + ($x * 4)
                $sum += ([Math]::Abs([int]$beforeBytes[$offset + 2] - [int]$afterBytes[$offset + 2]) + [Math]::Abs([int]$beforeBytes[$offset + 1] - [int]$afterBytes[$offset + 1]) + [Math]::Abs([int]$beforeBytes[$offset] - [int]$afterBytes[$offset])) / (3 * 255)
            }
        }
        return [Math]::Round(($sum / ($width * $height)) * 100, 2)
    } catch {
        return $null
    } finally {
        if ($null -ne $afterThumb) { $afterThumb.Dispose() }
        if ($null -ne $beforeThumb) { $beforeThumb.Dispose() }
        if ($null -ne $after) { $after.Dispose() }
        if ($null -ne $before) { $before.Dispose() }
    }
}

function Get-ImageWhitePercent {
    param([string]$ImagePath)

    if ([string]::IsNullOrWhiteSpace($ImagePath) -or -not (Test-Path -LiteralPath $ImagePath)) { return $null }

    Initialize-SystemDrawing
    $image = $null
    $thumb = $null
    try {
        $image = [System.Drawing.Image]::FromFile($ImagePath)
        $width = 160
        $height = 90
        $thumb = New-Object System.Drawing.Bitmap $image, $width, $height
        $pixels = Copy-BitmapPixelsToBytes -Bitmap $thumb
        $bytes = $pixels.Bytes
        $white = 0
        for ($y = 0; $y -lt $height; $y++) {
            $rowBase = $y * $pixels.Stride
            for ($x = 0; $x -lt $width; $x++) {
                $offset = $rowBase + ($x * 4)
                if ($bytes[$offset + 2] -ge 245 -and $bytes[$offset + 1] -ge 245 -and $bytes[$offset] -ge 245) { $white++ }
            }
        }
        return [Math]::Round(($white / ($width * $height)) * 100, 2)
    } catch {
        return $null
    } finally {
        if ($null -ne $thumb) { $thumb.Dispose() }
        if ($null -ne $image) { $image.Dispose() }
    }
}

function Get-PresentationFiles {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [string]$Pattern = '*.ppt*',
        [switch]$Recurse,
        [string[]]$SupportedExtensions = @('.pptx'),
        [string[]]$ExcludedRoots = @()
    )

    if (-not (Test-Path -LiteralPath $Path)) { throw "InputPath not found: $Path" }
    $item = Get-Item -LiteralPath $Path
    $extensions = @($SupportedExtensions | ForEach-Object { ([string]$_).ToLowerInvariant() })

    if (-not $item.PSIsContainer) {
        if ($item.Extension.ToLowerInvariant() -notin $extensions) {
            throw "Unsupported presentation extension: $($item.FullName)"
        }
        return @($item)
    }

    $rootFull = [System.IO.Path]::GetFullPath($item.FullName)
    $excludedFull = @(
        $ExcludedRoots |
            Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
            ForEach-Object { [System.IO.Path]::GetFullPath([string]$_) }
    )
    $options = @{ LiteralPath = $rootFull; Filter = $Pattern; File = $true }
    if ($Recurse) { $options.Recurse = $true }

    return @(
        Get-ChildItem @options |
            Where-Object {
                $candidate = $_
                if ($candidate.Name -like '~$*' -or $candidate.Extension.ToLowerInvariant() -notin $extensions) {
                    return $false
                }
                foreach ($excludedRoot in $excludedFull) {
                    if (Test-PathInsideDirectory -ChildPath $candidate.FullName -ParentPath $excludedRoot) {
                        return $false
                    }
                }
                $relative = $candidate.FullName.Substring($rootFull.Length).TrimStart(
                    [System.IO.Path]::DirectorySeparatorChar,
                    [System.IO.Path]::AltDirectorySeparatorChar
                )
                $segments = $relative -split '[\\/]'
                for ($i = 0; $i -lt $segments.Count; $i++) {
                    $segment = $segments[$i]
                    if ($segment -match '^_physics_ppt_output_\d{8}_\d{6}$') { return $false }
                    if ($i -eq 0 -and $segment -eq 'reports') { return $false }
                }
                return $true
            } |
            Sort-Object FullName
    )
}

function Resolve-PackagePath {
    param([string]$PackagePath)

    if ([string]::IsNullOrWhiteSpace($PackagePath)) { return '' }
    $normalized = $PackagePath -replace '\\', '/'
    if ($normalized -match '^[A-Za-z][A-Za-z0-9+.-]*:') { return '' }
    $normalized = $normalized.TrimStart('/')

    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($part in ($normalized -split '/')) {
        if ([string]::IsNullOrWhiteSpace($part) -or $part -eq '.') { continue }
        if ($part -eq '..') {
            if ($parts.Count -eq 0) { return '' }
            $parts.RemoveAt($parts.Count - 1)
            continue
        }
        $parts.Add($part) | Out-Null
    }
    return ($parts -join '/')
}

function Resolve-PackageTarget {
    param(
        [string]$SourcePart,
        [string]$Target
    )

    if ([string]::IsNullOrWhiteSpace($Target)) { return '' }
    $targetPath = $Target -replace '\\', '/'
    if ($targetPath -match '^[A-Za-z][A-Za-z0-9+.-]*:') { return '' }

    if ($targetPath.StartsWith('/')) {
        $combined = $targetPath.TrimStart('/')
    } else {
        $sourceDir = ''
        $lastSlash = $SourcePart.LastIndexOf('/')
        if ($lastSlash -ge 0) { $sourceDir = $SourcePart.Substring(0, $lastSlash) }
        $combined = if ([string]::IsNullOrWhiteSpace($sourceDir)) { $targetPath } else { "$sourceDir/$targetPath" }
    }

    return Resolve-PackagePath -PackagePath $combined
}

function Get-CanonicalDeckStem {
    # Strip workflow stage suffixes (.normalized/.brand/.callout) from a deck
    # file name, repeatedly, so compound lineage names (X.brand.callout) and
    # re-run inputs resolve to the clean <deck> stem. Deliveries must keep the
    # reports/<deck>_v<N> convention: a letter directly before _v<N> is a
    # layout-gate violation, which a half-stripped stem would produce.
    param([Parameter(Mandatory = $true)][string]$FileName)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
    $changed = $true
    while ($changed) {
        $changed = $false
        foreach ($stageSuffix in @('.normalized', '.brand', '.callout')) {
            if ($stem.EndsWith($stageSuffix)) {
                $stem = $stem.Substring(0, $stem.Length - $stageSuffix.Length)
                $changed = $true
            }
        }
    }
    return $stem
}

function Get-ManifestRelativePathOrThrow {
    # .NET Framework (the Windows PowerShell 5.1 fallback host) has no
    # Path.GetRelativePath / IsPathFullyQualified, so evidence manifests must
    # compute the relative form with segment prefix logic. Matches the
    # GetRelativePath contract for same-volume paths (including ..\ walk-up
    # out of the base); a different volume refuses to become relative.
    param(
        [Parameter(Mandatory = $true)][string]$BaseDirectory,
        [Parameter(Mandatory = $true)][string]$TargetPath
    )
    $base = [System.IO.Path]::GetFullPath($BaseDirectory).TrimEnd('\')
    $full = [System.IO.Path]::GetFullPath($TargetPath).TrimEnd('\')
    $baseSegments = @($base -split '\\')
    $fullSegments = @($full -split '\\')
    if (-not $baseSegments[0].Equals($fullSegments[0], [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Evidence path is on another volume and cannot be made manifest-relative: base=$base target=$full"
    }
    $common = 0
    while ($common -lt $baseSegments.Count -and $common -lt $fullSegments.Count -and
        $baseSegments[$common].Equals($fullSegments[$common], [System.StringComparison]::OrdinalIgnoreCase)) {
        $common++
    }
    $parts = @()
    for ($up = $common; $up -lt $baseSegments.Count; $up++) { $parts += '..' }
    for ($down = $common; $down -lt $fullSegments.Count; $down++) { $parts += $fullSegments[$down] }
    if ($parts.Count -eq 0) { return '.' }
    return ($parts -join '/')
}

function Test-StageWordVersionSuffixName {
    # Shared reports/ layout predicate: a stage word directly before _v<N>
    # (normalized_v1, brand_v2, __pptx_v1) is the legacy dotted-naming
    # fingerprint the layout gate rejects. Delivery-root naming applies the
    # same rule at creation time, so a bad input stem fails here with the
    # remedy named instead of silently producing a directory the gate later
    # flags (a directory input named "PPTX" used to yield PPTX_v1).
    param([Parameter(Mandatory = $true)][string]$Name)
    return ($Name -match '(^|[^A-Za-z0-9])(normalized|brand|callout|highlight|pptx)_v\d+$')
}

function New-VersionedDeliveryRoot {
    # Atomic claim of <root>/<stem>_v<N>: the highest _vN is the newest
    # generation, and the directory creation itself is the claim under normal
    # Windows filesystem semantics — a concurrent winner causes a re-scan
    # retry. Callers either pass -InputItem (stem = file stem / directory
    # name) or an already suffix-stripped -Stem plus -ReportsRoot.
    param(
        [System.IO.FileSystemInfo]$InputItem,
        [string]$Stem = '',
        [string]$ReportsRoot = ''
    )
    if ([string]::IsNullOrWhiteSpace($Stem)) {
        if ($null -eq $InputItem) { throw 'New-VersionedDeliveryRoot requires -InputItem or -Stem.' }
        $Stem = if ($InputItem.PSIsContainer) { $InputItem.Name } else { [System.IO.Path]::GetFileNameWithoutExtension($InputItem.Name) }
    }
    if (Test-StageWordVersionSuffixName -Name ('{0}_v1' -f $Stem)) {
        throw ("Delivery stem '{0}' would produce a versioned directory the reports/ layout gate rejects (stage word directly before _v<N>). Run the workflow per deck file, or pass -OutputRoot outside reports/." -f $Stem)
    }
    if ([string]::IsNullOrWhiteSpace($ReportsRoot)) { $ReportsRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'reports' }
    if (-not (Test-Path -LiteralPath $ReportsRoot)) { New-Item -ItemType Directory -Path $ReportsRoot -Force | Out-Null }
    for ($attempt = 0; $attempt -lt 100; $attempt++) {
        $maxVersion = if (Test-Path -LiteralPath (Join-Path $ReportsRoot $Stem)) { 1 } else { 0 }
        foreach ($dir in @(Get-ChildItem -LiteralPath $ReportsRoot -Directory -ErrorAction SilentlyContinue)) {
            if ($dir.Name -match ('^' + [regex]::Escape($Stem) + '_v(\d+)$')) {
                $maxVersion = [Math]::Max($maxVersion, [int]$Matches[1])
            }
        }
        $candidate = Join-Path $ReportsRoot ('{0}_v{1}' -f $Stem, ($maxVersion + 1))
        try {
            New-Item -ItemType Directory -Path $candidate -ErrorAction Stop | Out-Null
            return $candidate
        } catch {
            if (-not (Test-Path -LiteralPath $candidate -PathType Container)) { throw }
        }
    }
    throw "Unable to claim a unique versioned delivery directory under $ReportsRoot."
}

function Convert-XmlDocumentToString {
    # Canonical part serialization shared by the PPTX write-back scripts:
    # indented, XML declaration omitted (Write-ZipEntryText decides the
    # package-level declaration policy).
    param([System.Xml.XmlDocument]$Document)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.OmitXmlDeclaration = $true
    $builder = New-Object System.Text.StringBuilder
    $writer = [System.Xml.XmlWriter]::Create($builder, $settings)
    try {
        $Document.Save($writer)
    } finally {
        if ($null -ne $writer) { $writer.Dispose() }
    }
    return $builder.ToString()
}

function Write-ZipEntryText {
    # Idempotent XML-part write: UTF-8 without BOM to match PowerPoint's own
    # output; Read-ZipEntryText detects either encoding on the read side.
    # Replace-only unless -CreateIfMissing, so a wrong entry name fails loud
    # instead of silently appending a new part.
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$EntryName,
        [string]$Text,
        [switch]$CreateIfMissing
    )
    $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes($Text)
    $entry = $Zip.GetEntry($EntryName)
    if ($null -ne $entry) {
        # Overwrite the existing entry in place (Update mode replaces the
        # content when the stream is disposed): the Delete->Create dance left
        # a window where a mid-write failure stranded the package without its
        # part (0381ac1⑦ applied the same change to the geometry heal writer;
        # this closes it for every other zip text consumer).
        $stream = $entry.Open()
        try {
            $stream.Write($bytes, 0, $bytes.Length)
            $stream.SetLength($bytes.Length)
        } finally {
            $stream.Dispose()
        }
        return
    }
    if (-not $CreateIfMissing) { throw "Zip entry not found: $EntryName" }
    $newEntry = $Zip.CreateEntry($EntryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $stream = $newEntry.Open()
    try {
        $stream.Write($bytes, 0, $bytes.Length)
    } finally {
        $stream.Dispose()
    }
}

function Get-RowValue {
    param(
        [object]$Row,
        [string]$Name,
        [object]$Default = ''
    )
    if ($null -eq $Row) { return $Default }
    $property = $Row.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    return $property.Value
}

function Get-FileSha256Hex {
    # Opens with FileShare.ReadWrite: outputs may still be held open by a live
    # PowerPoint COM session minutes after SaveAs, which Get-FileHash's
    # FileShare.Read open would refuse.
    param([Parameter(Mandatory = $true)][string]$Path)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try {
            return ([System.BitConverter]::ToString($sha.ComputeHash($stream)) -replace '-', '').ToLowerInvariant()
        } finally { $stream.Dispose() }
    } finally {
        $sha.Dispose()
    }
}

function Test-PdfPackageIntegrity {
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    $length = (Get-Item -LiteralPath $Path).Length
    if ($length -lt 20) { return $false }
    $stream = $null
    try {
        $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        $header = New-Object byte[] 5
        $headerBytesRead = $stream.Read($header, 0, 5)
        if ($headerBytesRead -ne 5 -or [Text.Encoding]::ASCII.GetString($header) -cne '%PDF-') { return $false }
        $tailStart = [Math]::Max(0, $length - 2048)
        $stream.Seek($tailStart, [IO.SeekOrigin]::Begin) | Out-Null
        $tail = New-Object byte[] ($length - $tailStart)
        $count = $stream.Read($tail, 0, $tail.Length)
        return ([Text.Encoding]::ASCII.GetString($tail, 0, $count) -match '%%EOF')
    } catch {
        return $false
    } finally {
        if ($null -ne $stream) { $stream.Dispose() }
    }
}

function Test-PptxPackageIntegrity {
    # An archive signature alone is not enough: inspect every slide part so a
    # damaged ZIP cannot be reused from a normalization cache or receipt.
    param([Parameter(Mandatory = $true)][string]$Path)
    $archive = $null
    try {
        $archive = [IO.Compression.ZipFile]::OpenRead($Path)
        $requiredParts = @($archive.GetEntry('[Content_Types].xml'), $archive.GetEntry('ppt/presentation.xml'))
        if (@($requiredParts | Where-Object { $null -eq $_ }).Count -gt 0) { return $false }
        $slideEntries = @($archive.Entries | Where-Object { $_.FullName -match '^ppt/slides/slide\d+\.xml$' })
        if ($slideEntries.Count -eq 0) { return $false }
        foreach ($entry in $slideEntries) {
        [xml]$document = Read-ZipEntryText -Zip $archive -EntryName $entry.FullName
            if ($null -eq $document.DocumentElement) { return $false }
        }
        return $true
    } catch {
        return $false
    } finally {
        if ($null -ne $archive) { $archive.Dispose() }
    }
}

function Get-TextSha256Hex {
    param([Parameter(Mandatory = $true)][string]$Text)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        return ([System.BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text))) -replace '-', '').ToLowerInvariant()
    } finally {
        $sha.Dispose()
    }
}

function Test-PathInsideDirectory {
    param(
        [string]$ChildPath,
        [string]$ParentPath
    )

    if ([string]::IsNullOrWhiteSpace($ChildPath) -or [string]::IsNullOrWhiteSpace($ParentPath)) {
        return $false
    }
    $childFull = [System.IO.Path]::GetFullPath($ChildPath).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
    $parentFull = [System.IO.Path]::GetFullPath($ParentPath).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
    if ($childFull.Equals($parentFull, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }

    $separator = [System.IO.Path]::DirectorySeparatorChar
    return $childFull.StartsWith($parentFull + $separator, [System.StringComparison]::OrdinalIgnoreCase)
}

function Resolve-ExtractedPackageFilePath {
    param(
        [string]$ExtractionRoot,
        [string]$PackagePath
    )

    $resolvedPackagePath = Resolve-PackagePath -PackagePath $PackagePath
    if ([string]::IsNullOrWhiteSpace($resolvedPackagePath)) { return '' }

    $relativePath = $resolvedPackagePath -replace '/', [System.IO.Path]::DirectorySeparatorChar
    $candidate = Join-Path $ExtractionRoot $relativePath
    if (-not (Test-PathInsideDirectory -ChildPath $candidate -ParentPath $ExtractionRoot)) { return '' }
    return [System.IO.Path]::GetFullPath($candidate)
}

function Expand-PptxPackageSafely {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PptxPath,
        [Parameter(Mandatory = $true)]
        [string]$DestinationDir
    )

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $sourceFull = [System.IO.Path]::GetFullPath($PptxPath)
    $destinationFull = [System.IO.Path]::GetFullPath($DestinationDir)
    if (-not (Test-Path -LiteralPath $sourceFull -PathType Leaf)) { throw "PPTX package not found: $sourceFull" }
    if (Test-Path -LiteralPath $destinationFull) {
        if (@(Get-ChildItem -LiteralPath $destinationFull -Force).Count -gt 0) {
            throw "Extraction directory must be empty: $destinationFull"
        }
    } else {
        New-Item -ItemType Directory -Path $destinationFull -Force | Out-Null
    }

    $zip = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($sourceFull)
        foreach ($entry in $zip.Entries) {
            $target = Resolve-ExtractedPackageFilePath -ExtractionRoot $destinationFull -PackagePath $entry.FullName
            if ([string]::IsNullOrWhiteSpace($target)) {
                throw "Unsafe package entry path: $($entry.FullName)"
            }
            if ([string]::IsNullOrWhiteSpace($entry.Name)) {
                if (-not (Test-Path -LiteralPath $target)) { New-Item -ItemType Directory -Path $target -Force | Out-Null }
                continue
            }

            $parent = Split-Path -Parent $target
            if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
            $inputStream = $null
            $outputStream = $null
            try {
                $inputStream = $entry.Open()
                $outputStream = New-Object System.IO.FileStream($target, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
                $inputStream.CopyTo($outputStream)
            } finally {
                if ($null -ne $outputStream) { $outputStream.Dispose() }
                if ($null -ne $inputStream) { $inputStream.Dispose() }
            }
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
    }
}

function Convert-ToSafePathSegment {
    param([string]$Name)

    $safe = [string]$Name
    foreach ($ch in [System.IO.Path]::GetInvalidFileNameChars()) {
        $safe = $safe.Replace([string]$ch, '_')
    }
    # Dots are legal in Windows file names (e.g. "13.2内能"); only trailing dots break Win32 naming.
    $safe = $safe.Trim().TrimEnd('.')
    if ([string]::IsNullOrWhiteSpace($safe)) { return 'presentation' }
    return $safe
}

function Get-RelativePathSafeStem {
    param(
        [string]$RootPath,
        [string]$TargetPath
    )

    if ([string]::IsNullOrWhiteSpace($TargetPath)) { return 'presentation' }

    $targetItem = Get-Item -LiteralPath $TargetPath
    if ([string]::IsNullOrWhiteSpace($RootPath)) {
        return Convert-ToSafePathSegment -Name ([System.IO.Path]::GetFileNameWithoutExtension($targetItem.Name))
    }

    $rootFull = [System.IO.Path]::GetFullPath($RootPath)
    $targetFull = [System.IO.Path]::GetFullPath($targetItem.FullName)
    $baseDir = if ($targetItem.PSIsContainer) { $targetFull } else { Split-Path -Parent $targetFull }

    if (-not (Test-PathInsideDirectory -ChildPath $baseDir -ParentPath $rootFull)) {
        return Convert-ToSafePathSegment -Name ([System.IO.Path]::GetFileNameWithoutExtension($targetItem.Name))
    }

    $relativeDir = ''
    if (-not $baseDir.Equals($rootFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        $relativeDir = $baseDir.Substring($rootFull.Length).TrimStart([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
    }

    $parts = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($relativeDir)) {
        foreach ($segment in ($relativeDir -split '[\\/]')) {
            $safeSegment = Convert-ToSafePathSegment -Name $segment
            if (-not [string]::IsNullOrWhiteSpace($safeSegment)) { $parts.Add($safeSegment) | Out-Null }
        }
    }

    $parts.Add((Convert-ToSafePathSegment -Name ([System.IO.Path]::GetFileNameWithoutExtension($targetItem.Name)))) | Out-Null
    $baseStem = ($parts -join '__')

    # Sanitizing names and removing extensions is not injective: e.g. a:b.pptx
    # and a?b.pptm can collapse to the same artifact stem. Keep the readable
    # relative stem, then append a stable short identity derived from the
    # source-relative path and extension so PDFs, backups, page images, and
    # recursive same-name decks cannot overwrite one another.
    $identityKey = $targetFull.ToLowerInvariant()
    if (-not $targetItem.PSIsContainer -and (Test-PathInsideDirectory -ChildPath $baseDir -ParentPath $rootFull)) {
        $relativeFile = $targetFull.Substring($rootFull.Length).TrimStart([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
        $identityKey = ($relativeFile -replace '\\', '/').ToLowerInvariant()
    }
    $identityBytes = [System.Text.Encoding]::UTF8.GetBytes($identityKey)
    $identityHasher = [System.Security.Cryptography.SHA256]::Create()
    try { $identityHash = ($identityHasher.ComputeHash($identityBytes) | ForEach-Object { $_.ToString('x2') }) -join '' } finally { $identityHasher.Dispose() }
    return ($baseStem + '__' + $identityHash.Substring(0, 10))
}

function Get-PresentationOrderSlidePartMap {
    <#
      Return a 1-based presentation-order map to physical slide part names.
      The slideN.xml number is creation order and is not a reliable page number
      after a user reorders slides in PowerPoint.
    #>
    param([System.IO.Compression.ZipArchive]$Zip)
    $map = @{}
    $presText = Read-ZipEntryText -Zip $Zip -EntryName 'ppt/presentation.xml'
    $relsText = Read-ZipEntryText -Zip $Zip -EntryName 'ppt/_rels/presentation.xml.rels'
    if ([string]::IsNullOrWhiteSpace($presText) -or [string]::IsNullOrWhiteSpace($relsText)) { return $map }

    $presDoc = New-Object System.Xml.XmlDocument
    $presDoc.PreserveWhitespace = $false
    $presDoc.LoadXml($presText)
    $relsDoc = New-Object System.Xml.XmlDocument
    $relsDoc.PreserveWhitespace = $false
    $relsDoc.LoadXml($relsText)
    $relTargets = @{}
    foreach ($rel in $relsDoc.GetElementsByTagName('Relationship')) {
        $id = [string]$rel.GetAttribute('Id')
        if (-not [string]::IsNullOrWhiteSpace($id)) { $relTargets[$id] = [string]$rel.GetAttribute('Target') }
    }
    $relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $index = 0
    foreach ($sldId in $presDoc.SelectNodes('//*[local-name()="sldId"]')) {
        $index++
        $rid = [string]$sldId.GetAttribute('id', $relationshipNamespace)
        if ([string]::IsNullOrWhiteSpace($rid) -or -not $relTargets.ContainsKey($rid)) { continue }
        $target = Resolve-PackageTarget -SourcePart 'ppt/presentation.xml' -Target $relTargets[$rid]
        if (-not [string]::IsNullOrWhiteSpace($target)) { $map[$index] = $target }
    }
    return $map
}

function Get-VideoPosterImageMap {
    param([System.IO.FileInfo]$PptxFile)

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $map = @{}
    $relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $zip = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($PptxFile.FullName)
        $slidePartMap = Get-PresentationOrderSlidePartMap -Zip $zip
        foreach ($slidePair in @($slidePartMap.GetEnumerator() | Sort-Object Key)) {
            $slideNumber = [int]$slidePair.Key
            $sourcePart = [string]$slidePair.Value
            $relEntryName = $sourcePart -replace '^ppt/slides/(slide\d+\.xml)$', 'ppt/slides/_rels/$1.rels'

            $relText = Read-ZipEntryText -Zip $zip -EntryName $relEntryName
            if ([string]::IsNullOrWhiteSpace($relText)) { continue }
            $relXml = New-Object System.Xml.XmlDocument
            $relXml.PreserveWhitespace = $false
            $relXml.LoadXml($relText)

            $relTargets = @{}
            foreach ($rel in $relXml.GetElementsByTagName('Relationship')) {
                $targetMode = [string]$rel.GetAttribute('TargetMode')
                if ($targetMode -eq 'External') { continue }
                $id = [string]$rel.GetAttribute('Id')
                if ([string]::IsNullOrWhiteSpace($id)) { continue }
                $relTargets[$id] = Resolve-PackageTarget -SourcePart $sourcePart -Target ([string]$rel.GetAttribute('Target'))
            }

            $slideText = Read-ZipEntryText -Zip $zip -EntryName $sourcePart
            if ([string]::IsNullOrWhiteSpace($slideText)) { continue }
            $slideXml = New-Object System.Xml.XmlDocument
            $slideXml.PreserveWhitespace = $false
            $slideXml.LoadXml($slideText)

            foreach ($picNode in $slideXml.SelectNodes('//*[local-name()="pic"]')) {
                $hasVideo = ($null -ne $picNode.SelectSingleNode('.//*[local-name()="videoFile"]')) -or
                    ($null -ne $picNode.SelectSingleNode('.//*[local-name()="media"]'))
                if (-not $hasVideo) { continue }

                foreach ($blipNode in $picNode.SelectNodes('.//*[local-name()="blip"]')) {
                    $relId = [string]$blipNode.GetAttribute('embed', $relationshipNamespace)
                    if ([string]::IsNullOrWhiteSpace($relId)) { $relId = [string]$blipNode.GetAttribute('r:embed') }
                    if ([string]::IsNullOrWhiteSpace($relId) -or -not $relTargets.ContainsKey($relId)) { continue }

                    $resolved = [string]$relTargets[$relId]
                    if (-not $resolved.StartsWith('ppt/media/', [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                    if (-not $map.ContainsKey($resolved)) {
                        $map[$resolved] = New-Object System.Collections.Generic.List[int]
                    }
                    if (-not $map[$resolved].Contains($slideNumber)) {
                        $map[$resolved].Add($slideNumber) | Out-Null
                    }
                }
            }
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
    }
    return $map
}

function New-PptxPackageFromDirectory {
    param(
        [string]$SourceDir,
        [string]$DestinationPath
    )

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $basePath = [System.IO.Path]::GetFullPath($SourceDir).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
    $destinationFull = [System.IO.Path]::GetFullPath($DestinationPath)
    $destinationDir = Split-Path -Parent $destinationFull
    if (-not (Test-Path -LiteralPath $destinationDir)) { New-Item -ItemType Directory -Path $destinationDir -Force | Out-Null }
    $temporaryPath = Join-Path $destinationDir ('.' + [System.IO.Path]::GetFileName($destinationFull) + '.' + [Guid]::NewGuid().ToString('N') + '.tmp')
    $archive = $null
    try {
        $archive = [System.IO.Compression.ZipFile]::Open($temporaryPath, [System.IO.Compression.ZipArchiveMode]::Create)
        Get-ChildItem -LiteralPath $SourceDir -Recurse -File | ForEach-Object {
            $fullName = [System.IO.Path]::GetFullPath($_.FullName)
            $relative = $fullName.Substring($basePath.Length).TrimStart([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
            $entryName = $relative -replace '\\', '/'
            [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $fullName, $entryName, [System.IO.Compression.CompressionLevel]::Optimal) | Out-Null
        }
        $archive.Dispose()
        $archive = $null
        if (Test-Path -LiteralPath $destinationFull) {
            [System.IO.File]::Replace($temporaryPath, $destinationFull, $null)
        } else {
            [System.IO.File]::Move($temporaryPath, $destinationFull)
        }
    } finally {
        if ($null -ne $archive) { $archive.Dispose() }
        if (Test-Path -LiteralPath $temporaryPath) { Remove-Item -LiteralPath $temporaryPath -Force }
    }
}

function Get-OleEquationCjkFingerprint {
    <#
      Extract the CJK character fingerprint of one MathType OLE embedding
      from a PPTX package. MathType stores equation characters as UTF-16LE
      records inside the OLE binary, so the Chinese subscripts (吸/放/…)
      discriminate sibling equations that differ only by those glyphs.
      Returns the sorted unique CJK characters found; both byte parities are
      scanned so stream alignment cannot hide a character. The package is
      opened with shared access because PowerPoint keeps packages locked
      for a while after Quit().
      -SlideNumber is the 1-based PRESENTATION order (sldIdLst); the physical
      slide part is resolved through Get-PresentationOrderSlidePartMap
      because the slideN.xml number is creation order and drifts from the
      presentation order once a deck is reordered in PowerPoint.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$PptxPath,
        [Parameter(Mandatory = $true)][int]$SlideNumber,
        [Parameter(Mandatory = $true)][int]$ShapeId
    )
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $full = [System.IO.Path]::GetFullPath($PptxPath)
    $stream = [System.IO.File]::Open($full, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read)
        try {
            $slidePartMap = Get-PresentationOrderSlidePartMap -Zip $zip
            if (-not $slidePartMap.ContainsKey($SlideNumber)) { throw "Presentation-order slide $SlideNumber not found in sldIdLst" }
            $slideEntryName = [string]$slidePartMap[$SlideNumber]
            $slideEntry = $zip.GetEntry($slideEntryName)
            if ($null -eq $slideEntry) { throw "Slide part not found: $slideEntryName" }
            $slideText = Read-ZipEntryText -Zip $zip -EntryName $slideEntryName
            $relsEntryName = $slideEntryName -replace '^ppt/slides/(slide\d+\.xml)$', 'ppt/slides/_rels/$1.rels'
            $relsEntry = $zip.GetEntry($relsEntryName)
            if ($null -eq $relsEntry) { throw "Slide rels part not found: $relsEntryName" }
            $relsText = Read-ZipEntryText -Zip $zip -EntryName $relsEntryName
            $relTargets = @{}
            foreach ($relMatch in [regex]::Matches($relsText, 'Id="([^"]+)"[^>]*Target="([^"]+)"')) {
                $target = $relMatch.Groups[2].Value
                if ($target -like '../*') { $target = 'ppt/' + $target.Substring(3) }
                $relTargets[$relMatch.Groups[1].Value] = $target
            }
            $embeddingPart = ''
            foreach ($frameMatch in [regex]::Matches($slideText, '<p:graphicFrame>.*?</p:graphicFrame>', 'Singleline')) {
                $idMatch = [regex]::Match($frameMatch.Value, '<p:cNvPr id="(\d+)"')
                $ridMatch = [regex]::Match($frameMatch.Value, 'r:id="(rId\d+)"')
                if (-not $idMatch.Success -or -not $ridMatch.Success) { continue }
                if ([int]$idMatch.Groups[1].Value -ne $ShapeId) { continue }
                $target = $relTargets[$ridMatch.Groups[1].Value]
                if (-not [string]::IsNullOrWhiteSpace($target) -and $target -like 'ppt/embeddings/*') {
                    $embeddingPart = $target
                }
            }
            if ([string]::IsNullOrWhiteSpace($embeddingPart)) {
                throw "OLE embedding part not found for slide $SlideNumber shape id $ShapeId"
            }
            $embeddingEntry = $zip.GetEntry($embeddingPart)
            if ($null -eq $embeddingEntry) { throw "OLE embedding part missing in package: $embeddingPart" }
            $bytes = New-Object byte[] ([int]$embeddingEntry.Length)
            $embeddingStream = $embeddingEntry.Open()
            try {
                $readTotal = 0
                while ($readTotal -lt $bytes.Length) {
                    $read = $embeddingStream.Read($bytes, $readTotal, $bytes.Length - $readTotal)
                    if ($read -le 0) { break }
                    $readTotal += $read
                }
            } finally {
                $embeddingStream.Dispose()
            }
        } finally {
            $zip.Dispose()
        }
    } finally {
        $stream.Dispose()
    }
    $chars = New-Object System.Collections.Generic.List[char]
    foreach ($parity in @(0, 1)) {
        for ($i = $parity; $i + 1 -lt $bytes.Length; $i += 2) {
            $code = [int]$bytes[$i] -bor ([int]$bytes[$i + 1] * 256)
            if ($code -ge 0x4E00 -and $code -le 0x9FFF -and -not $chars.Contains([char]$code)) {
                $chars.Add([char]$code)
            }
        }
        # MathType stores UTF-16 characters 2-byte aligned, so the primary
        # (even) parity holds the real stream. The fallback parity only runs
        # when the primary finds nothing — scanning both unconditionally would
        # mirror ASCII letters (00 6D -> 洀) into phantom CJK hits.
        if ($chars.Count -gt 0) { break }
    }
    return ,(($chars | Sort-Object) -join '')
}

function Get-PptxFormulaCarrierInventory {
    <#
      Pure-XML carrier audit for a delivered PPTX: per-page counts of native
      OfficeMath (m:oMath), MathType OLE equation objects (Equation.DSMT4 via
      slide rels) and picture shapes. Zip-level only — never opens PowerPoint,
      so it is safe to run against a deliverable at any time. This is the
      counter-mechanism for silent coverage gaps: a deck that still ships OLE
      carriers shows up here as oleEquation > 0 instead of being rediscovered
      by the user.
    #>
    param([string]$PptxPath)

    $inventory = [ordered]@{
        status = 'Pending'
        error = ''
        slideCount = 0
        nativeOfficeMath = 0
        oleEquation = 0
        pictureShapes = 0
        slidesWithOle = (New-Object System.Collections.Generic.List[int])
        oleBySlide = [ordered]@{}
    }
    if ([string]::IsNullOrWhiteSpace($PptxPath) -or -not (Test-Path -LiteralPath $PptxPath -PathType Leaf)) {
        $inventory.status = 'Failed'
        $inventory.error = "PPTX not found: $PptxPath"
        return [pscustomobject]$inventory
    }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zipStream = $null
    $zip = $null
    try {
        $zipStream = [System.IO.File]::Open($PptxPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $zip = New-Object System.IO.Compression.ZipArchive($zipStream, [System.IO.Compression.ZipArchiveMode]::Read)

        $slideMap = Get-PresentationOrderSlidePartMap -Zip $zip
        $inventory.slideCount = $slideMap.Keys.Count
        if ($inventory.slideCount -eq 0) {
            $inventory.status = 'Failed'
            $inventory.error = 'No slides found in presentation.xml order map.'
            return [pscustomobject]$inventory
        }

        foreach ($pageNumber in @($slideMap.Keys | Sort-Object)) {
            $partName = [string]$slideMap[$pageNumber]
            $slideText = Read-ZipEntryText -Zip $zip -EntryName $partName
            if ([string]::IsNullOrWhiteSpace($slideText)) { continue }
            [int]$inventory.nativeOfficeMath += ([System.Text.RegularExpressions.Regex]::Matches($slideText, '<m:oMath\b')).Count
            [int]$inventory.pictureShapes += ([System.Text.RegularExpressions.Regex]::Matches($slideText, '<p:pic>')).Count

            # Count OLE equation objects by joining two facts: progId lives on the
            # graphicFrame in the slide XML, the oleObject relationship lives in the
            # slide rels. AlternateContent Choice/Fallback twins duplicate the same
            # graphicFrame with the same r:id (18.2 s37 showed 12 progId hits for 6
            # real objects), so the rId set is the deduplicated carrier count.
            [int]$slideOleCount = 0
            $oleRelIds = New-Object 'System.Collections.Generic.HashSet[string]'
            $relsEntryName = 'ppt/slides/_rels/' + (Split-Path $partName -Leaf) + '.rels'
            $relsEntry = $zip.GetEntry($relsEntryName)
            if ($null -ne $relsEntry) {
                $relsText = Read-ZipEntryText -Zip $zip -EntryName $relsEntryName
                if (-not [string]::IsNullOrWhiteSpace($relsText)) {
                    foreach ($relMatch in [System.Text.RegularExpressions.Regex]::Matches($relsText, '<Relationship\b[^>]*>')) {
                        $relXml = $relMatch.Value
                        if ($relXml -notmatch 'Type="[^"]*/oleObject"') { continue }
                        $null = $oleRelIds.Add([string]([System.Text.RegularExpressions.Regex]::Match($relXml, 'Id="([^"]+)"').Groups[1].Value))
                    }
                }
            }
            if ($oleRelIds.Count -gt 0) {
                # The r:id the oleObject relationship resolves lives on p:oleObj
                # inside a:graphicData (Choice/Fallback twins share it); the frame's
                # other r:embed hits are the Fallback preview image and must not
                # participate, so scan only p:oleObj elements. OLE objects inside
                # mc:Fallback are deliberately retained fallback twins of a
                # converted FormulaOmml (the OLE batch keeps the original OLE as
                # the non-a14 rendering path) and are NOT unconverted carriers:
                # only Choice/activation-path OLE objects count, because those
                # are what every modern PowerPoint actually renders (v8 probe:
                # s37 shipped 12 oleObj, all 12 inside Fallback, 0 in Choice).
                $equationRIds = New-Object 'System.Collections.Generic.HashSet[string]'
                $fallbackZones = New-Object System.Collections.Generic.List[System.Text.RegularExpressions.Match]
                foreach ($fbMatch in [System.Text.RegularExpressions.Regex]::Matches($slideText, '<mc:Fallback>.*?</mc:Fallback>', [System.Text.RegularExpressions.RegexOptions]::Singleline)) {
                    $fallbackZones.Add($fbMatch) | Out-Null
                }
                foreach ($oleObjMatch in [System.Text.RegularExpressions.Regex]::Matches($slideText, '<p:oleObj\b[^>]*>', [System.Text.RegularExpressions.RegexOptions]::Singleline)) {
                    $oleObjXml = $oleObjMatch.Value
                    $oleObjIndex = $oleObjMatch.Index
                    $inFallback = $false
                    foreach ($fbMatch in $fallbackZones) {
                        if ($oleObjIndex -ge $fbMatch.Index -and $oleObjIndex -lt ($fbMatch.Index + $fbMatch.Length)) { $inFallback = $true; break }
                    }
                    if ($inFallback) { continue }
                    $progId = [string]([System.Text.RegularExpressions.Regex]::Match($oleObjXml, 'progId="([^"]+)"').Groups[1].Value)
                    if ($progId -notmatch '^Equation\.') { continue }
                    $rId = [string]([System.Text.RegularExpressions.Regex]::Match($oleObjXml, 'r:id="([^"]+)"').Groups[1].Value)
                    if (-not [string]::IsNullOrWhiteSpace($rId) -and $oleRelIds.Contains($rId)) {
                        $null = $equationRIds.Add($rId)
                    }
                }
                $slideOleCount = $equationRIds.Count
            }
            if ($slideOleCount -gt 0) {
                [int]$inventory.oleEquation += $slideOleCount
                $inventory.slidesWithOle.Add([int]$pageNumber)
                # OrderedDictionary int keys hit the index setter and throw
                # ("Parameter 'index'") under pwsh 7 for a fresh [ordered]@{}
                # (live-probed); string keys are the portable carrier.
                $inventory.oleBySlide[[string]$pageNumber] = $slideOleCount
            }
        }
        $inventory.status = 'Completed'
    } catch {
        $inventory.status = 'Failed'
        $inventory.error = $_.Exception.Message
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        if ($null -ne $zipStream) { $zipStream.Dispose() }
    }
    return [pscustomobject]$inventory
}
