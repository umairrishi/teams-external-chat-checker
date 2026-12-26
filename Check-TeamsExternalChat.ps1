<#
.SYNOPSIS
    Helps you move Microsoft Teams external chat from "open to everyone" to
    "approved partners only" without cutting off the partners people use.

.DESCRIPTION
    Run it with no options. It asks you to sign in, reads your external access settings,
    finds the outside companies your people chat with, and sorts each one into
    Likely partner, Ask someone or Suspicious. The list is saved as review.csv.

    Fill in the Decision column (Allow or Block), then run it again with -Review.
    It shows who would be cut off and writes a change script.

    This script only reads your tenant. The change script it writes only previews,
    unless an admin runs it with -Apply.

.EXAMPLE
    .\Check-TeamsExternalChat.ps1

.EXAMPLE
    .\Check-TeamsExternalChat.ps1 -Days 90

.EXAMPLE
    .\Check-TeamsExternalChat.ps1 -Review .\external-chat-results\review.csv

.EXAMPLE
    .\Check-TeamsExternalChat.ps1 -Report .\ExternalDomainActivity.csv -OwnDomain contoso.com

    Works offline from a CSV exported from the Teams admin center.
#>
[CmdletBinding(DefaultParameterSetName = 'Scan')]
param(
    # How many days of chat to look back over.
    [Parameter(ParameterSetName = 'Scan')]
    [ValidateRange(1, 180)]
    [int]$Days = 30,

    # Work offline from a CSV exported from the Teams admin center instead of signing in.
    [Parameter(Mandatory, Position = 0, ParameterSetName = 'Report')]
    [string]$Report,

    # Your own domains. Found automatically when you sign in. Needed with -Report.
    [Parameter(ParameterSetName = 'Scan')]
    [Parameter(ParameterSetName = 'Report')]
    [string[]]$OwnDomain = @(),

    # Optional text file of partners you already trust, one domain per line.
    [Parameter(ParameterSetName = 'Scan')]
    [Parameter(ParameterSetName = 'Report')]
    [string]$KnownPartners,

    # A domain used by at least this many of your people counts as a likely partner.
    [Parameter(ParameterSetName = 'Scan')]
    [Parameter(ParameterSetName = 'Report')]
    [ValidateRange(1, 100000)]
    [int]$MinPeople = 3,

    # Use these if the script can't recognize the columns in your export.
    [Parameter(ParameterSetName = 'Report')]
    [string]$DomainColumn,
    [Parameter(ParameterSetName = 'Report')]
    [string]$PeopleColumn,

    # The review.csv you filled in.
    [Parameter(Mandatory, ParameterSetName = 'Review')]
    [string]$Review,

    # Only reads the external access settings.
    [Parameter(Mandatory, ParameterSetName = 'Settings')]
    [switch]$CheckSettings,

    # Where results go. Defaults to external-chat-results, or the review file's folder.
    [Parameter(ParameterSetName = 'Scan')]
    [Parameter(ParameterSetName = 'Report')]
    [Parameter(ParameterSetName = 'Review')]
    [string]$OutputFolder,

    # Replace result files that already exist.
    [Parameter(ParameterSetName = 'Scan')]
    [Parameter(ParameterSetName = 'Report')]
    [Parameter(ParameterSetName = 'Review')]
    [switch]$Force
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$DomainPattern = '^(?=.{4,253}$)([a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z0-9][a-z0-9-]{0,61}[a-z0-9]$'
$MicrosoftDomains = @('microsoft.com')
$PersonalDomains = @('gmail.com', 'outlook.com', 'hotmail.com', 'live.com', 'yahoo.com', 'icloud.com', 'aol.com', 'proton.me')
$ItWords = 'help-?desk|service-?desk|support-?desk|(^|[-.])it-?(support|help|admin|dept|team)|tech-?support|microsoft|msteams|office-?365|m365|account-?(verify|security)|mfa-|-mfa'
$MaxDomains = 4000

function Resolve-Input([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "File not found: $Path" }
    (Resolve-Path -LiteralPath $Path).ProviderPath
}

function Get-Label([string]$Domain) {
    # The recognizable part of a domain: mail.contoso.co.uk -> contoso
    $parts = $Domain.Split('.')
    if ($Domain -like '*.onmicrosoft.com') { return $parts[0] }
    if ($parts.Count -ge 3 -and $parts[-1].Length -eq 2 -and $parts[-2] -match '^(co|com|org|net|gov|gob|ac|edu)$') { return $parts[-3] }
    $parts[-2]
}

function Get-EditDistance([string]$A, [string]$B) {
    $previous = 0..$B.Length
    for ($i = 1; $i -le $A.Length; $i++) {
        $current = New-Object 'int[]' ($B.Length + 1)
        $current[0] = $i
        for ($j = 1; $j -le $B.Length; $j++) {
            $cost = if ($A[$i - 1] -ceq $B[$j - 1]) { 0 } else { 1 }
            $current[$j] = [Math]::Min([Math]::Min($current[$j - 1] + 1, $previous[$j] + 1), $previous[$j - 1] + $cost)
        }
        $previous = $current
    }
    $previous[$B.Length]
}

function Get-Lookalike([string]$Domain, [string[]]$Protected) {
    # Returns the trusted domain this one imitates, or nothing.
    $label = Get-Label $Domain
    foreach ($trusted in $Protected) {
        $name = Get-Label $trusted
        if ($name.Length -lt 5) { continue }
        if ($label -eq $name -or $label -like "*$name*") { return $trusted }
        $allowed = if ($name.Length -ge 8) { 2 } else { 1 }
        if ([Math]::Abs($label.Length - $name.Length) -le $allowed -and (Get-EditDistance $label $name) -le $allowed) { return $trusted }
    }
}

function ConvertTo-Count($Value) {
    # Empty or unreadable means unknown, which is not the same as zero.
    $text = "$Value" -replace '[,\s]', ''
    $number = 0
    if ([int]::TryParse($text, [ref]$number)) { return $number }
    return $null
}

function Test-IsOwn([string]$Domain, [string[]]$Own) {
    foreach ($o in $Own) { if ($Domain -eq $o -or $Domain.EndsWith(".$o")) { return $true } }
    $false
}

function Find-Column($Headers, [string]$Chosen, [string[]]$Names, [string]$Option) {
    if ($Chosen) {
        if ($Headers -contains $Chosen) { return $Chosen }
        throw "Column '$Chosen' is not in the report. Columns found: $($Headers -join ', ')"
    }
    foreach ($name in $Names) {
        foreach ($header in $Headers) { if (($header -replace '[^A-Za-z]', '') -eq $name) { return $header } }
    }
    if ($Option) { throw "Can't tell which column to use. Columns found: $($Headers -join ', '). Choose one with $Option." }
}

function Import-DomainReport([string]$Path) {
    $lines = @(Get-Content -LiteralPath $Path | Where-Object { $_.Trim() })
    if ($lines.Count -lt 2) { throw 'The report has no data rows.' }
    $delimiter = ','
    foreach ($candidate in "`t", ';', ',') { if ($lines[0].Contains($candidate)) { $delimiter = $candidate; break } }
    @($lines | ConvertFrom-Csv -Delimiter $delimiter)
}

function Save-Text([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text, (New-Object Text.UTF8Encoding $true))
}

function Assert-CanWrite([string]$Path) {
    if ((Test-Path -LiteralPath $Path) -and -not $Force) {
        throw "$Path already exists. Use -Force to replace it, or choose another -OutputFolder."
    }
}

function Get-Rating($Row, [string[]]$Own, [string[]]$Known) {
    $domain = $Row.Domain
    if ($Known -contains $domain) { return 'Likely partner', 'On your known partners list' }
    if ($MicrosoftDomains -contains $domain) { return 'Likely partner', 'Microsoft' }

    $bad = @()
    if ($domain -match '(^|\.)xn--') { $bad += 'Uses special characters that can imitate other names' }
    $copy = Get-Lookalike $domain (@($Own) + @($Known))
    if ($copy) { $bad += "Name is very close to $copy" }
    if (($domain -replace '\.onmicrosoft\.com$', '') -match $ItWords) { $bad += 'Name sounds like IT support or Microsoft' }
    if ($domain -like '*.onmicrosoft.com' -and ($null -eq $Row.People -or $Row.People -lt $MinPeople)) {
        $bad += 'No company domain, only a default Microsoft one'
    }
    if ($bad.Count) { return 'Suspicious', ($bad -join '; ') }

    if ($PersonalDomains -contains $domain) { return 'Ask someone', 'Personal email provider, not a company' }
    if ($domain -like '*.onmicrosoft.com') { return 'Ask someone', 'Used by several people, but only has a default Microsoft domain' }
    if ($Row.People -eq 0) { return 'Ask someone', 'They made contact and nobody replied' }
    if ($Row.People -ge $MinPeople) { return 'Likely partner', "$($Row.People) of your people chat with them" }
    if ($Row.Sent -ge 20 -and $Row.Received -ge 20) { return 'Likely partner', 'Regular two-way chat' }
    if ($null -eq $Row.People) { return 'Ask someone', 'The report does not say how many people use it' }
    $who = if ($Row.People -eq 1) { '1 person chats' } else { "$($Row.People) people chat" }
    return 'Ask someone', "Only $who with them"
}

function Get-TrustedDomain {
    # Reads -OwnDomain and -KnownPartners.
    $own = @($OwnDomain | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim().TrimStart('@').ToLowerInvariant() } | Where-Object { $_ })
    foreach ($o in $own) { if ($o -notmatch $DomainPattern) { throw "Not a valid domain in -OwnDomain: $o" } }
    $known = @()
    if ($KnownPartners) {
        $known = @(Get-Content -LiteralPath (Resolve-Input $KnownPartners) |
            ForEach-Object { ($_ -replace '#.*$', '').Trim().Trim(',', '"').TrimStart('@').ToLowerInvariant() } | Where-Object { $_ })
        foreach ($k in $known) { if ($k -notmatch $DomainPattern) { throw "Not a valid domain in ${KnownPartners}: $k" } }
    }

    @{ Own = $own; Known = $known }
}

function Get-ReviewPath {
    $folder = if ($OutputFolder) { $OutputFolder } else { 'external-chat-results' }
    $folder = (New-Item -ItemType Directory -Path $folder -Force).FullName
    $file = Join-Path $folder 'review.csv'
    Assert-CanWrite $file
    $file
}

function Invoke-Report {
    $path = Resolve-Input $Report
    $trusted = Get-TrustedDomain
    $own = $trusted.Own
    $file = Get-ReviewPath
    $rows = @(Import-DomainReport $path)
    $headers = @($rows[0].PSObject.Properties.Name)
    $dCol = Find-Column $headers $DomainColumn @('DomainName', 'Domain', 'ExternalDomain') '-DomainColumn'
    $pCol = Find-Column $headers $PeopleColumn @('PeopleInMyOrg', 'PeopleInMyOrganization', 'ActiveUsers', 'Users', 'UserCount') '-PeopleColumn'
    $sCol = Find-Column $headers '' @('MessagesSent') ''
    $rCol = Find-Column $headers '' @('MessagesReceived') ''

    $skipped = @()
    $byDomain = @{}
    foreach ($row in $rows) {
        $domain = "$($row.$dCol)".Trim().ToLowerInvariant()
        if ($domain -notmatch $DomainPattern) { $skipped += $domain; continue }
        if (Test-IsOwn $domain $own) { continue }
        $item = [pscustomobject]@{
            Domain   = $domain
            People   = ConvertTo-Count $row.$pCol
            Sent     = if ($sCol) { ConvertTo-Count $row.$sCol } else { $null }
            Received = if ($rCol) { ConvertTo-Count $row.$rCol } else { $null }
        }
        # If a domain is listed twice, keep the busier row.
        if (-not $byDomain.ContainsKey($domain) -or $item.People -gt $byDomain[$domain].People) { $byDomain[$domain] = $item }
    }
    if (-not $byDomain.Count) { throw 'No outside domains found in the report.' }

    if ($skipped.Count) { Write-Warning "$($skipped.Count) row(s) skipped because the domain wasn't valid: $(($skipped | Select-Object -First 5) -join ', ')" }
    if (-not $own.Count) { Write-Warning 'No -OwnDomain given, so lookalikes of your company name were not checked.' }
    Write-Result $byDomain.Values $own $trusted.Known $file
}

function Write-Result($Items, [string[]]$Own, [string[]]$Known, [string]$File) {
    $results = foreach ($item in $Items) {
        $rating, $reason = Get-Rating $item $Own $Known
        [pscustomobject]@{
            Decision         = if ($rating -eq 'Likely partner') { 'Allow' } else { '' }
            Domain           = $item.Domain
            Rating           = $rating
            Reason           = $reason
            PeopleInMyOrg    = $item.People
            MessagesSent     = $item.Sent
            MessagesReceived = $item.Received
        }
    }
    $order = @{ 'Suspicious' = 0; 'Ask someone' = 1; 'Likely partner' = 2 }
    $results = @($results | Sort-Object @{ e = { $order[$_.Rating] } }, @{ e = { [int]$_.PeopleInMyOrg }; Descending = $true }, Domain)

    Save-Text $File ((@($results | ConvertTo-Csv -NoTypeInformation) -join "`r`n") + "`r`n")

    Write-Host ''
    Write-Host "Outside domains found: $($results.Count)"
    foreach ($group in @(@('Likely partner', 'Green'), @('Ask someone', 'Yellow'), @('Suspicious', 'Red'))) {
        Write-Host ('  {0,-15} {1}' -f $group[0], @($results | Where-Object Rating -eq $group[0]).Count) -ForegroundColor $group[1]
    }
    foreach ($rating in 'Suspicious', 'Ask someone') {
        $list = @($results | Where-Object Rating -eq $rating)
        if (-not $list.Count) { continue }
        Write-Host ''
        Write-Host "${rating}:"
        foreach ($r in ($list | Select-Object -First 15)) { Write-Host "  $($r.Domain) - $($r.Reason)" }
        if ($list.Count -gt 15) { Write-Host "  ...and $($list.Count - 15) more in review.csv" }
    }
    Write-Host ''
    Write-Host 'These ratings are hints from names and usage. They do not prove a domain is safe or unsafe.'
    Write-Host 'This covers chat only. Add partners you only call or meet with to review.csv yourself.'
    Write-Host ''
    Write-Host "Next: open $file"
    Write-Host 'Put Allow or Block in every Decision box, save it as CSV, then run:'
    Write-Host "  .\Check-TeamsExternalChat.ps1 -Review `"$file`""
}

$ChangeTemplate = @'
<#
    Teams external access: approved partners only.
    Written by Check-TeamsExternalChat.ps1 on __DATE__. Read it before you run it.

    Preview (changes nothing):  .\apply-allowlist.ps1
    Make the change:            .\apply-allowlist.ps1 -Apply

    You need an account that can manage Teams.
#>
param([switch]$Apply)
$ErrorActionPreference = 'Stop'

$allow = @(
__ALLOW__
)
$block = @(
__BLOCK__
)

try { $current = Get-CsTenantFederationConfiguration -ErrorAction Stop }
catch { Connect-MicrosoftTeams -ErrorAction Stop | Out-Null; $current = Get-CsTenantFederationConfiguration -ErrorAction Stop }
$existing = @()
$listProperty = if ($current.AllowedDomains) { $current.AllowedDomains.PSObject.Properties['AllowedDomain'] }
if ($listProperty) { $existing = @($listProperty.Value | ForEach-Object { $_.Domain } | Where-Object { $_ }) }

# Domains already on your list stay on it, unless you marked them Block.
$final = @(@($existing) + $allow | Where-Object { $block -notcontains $_ } | Sort-Object -Unique)
$removed = @($existing | Where-Object { $block -contains $_ })

Write-Host "On your allowlist today: $($existing.Count)"
Write-Host "Allowlist after the change: $($final.Count)"
$final | ForEach-Object { Write-Host "  $_" }
if ($removed.Count) { Write-Host "Removed from today's list: $($removed -join ', ')" }

if (-not $current.AllowFederatedUsers) {
    Write-Warning 'External access is turned off for everyone, so an allowlist has no effect. Nothing was changed.'
    return
}
if (-not $final.Count) { throw 'The allowlist would be empty, which blocks every outside company. Nothing was changed.' }
if ($final.Count -gt __MAX__) { throw 'Teams accepts at most __MAX__ domains. Nothing was changed.' }
if (-not $Apply) {
    Write-Host 'Preview only. Nothing was changed. Run again with -Apply to make the change.'
    return
}

$backup = Join-Path $PSScriptRoot ("federation-backup-{0:yyyyMMdd-HHmmss}.xml" -f (Get-Date))
$current | Export-Clixml -LiteralPath $backup -Depth 5
Write-Host "Current settings saved to $backup"

$list = New-Object 'Collections.Generic.List[String]'
$final | ForEach-Object { $list.Add($_) }
Set-CsTenantFederationConfiguration -AllowedDomainsAsAList $list -ErrorAction Stop
Write-Host 'Done. Only the domains above can now use external access.'

if ($existing.Count) {
    Write-Host 'To undo, run:'
    Write-Host "  `$old = New-Object 'Collections.Generic.List[String]'"
    Write-Host "  '$($existing -join "','")' | ForEach-Object { `$old.Add(`$_) }"
    Write-Host '  Set-CsTenantFederationConfiguration -AllowedDomainsAsAList $old'
} else {
    Write-Host 'To undo and open it to everyone again, run:'
    Write-Host '  Set-CsTenantFederationConfiguration -AllowedDomains (New-CsEdgeAllowAllKnownDomains)'
}
'@

function Invoke-Review {
    $path = Resolve-Input $Review
    $rows = @(Import-DomainReport $path)
    $headers = @($rows[0].PSObject.Properties.Name)
    foreach ($needed in 'Decision', 'Domain') { if ($headers -notcontains $needed) { throw "This doesn't look like review.csv: there is no $needed column." } }

    $allow = @(); $block = @(); $open = @(); $cut = @(); $risky = @()
    foreach ($row in $rows) {
        $domain = "$($row.Domain)".Trim().ToLowerInvariant()
        # Domains are written into a script, so anything unusual stops the run.
        if ($domain -notmatch $DomainPattern) { throw "Not a valid domain in review.csv: '$domain'" }
        switch ("$($row.Decision)".Trim()) {
            'Allow' {
                $allow += $domain
                if ($headers -contains 'Rating' -and $row.Rating -eq 'Suspicious') { $risky += $domain }
            }
            'Block' {
                $block += $domain
                $people = if ($headers -contains 'PeopleInMyOrg') { ConvertTo-Count $row.PeopleInMyOrg } else { $null }
                if ($null -eq $people -or $people -gt 0) { $cut += [pscustomobject]@{ Domain = $domain; People = $people } }
            }
            '' { $open += $domain }
            default { throw "Decision for $domain must be Allow or Block, not '$($row.Decision)'." }
        }
    }
    if ($open.Count) {
        throw "$($open.Count) domain(s) still need a decision: $(($open | Select-Object -First 10) -join ', ')$(if ($open.Count -gt 10) { ', ...' })"
    }
    $allow = @($allow | Sort-Object -Unique); $block = @($block | Sort-Object -Unique)
    $both = @($allow | Where-Object { $block -contains $_ })
    if ($both.Count) { throw "Marked both Allow and Block: $($both -join ', ')" }
    if (-not $allow.Count) { throw 'Nothing is marked Allow. That would block every outside company.' }
    if ($allow.Count -gt $MaxDomains) { throw "Teams accepts at most $MaxDomains allowed domains. You have $($allow.Count)." }

    $folder = if ($OutputFolder) { (New-Item -ItemType Directory -Path $OutputFolder -Force).FullName } else { Split-Path -Parent $path }
    $file = Join-Path $folder 'apply-allowlist.ps1'
    Assert-CanWrite $file
    $quote = { param($items) (@($items | ForEach-Object { "    '$_'" }) -join "`r`n") }
    $text = $ChangeTemplate -replace "`r?`n", "`r`n"
    $text = $text.Replace('__DATE__', (Get-Date -Format 'yyyy-MM-dd')).Replace('__MAX__', "$MaxDomains")
    $text = $text.Replace('__ALLOW__', (& $quote $allow)).Replace('__BLOCK__', (& $quote $block))
    Save-Text $file $text

    Write-Host ''
    Write-Host "Allowed: $($allow.Count)   Blocked: $($block.Count)"
    if ($risky.Count) { Write-Warning "You allowed domains rated Suspicious: $($risky -join ', ')" }
    Write-Host ''
    if ($cut.Count) {
        Write-Host "These $($cut.Count) blocked domain(s) are in use. Tell people before you make the change:"
        foreach ($c in ($cut | Sort-Object @{ e = { [int]$_.People }; Descending = $true }, Domain)) {
            $who = if ($null -eq $c.People) { 'number of people unknown' } elseif ($c.People -eq 1) { '1 person' } else { "$($c.People) people" }
            Write-Host "  $($c.Domain) - $who"
        }
    } else { Write-Host 'Nobody in this list is using a blocked domain.' }
    Write-Host ''
    Write-Host 'Any domain that is not in review.csv will also be cut off, unless it is already on your allowlist.'
    Write-Host "Change script written to $file"
    Write-Host 'Nothing in your tenant was changed. The script only previews until it is run with -Apply.'
}

function Invoke-Settings {
    if (-not (Get-Command Get-CsTenantFederationConfiguration -ErrorAction SilentlyContinue)) {
        Install-IfMissing 'MicrosoftTeams'
    }
    try { $c = Get-CsTenantFederationConfiguration -ErrorAction Stop }
    catch {
        Write-Host 'Sign in to read the Teams settings...'
        Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
        $c = Get-CsTenantFederationConfiguration -ErrorAction Stop
    }
    $domains = @()
    $property = if ($c.AllowedDomains) { $c.AllowedDomains.PSObject.Properties['AllowedDomain'] }
    if ($property) { $domains = @($property.Value | ForEach-Object { $_.Domain } | Where-Object { $_ }) }
    $blocked = @($c.BlockedDomains | Where-Object { $_ })

    Write-Host ''
    if (-not $c.AllowFederatedUsers) { Write-Host 'Outside companies: CLOSED. Nobody outside can chat with your people.' -ForegroundColor Green }
    elseif ($domains.Count) { Write-Host "Outside companies: APPROVED ONLY. $($domains.Count) domain(s) on the allowlist." -ForegroundColor Green }
    elseif ("$($c.AllowedDomains)" -match 'AllowAllKnownDomains') {
        $except = if ($blocked.Count) { ", except $($blocked.Count) blocked" } else { '' }
        Write-Host "Outside companies: OPEN. Any outside organization can contact your people$except." -ForegroundColor Red
    } else { Write-Host "Outside companies: could not tell. AllowedDomains is '$($c.AllowedDomains)'." -ForegroundColor Yellow }

    if (-not $c.AllowTeamsConsumer) { Write-Host 'Personal Teams accounts: OFF.' -ForegroundColor Green }
    elseif ($c.AllowTeamsConsumerInbound) { Write-Host 'Personal Teams accounts: OPEN. They can start chats with your people.' -ForegroundColor Red }
    else { Write-Host 'Personal Teams accounts: LIMITED. Only your people can start the chat.' -ForegroundColor Yellow }

    $trial = $c.PSObject.Properties['ExternalAccessWithTrialTenants']
    if ($trial) {
        $color = if ("$($trial.Value)" -eq 'Blocked') { 'Green' } else { 'Red' }
        Write-Host "Trial tenants: $("$($trial.Value)".ToUpperInvariant())." -ForegroundColor $color
    }
    Write-Host ''
    Write-Host 'These are the organization settings. User policies can restrict people further.'
    Write-Host 'Nothing was changed.'
}

function Install-IfMissing([string]$Module) {
    if (Get-Module -ListAvailable -Name $Module) { return }
    if (-not $PSCmdlet.ShouldContinue("Install Microsoft's $Module module for your user account?", 'A module is missing')) {
        throw "$Module is needed. Install it with: Install-Module $Module -Scope CurrentUser"
    }
    Install-Module $Module -Scope CurrentUser -Force -AllowClobber
}

function Get-Field($Object, [string]$Name) {
    if ($null -eq $Object) { return $null }
    $property = $Object.PSObject.Properties[$Name]
    if ($property) { return $property.Value }
}

function Get-MailDomain([string]$Address) {
    if ($Address -match '#EXT#' -or $Address -notmatch '@([^@\s]+)$') { return '' }
    $Matches[1].ToLowerInvariant()
}

function Search-TeamsAudit([datetime]$Start, [datetime]$End) {
    # One search returns at most 50,000 records, so busy periods are split in half.
    $limit = 50000
    $queue = New-Object 'Collections.Generic.Stack[object]'
    $queue.Push(@($Start, $End))
    while ($queue.Count) {
        $from, $to = $queue.Pop()
        Write-Progress -Activity 'Searching the audit log' -Status "$($from.ToString('yyyy-MM-dd HH:mm')) to $($to.ToString('yyyy-MM-dd HH:mm')) UTC"
        $session = [guid]::NewGuid().ToString()
        $got = 0
        while ($got -lt $limit) {
            $batch = @()
            for ($try = 1; $try -le 3; $try++) {
                try {
                    $batch = @(Search-UnifiedAuditLog -StartDate $from -EndDate $to -RecordType MicrosoftTeams -Operations MessageSent, ChatCreated, MemberAdded -SessionId $session -SessionCommand ReturnLargeSet -ResultSize 5000 -ErrorAction Stop | Where-Object { $_ })
                    break
                } catch {
                    if ($try -eq 3) { throw "The audit log search failed: $($_.Exception.Message)" }
                    Start-Sleep -Seconds (5 * $try)
                }
            }
            if (-not $batch.Count) { break }
            if ($got -eq 0 -and [int](Get-Field $batch[0] 'ResultCount') -ge $limit) {
                if (($to - $from).TotalMinutes -gt 10) {
                    $middle = $from.AddTicks([long](($to - $from).Ticks / 2))
                    $queue.Push(@($middle, $to)); $queue.Push(@($from, $middle))
                    break
                }
                Write-Warning "Too many events around $from UTC to read them all. Some chats may be missing."
            }
            $got += $batch.Count
            $batch
        }
    }
    Write-Progress -Activity 'Searching the audit log' -Completed
}

function Get-ExternalDomain($Audit, [string[]]$Own) {
    # Outside domains in one chat event. Guests and channels follow different settings, so they are skipped.
    if ((Get-Field $Audit 'ChannelGuid') -or (Get-Field $Audit 'TeamGuid')) { return }
    $info = Get-Field $Audit 'ParticipantInfo'
    if ("$(Get-Field $info 'HasForeignTenantUsers')" -ne 'True') { return }
    $names = @()
    foreach ($field in 'ParticipatingDomains', 'ParticipatingSIPDomains') {
        foreach ($value in @(Get-Field $info $field)) {
            if ($value -is [string]) { $names += $value }
            elseif ($value) { $names += "$(Get-Field $value 'DomainName')" }
        }
    }
    $names += Get-MailDomain "$(Get-Field $Audit 'UserId')"
    $names | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ -match $DomainPattern -and -not (Test-IsOwn $_ $Own) } | Sort-Object -Unique
}

function Invoke-Scan {
    $trusted = Get-TrustedDomain
    $file = Get-ReviewPath

    # Exchange Online goes first. Its sign-in can fail if the Teams module is already loaded.
    if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
        Install-IfMissing 'ExchangeOnlineManagement'
        Write-Host 'Sign in to read the audit log (1 of 2)...'
        try { Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop }
        catch { throw "Sign-in failed: $($_.Exception.Message) If you used Teams commands in this window, open a new PowerShell window and try again." }
        if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
            throw 'This account cannot search the audit log. It needs the View-Only Audit Logs role.'
        }
    }
    $accepted = @(Get-AcceptedDomain -ErrorAction Stop | ForEach-Object { "$($_.DomainName)".ToLowerInvariant() } | Where-Object { $_ -match $DomainPattern })
    if (-not $accepted.Count -and -not $trusted.Own.Count) { throw 'Could not read your own domains. Add them with -OwnDomain.' }
    $own = @(@($trusted.Own) + $accepted | Where-Object { $_ } | Sort-Object -Unique)
    Write-Host "Your domains: $($own -join ', ')"

    try { Invoke-Settings } catch { Write-Warning "Could not read the external access settings: $($_.Exception.Message)" }

    if ("$(Get-Field (Get-AdminAuditLogConfig -ErrorAction Stop) 'UnifiedAuditLogIngestionEnabled')" -eq 'False') {
        Write-Warning 'Audit logging is turned off in this tenant, so there is no chat history to search.'
        Write-Host 'An admin can turn it on with: Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true'
        Write-Host 'It only records chats from then on. Nothing was changed.'
        return
    }

    Write-Host ''
    Write-Host "Looking for outside companies in the last $Days days. Large tenants can take a while..."
    $end = (Get-Date).ToUniversalTime()
    $found = @{}; $seen = New-Object 'Collections.Generic.HashSet[string]'; $events = 0
    Search-TeamsAudit $end.AddDays(-$Days) $end | ForEach-Object {
        $audit = $null
        try { $audit = $_.AuditData | ConvertFrom-Json } catch { Write-Verbose 'Skipped an unreadable audit record.' }
        $id = "$(Get-Field $audit 'Id')"
        if ($audit -and (-not $id -or $seen.Add($id))) {
            $events++
            $user = "$(Get-Field $audit 'UserId')".ToLowerInvariant()
            $from = Get-MailDomain $user
            $isOwn = $from -and (Test-IsOwn $from $own)
            $isMessage = (Get-Field $audit 'Operation') -eq 'MessageSent'
            foreach ($domain in @(Get-ExternalDomain $audit $own)) {
                if (-not $found.ContainsKey($domain)) { $found[$domain] = @{ People = @{}; Sent = 0; Received = 0 } }
                if ($isOwn) { $found[$domain].People[$user] = 1; if ($isMessage) { $found[$domain].Sent++ } }
                elseif ($isMessage -and $from -eq $domain) { $found[$domain].Received++ }
            }
        }
    }
    Write-Host "Chat events checked: $events"
    if (-not $found.Count) {
        Write-Host ''
        if ($events) { Write-Host "No outside companies found. Nobody chatted with one in the last $Days days." }
        else { Write-Host "No Teams chat events were found in the last $Days days. New chats can take hours to show up in the audit log." }
        return
    }
    $items = foreach ($domain in $found.Keys) {
        [pscustomobject]@{ Domain = $domain; People = $found[$domain].People.Count; Sent = $found[$domain].Sent; Received = $found[$domain].Received }
    }
    Write-Result $items $own $trusted.Known $file
}

switch ($PSCmdlet.ParameterSetName) {
    'Scan' { Invoke-Scan }
    'Report' { Invoke-Report }
    'Review' { Invoke-Review }
    'Settings' { Invoke-Settings }
}
