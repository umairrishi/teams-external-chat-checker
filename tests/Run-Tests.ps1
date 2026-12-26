# Plain test script, no modules needed. Uses fake Teams commands, never a real tenant.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$tool = Join-Path $root 'Check-TeamsExternalChat.ps1'
$work = Join-Path ([IO.Path]::GetTempPath()) ("chatcheck-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $work | Out-Null
$script:passed = 0; $script:failed = 0

function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:passed++; Write-Host "ok    $Name" } else { $script:failed++; Write-Host "FAIL  $Name" -ForegroundColor Red }
}
function Get-Failure([scriptblock]$Block) { try { & $Block *> $null; '' } catch { "$_" } }
function New-File([string]$Name, [string]$Text) { $p = Join-Path $work $Name; [IO.File]::WriteAllText($p, $Text); $p }
function Rate([string]$Csv, [hashtable]$More = @{}) {
    $in = New-File ([guid]::NewGuid().ToString('N') + '.csv') $Csv
    $out = Join-Path $work ([guid]::NewGuid().ToString('N'))
    & $tool -Report $in -OutputFolder $out @More *> $null
    $map = @{}; Import-Csv (Join-Path $out 'review.csv') | ForEach-Object { $map[$_.Domain] = $_ }; $map
}

# --- Sorting the sample report ---
$out = Join-Path $work 'sample'
& $tool -Report (Join-Path $root 'examples/sample-report.csv') -OwnDomain contoso.com -KnownPartners (Join-Path $root 'examples/known-partners.txt') -OutputFolder $out *> $null
$review = Join-Path $out 'review.csv'
$s = @{}; $rows = @(Import-Csv $review); $rows | ForEach-Object { $s[$_.Domain] = $_ }
Check 'own domain is left out' (-not $s.ContainsKey('contoso.com'))
Check 'all 12 outside domains kept' ($rows.Count -eq 12)
Check 'busy domain is a likely partner' ($s['fabrikam.com'].Rating -eq 'Likely partner' -and $s['fabrikam.com'].Decision -eq 'Allow')
Check 'one person with regular two-way chat is a likely partner' ($s['tailspintoys.com'].Rating -eq 'Likely partner')
Check 'known partner is trusted' ($s['litwareinc.com'].Rating -eq 'Likely partner')
Check 'rare domain needs a person to decide' ($s['proseware.com'].Rating -eq 'Ask someone' -and $s['proseware.com'].Decision -eq '')
Check 'no reply is flagged' ($s['lucernepublishing.com'].Reason -match 'nobody replied')
Check 'company name with extra words is suspicious' ($s['contoso-it.com'].Rating -eq 'Suspicious')
Check 'swapped character is suspicious' ($s['c0ntoso.com'].Rating -eq 'Suspicious')
Check 'helpdesk name is suspicious' ($s['helpdesk-online.net'].Rating -eq 'Suspicious')
Check 'default Microsoft domain is suspicious' ($s['qx7431.onmicrosoft.com'].Rating -eq 'Suspicious')
Check 'suspicious is never pre-approved' (-not ($rows | Where-Object { $_.Rating -eq 'Suspicious' -and $_.Decision }))
Check 'suspicious listed first' ($rows[0].Rating -eq 'Suspicious')

# --- Report formats ---
$r = Rate "Domain name,People in my org`nfabrikam.com,7`nproseware.com,1`n"
Check 'works without Teams Premium columns' ($r['fabrikam.com'].Rating -eq 'Likely partner' -and $r['proseware.com'].Rating -eq 'Ask someone')
$r = Rate "Domain name;People in my org`nfabrikam.com;7`n"
Check 'semicolon file' ($r['fabrikam.com'].PeopleInMyOrg -eq '7')
$r = Rate "`"Domain name`",`"People in my org`"`n`"FABRIKAM.com`",`"1,204`"`n"
Check 'capital letters and thousands comma' ($r['fabrikam.com'].PeopleInMyOrg -eq '1204')
$r = Rate "Domain name,People in my org`nfabrikam.com,`n"
Check 'missing count is unknown, not zero' ($r['fabrikam.com'].Reason -match 'does not say')
$r = Rate "Domain name,People in my org`nfabrikam.com,2`nfabrikam.com,9`n"
Check 'duplicate keeps the busier row' ($r['fabrikam.com'].PeopleInMyOrg -eq '9')
$r = Rate "Site,Heads`nfabrikam.com,7`n" @{ DomainColumn = 'Site'; PeopleColumn = 'Heads' }
Check 'columns can be chosen' ($r['fabrikam.com'].Rating -eq 'Likely partner')
$bad = New-File 'odd.csv' "Site,Heads`nfabrikam.com,7`n"
Check 'unknown columns are listed in the error' ((Get-Failure { & $tool -Report $bad -OutputFolder (Join-Path $work 'odd') }) -match 'Site, Heads')
$r = Rate "Domain name,People in my org`nfabrikam.com,7`n`"x.com'; Remove-Item C:\`",5`n=cmd,3`n"
Check 'invalid domains are dropped' ($r.Count -eq 1)
$r = Rate "Domain name,People in my org`nmicrosoft.com,2`nmicrosoft-help.com,8`nsupportlogic.com,6`nbigbank.onmicrosoft.com,6`n"
Check 'real Microsoft is fine, imitation is not' ($r['microsoft.com'].Rating -eq 'Likely partner' -and $r['microsoft-help.com'].Rating -eq 'Suspicious')
Check 'the word support alone is not suspicious' ($r['supportlogic.com'].Rating -eq 'Likely partner')
Check 'well-used default domain is a question' ($r['bigbank.onmicrosoft.com'].Rating -eq 'Ask someone')
$r = Rate "Domain name,People in my org`nmail.contoso.com,7`nfabrikam.com,7`ncontoso.co.uk,7`n" @{ OwnDomain = 'contoso.com' }
Check 'own subdomain left out, other ending flagged' (-not $r.ContainsKey('mail.contoso.com') -and $r['contoso.co.uk'].Rating -eq 'Suspicious')

$r = Rate "Domain name,People in my org`nithelpdesk.onmicrosoft.com,6`n"
Check 'IT name on a default domain is still suspicious' ($r['ithelpdesk.onmicrosoft.com'].Rating -eq 'Suspicious')

# --- Review step ---
Check 'refuses to overwrite a review' ((Get-Failure { & $tool -Report (Join-Path $root 'examples/sample-report.csv') -OutputFolder $out }) -match 'already exists')
Check 'refuses while decisions are missing' ((Get-Failure { & $tool -Review $review }) -match 'still need a decision')
Check 'no change script after a refusal' (-not (Test-Path (Join-Path $out 'apply-allowlist.ps1')))
$rows | ForEach-Object { if (-not $_.Decision) { $_.Decision = 'Block' } }
$rows | Export-Csv $review -NoTypeInformation
$text = & $tool -Review $review *>&1 | Out-String
$apply = Join-Path $out 'apply-allowlist.ps1'
Check 'shows who gets cut off' ($text -match 'helpdesk-online.net - 2 people' -and $text -match 'proseware.com - 1 person')
Check 'unused domain is not listed as cut off' ($text -notmatch 'lucernepublishing.com - ')
$errors = $null; [void][Management.Automation.Language.Parser]::ParseFile($apply, [ref]$null, [ref]$errors)
Check 'change script is valid PowerShell' ($errors.Count -eq 0)
$evil = New-File 'evil.csv' "Decision,Domain`nAllow,`"a.com'; Remove-Item x; '`"`n"
Check 'refuses code hidden in a domain' ((Get-Failure { & $tool -Review $evil }) -match 'Not a valid domain')
$none = New-File 'none.csv' "Decision,Domain`nBlock,a1.com`n"
Check 'refuses an empty allowlist' ((Get-Failure { & $tool -Review $none }) -match 'Nothing is marked Allow')
$typo = New-File 'typo.csv' "Decision,Domain`nAlow,a1.com`n"
Check 'refuses a misspelled decision' ((Get-Failure { & $tool -Review $typo }) -match 'must be Allow or Block')

# --- Change script and settings check, against fake Teams commands ---
$global:SetCalls = @()
function global:Get-CsTenantFederationConfiguration { $global:FakeConfig }
function global:Set-CsTenantFederationConfiguration { param($AllowedDomainsAsAList) $global:SetCalls += , @($AllowedDomainsAsAList) }
function New-Config($Allowed, $Federated = $true, $Consumer = $true, $Inbound = $true) {
    [pscustomobject]@{ AllowFederatedUsers = $Federated; AllowedDomains = $Allowed; BlockedDomains = @(); AllowTeamsConsumer = $Consumer; AllowTeamsConsumerInbound = $Inbound; ExternalAccessWithTrialTenants = 'Blocked' }
}
$listConfig = [pscustomobject]@{ AllowedDomain = @([pscustomobject]@{ Domain = 'oldpartner.com' }, [pscustomobject]@{ Domain = 'proseware.com' }) }

$global:FakeConfig = New-Config 'AllowAllKnownDomains'
& $apply *> $null
Check 'preview changes nothing' ($global:SetCalls.Count -eq 0)
$text = & $apply -Apply *>&1 | Out-String
Check 'apply sets exactly the approved domains' ($global:SetCalls.Count -eq 1 -and (($global:SetCalls[0] -join ',') -eq 'adventure-works.com,fabrikam.com,litwareinc.com,northwindtraders.com,tailspintoys.com,wingtiptoys.com'))
Check 'apply saves a backup and shows how to undo' (@(Get-ChildItem $out -Filter 'federation-backup-*.xml').Count -eq 1 -and $text -match 'New-CsEdgeAllowAllKnownDomains')
$global:SetCalls = @(); $global:FakeConfig = New-Config $listConfig
$text = & $apply -Apply *>&1 | Out-String
Check 'existing allowlist is kept, blocked one removed' ($global:SetCalls[0] -contains 'oldpartner.com' -and $global:SetCalls[0] -notcontains 'proseware.com')
Check 'undo restores the old list' ($text -match "'oldpartner.com','proseware.com'")
$global:SetCalls = @(); $global:FakeConfig = New-Config 'AllowAllKnownDomains' $false
& $apply -Apply *> $null
Check 'does nothing if external access is off' ($global:SetCalls.Count -eq 0)

$global:FakeConfig = New-Config 'AllowAllKnownDomains'
$text = & $tool -CheckSettings *>&1 | Out-String
Check 'settings check reports open' ($text -match 'companies: OPEN' -and $text -match 'accounts: OPEN' -and $text -match 'BLOCKED')
$global:FakeConfig = New-Config $listConfig $true $true $false
$text = & $tool -CheckSettings *>&1 | Out-String
Check 'settings check reports approved only' ($text -match 'APPROVED ONLY. 2' -and $text -match 'LIMITED')
$global:FakeConfig = New-Config 'AllowAllKnownDomains' $false $false
$text = & $tool -CheckSettings *>&1 | Out-String
Check 'settings check reports closed' ($text -match 'CLOSED' -and $text -match 'accounts: OFF')
Check 'settings check never changes anything' ($global:SetCalls.Count -eq 0)

Remove-Item function:global:Get-CsTenantFederationConfiguration, function:global:Set-CsTenantFederationConfiguration
Remove-Item $work -Recurse -Force
Write-Host "`n$script:passed passed, $script:failed failed"
if ($script:failed) { exit 1 }
