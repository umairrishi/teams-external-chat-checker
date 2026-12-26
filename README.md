# Teams External Chat Checker

**Close Microsoft Teams to strangers without cutting off the partners your people use.**

By default, any outside organization that also allows external access can chat with your users. Scammers use this to pose as your IT helpdesk. The usual advice is to allow only approved domains. The hard part is knowing which domains to approve.

This script reads the report Teams already has and helps you build that list.

![license](https://img.shields.io/badge/license-MIT-green) ![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207-blue)

## What it does

1. **Sorts every outside domain** into Likely partner, Ask someone or Suspicious, with a reason.
2. **Shows who would be cut off** before you change anything.
3. **Writes a change script** for an admin to read and run. It keeps your existing allowlist, saves a backup and prints the undo steps.

The checker never changes your tenant. It needs no sign-in for steps 1 to 3, and it sends nothing anywhere.

## Try it with the sample data

Download the repository (**Code > Download ZIP**), unzip it, and open PowerShell in that folder.

```powershell
Unblock-File .\Check-TeamsExternalChat.ps1

.\Check-TeamsExternalChat.ps1 -Report .\examples\sample-report.csv -OwnDomain contoso.com -KnownPartners .\examples\known-partners.txt
```

```text
Outside domains found: 12
  Likely partner  6
  Ask someone     2
  Suspicious      4

Suspicious:
  helpdesk-online.net - Name sounds like IT support or Microsoft
  contoso-it.com - Name is very close to contoso.com
  qx7431.onmicrosoft.com - No company domain, only a default Microsoft one
  c0ntoso.com - Name is very close to contoso.com

Ask someone:
  proseware.com - Only 1 person chats with them
  lucernepublishing.com - They made contact and nobody replied
```

If PowerShell says running scripts is disabled, run `Set-ExecutionPolicy -Scope Process RemoteSigned` first. It lasts until you close the window.

## Use it with your own report

**1. Get the report.** In the Teams admin center, go to **Analytics & reports > Usage reports > External domain activity**. Choose the longest date range, run it, and export it to CSV.

**2. Sort the domains.**

```powershell
.\Check-TeamsExternalChat.ps1 -Report .\your-report.csv -OwnDomain yourcompany.com
```

**3. Decide.** Open `external-chat-results\review.csv`. Likely partners already say `Allow`. Check those too, and put `Allow` or `Block` on the rest. Add partners you only call or meet with. Save it as CSV.

**4. See the impact and get the change script.**

```powershell
.\Check-TeamsExternalChat.ps1 -Review .\external-chat-results\review.csv
```

```text
These 4 blocked domain(s) are in use. Tell people before you make the change:
  helpdesk-online.net - 2 people
  contoso-it.com - 1 person
  ...
```

**5. Preview, then apply.** This is the only part that needs a Teams admin sign-in.

```powershell
Connect-MicrosoftTeams
.\external-chat-results\apply-allowlist.ps1          # preview, changes nothing
.\external-chat-results\apply-allowlist.ps1 -Apply   # makes the change
```

## Check your current settings

```powershell
Connect-MicrosoftTeams
.\Check-TeamsExternalChat.ps1 -CheckSettings
```

This tells you whether outside companies, personal Teams accounts and trial tenants can reach your people. It only reads.

## How domains are rated

| Rating | Why |
|---|---|
| **Suspicious** | Looks like your name or a known partner's, sounds like IT support or Microsoft, uses lookalike characters, or has only a little-used `onmicrosoft.com` domain |
| **Likely partner** | On your known partners list, used by 3 or more of your people (`-MinPeople` changes this), or has regular two-way chat |
| **Ask someone** | Everything else |

## Limits

- **Ratings are hints, not proof.** They come from names and usage. A scammer with an ordinary name who reached several people can look like a partner.
- **The report covers chat only.** Partners you only call or meet with won't be in it.
- **Message counts need Teams Premium.** Without it, ratings use the number of people.
- **An allowlist doesn't stop everything.** An approved partner's account can still be hacked.
- **Tested with sample data and fake Teams commands, not yet with a live tenant or a real export.** Column names follow Microsoft's documentation. If yours differ, use `-DomainColumn` and `-PeopleColumn`, and please open an issue.

The report and results name the companies you work with. Don't post them in a public issue.

## Tests

```powershell
.\tests\Run-Tests.ps1
```

## License

MIT. Not affiliated with or endorsed by Microsoft.
