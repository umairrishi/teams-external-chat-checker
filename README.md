# Teams External Chat Checker

**Close Microsoft Teams to strangers without cutting off the partners your people use.**

By default, any outside organization that also allows external access can chat with your users. Scammers use this to pose as your IT helpdesk. The usual advice is to allow only approved domains. The hard part is knowing which domains to approve.

This script signs in, finds the outside companies your people already chat with, and helps you build that list.

![license](https://img.shields.io/badge/license-MIT-green) ![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207-blue)

## What it does

1. **Checks your settings.** It tells you whether outside companies, personal Teams accounts and trial tenants can reach your people.
2. **Finds every outside company** your people chat with, from the Microsoft 365 audit log. There is no report to download.
3. **Sorts them** into Likely partner, Ask someone or Suspicious, with a reason.
4. **Shows who would be cut off** before you change anything.
5. **Writes a change script** for an admin to read and run. It keeps your existing allowlist, saves a backup and prints the undo steps.

The checker only reads your tenant. It never reads message text, and results stay on your computer.

## Run it

Download the repository (**Code > Download ZIP**), unzip it, and open a new PowerShell window in that folder.

```powershell
Set-ExecutionPolicy -Scope Process RemoteSigned
Unblock-File .\Check-TeamsExternalChat.ps1
.\Check-TeamsExternalChat.ps1
```

You sign in twice: once for the audit log and once for the Teams settings. If a Microsoft module is missing, it offers to install it. It looks back 30 days. Use `-Days 90` for longer.

```text
Outside companies: OPEN. Any outside organization can contact your people.
Personal Teams accounts: OPEN. They can start chats with your people.
Trial tenants: BLOCKED.

Outside domains found: 12
  Likely partner  6
  Ask someone     2
  Suspicious      4

Suspicious:
  helpdesk-online.net - Name sounds like IT support or Microsoft
  contoso-it.com - Name is very close to contoso.com
  ...
```

**What you need:** an account with the View-Only Audit Logs role that can also read Teams settings, and audit logging turned on in the tenant. The script tells you if logging is off.

## Decide, then change

**1.** Open `external-chat-results\review.csv`. Likely partners already say `Allow`. Check those too, and put `Allow` or `Block` on the rest. Add partners you only call or meet with. Save it as CSV.

**2.** See the impact and get the change script.

```powershell
.\Check-TeamsExternalChat.ps1 -Review .\external-chat-results\review.csv
```

```text
These 4 blocked domain(s) are in use. Tell people before you make the change:
  helpdesk-online.net - 2 people
  contoso-it.com - 1 person
  ...
```

**3.** Preview, then apply. This needs an account that can manage Teams.

```powershell
.\external-chat-results\apply-allowlist.ps1          # preview, changes nothing
.\external-chat-results\apply-allowlist.ps1 -Apply   # makes the change
```

## Other options

Check only the settings: `.\Check-TeamsExternalChat.ps1 -CheckSettings`

Try it with sample data and no sign-in:

```powershell
.\Check-TeamsExternalChat.ps1 -Report .\examples\sample-report.csv -OwnDomain contoso.com -KnownPartners .\examples\known-partners.txt
```

`-Report` also works with the External domain activity report exported from the Teams admin center.

## How domains are rated

| Rating | Why |
|---|---|
| **Suspicious** | Looks like your name or a known partner's, sounds like IT support or Microsoft, uses lookalike characters, or has only a little-used `onmicrosoft.com` domain |
| **Likely partner** | On your known partners list, used by 3 or more of your people (`-MinPeople` changes this), or has regular two-way chat |
| **Ask someone** | Everything else |

## Limits

- **Ratings are hints, not proof.** They come from names and usage. A scammer with an ordinary name who reached several people can look like a partner.
- **It covers chat only.** Partners you only call or meet with won't be in it.
- **The audit log has limits.** It only goes back as far as your license keeps it, new chats can take hours to appear, and large tenants take a while to search.
- **An allowlist doesn't stop everything.** An approved partner's account can still be hacked.
- **Early version.** The settings check has run on a live tenant. The audit log search and the change script have only been tested with fake Teams data.

The results name the companies you work with. Don't post them in a public issue.

## Tests

```powershell
.\tests\Run-Tests.ps1
```

## License

MIT. Not affiliated with or endorsed by Microsoft.
