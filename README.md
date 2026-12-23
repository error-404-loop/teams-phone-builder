# Teams Phone Builder

Browser-based bulk PowerShell command generator for Microsoft Teams Phone rollouts.

Paste a CSV (or drop a file), review validation, and copy ready-to-run `MicrosoftTeams` PowerShell. Everything stays on your machine.

## Privacy

Teams Phone Builder is a static page. Parsing, validation, and script generation run **100% locally in your browser**. No CSV, phone number, or user data is uploaded or sent to a server.

Use placeholders in screenshots, issues, and pull requests. Do not paste real tenant users, phone numbers, or LocationIds into this repository.

## What it does

Two modes:

1. **Bulk Assign** — generate `Set-CsPhoneNumberAssignment` (and optional policy grants) from the Microsoft FastTrack Teams Phone CSV layout.
2. **Bulk Offboard (Remove Numbers)** — generate `Remove-CsPhoneNumberAssignment -Identity '<UPN>' -RemoveAll` from a UPN list or CSV.

Input options:

- Paste CSV or tab-separated text (Excel copy/paste)
- Drag-and-drop or file picker for `.csv`
- Load Sample Data (fake `contoso.com` users only)
- Download CSV Template

The preview table flags invalid rows. Only valid rows are written into the generated script. Pilot mode can emit the first 3 valid users so you can test before a full run.

## CSV columns (Bulk Assign)

| Column | Required | Notes |
| --- | --- | --- |
| `UserPrincipalName` | Yes | User sign-in, email-like format |
| `PhoneNumber` | Yes | E.164, for example `+15755550100` |
| `PhoneNumberType` | Yes | `CallingPlan`, `OperatorConnect`, or `DirectRouting` (case-insensitive) |
| `LocationId` | When `CallingPlan` | Emergency location GUID. Optional for other types |
| `VoiceRoutingPolicy` | No | When present, emits `Grant-CsOnlineVoiceRoutingPolicy` |
| `TeamsCallingPolicy` | No | When present, emits `Grant-CsTeamsCallingPolicy` |

Bulk Offboard accepts a `UserPrincipalName` column or a plain newline list of UPNs.

## Sample placeholders

Sample data uses only fake values:

- Users such as `alex.wilber@contoso.com`
- Numbers `+15755550100` through `+15755550104`
- LocationId `00000000-0000-0000-0000-000000000001`

Replace every placeholder with values from your own tenant before you run anything.

## Run locally

No build step. Serve the folder with any static file server, or open `index.html` from a local web server:

```bash
python3 -m http.server 8080
```

Then visit `http://localhost:8080`.

## GitHub Pages

This repository is plain HTML, CSS, and JavaScript, so GitHub Pages can serve it directly from `main`:

1. Open the repository **Settings**.
2. Go to **Pages**.
3. Set **Source** to **Deploy from a branch**.
4. Choose branch **main** and folder **/ (root)**.
5. Save. After GitHub publishes the site, open the Pages URL for this repository.

The live site still runs entirely in the visitor's browser.

## Tests

Core parsing, validation, and generation live in `js/core.js` and can be tested with Node:

```bash
node --test tests/core.test.js
```

## Generated commands

For each valid Bulk Assign row the tool can emit:

```powershell
Set-CsPhoneNumberAssignment -Identity '<UPN>' -PhoneNumber '<PhoneNumber>' -PhoneNumberType <Type>
Grant-CsOnlineVoiceRoutingPolicy -Identity '<UPN>' -PolicyName '<VoiceRoutingPolicy>'
Grant-CsTeamsCallingPolicy -Identity '<UPN>' -PolicyName '<TeamsCallingPolicy>'
```

`-LocationId` is added when the CSV provides one. Optional header and verification toggles add `Connect-MicrosoftTeams`, a tenant display-name check, and a `Get-CsOnlineUser` voice snapshot.

Review every command, confirm you are connected to the intended tenant, and pilot with a small set of users before a full rollout.

## Disclaimer

This is a helper for building PowerShell. It is not official Microsoft guidance. Test in a lab or with pilot users first. You are responsible for the commands you run in your tenant.
