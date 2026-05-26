# Export-M365Vcards

Exports licensed Microsoft 365 users from a tenant into a single vCard 3.0 file
formatted to import cleanly into Google Contacts, plus a CSV sidecar for review.

## What it includes per user
- Display name, first/last name
- Primary email (mail attribute, falls back to UPN)
- Job title, department, company
- Work phone(s) and mobile phone (if set)
- Profile photo, base64-embedded (if set)

## Requirements
- PowerShell 7+ (works on macOS, Windows, Linux)
- Microsoft Graph PowerShell SDK:
```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
```
- Graph permissions (consented on first run): `User.Read.All`, `Organization.Read.All`

## Usage

List available licenses in your tenant first to find the SKU part numbers you want:
```powershell
./Export-M365Vcards.ps1 -ListSkus
```

Export only M365 Business Standard + Business Premium users:
```powershell
./Export-M365Vcards.ps1 -SkuPartNumbers O365_BUSINESS_PREMIUM, SPB
```

Export every licensed user, no photos, default filenames:
```powershell
./Export-M365Vcards.ps1 -NoPhotos
```

Custom output paths:
```powershell
./Export-M365Vcards.ps1 -OutFile ./columinate.vcf -CsvFile ./columinate.csv
```

## Parameters
| Param              | Default                                  | Notes |
|--------------------|------------------------------------------|-------|
| `-OutFile`         | `./M365-Directory_<yyyy-MM-dd>.vcf`      | Output vCard path |
| `-CsvFile`         | Same name as `-OutFile`, `.csv` ext      | CSV sidecar path |
| `-SkuPartNumbers`  | (empty = any licensed user)              | One or more SKU part numbers; see `-ListSkus` |
| `-IncludeDisabled` | off                                      | Include `accountEnabled=false` users |
| `-NoPhotos`        | off                                      | Skip photo download (much faster) |
| `-NoCsv`           | off                                      | Skip CSV sidecar |
| `-ListSkus`        | —                                        | Print tenant SKUs and exit |

## Common SKU part numbers
| Plan                         | SkuPartNumber              |
|------------------------------|----------------------------|
| M365 Business Basic          | `O365_BUSINESS_ESSENTIALS` |
| M365 Business Standard       | `O365_BUSINESS_PREMIUM`    |
| M365 Business Premium        | `SPB`                      |
| M365 Apps for Business       | `O365_BUSINESS`            |
| M365 E3 / E5                 | `SPE_E3` / `SPE_E5`        |
| Exchange Online Plan 1 / 2   | `EXCHANGESTANDARD` / `EXCHANGEENTERPRISE` |

Always confirm with `-ListSkus` — tenant inventory varies.

## Importing into Google Contacts
1. Go to https://contacts.google.com → **Import**
2. Select the `.vcf`
3. Suggested: import into a throwaway/test Google account first to spot-check
4. Within 30 days you can bulk-undo from Contacts → **Trash** / **Undo changes**

## Notes / gotchas
- vCard 3.0 with inline base64 photos is the most reliable format for Google Contacts.
- Users without a photo are skipped silently — no error.
- The CSV is for human review, not for Google Contacts import (use the `.vcf` for that).
- Re-running with the same `-OutFile` overwrites both files.