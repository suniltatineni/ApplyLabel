# Apply-SensitivityLabel.ps1

## Purpose

This repository contains `Apply-SensitivityLabel.ps1`, a PowerShell helper that applies Microsoft Purview sensitivity labels to non-Office files (.txt, .csv, .msg, etc.) stored in SharePoint Online / OneDrive.

## Approaches implemented

1. Set the SharePoint list item metadata field `ComplianceTag` to the label display name. This is fast and makes the label visible in the SharePoint UI and in reporting.
2. (Optional) Use a local Microsoft Purview / Azure Information Protection client cmdlet (`Set-AIPFileLabel`) to apply the label to the file bytes. The script downloads matching files, labels them locally, and uploads them back (overwriting). Use this when your label includes encryption or content marking that must be persisted into the file.

## Prerequisites

- Windows PowerShell (or PowerShell 7+). The examples use PowerShell on Windows.
- Install the PnP.PowerShell module (interactive auth to SharePoint):

```powershell
Install-Module -Name PnP.PowerShell -Scope CurrentUser -Force
```

- A user account that has write access to the target library (or an app registration with appropriate permissions for app-only scenarios). For interactive runs, you'll sign-in when the script calls `Connect-PnPOnline -Interactive`.

- If you want to use the MIP/AIP local labeling approach (`-UseMIP`):
  - Install the Microsoft Purview / Azure Information Protection client PowerShell module that exposes `Set-AIPFileLabel` (this may be the legacy `AzureInformationProtection` module or the newer Information Protection client depending on your environment). Confirm `Get-Command Set-AIPFileLabel` returns the cmdlet before using `-UseMIP`.
  - Running `Set-AIPFileLabel` typically requires the user to be signed in and appropriate licensing in your tenant.

## Permissions

To update list item metadata (set `ComplianceTag`) you need permission to edit items in the library. For the MIP client approach, you need the ability to download and upload files and to apply the chosen sensitivity label.

## Usage

Open PowerShell and run the script. Example:

```powershell
# Apply only the ComplianceTag metadata (fast)
.\Apply-SensitivityLabel.ps1 -SiteUrl 'https://contoso.sharepoint.com/sites/MySite' -LabelName 'Confidential' -LibraryName 'Shared Documents' -Extensions txt,csv,msg

# Apply both ComplianceTag and label files via local MIP client (requires Set-AIPFileLabel available)
.\Apply-SensitivityLabel.ps1 -SiteUrl 'https://contoso.sharepoint.com/sites/MySite' -LabelName 'Confidential' -UseMIP -SetComplianceTag -Extensions txt,csv,msg

# Dry-run
.\Apply-SensitivityLabel.ps1 -SiteUrl 'https://contoso.sharepoint.com/sites/MySite' -LabelName 'Confidential' -WhatIf
```

## Important notes and troubleshooting

- The script uses `ComplianceTag` as the internal column name used by SharePoint for sensitivity labels. If your tenant uses a different field name for compliance/sensitivity, update the script where `ComplianceTag` is used.
- The script attempts to detect the library root using common library names (`Shared Documents`, `Documents`) and an optional `-LibraryRelativeRoot` parameter if your library has a different root path.
- The MIP labeling flow downloads files to a temporary folder. Ensure you have disk space for the largest file(s) you will process.
- Label names vs Label IDs: the script calls `Set-AIPFileLabel -LabelName <LabelName>`. If your environment requires using LabelId (GUID) replace the call accordingly.

## Security and safety

- Test the script in a small test site/library first. Run with `-WhatIf` to verify which items would be affected.
- Have a rollback plan (versioning enabled in the library helps). The script overwrites files when using the MIP re-upload path.

## Next steps and improvements

- Add app-only authentication support using a certificate and app registration (PnP PowerShell supports that). This is useful for automation.
- Use Microsoft Graph or the Microsoft Information Protection SDK for high-scale/enterprise labeling (to avoid download-upload churn).
- Add logging and progress reporting to a CSV for auditability.

If you want, I can:

- Add app-only auth support to the script (provide steps to register the app and required permissions).
- Convert the MIP flow to use label GUIDs (LabelId) instead of LabelName.
- Add a reconciliation/reporting CSV output listing files changed and results.
