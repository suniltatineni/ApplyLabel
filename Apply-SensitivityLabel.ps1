<#
.SYNOPSIS
    Apply a Microsoft Purview sensitivity label to non-Office files (.txt, .csv, .msg, etc.) stored in SharePoint / OneDrive.

.DESCRIPTION
    This script provides two approaches:
      1) Set the SharePoint "ComplianceTag" metadata (works as a label metadata flag visible in SharePoint/OneDrive UI).
      2) (Optional) Use a local Microsoft Purview / Azure Information Protection client cmdlet (Set-AIPFileLabel) to apply the label to the file itself (downloads file, labels locally, re-uploads).

    Use either or both approaches. Setting the ComplianceTag is fast and useful for reporting and for labels that do not require encryption. Using the MIP client produces fully labeled/encrypted files where the label has protection to the binary.

.PARAMETER SiteUrl
    The SharePoint or OneDrive site URL (e.g. https://contoso.sharepoint.com/sites/TeamSite or user's OneDrive site URL).

.PARAMETER LibraryName
    The document library name (default: "Documents" / "Shared Documents").

.PARAMETER LabelName
    The display name of the sensitivity label to apply.

.PARAMETER Extensions
    Array of file extensions (without dot) to process. Default: txt,csv,msg

.PARAMETER UseMIP
    Switch. When set, attempt to apply the label using the local MIP/AIP PowerShell client cmdlet (Set-AIPFileLabel). Requires that cmdlet to be available.

.PARAMETER SetComplianceTag
    Switch. When set, update the SharePoint list item field "ComplianceTag" with the label name. Default behavior if neither switch provided: SetComplianceTag.

.PARAMETER LibraryRelativeRoot
    Optional site-relative folder to use as root (eg "Shared Documents" or "Documents"). If omitted the script tries common defaults.

.PARAMETER WhatIf
    Switch. When set, script will run in dry-run mode and won't make changes.

.EXAMPLE
    .\Apply-SensitivityLabel.ps1 -SiteUrl 'https://contoso.sharepoint.com/sites/MySite' -LabelName 'Confidential' -UseMIP -Extensions txt,csv

.NOTES
    Author: Generated helper script
    - You must install and import the PnP.PowerShell module.
    - For UseMIP: install the Microsoft Purview / AzureInformationProtection client PowerShell module that provides Set-AIPFileLabel (or adapt to your environment).
#>

param(
    [Parameter(Mandatory=$true)] [string] $SiteUrl,
    [Parameter(Mandatory=$true)] [string] $LabelName,
    [string] $LibraryName = "Shared Documents",
    [string[]] $Extensions = @('txt','csv','msg'),
    [switch] $UseMIP,
    [switch] $SetComplianceTag,
    [string] $LibraryRelativeRoot = '',
    [switch] $WhatIf
)

function Write-Header {
    param([string]$Text)
    Write-Host "`n==== $Text ====" -ForegroundColor Cyan
}

# Default behavior: if neither switch provided, set compliance tag only
if (-not $UseMIP -and -not $SetComplianceTag) {
    $SetComplianceTag = $true
}

# Ensure PnP.PowerShell available
if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Write-Host "PnP.PowerShell module not found. Installing..." -ForegroundColor Yellow
    if ($WhatIf) {
        Write-Host "WhatIf: Would install PnP.PowerShell module from PSGallery"
    }
    else {
        Install-Module -Name PnP.PowerShell -Scope CurrentUser -Force -AllowClobber
    }
}

Import-Module PnP.PowerShell -ErrorAction Stop

# If UseMIP, verify Set-AIPFileLabel cmdlet is present
if ($UseMIP) {
    if (-not (Get-Command -Name Set-AIPFileLabel -ErrorAction SilentlyContinue)) {
        Write-Warning "Set-AIPFileLabel not found in this session. Install/enable Microsoft Purview/AIP client PowerShell module that exposes Set-AIPFileLabel before using -UseMIP."
        if ($WhatIf) {
            Write-Host "WhatIf: Would proceed without Set-AIPFileLabel available (no MIP labeling will be performed)." -ForegroundColor Yellow
        }
        else {
            throw "Set-AIPFileLabel cmdlet is required for -UseMIP. Aborting."
        }
    }
}

Write-Header "Connecting to SharePoint / OneDrive"
# Interactive connection - user must have access rights to update files/metadata in the target library
if ($WhatIf) {
    Write-Host "WhatIf: Would connect to $SiteUrl" -ForegroundColor Yellow
}
else {
    Connect-PnPOnline -Url $SiteUrl -Interactive -ErrorAction Stop
}

# Determine library root path to enumerate
$rootsToTry = @()
if ($LibraryRelativeRoot -ne '') { $rootsToTry += $LibraryRelativeRoot }
$rootsToTry += $LibraryName
$rootsToTry += 'Documents'
$rootsToTry += 'Shared Documents'

$foundRoot = $null
foreach ($r in $rootsToTry | Select-Object -Unique) {
    try {
        if ($WhatIf) {
            Write-Host "WhatIf: Would check existence of folder '$r' in site." -ForegroundColor Yellow
            $foundRoot = $r
            break
        }
        $folder = Get-PnPFolder -Url $r -ErrorAction SilentlyContinue
        if ($folder) { $foundRoot = $r; break }
    }
    catch { }
}

if (-not $foundRoot) {
    Write-Warning "Could not find a default library folder. Specify -LibraryRelativeRoot or -LibraryName pointing to a valid library root."
    throw "Library root not found"
}

Write-Host "Using library root: $foundRoot" -ForegroundColor Green

# Enumerate files recursively under the root
Write-Header "Enumerating files"
$files = @()
if ($WhatIf) {
    Write-Host "WhatIf: Would enumerate files under: $foundRoot" -ForegroundColor Yellow
}
else {
    # Use Get-PnPFolderItem which returns files and folders; request recursive
    try {
        $folderItems = Get-PnPFolderItem -FolderSiteRelativeUrl $foundRoot -ItemType File -Recursive -ErrorAction Stop
        $files = $folderItems
    }
    catch {
        # fallback: attempt listing via Get-PnPListItem / Caml or Get-PnPList - often list is the library itself
        Write-Host "Get-PnPFolderItem -Recursive failed, attempting fallback via Get-PnPListItem (may be slower)." -ForegroundColor Yellow
        try {
            $list = Get-PnPList -Identity $LibraryName -ErrorAction Stop
            $listItems = Get-PnPListItem -List $list -PageSize 2000 -ScriptBlock { param($items) } -ErrorAction Stop
            foreach ($li in $listItems) {
                if ($li.FieldValues.FileRef) {
                    $files += New-Object psobject -Property @{ ServerRelativeUrl = $li.FieldValues.FileRef; Name = $li.FieldValues.FileLeafRef; ListItem = $li }
                }
            }
        }
        catch {
            throw "Unable to enumerate files from library: $_"
        }
    }
}

if ($WhatIf) {
    Write-Host "WhatIf: Would process files with extensions: $($Extensions -join ', ')" -ForegroundColor Yellow
}
else {
    Write-Host "Found $($files.Count) files (before extension filter)" -ForegroundColor Cyan
}

# Filter files by extension
$extSet = $Extensions | ForEach-Object { $_.TrimStart('.') } | ForEach-Object { $_.ToLowerInvariant() }
$filesToProcess = @()
if ($WhatIf) {
    Write-Host "WhatIf: Listing matching files (simulated):" -ForegroundColor Yellow
    foreach ($e in $extSet) { Write-Host "  * *.$e" }
}
else {
    foreach ($f in $files) {
        $name = if ($f.Name) { $f.Name } elseif ($f.FieldValues -and $f.FieldValues.FileLeafRef) { $f.FieldValues.FileLeafRef } else { $null }
        if (-not $name) { continue }
        $ext = [IO.Path]::GetExtension($name)
        if ($ext -and $ext.Length -gt 1) {
            $ext = $ext.TrimStart('.').ToLowerInvariant()
            if ($extSet -contains $ext) { $filesToProcess += $f }
        }
    }
    Write-Host "Files matching extensions: $($filesToProcess.Count)" -ForegroundColor Green
}

# Temp folder for download when using MIP
$tempRoot = Join-Path -Path $env:TEMP -ChildPath ("ApplyLabel_{0}" -f ([guid]::NewGuid().ToString()))
if ($UseMIP -and -not $WhatIf) { New-Item -Path $tempRoot -ItemType Directory | Out-Null }

# Process files
$processed = 0
$skipped = 0
foreach ($item in $filesToProcess) {
    $fileName = if ($item.Name) { $item.Name } elseif ($item.FieldValues.FileLeafRef) { $item.FieldValues.FileLeafRef } else { '' }
    $serverRelativeUrl = if ($item.ServerRelativeUrl) { $item.ServerRelativeUrl } elseif ($item.FieldValues -and $item.FieldValues.FileRef) { $item.FieldValues.FileRef } else { '' }

    Write-Host "Processing: $fileName" -ForegroundColor White

    if ($SetComplianceTag) {
        Write-Host " - Setting ComplianceTag='$LabelName'" -ForegroundColor DarkYellow
        if ($WhatIf) {
            Write-Host "   WhatIf: would set ComplianceTag on item: $serverRelativeUrl"
        }
        else {
            try {
                # Try to set list item field if list item available
                if ($item.ListItem -ne $null) {
                    Set-PnPListItem -List $LibraryName -Identity $item.ListItem.Id -Values @{ 'ComplianceTag' = $LabelName } -SystemUpdate -ErrorAction Stop
                }
                else {
                    # resolve list item by server relative url -> Get-PnPFile / Get-PnPListItem
                    $li = Get-PnPFile -Url $serverRelativeUrl -AsListItem -ErrorAction SilentlyContinue
                    if ($li -and $li.Id) {
                        Set-PnPListItem -List $LibraryName -Identity $li.Id -Values @{ 'ComplianceTag' = $LabelName } -SystemUpdate -ErrorAction Stop
                    }
                    else {
                        Write-Warning "Unable to find list item for $serverRelativeUrl to set ComplianceTag."
                    }
                }
            }
            catch {
                Write-Warning "Failed to set ComplianceTag: $_"
            }
        }
    }

    if ($UseMIP) {
        Write-Host " - Applying MIP label using local client" -ForegroundColor DarkYellow
        if ($WhatIf) {
            Write-Host "   WhatIf: would download and call Set-AIPFileLabel for $fileName"
        }
        else {
            try {
                $localPath = Join-Path -Path $tempRoot -ChildPath $fileName
                # Ensure directory
                $localDir = [IO.Path]::GetDirectoryName($localPath)
                if (-not (Test-Path $localDir)) { New-Item -Path $localDir -ItemType Directory | Out-Null }

                Get-PnPFile -Url $serverRelativeUrl -Path $tempRoot -FileName $fileName -AsFile -Force -ErrorAction Stop

                # Apply label using Set-AIPFileLabel (the cmdlet may vary depending on installed client) - using LabelName for readability.
                # NOTE: administrators might prefer using LabelId (GUID). Adjust if required in your environment.
                Set-AIPFileLabel -Path $localPath -LabelName $LabelName -Confirm:$false -ErrorAction Stop

                # Upload and overwrite
                $destFolder = [IO.Path]::GetDirectoryName($serverRelativeUrl.TrimStart('/'))
                # PnP Add-PnPFile expects a folder site relative path (e.g. 'Shared Documents/Folder')
                $serverRelativeParts = $serverRelativeUrl -split '/' | Where-Object { $_ -ne '' }
                # Build folder path excluding file name
                $normalizedFolderPath = ($serverRelativeParts[3..($serverRelativeParts.Length - 2)] -join '/')
                if (-not $normalizedFolderPath) { $normalizedFolderPath = $foundRoot }

                Add-PnPFile -Path $localPath -Folder $normalizedFolderPath -Overwrite -ErrorAction Stop

                # Optionally re-apply ComplianceTag metadata after upload
                try {
                    $li = Get-PnPFile -Url $serverRelativeUrl -AsListItem -ErrorAction SilentlyContinue
                    if ($li -and $li.Id) {
                        Set-PnPListItem -List $LibraryName -Identity $li.Id -Values @{ 'ComplianceTag' = $LabelName } -SystemUpdate -ErrorAction SilentlyContinue
                    }
                }
                catch { }

                Remove-Item -Path $localPath -Force -ErrorAction SilentlyContinue
            }
            catch {
                Write-Warning "MIP apply failed for $fileName: $_"
            }
        }
    }

    $processed++
}

Write-Header "Summary"
Write-Host "Processed: $processed" -ForegroundColor Green
if ($tempRoot -and (Test-Path $tempRoot)) {
    try { Remove-Item -Path $tempRoot -Recurse -Force -ErrorAction SilentlyContinue } catch { }
}

Write-Host "Done." -ForegroundColor Cyan

# Disconnect
if (-not $WhatIf) { Disconnect-PnPOnline }
