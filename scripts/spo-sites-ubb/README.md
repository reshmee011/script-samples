
# Manage SharePoint Usage-Based Billing (UBB) with PowerShell 

## Summary

SharePoint Usage-Based Billing (UBB) lets a site use shared Copilot Credits for supported AI features, such as advanced autofill, faster document processing or any operations which need to be at scale. When credits are unavailable, autofill can fall back to standard processing. Users are prompted within Copilot in SharePoint where credits will be used for task execution with users either accepting credits usage for the task or declining it. 

UBB can be configured per site. A site can manage the **Share Copilot Credits with this site** setting in the SharePoint site's settings experience. The following PowerShell example reports UBB status for SharePoint sites and optionally turns UBB off. 

![Example Screenshot](assets/preview.png)

# [PnP PowerShell](#tab/pnpps)

```powershell
$tenantAdminUrl = Read-Host -Prompt "Enter the SharePoint admin center URL"
$scriptDirectory = $PSScriptRoot

if (-not $scriptDirectory) {
    $scriptDirectory = (Get-Location).Path
}

$logsFolder = Join-Path -Path $scriptDirectory -ChildPath "Logs"
New-Item -Path $logsFolder -ItemType Directory -Force | Out-Null

$timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
$reportOutput = Join-Path -Path $logsFolder -ChildPath "UBBStatus-$timestamp.csv"

# Connect to the SharePoint admin center to enumerate sites.
Connect-PnPOnline -Url $tenantAdminUrl -Interactive -ErrorAction Stop
$sites = Get-PnPTenantSite | Where-Object {
    $_.Template -in @('GROUP#0', 'TEAMCHANNEL#0')
}

$turnOffUBB = (Read-Host -Prompt "Turn off UBB on all listed sites? (yes/no)") -match '^(?i:y|yes)$'

$results = foreach ($site in $sites) {
    $siteUrl = $site.Url
    Write-Host "Processing $siteUrl"

    try {
        Connect-PnPOnline -Url $siteUrl -Interactive -ErrorAction Stop

        $ubb = Invoke-PnPSPRestMethod -Url '/_api/SP.UBB.GetUBB' -Method Get -ErrorAction Stop
        if ($ubb.d) { $ubb = $ubb.d }
        if ($ubb.GetUBB) { $ubb = $ubb.GetUBB }

        if ($turnOffUBB -and $ubb.IsUBB) {
            Invoke-PnPSPRestMethod `
                -Url '/_api/SP.UBB.SetUBB(isUBB=false)' `
                -Method Post `
                -ErrorAction Stop | Out-Null

            # Read the setting again to report its current value.
            $ubb = Invoke-PnPSPRestMethod -Url '/_api/SP.UBB.GetUBB' -Method Get -ErrorAction Stop
            if ($ubb.d) { $ubb = $ubb.d }
            if ($ubb.GetUBB) { $ubb = $ubb.GetUBB }
        }

        [PSCustomObject]@{
            SiteUrl                 = $siteUrl
            IsUBB                   = $ubb.IsUBB
            EnabledDate             = $ubb.EnabledDate
            CurrentUserCreditStatus = $ubb.CurrentUserCreditStatus
            BillingPointOfContact   = $ubb.BillingPointOfContact
        }
    }
    catch {
        Write-Warning "Failed to get or update UBB details for ${siteUrl}: $_"
    }
}

$results | Export-Csv -Path $reportOutput -NoTypeInformation
Write-Host "UBB report saved to $reportOutput"
```

[!INCLUDE [More about PnP PowerShell](../../site/docs/includes/MORE-PNPPS.md)]

***

## Source Credit

Sample first appeared on [Manage SharePoint Usage-Based Billing (UBB) with PowerShell](https://reshmeeauckloo.com/posts/sharepoint-powershell-ubb/)

## Contributors

| Author(s) |
|-----------|
| [Reshmee Auckloo](https://github.com/reshmee011) |


[!INCLUDE [DISCLAIMER](../../site/docs/includes/DISCLAIMER.md)]
<img src="https://m365-visitor-stats.azurewebsites.net/script-samples/scripts/spo-sites-ubb" aria-hidden="true" />
