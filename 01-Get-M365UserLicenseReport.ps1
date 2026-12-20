<#
====================================================================================
Script Name: 1-Get-M365UserLicenseReport.ps1
Description: Comprehensive Microsoft 365 user license assignment and usage report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

SCRIPT HIGHLIGHTS:
• Retrieves all licensed users across the Microsoft 365 tenant
• Displays detailed license SKU assignments per user
• Shows enabled/disabled service plans within each license
• Exports friendly license names (E3, E5, F3, etc.)
• Supports filtering by license type or user
• Includes license cost estimation capabilities
• Generates timestamped CSV reports
• MFA-compatible authentication
• NO API calls inside loops (uses hashtable lookups)
• Comprehensive error handling with try/catch/finally
• Progress indicators for long operations

REQUIREMENTS:
• Microsoft.Graph.Users module
• Microsoft.Graph.Identity.DirectoryManagement module
• User.Read.All permission
• LicenseAssignment.Read.All permission

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Specific user to query")]
    [string]$UserPrincipalName,

    [Parameter(Mandatory=$false, HelpMessage="Filter by license: SKU GUID (SkuId) or SkuPartNumber (e.g. SPE_E5)")]
    [string]$LicenseSkuId,

    [Parameter(Mandatory=$false, HelpMessage="Include disabled user accounts")]
    [switch]$IncludeDisabledUsers,

    [Parameter(Mandatory=$false, HelpMessage="Show service plans for each license")]
    [switch]$ShowServicePlans,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

Set-StrictMode -Version Latest

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput
$ErrorActionPreference = "Stop"

# Initialize script variables
$script:Results = @()
$script:SkuLookup = @{}

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 User License Report Generator" -ForegroundColor Green
Write-Host "Pre-release (v0.x) - see README: Bilinen sorunlar" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
Write-Host "Validating required modules..." -ForegroundColor Cyan
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Users", "Microsoft.Graph.Identity.DirectoryManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host ""

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("User.Read.All", "LicenseAssignment.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

# License SKU friendly name mapping
# NOT: SKU kodlari her zaman urun adiyla ayni degildir!
#   O365_BUSINESS_PREMIUM  = Microsoft 365 Business STANDARD (eski ad; icinde PREMIUM gecer)
#   SPB                    = Microsoft 365 Business PREMIUM
$skuMappings = @{
    # --- Isletme (Business) paketleri ---
    "O365_BUSINESS_ESSENTIALS" = "Microsoft 365 Business Basic"
    "O365_BUSINESS_PREMIUM"    = "Microsoft 365 Business Standard"
    "SPB"                      = "Microsoft 365 Business Premium"
    "O365_BUSINESS"            = "Microsoft 365 Apps for business"
    "SMB_BUSINESS"             = "Microsoft 365 Business (eski)"
    "SMB_BUSINESS_ESSENTIALS"  = "Microsoft 365 Business Basic (eski)"
    "SMB_BUSINESS_PREMIUM"     = "Microsoft 365 Business Premium (eski)"

    # --- Kurumsal (Enterprise) paketleri ---
    "SPE_E3"                   = "Microsoft 365 E3"
    "SPE_E5"                   = "Microsoft 365 E5"
    "SPE_F1"                   = "Microsoft 365 F1"
    "DESKLESSPACK"             = "Microsoft 365 F3"
    "ENTERPRISEPREMIUM"        = "Office 365 E5"
    "ENTERPRISEPACK"           = "Office 365 E3"
    "STANDARDPACK"             = "Office 365 E1"

    # --- Guvenlik / kimlik ---
    "AAD_PREMIUM"              = "Microsoft Entra ID P1"
    "AAD_PREMIUM_P2"           = "Microsoft Entra ID P2"
    "EMS"                      = "Enterprise Mobility + Security E3"
    "EMSPREMIUM"               = "Enterprise Mobility + Security E5"
    "INTUNE_A"                 = "Microsoft Intune Plan 1"
    "ATP_ENTERPRISE"           = "Microsoft Defender for Office 365 P1"
    "THREAT_INTELLIGENCE"      = "Microsoft Defender for Office 365 P2"

    # --- Tekil servis paketleri ---
    "EXCHANGESTANDARD"         = "Exchange Online (Plan 1)"
    "EXCHANGEENTERPRISE"       = "Exchange Online (Plan 2)"
    "SHAREPOINTSTANDARD"       = "SharePoint Online (Plan 1)"
    "SHAREPOINTENTERPRISE"     = "SharePoint Online (Plan 2)"
    "TEAMS_EXPLORATORY"        = "Microsoft Teams Exploratory"
    "POWER_BI_PRO"             = "Power BI Pro"
    "POWER_BI_PREMIUM_PER_USER" = "Power BI Premium Per User"
    "POWER_BI_STANDARD"        = "Power BI Free"
    "PROJECTPROFESSIONAL"      = "Project Plan 3"
    "PROJECTPREMIUM"           = "Project Plan 5"
    "PROJECTESSENTIALS"        = "Project Plan 1"
    "VISIOCLIENT"              = "Visio Plan 2"
    "VISIONLINE"               = "Visio Plan 1"
    "STREAM"                   = "Microsoft Stream"
    "FLOW_FREE"                = "Power Automate Free"
    "POWERAPPS_VIRAL"          = "Power Apps Trial"
}

# Retrieve organization license SKUs ONCE (critical: no API calls in loops)
Write-Host "Retrieving organization license SKUs..." -ForegroundColor Cyan

try {
    $subscribedSkus = @(Get-MgSubscribedSku -All -ErrorAction Stop)
    Write-Host "Retrieved $($subscribedSkus.Count) license SKU(s)." -ForegroundColor Green

    # Create hashtable for FAST lookups (no API calls in user loop)
    foreach ($sku in $subscribedSkus) {
        $script:SkuLookup[$sku.SkuId] = $sku
    }

    Write-Host "SKU lookup table created for optimized processing.`n" -ForegroundColor Green
}
catch {
    Write-Host "Error retrieving license SKUs: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Ensure you have LicenseAssignment.Read.All permission." -ForegroundColor Yellow
    # oturum acik birakilir (hata olsa da tekrar giris gerekmesin)
    Stop-M365Script -Message "Error retrieving license SKUs: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Retrieve users
Write-Host "Retrieving user license information..." -ForegroundColor Cyan

try {
    $users = @()

    if ($UserPrincipalName) {
        $users = @(Get-MgUser -UserId $UserPrincipalName `
            -Property DisplayName, UserPrincipalName, AccountEnabled, AssignedLicenses, LicenseAssignmentStates `
            -ErrorAction Stop)
        Write-Host "Retrieved specific user: $UserPrincipalName" -ForegroundColor Green
    }
    else {
        $filter = "assignedLicenses/`$count ne 0"
        if (-not $IncludeDisabledUsers) {
            $filter += " and accountEnabled eq true"
        }

        $users = Get-MgUser -Filter $filter `
            -ConsistencyLevel eventual `
            -CountVariable userCount `
            -All `
            -Property DisplayName, UserPrincipalName, AccountEnabled, AssignedLicenses, LicenseAssignmentStates `
            -ErrorAction Stop

        Write-Host "Retrieved $(@($users).Count) licensed user(s)." -ForegroundColor Green
    }

    Write-Host "Processing users...`n" -ForegroundColor Cyan

    $progressCounter = 0

    foreach ($user in $users) {
        $progressCounter++
        Write-Progress -Activity "Processing Users" `
            -Status "User $progressCounter of $(@($users).Count): $($user.UserPrincipalName)" `
            -PercentComplete (($progressCounter / @($users).Count) * 100)

        if ($user.AssignedLicenses.Count -gt 0) {
            foreach ($license in $user.AssignedLicenses) {
                $skuId = $license.SkuId

                # Lookup SKU from hashtable (FAST - no API call)
                if ($script:SkuLookup.ContainsKey($skuId)) {
                    $subscribedSku = $script:SkuLookup[$skuId]
                    $skuPartNumber = $subscribedSku.SkuPartNumber
                    $friendlyName = if ($skuMappings.ContainsKey($skuPartNumber)) {
                        $skuMappings[$skuPartNumber]
                    } else {
                        $skuPartNumber
                    }

                    # Apply license filter if specified
                    # Accept either the SKU GUID (SkuId) or the SkuPartNumber (e.g. SPE_E5)
                    if ($LicenseSkuId -and ([string]$skuId -ne $LicenseSkuId) -and ($skuPartNumber -ne $LicenseSkuId)) {
                        continue
                    }

                    $servicePlans = ""
                    if ($ShowServicePlans -and $subscribedSku.ServicePlans) {
                        $servicePlans = ($subscribedSku.ServicePlans |
                            ForEach-Object { $_.ServicePlanName }) -join "; "
                    }

                    $obj = [PSCustomObject]@{
                        DisplayName = $user.DisplayName
                        UserPrincipalName = $user.UserPrincipalName
                        AccountEnabled = $user.AccountEnabled
                        LicenseName = $friendlyName
                        LicenseSKU = $skuPartNumber
                        SkuId = $skuId
                        ServicePlans = $servicePlans
                        ConsumedUnits = $subscribedSku.ConsumedUnits
                        TotalUnits = if ($subscribedSku.PrepaidUnits) { $subscribedSku.PrepaidUnits.Enabled } else { 0 }
                        AvailableUnits = if ($subscribedSku.PrepaidUnits) {
                            $subscribedSku.PrepaidUnits.Enabled - $subscribedSku.ConsumedUnits
                        } else { 0 }
                        ReportDate = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
                    }

                    $script:Results += $obj
                }
                else {
                    Write-Warning "Unknown SKU ID for user $($user.UserPrincipalName): $skuId"
                }
            }
        }
    }

    Write-Progress -Activity "Processing Users" -Completed

    Write-Host "`nProcessing completed successfully." -ForegroundColor Green
}
catch {
    Write-Host "Error retrieving or processing users: $($_.Exception.Message)" -ForegroundColor Red
    Write-Progress -Activity "Processing Users" -Completed
    # oturum acik birakilir (hata olsa da tekrar giris gerekmesin)
    Stop-M365Script -Message "Error retrieving or processing users: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "License Assignment Summary:" -ForegroundColor Green
    Write-Host "  Total License Assignments: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Unique Users: $(@($script:Results | Select-Object -Unique UserPrincipalName).Count)" -ForegroundColor White
    Write-Host "  Unique License Types: $(@($script:Results | Select-Object -Unique LicenseSKU).Count)" -ForegroundColor White

    # License breakdown
    Write-Host "`n  Assignments by License Type:" -ForegroundColor Cyan
    $script:Results | Group-Object LicenseName | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }


    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

    # Display sample results
    Write-Host "Sample Results (First 10):" -ForegroundColor Yellow
    $script:Results | Select-Object -First 10 |
        Format-Table DisplayName, UserPrincipalName, LicenseName, AccountEnabled -AutoSize

    $licenseCols = @(
        @{ Name = 'DisplayName';       Label = 'Ad Soyad' },
        @{ Name = 'UserPrincipalName'; Label = 'Kullanıcı adı (UPN)' },
        @{ Name = 'AccountEnabled';    Label = 'Hesap aktif' },
        @{ Name = 'LicenseName';       Label = 'Lisans' },
        @{ Name = 'LicenseSKU';        Label = 'Lisans kodu (SKU)' },
        @{ Name = 'ConsumedUnits';     Label = 'Kullanılan adet' },
        @{ Name = 'TotalUnits';        Label = 'Toplam adet' },
        @{ Name = 'AvailableUnits';    Label = 'Boş adet' }
    )
    if ($ShowServicePlans) { $licenseCols += @{ Name = 'ServicePlans'; Label = 'Hizmet planları' } }

    $disabledWithLicense = @($script:Results | Where-Object { -not $_.AccountEnabled }).Count
    $licenseSummary = @(
        @{ Label = 'Toplam lisans ataması'; Value = $script:Results.Count },
        @{ Label = 'Lisanslı kullanıcı';    Value = @($script:Results | Select-Object -ExpandProperty UserPrincipalName -Unique).Count },
        @{ Label = 'Farklı lisans türü';    Value = @($script:Results | Select-Object -ExpandProperty LicenseSKU -Unique).Count },
        @{ Label = 'Devre dışı hesapta lisans'; Value = $disabledWithLicense; Tone = $(if ($disabledWithLicense -gt 0) { 'warn' } else { 'ok' }) }
    )
    $licenseNotes = @()
    if ($disabledWithLicense -gt 0) { $licenseNotes += "Devre dışı $disabledWithLicense hesapta lisans atanmış görünüyor; lisans geri alınarak maliyet azaltılabilir." }

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Kullanıcı Lisans Raporu' `
        -Subtitle 'Kullanıcılara atanmış lisanslar ve kullanım durumu' `
        -BaseName 'M365_Lisans_Raporu' `
        -Columns $licenseCols -Summary $licenseSummary -Notes $licenseNotes `
        -BadgeRules @{ AccountEnabled = @{ 'True' = 'ok'; 'False' = 'bad' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "`nNo licensed users found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect

Write-Host "`nScript completed successfully.`n" -ForegroundColor Green
exit 0
