<#
====================================================================================
Script Name: 25-Audit-M365AdminActivityReport.ps1
Description: Administrator Activity and Privileged Actions Audit
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [datetime]$StartDate = (Get-Date).AddDays(-7),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [string]$AdminUser,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("AzureActiveDirectory","Exchange","SharePoint","Teams","All")]
    [string]$Workload = "All",

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)


Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Administrator Activity Audit" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Validate dates
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Invalid date range."
}

$dateRange = (New-TimeSpan -Start $StartDate -End $EndDate).Days
if ($dateRange -gt 90) {
    Write-Host "WARNING: Adjusting to 90-day limit." -ForegroundColor Yellow
    $StartDate = (Get-Date).AddDays(-90)
}

Write-Host "Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Cyan

# Connect
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

# Admin operations list
# Faz 5.2c: Entra islemleri Learn "Audit log activities" (Role / User administration)
# adlariyla, sondaki noktayla birlikte. Eski "Set-MsolUser" bir denetim islem adi degildi
# (hicbir kayitla eslesmezdi); Entra kullanici degisiklikleri "Update user." olarak kaydedilir.
$adminOps = @(
    "Add member to role.",
    "Remove member from role.",
    "Add user.",
    "Delete user.",
    "Update user.",
    "Reset user password.",
    "Set force change user password.",
    "Change user license.",
    "Set license properties.",
    "Add-RoleGroupMember",
    "Set-Mailbox",
    "Set-User",
    "New-TransportRule",
    "Set-TransportRule",
    "Remove-TransportRule",
    "New-InboundConnector",
    "Set-OrganizationConfig",
    "Set-SharingPolicy",
    "Add-MailboxPermission",
    "Add-RecipientPermission",
    "Set-CASMailbox"
)

# Search
Write-Host "Searching for admin activities..." -ForegroundColor Cyan
$script:Results = @()

try {
    $searchParams = @{
        StartDate = $StartDate
        EndDate = $EndDate
        ResultSize = 5000
    }
    
    if ($AdminUser) {
        $searchParams.Add("UserIds", $AdminUser)
    }
    
    if ($Workload -ne "All") {
        # Faz 5.2c: -Workload degerleri AuditLogRecordType adi degil (Learn, Management Activity
        # API schema): "Exchange" ve "Teams" diye kayit turu yok; dogrudan gonderilince arama hata verir.
        # Exchange yonetici cmdlet'leri ExchangeAdmin (1); Teams etkinlikleri MicrosoftTeams (25).
        # Teams yonetim merkezi kayitlari (MicrosoftTeamsAdmin, 57) bu secime dahil degildir.
        $recordTypeMap = @{
            AzureActiveDirectory = 'AzureActiveDirectory'
            Exchange             = 'ExchangeAdmin'
            SharePoint           = 'SharePoint'
            Teams                = 'MicrosoftTeams'
        }
        $searchParams.Add("RecordType", $recordTypeMap[$Workload])
    }
    
    $auditRecords = @((Invoke-M365AuditLogSearch -Parameters $searchParams -Source 'Birleşik denetim günlüğü (yönetici etkinlikleri)').Records)
    
    Write-Host "Found $(@($auditRecords).Count) audit record(s). Filtering admin activities...`n" -ForegroundColor Green
    
    foreach ($record in $auditRecords) {
        try {
            $auditData = $record.AuditData | ConvertFrom-Json
            
            # Filter for admin operations
            $isAdminOp = $false
            foreach ($op in $adminOps) {
                if ($record.Operations -like "*$op*") {
                    $isAdminOp = $true
                    break
                }
            }
            
            # Faz 5.2c: UserType bir sayi (Self.UserType, Edm.Int32; 2 = Admin). Onceki "Admin" metniyle
            # karsilastirma hicbir kayitta tutmuyordu. Entra yonetici islemleri UserType 0 ile
            # kaydedilir (Learn); onlar yukaridaki islem listesiyle yakalanir.
            $isAdminUser = ([string](Get-M365PropValue $auditData 'UserType')) -eq '2'
            if (-not $isAdminOp -and -not $isAdminUser) {
                continue
            }

            $params = Get-M365PropValue $auditData 'Parameters'
            $script:Results += [PSCustomObject]@{
                TimeStamp = $record.CreationDate
                AdminUser = $record.UserIds
                Operation = $record.Operations
                Workload = Get-M365PropValue $auditData 'Workload'
                TargetObject = Get-M365PropValue $auditData 'ObjectId'
                ClientIP = Get-M365PropValue $auditData 'ClientIP'
                UserAgent = Get-M365PropValue $auditData 'UserAgent'
                ResultStatus = Get-M365PropValue $auditData 'ResultStatus'
                Parameters = if ($params) { ($params | ConvertTo-Json -Compress) } else { "N/A" }
                AuditDataJson = $record.AuditData
            }
        }
        catch {
            Write-Warning "Parse error: $_"
        }
    }
}
catch {
    Stop-M365Script -Message "Search error: $_" -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Admin Activity Summary:" -ForegroundColor Green
    Write-Host "  Total Admin Actions: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Unique Admins: $(@($script:Results | Select-Object -Unique AdminUser).Count)" -ForegroundColor White
    Write-Host "  Unique Operations: $(@($script:Results | Select-Object -Unique Operation).Count)" -ForegroundColor White
    
    Write-Host "`n  Top Admin Operations:" -ForegroundColor Cyan
    $script:Results | Group-Object Operation | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    Write-Host "`n  Top Administrators:" -ForegroundColor Cyan
    $script:Results | Group-Object AdminUser | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count) actions" -ForegroundColor White
    }
    
    $admCols = @(
        @{ Name='TimeStamp'; Label='Zaman' },
        @{ Name='AdminUser'; Label='Yönetici' },
        @{ Name='Operation'; Label='İşlem' },
        @{ Name='Workload'; Label='İş yükü' },
        @{ Name='TargetObject'; Label='Hedef nesne' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='UserAgent'; Label='Tarayıcı/istemci' },
        @{ Name='ResultStatus'; Label='Sonuç' },
        @{ Name='Parameters'; Label='Parametreler' }
    )
    $admSummary = @(
        @{ Label='Yönetici işlemi'; Value=$script:Results.Count },
        @{ Label='Farklı yönetici'; Value=@($script:Results | Select-Object -Unique AdminUser).Count; Tone='info' },
        @{ Label='Farklı işlem'; Value=@($script:Results | Select-Object -Unique Operation).Count; Tone='info' }
    )
    $admNotes = @('Yönetici etkinliklerini yetkisiz değişiklikler açısından düzenli olarak gözden geçirin.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Yönetici Etkinlikleri Denetimi' `
        -Subtitle "Ayrıcalıklı işlemler — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Yonetici_Etkinlikleri' `
        -Columns $admCols -Summary $admSummary -Notes $admNotes `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No admin activities found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
