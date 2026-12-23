<#
.SYNOPSIS
    Uzun süredir oturum açmayan etkin hesapları listeler.

.DESCRIPTION
    Son oturum açma tarihini eşik gün sayısıyla karşılaştırır. Devre dışı hesaplar incelenmez. Hiç
    oturum açmamış hesaplar yalnızca -IncludeNeverSignedIn ile listelenir.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER InactiveDays
    Bu kadar gündür oturum açmayan hesap pasif sayılır (1-365). Varsayılan: 90.

.PARAMETER Department
    Yalnızca bu departmandaki kullanıcılar. Departman adı tam eşleşmelidir.

.PARAMETER LicensedOnly
    Yalnızca lisansı olan kullanıcıları inceler.

.PARAMETER IncludeNeverSignedIn
    Hiç oturum açmamış hesapları da listeler.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.PARAMETER Disconnect
    Script bitince açık Microsoft 365 oturumlarını kapatır. Verilmezse oturum sonraki raporlar için
    açık kalır.

.EXAMPLE
    .\02-Get-M365InactiveUsersReport.ps1

    90 gündür oturum açmayan hesapları listeler.

.EXAMPLE
    .\02-Get-M365InactiveUsersReport.ps1 -InactiveDays 180 -LicensedOnly -IncludeNeverSignedIn

    Lisansı olduğu halde 180 gündür veya hiç oturum açmamış hesapları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.Reports,
        Microsoft.Graph.Users
    Graph izinleri: AuditLog.Read.All, LicenseAssignment.Read.All, User.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Number of days to consider user inactive")]
    [ValidateRange(1, 365)]
    [int]$InactiveDays = 90,
    
    [Parameter(Mandatory=$false, HelpMessage="Filter by specific department")]
    [string]$Department,
    
    [Parameter(Mandatory=$false, HelpMessage="Only include users with licenses")]
    [switch]$LicensedOnly,
    
    [Parameter(Mandatory=$false, HelpMessage="Include users who never signed in")]
    [switch]$IncludeNeverSignedIn,
    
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

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Inactive Users Report Generator" -ForegroundColor Green
Write-Host "Pre-release (v0.x) - see README: Bilinen sorunlar" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
Write-Host "Validating required modules..." -ForegroundColor Cyan
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Users", "Microsoft.Graph.Reports", "Microsoft.Graph.Identity.DirectoryManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host ""

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("User.Read.All", "AuditLog.Read.All", "LicenseAssignment.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365InactiveUser -InactiveDays $InactiveDays -Department $Department -LicensedOnly:$LicensedOnly -IncludeNeverSignedIn:$IncludeNeverSignedIn
}
catch {
    Write-Host "Error retrieving or analyzing users: $($_.Exception.Message)" -ForegroundColor Red
    Write-Progress -Activity "Analyzing User Activity" -Completed
    # oturum acik birakilir (hata olsa da tekrar giris gerekmesin)
    Stop-M365Script -Message "Error retrieving or analyzing users: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$inactiveCount = $report.Summary.InactiveCount
$neverSignedInCount = $report.Summary.NeverSignedInCount
$licensedInactive = $report.Summary.LicensedInactive

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Inactive User Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Inactive Users: $InactiveCount" -ForegroundColor White
    Write-Host "  Users Never Signed In: $NeverSignedInCount" -ForegroundColor White
    Write-Host "  Licensed Inactive Users: $(@($report.Rows | Where-Object { $_.LicenseCount -gt 0 }).Count)" -ForegroundColor Yellow
    Write-Host "  Total Results Exported: $($report.Rows.Count)" -ForegroundColor White
    
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    # Display sample results
    Write-Host "Sample Results (First 10):" -ForegroundColor Yellow
    $report.Rows | Select-Object -First 10 | 
        Format-Table DisplayName, UserPrincipalName, Status, DaysSinceLastActivity, LicenseCount -AutoSize
    
    $inactiveCols = @(
        @{ Name = 'DisplayName';              Label = 'Ad Soyad' },
        @{ Name = 'UserPrincipalName';        Label = 'Kullanıcı adı (UPN)' },
        @{ Name = 'Mail';                     Label = 'E-posta' },
        @{ Name = 'Department';               Label = 'Departman' },
        @{ Name = 'JobTitle';                 Label = 'Unvan' },
        @{ Name = 'Status';                   Label = 'Durum' },
        @{ Name = 'LastInteractiveSignIn';    Label = 'Son etkileşimli giriş' },
        @{ Name = 'LastNonInteractiveSignIn'; Label = 'Son arka plan girişi' },
        @{ Name = 'DaysSinceLastActivity';    Label = 'Hareketsiz gün' },
        @{ Name = 'AccountCreated';           Label = 'Hesap oluşturma' },
        @{ Name = 'LicenseCount';             Label = 'Lisans sayısı' },
        @{ Name = 'AssignedLicenses';         Label = 'Atanmış lisanslar' }
    )
    $inactiveSummary = @(
        @{ Label = "Pasif kullanıcı ($InactiveDays gün+)"; Value = $InactiveCount; Tone = $(if ($InactiveCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label = 'Hiç giriş yapmamış';        Value = $NeverSignedInCount },
        @{ Label = 'Lisanslı pasif kullanıcı'; Value = $licensedInactive; Tone = $(if ($licensedInactive -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label = 'Rapordaki kayıt';           Value = $report.Rows.Count }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Pasif Kullanıcı Raporu' `
        -Subtitle "Son $InactiveDays gündür oturum açmayan hesaplar" `
        -BaseName 'M365_Pasif_Kullanicilar' `
        -Columns $inactiveCols -Summary $inactiveSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ Status = @{ 'Inactive' = 'warn'; 'Never Signed In' = 'bad'; 'Active' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "`nNo inactive users found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "`nScript completed successfully.`n" -ForegroundColor Green
exit 0
