<#
.SYNOPSIS
    Entra ID uygulama kayıtlarını listeler.

.DESCRIPTION
    Uygulamaların sahiplerini ve parola/sertifika bitiş tarihlerini yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER ExpiringCredentialsOnly
    Yalnızca parolası veya sertifikası dolmuş ya da dolmak üzere olan uygulamaları listeler.

.PARAMETER ExpiringInDays
    Bitişine bu kadar gün kalan parola ve sertifikalar dolmak üzere sayılır (0-3650). Varsayılan:
    30.

.PARAMETER IncludePermissions
    Uygulamanın istediği API izinlerini de yazar.

.PARAMETER OrphanedAppsOnly
    Yalnızca sahibi olmayan uygulamaları listeler. Sahipleri okunamayan uygulamalar da listede
    kalır.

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
    .\52-Get-AzureADAppRegistrationsReport.ps1 -ExpiringCredentialsOnly -ExpiringInDays 60

    60 gün içinde dolacak veya dolmuş parola ve sertifikaları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Applications
    Graph izinleri: Application.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [switch]$ExpiringCredentialsOnly,

    [Parameter(Mandatory=$false)]
    [ValidateRange(0, 3650)]
    [int]$ExpiringInDays = 30,

    [Parameter(Mandatory=$false)]
    [switch]$IncludePermissions,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedAppsOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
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

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Entra ID Application Registrations Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Applications")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Application.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365AppRegistration -ExpiringCredentialsOnly:$ExpiringCredentialsOnly -ExpiringInDays $ExpiringInDays -IncludePermissions:$IncludePermissions -OrphanedAppsOnly:$OrphanedAppsOnly
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$totalApps = $report.Summary.TotalApps
$orphanedCount = $report.Summary.OrphanedCount
$expiringCount = $report.Summary.ExpiringCount
$expiredCount = $report.Summary.ExpiredCount

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "App Registrations Summary:" -ForegroundColor Green
    Write-Host "  Total Apps: $totalApps" -ForegroundColor White
    Write-Host "  Apps in Report: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Orphaned Apps (no owners): $orphanedCount" -ForegroundColor Red
    Write-Host "  Apps with Expiring Credentials: $expiringCount" -ForegroundColor Yellow
    Write-Host "  Apps with Expired Credentials: $expiredCount" -ForegroundColor Red

    if ($IncludePermissions) {
        Write-Host "  Total Permissions Tracked: $(($report.Rows | Measure-Object -Property PermissionCount -Sum).Sum)" -ForegroundColor Cyan
    }

    $appCols = @(
        @{ Name='ApplicationName'; Label='Uygulama adı' },
        @{ Name='ApplicationId'; Label='Uygulama (istemci) kimliği' },
        @{ Name='ObjectId'; Label='Nesne kimliği' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='Owners'; Label='Sahipler' },
        @{ Name='OwnerCount'; Label='Sahip sayısı' },
        @{ Name='IsOrphaned'; Label='Sahipsiz' },
        @{ Name='CredentialCount'; Label='Kimlik bilgisi sayısı' },
        @{ Name='HasExpiringCredentials'; Label='Süresi yaklaşan' },
        @{ Name='HasExpiredCredentials'; Label='Süresi geçmiş' },
        @{ Name='NextCredentialExpiry'; Label='Sonraki bitiş' },
        @{ Name='DaysUntilExpiry'; Label='Kalan gün' },
        @{ Name='SignInAudience'; Label='Oturum açma kitlesi' },
        @{ Name='PermissionCount'; Label='İzin sayısı' },
        @{ Name='APIPermissions'; Label='API izinleri' },
        @{ Name='PublisherDomain'; Label='Yayıncı alan adı' },
        @{ Name='Notes'; Label='Notlar' }
    )
    $appSummary = @(
        @{ Label='Uygulama'; Value=$report.Rows.Count },
        @{ Label='Sahipsiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Süresi yaklaşan'; Value=$expiringCount; Tone=$(if ($expiringCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Süresi geçmiş'; Value=$expiredCount; Tone=$(if ($expiredCount -gt 0) { 'bad' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Entra ID Uygulama Kayıtları Raporu' `
        -Subtitle 'Uygulama kayıtları, sahipler ve kimlik bilgisi süreleri' `
        -BaseName 'Entra_Uygulama_Kayitlari' `
        -Columns $appCols -Summary $appSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; HasExpiringCredentials = @{ 'True' = 'warn'; 'False' = 'ok' }; HasExpiredCredentials = @{ 'True' = 'bad'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No apps found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
