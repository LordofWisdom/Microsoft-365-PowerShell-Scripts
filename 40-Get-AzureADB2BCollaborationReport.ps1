<#
.SYNOPSIS
    B2B iş birliği ve konuk erişimi ayarlarını listeler.

.DESCRIPTION
    Kiracının konuk davet ve dış iş birliği ayarlarını yazar. Yalnızca Graph beta'da bulunan ayar
    okunmaz; raporda "Okunamadı" görünür.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER IncludeGuestUsers
    Konuk hesap sayılarını da okur.

.PARAMETER ShowCrossTenantAccess
    Kiracılar arası erişim ayarlarını da okur.

.PARAMETER DetailedOutput
    -IncludeGuestUsers ile konukları tek tek listeler.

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
    .\40-Get-AzureADB2BCollaborationReport.ps1 -ShowCrossTenantAccess

    İş birliği ve kiracılar arası erişim ayarlarını listeler.

.EXAMPLE
    .\40-Get-AzureADB2BCollaborationReport.ps1 -IncludeGuestUsers -DetailedOutput

    Ayarları ve bütün konukları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Identity.SignIns, Microsoft.Graph.Users
    Graph izinleri: Policy.Read.All, User.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [switch]$IncludeGuestUsers,
    
    [Parameter(Mandatory=$false)]
    [switch]$ShowCrossTenantAccess,
    
    [Parameter(Mandatory=$false)]
    [switch]$DetailedOutput,
    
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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Azure AD B2B Collaboration Settings Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.SignIns", "Microsoft.Graph.Users")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @("Policy.Read.All", "User.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365ExternalCollaboration -IncludeGuestUsers:$IncludeGuestUsers -ShowCrossTenantAccess:$ShowCrossTenantAccess -DetailedOutput:$DetailedOutput
}
catch {
    Write-Host "Error collecting data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error collecting data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$guestUserCount = $report.Summary.GuestUserCount
$activeGuestCount = $report.Summary.ActiveGuestCount
$guestReadFailed = $report.Summary.GuestReadFailed

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "B2B Collaboration Summary:" -ForegroundColor Green
    Write-Host "  Total Settings Retrieved: $($report.Rows.Count)" -ForegroundColor White
    
    if ($IncludeGuestUsers -and -not $guestReadFailed) {
        Write-Host "  Total Guest Users: $guestUserCount" -ForegroundColor Yellow
        Write-Host "  Active Guest Users: $activeGuestCount" -ForegroundColor Green
    }
    
    # Export to CSV
    $b2bCols = @(
        @{ Name='Category'; Label='Kategori' },
        @{ Name='Setting'; Label='Ayar' },
        @{ Name='Value'; Label='Değer' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Details'; Label='Ayrıntı' },
        @{ Name='ExternalUserState'; Label='Dış kullanıcı durumu' },
        @{ Name='CreatedDateTime'; Label='Oluşturma' }
    )
    $b2bSummary = @(
        @{ Label='Bulunan ayar'; Value=$report.Rows.Count }
    )
    if ($IncludeGuestUsers) {
        $b2bSummary += @{ Label='Konuk kullanıcı'; Value=$(if ($guestReadFailed) { 'Okunamadı' } else { $guestUserCount }); Tone=$(if ($guestReadFailed -or $guestUserCount -gt 0) { 'warn' } else { 'ok' }) }
    }

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Azure AD B2B İşbirliği Ayarları Raporu' `
        -Subtitle 'Dış işbirliği (B2B) yapılandırması ve konuk erişimi' `
        -BaseName 'AzureAD_B2B_Isbirligi' `
        -Columns $b2bCols -Summary $b2bSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No B2B collaboration settings found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
