<#
.SYNOPSIS
    Teams ekiplerindeki konukları ve dış erişim ayarlarını listeler.

.DESCRIPTION
    Her ekibin konuklarını ve kiracının dış erişim ayarlarını yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER TeamsWithGuestsOnly
    Yalnızca konuğu olan ekipleri listeler. Üyeleri okunamayan ekipler de listede kalır.

.PARAMETER ShowPolicyDetails
    Kiracının dış erişim ayarlarını konsola da yazar. Raporu değiştirmez.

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
    .\19-Get-M365TeamsExternalAccessReport.ps1 -TeamsWithGuestsOnly

    Konuğu olan ekipleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.2+
    Modüller: MicrosoftTeams
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [switch]$TeamsWithGuestsOnly,

    [Parameter(Mandatory=$false)]
    [switch]$ShowPolicyDetails,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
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
Write-Host "Microsoft 365 Teams External Access Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Teams
Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365TeamExternalAccess -TeamsWithGuestsOnly:$TeamsWithGuestsOnly
}
catch {
    Write-Host "Error retrieving Teams data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving Teams data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$results = $report.Rows
$teamsWithGuests = $report.Summary.TeamsWithGuests
$externalAccessEnabled = $report.Summary.ExternalAccessEnabled
$guestMessagingEnabled = $report.Summary.GuestMessagingEnabled
$guestCallingEnabled = $report.Summary.GuestCallingEnabled
$extFailed = $report.Summary.ExtFailed

# Export and display results
if ($results.Count -gt 0) {
    $totalGuests = ($results | Measure-Object -Property GuestCount -Sum).Sum

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams External Access Summary:" -ForegroundColor Green
    Write-Host "  Total Teams Analyzed: $($results.Count)" -ForegroundColor White
    Write-Host "  Teams with Guest Members: $teamsWithGuests" -ForegroundColor Yellow
    Write-Host "  Total Guest Users: $totalGuests" -ForegroundColor White

    if ($ShowPolicyDetails) {
        Write-Host "`n  Tenant-Level External Access Settings:" -ForegroundColor Cyan
        Write-Host "    External Access Enabled: $externalAccessEnabled" -ForegroundColor White
        Write-Host "    Guest Messaging Enabled: $guestMessagingEnabled" -ForegroundColor White
        Write-Host "    Guest Calling Enabled: $guestCallingEnabled" -ForegroundColor White
    }

    $extCols = @(
        @{ Name='TeamName'; Label='Ekip adı' },
        @{ Name='TeamVisibility'; Label='Görünürlük' },
        @{ Name='GuestCount'; Label='Konuk sayısı' },
        @{ Name='HasGuests'; Label='Konuk var' },
        @{ Name='GuestUsers'; Label='Konuk kullanıcılar' },
        @{ Name='TotalMembers'; Label='Toplam üye' },
        @{ Name='ExternalAccessEnabled'; Label='Harici erişim etkin' },
        @{ Name='AllowedDomains'; Label='İzinli alan adları' },
        @{ Name='BlockedDomains'; Label='Engelli alan adları' },
        @{ Name='GuestMessagingEnabled'; Label='Konuk mesajlaşma' },
        @{ Name='GuestCallingEnabled'; Label='Konuk arama' },
        @{ Name='GuestMeetingEnabled'; Label='Konuk toplantı' },
        @{ Name='GroupId'; Label='Grup kimliği' }
    )
    $extSummary = @(
        @{ Label='Ekip'; Value=$results.Count },
        @{ Label='Konuklu ekip'; Value=$teamsWithGuests; Tone=$(if ($teamsWithGuests -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Toplam konuk'; Value=$totalGuests; Tone='info' },
        @{ Label='Harici erişim'; Value=$externalAccessEnabled; Tone=$(if ($extFailed) { 'warn' } elseif ($externalAccessEnabled) { 'ok' } else { 'info' }) }
    )
    $extNotes = @(
        'Konuk erişimini ve harici federasyon ayarlarını kurumsal güvenlik politikasına göre düzenli gözden geçirin.',
        'İzinli/engelli alan adı listeleri kiracı genelindedir ve her satırda aynı değeri gösterir.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft Teams Harici Erişim Raporu' `
        -Subtitle 'Konuk erişimi ve kiracı düzeyinde federasyon ayarları' `
        -BaseName 'Teams_Harici_Erisim' `
        -Columns $extCols -Summary $extSummary -Notes $extNotes `
        -BadgeRules @{ HasGuests = @{ 'True' = 'warn'; 'False' = 'ok' }; ExternalAccessEnabled = @{ 'True' = 'ok'; 'False' = 'info' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No teams found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
