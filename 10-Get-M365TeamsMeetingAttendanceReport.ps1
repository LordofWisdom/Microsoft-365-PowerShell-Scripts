<#
.SYNOPSIS
    Teams çağrı ve toplantı kayıtlarını katılımcı sayılarıyla listeler.

.DESCRIPTION
    Microsoft Graph callRecords verisini okur. Bu veri kullanıcı oturumuyla okunamaz: script
    uygulama (app-only) oturumu ister, kullanıcı oturumunda hatayla durur. Microsoft yalnızca son 30
    günü verir.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER StartDate
    Aralığın başlangıcı. Varsayılan: 7 gün önce. 30 günden eskisi okunamaz.

.PARAMETER EndDate
    Aralığın sonu. Varsayılan: şu an.

.PARAMETER OrganizerEmail
    Yalnızca bu düzenleyicinin kayıtları. Adın, e-postanın veya kimliğin bir bölümü yeterlidir.

.PARAMETER ExternalParticipantsOnly
    Yalnızca dış katılımcısı olan kayıtları listeler.

.PARAMETER MinimumDurationMinutes
    Bu süreden (dakika) kısa kayıtları listelemez (1-1440).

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
    .\10-Get-M365TeamsMeetingAttendanceReport.ps1 -ExternalParticipantsOnly -MinimumDurationMinutes 15

    Dış katılımcısı olan, en az 15 dakikalık kayıtları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: CallRecords.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [datetime]$StartDate = (Get-Date).AddDays(-7),

    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),

    [Parameter(Mandatory=$false, HelpMessage="Yalnızca bu düzenleyicinin toplantıları (e-posta veya görünen ad)")]
    [string]$OrganizerEmail,

    [Parameter(Mandatory=$false)]
    [switch]$ExternalParticipantsOnly,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 1440)]
    [int]$MinimumDurationMinutes,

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

# Validate date range
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Start date cannot be after end date."
}

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Teams Meeting Attendance Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# GET /communications/callRecords YALNIZCA uygulama (application) izniyle calisir;
# delegated (kullanici) oturumu Microsoft tarafindan desteklenmez.
# Bu nedenle etkilesimli Connect-MgGraph -Scopes denenmez; once app-only oturum aranir.
# https://learn.microsoft.com/graph/api/callrecords-cloudcommunications-list-callrecords
Write-Host "Checking Microsoft Graph session (application permission required)..." -ForegroundColor Cyan
$ctx = $null
# Sertifika / yonetilen kimlik ortam degiskenleri ayarliysa app-only oturumu ortak katman acar (IP-17).
if ($env:M365_GRAPH_CERT_THUMBPRINT -or $env:M365_GRAPH_MANAGED_IDENTITY -eq '1') {
    try { $null = Connect-M365GraphService -Scopes @('CallRecords.Read.All') }
    catch { Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_ }
}
try { $ctx = Get-MgContext -ErrorAction SilentlyContinue } catch { $ctx = $null }
$authType = [string](Get-M365PropValue $ctx 'AuthType')
if (-not $ctx -or $authType -ne 'AppOnly') {
    Write-Host "ERROR: This report needs an app-only Microsoft Graph session." -ForegroundColor Red
    Write-Host "  The callRecords API does not support delegated (user) sign-in." -ForegroundColor Yellow
    Write-Host "  Connect first with an app registration that has the CallRecords.Read.All" -ForegroundColor Yellow
    Write-Host "  application permission (admin consent), then run this script again, e.g.:" -ForegroundColor Yellow
    Write-Host "    Connect-MgGraph -ClientId <appId> -TenantId <tenantId> -CertificateThumbprint <thumbprint>" -ForegroundColor White
    Stop-M365Script -Message "ERROR: This report needs an app-only Microsoft Graph session." -Quiet
}
$appRoles = @(Get-M365PropValue $ctx 'Scopes')
if ($appRoles.Count -gt 0 -and -not ($appRoles -icontains 'CallRecords.Read.All')) {
    Stop-M365Script -Message "ERROR: The app-only session does not have the CallRecords.Read.All application permission."
}
Write-Host "  Using app-only session (AppId: $(Get-M365PropValue $ctx 'ClientId')).`n" -ForegroundColor Green

# Call records are kept for 30 days only; older start dates return nothing.
$retentionStart = (Get-Date).AddDays(-30)
if ($StartDate -lt $retentionStart) {
    Write-Host "WARNING: Call records are kept for 30 days. StartDate moved to $($retentionStart.ToString('yyyy-MM-dd HH:mm'))." -ForegroundColor Yellow
    $StartDate = $retentionStart
    if ($StartDate -ge $EndDate) {
        Stop-M365Script -Message "ERROR: The whole date range is older than 30 days; no call records can exist."
    }
}

Write-Host "Search Parameters:" -ForegroundColor Cyan
Write-Host "  Start Date: $($StartDate.ToString('yyyy-MM-dd HH:mm'))" -ForegroundColor White
Write-Host "  End Date: $($EndDate.ToString('yyyy-MM-dd HH:mm'))`n" -ForegroundColor White


try {
    $report = Get-M365TeamsCallRecord -StartDate $StartDate -EndDate $EndDate -OrganizerEmail $OrganizerEmail `
        -ExternalParticipantsOnly:$ExternalParticipantsOnly -MinimumDurationMinutes $MinimumDurationMinutes
}
catch {
    Write-Host "Error retrieving call records: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving call records: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    # Katilimcilari okunamayan kayitlar ($null) toplama girmez.
    $totalParticipants = 0
    foreach ($row in $script:Results) { if ($null -ne $row.TotalParticipants) { $totalParticipants += [int]$row.TotalParticipants } }
    $avgDuration = [math]::Round(($script:Results | Measure-Object -Property DurationMinutes -Average).Average, 1)
    $withExternal = @($script:Results | Where-Object { $_.ExternalParticipants -gt 0 }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Meeting Attendance Summary:" -ForegroundColor Green
    Write-Host "  Total Meetings Analyzed: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Total Participants: $totalParticipants" -ForegroundColor White
    Write-Host "  Average Meeting Duration: $avgDuration minutes" -ForegroundColor White
    Write-Host "  Meetings with External Participants: $withExternal" -ForegroundColor White

    $mtCols = @(
        @{ Name='CallId'; Label='Çağrı kimliği' },
        @{ Name='CallType'; Label='Çağrı türü' },
        @{ Name='Organizer'; Label='Düzenleyici' },
        @{ Name='StartTime'; Label='Başlangıç' },
        @{ Name='EndTime'; Label='Bitiş' },
        @{ Name='DurationMinutes'; Label='Süre (dk)' },
        @{ Name='TotalParticipants'; Label='Katılımcı sayısı' },
        @{ Name='ExternalParticipants'; Label='Harici katılımcı' },
        @{ Name='JoinWebUrl'; Label='Katılım bağlantısı' }
    )
    $mtSummary = @(
        @{ Label='Toplantı'; Value=$script:Results.Count },
        @{ Label='Ortalama süre (dk)'; Value=$avgDuration; Tone='info' },
        @{ Label='Harici katılımlı'; Value=$withExternal; Tone=$(if ($withExternal -gt 0) { 'warn' } else { 'ok' }) }
    )
    $mtNotes = @(
        'Katılım verisi Graph v1.0 callRecords üzerinden okunur; E5/Teams Premium ve CallRecords.Read.All izni gerekir.',
        'Düzenleyici organizer_v2, katılımcılar participants_v2 ilişkisinden okunur (eski organizer/participants alanları 30 Haziran 2026''dan beri veri döndürmüyor). Microsoft, participants_v2 için eksik katılımcıyla ilgili bilinen bir sorun yayımladı; sayılar alt sınır olarak değerlendirilmelidir. Boş katılımcı hücresi, o kaydın katılımcılarının okunamadığını gösterir.',
        'Harici katılımcılar guest kimliğiyle işaretlenmiştir; düzenli toplantılarda gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Toplantı Katılım Raporu' `
        -Subtitle 'Çağrı kayıtları, katılımcı sayıları ve süreler' `
        -BaseName 'Teams_Toplanti_Katilimi' `
        -Columns $mtCols -Summary $mtSummary -Notes $mtNotes `
        -BadgeRules @{ CallType = @{ 'groupCall' = 'info'; 'peerToPeer' = 'ok' }; ExternalParticipants = @{ '0' = 'ok' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No meeting data found for the specified date range." -ForegroundColor Yellow
    Write-Host "`nNOTE: Teams meeting attendance reporting requires:" -ForegroundColor Cyan
    Write-Host "  - Microsoft Teams Premium or Microsoft 365 E5 licensing" -ForegroundColor White
    Write-Host "  - Teams admin center meeting reports enabled" -ForegroundColor White
    Write-Host "  - Appropriate Graph API permissions`n" -ForegroundColor White
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
