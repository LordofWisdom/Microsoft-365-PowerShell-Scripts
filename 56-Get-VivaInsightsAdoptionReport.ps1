<#
.SYNOPSIS
    Microsoft 365 iş birliği etkinliğini listeler.

.DESCRIPTION
    Kullanıcı etkinliği raporundan e-posta, toplantı ve mesaj sayılarını okur. Viva Insights
    verisini okumaz; kişiler için iyilik veya tükenmişlik tahmini yapmaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER DaysBack
    Rapor dönemi. Microsoft yalnızca 7, 30, 90 ve 180 günlük dönem verir; değer bir üst döneme
    yuvarlanır, 90'ın üstü 180 olur. Varsayılan: 30.

.PARAMETER IncludeWellbeingMetrics
    Kaldırıldı: kişi bazlı iyilik tahmini üretilmez. Eski komutlar bozulmasın diye kabul edilir.

.PARAMETER DetailedAnalytics
    Etkisiz: ek analiz üretilmez. Eski komutlar bozulmasın diye kabul edilir.

.PARAMETER TopUsers
    Etkisiz: kişi sıralaması üretilmez (gizlilik). Eski komutlar bozulmasın diye kabul edilir.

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
    .\56-Get-VivaInsightsAdoptionReport.ps1 -DaysBack 90

    Son 90 günün etkinliğini raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: Reports.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$DaysBack = 30,

    [Parameter(Mandatory=$false, HelpMessage="KALDIRILDI: kişi bazlı iyilik/tükenmişlik tahmini artık üretilmez (geriye uyumluluk için kabul edilir)")]
    [switch]$IncludeWellbeingMetrics,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: ek analiz üretilmez (geriye uyumluluk için kabul edilir)")]
    [switch]$DetailedAnalytics,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: kişi sıralaması üretilmez (gizlilik, D-006; geriye uyumluluk için kabul edilir)")]
    [ValidateRange(1,100)]
    [int]$TopUsers = 10,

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

Register-M365IgnoredParameter -BoundParameters $PSBoundParameters -Parameters ([ordered]@{
    DetailedAnalytics = 'Ek analiz üretilmez; rapor her zaman aynı kullanım sütunlarını içerir.'
    TopUsers          = 'En etkin kişi sıralaması üretilmez (kişi bazlı değerlendirme, gizlilik kararı D-006).'
})

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Viva Insights Adoption Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

if ($IncludeWellbeingMetrics) {
    # Eski surum her calisan icin sabit katsayilarla "iyilik puani" ve "tukenmislik riski"
    # TAHMIN ediyordu. Bu, bilimsel dayanagi olmayan kisi bazli saglik/performans cikarimidir
    # (KVKK/GDPR olculuk ilkesi). Microsoft Viva Insights da bireysel veriyi yalnizca
    # calisanin kendisine gosterir. Bu nedenle ozellik kaldirildi.
    Write-Host "WARNING: -IncludeWellbeingMetrics is no longer supported and is ignored." -ForegroundColor Yellow
    Write-Host "  Per-user wellbeing/burnout estimates were removed for privacy (KVKK/GDPR).`n" -ForegroundColor Yellow
}

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Reports.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365VivaAdoption -DaysBack $DaysBack
}
catch {
    Write-Host "Error retrieving activity data: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: Ensure you have appropriate licensing and permissions.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving activity data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$totalUsers = $report.Summary.TotalUsers
$activeUsers = $report.Summary.ActiveUsers
$highCollaborators = $report.Summary.HighCollaborators
$period = $report.Summary.Period

if ($script:Results.Count -gt 0) {
    $avgCollaboration = [math]::Round((($script:Results | Measure-Object -Property CollaborationScore -Average).Average), 1)
    $avgMeetingHours = [math]::Round((($script:Results | Measure-Object -Property MeetingHours -Average).Average), 1)

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Viva Insights Adoption Summary:" -ForegroundColor Green
    Write-Host "  Total Users Analyzed: $totalUsers" -ForegroundColor White
    Write-Host "  Active Users: $activeUsers" -ForegroundColor Green
    Write-Host "  High Collaborators: $highCollaborators" -ForegroundColor Cyan
    Write-Host "  Average Collaboration Score: $avgCollaboration" -ForegroundColor White
    Write-Host "  Average Meeting Hours: $avgMeetingHours" -ForegroundColor Yellow

    $vivaCols = @(
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='IsActive'; Label='Etkin' },
        @{ Name='ActiveLicenses'; Label='Etkin lisanslar' },
        @{ Name='TeamsMeetingCount'; Label='Teams toplantı sayısı' },
        @{ Name='MeetingHours'; Label='Toplantı saati' },
        @{ Name='EmailsSent'; Label='Gönderilen e-posta' },
        @{ Name='TeamsMessages'; Label='Teams mesajı' },
        @{ Name='CollaborationScore'; Label='İş birliği puanı' },
        @{ Name='EngagementLevel'; Label='Etkileşim düzeyi' },
        @{ Name='LastActivityDate'; Label='Son etkinlik' },
        @{ Name='ReportPeriodDays'; Label='Dönem (gün)' }
    )

    $vivaSummary = @(
        @{ Label='Kullanıcı'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$activeUsers; Tone='ok' },
        @{ Label='Yüksek etkileşim'; Value=$highCollaborators; Tone='info' },
        @{ Label='Ort. iş birliği'; Value=$avgCollaboration; Tone='info' }
    )
    $vivaNotes = @(
        'İş birliği puanı ve etkileşim düzeyi, Microsoft 365 kullanım raporlarındaki e-posta/toplantı/mesaj sayılarından türetilir.',
        'Bu rapor Viva Insights API verisi kullanmaz. Kişi bazında iyilik/tükenmişlik tahmini, kişisel veri ve ölçülülük (KVKK/GDPR) gereği raporlanmaz.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Viva Insights Benimseme Raporu' `
        -Subtitle "İş birliği ve etkileşim analizi — $period dönemi" `
        -BaseName 'Viva_Benimseme' `
        -Columns $vivaCols -Summary $vivaSummary -Notes $vivaNotes `
        -BadgeRules @{ EngagementLevel = @{ 'High' = 'ok'; 'Medium' = 'info'; 'Low' = 'warn' }; IsActive = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No activity data found for the specified period." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
