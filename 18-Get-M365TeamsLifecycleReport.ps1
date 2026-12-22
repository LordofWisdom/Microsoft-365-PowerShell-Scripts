<#
.SYNOPSIS
    Teams ekiplerinin sahip, üye ve arşiv durumunu listeler.

.DESCRIPTION
    Sahipsiz ve arşivlenmiş ekipleri işaretler. Ekiplerin etkinliğini okumaz; hareketsiz ekipleri
    bulmaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER InactiveDays
    Etkisiz: ekip etkinliği okunmaz. Eski komutlar bozulmasın diye kabul edilir.

.PARAMETER ArchivedOnly
    Yalnızca arşivlenmiş ekipleri listeler.

.PARAMETER OrphanedOnly
    Yalnızca sahibi olmayan ekipleri listeler. Üyeleri okunamayan ekipler de listede kalır.

.PARAMETER MinimumMembers
    Üye sayısı bundan az olan ekipleri listelemez.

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
    .\18-Get-M365TeamsLifecycleReport.ps1 -OrphanedOnly

    Sahipsiz ekipleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.2+
    Modüller: MicrosoftTeams
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: ekip etkinlik verisi okunmaz (geriye uyumluluk için kabul edilir)")]
    [int]$InactiveDays = 90,

    [Parameter(Mandatory=$false)]
    [switch]$ArchivedOnly,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedOnly,

    [Parameter(Mandatory=$false)]
    [int]$MinimumMembers,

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

Register-M365IgnoredParameter -BoundParameters $PSBoundParameters -Parameters ([ordered]@{
    InactiveDays = 'Bu rapor ekip etkinlik verisi (son etkinlik tarihi) okumaz; hareketsiz ekipler belirlenmez. Durum yalnızca arşiv ve sahip bilgisinden gelir.'
})

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Teams Lifecycle Report" -ForegroundColor Green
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
    $report = Get-M365TeamLifecycle -ArchivedOnly:$ArchivedOnly -OrphanedOnly:$OrphanedOnly `
        -MinimumMembers $MinimumMembers
}
catch {
    Write-Host "Error retrieving teams: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving teams: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$results = $report.Rows
$archivedCount = $report.Summary.ArchivedCount
$orphanedCount = $report.Summary.OrphanedCount
$activeCount = $report.Summary.ActiveCount

# Export and display results
if ($results.Count -gt 0) {
    $avgSize = [math]::Round((($results | Measure-Object -Property TotalUsers -Average).Average), 2)

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Lifecycle Summary:" -ForegroundColor Green
    Write-Host "  Total Teams: $($results.Count)" -ForegroundColor White
    Write-Host "  Active Teams: $activeCount" -ForegroundColor Green
    Write-Host "  Archived Teams: $archivedCount" -ForegroundColor Yellow
    Write-Host "  Orphaned Teams (No Owners): $orphanedCount" -ForegroundColor Red
    Write-Host "  Average Team Size: $avgSize users" -ForegroundColor White

    if ($orphanedCount -gt 0) {
        Write-Host "`nWARNING: $orphanedCount orphaned team(s) detected without owners!" -ForegroundColor Red
    }

    $teamCols = @(
        @{ Name='TeamName'; Label='Ekip adı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='Visibility'; Label='Görünürlük' },
        @{ Name='Archived'; Label='Arşivli' },
        @{ Name='IsOrphaned'; Label='Sahipsiz' },
        @{ Name='OwnerCount'; Label='Sahip sayısı' },
        @{ Name='MemberCount'; Label='Üye sayısı' },
        @{ Name='GuestCount'; Label='Konuk sayısı' },
        @{ Name='TotalUsers'; Label='Toplam kullanıcı' },
        @{ Name='ChannelCount'; Label='Kanal sayısı' },
        @{ Name='MailNickName'; Label='Posta takma adı' },
        @{ Name='Classification'; Label='Sınıflandırma' },
        @{ Name='GroupId'; Label='Grup kimliği' },
        @{ Name='Status'; Label='Durum' }
    )
    $teamSummary = @(
        @{ Label='Ekip'; Value=$results.Count },
        @{ Label='Etkin'; Value=$activeCount; Tone='ok' },
        @{ Label='Arşivli'; Value=$archivedCount; Tone='info' },
        @{ Label='Sahipsiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $teamNotes = @(
        'Sahipsiz ekiplere en kısa sürede sahip atayın; arşivlenmiş ekipleri kullanım durumuna göre gözden geçirin.',
        'Get-Team oluşturulma tarihini döndürmez; ekiplerin oluşturulma tarihi 05 (grup raporu) çıktısındadır.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft Teams Yaşam Döngüsü Raporu' `
        -Subtitle 'Ekipler, sahiplik, üyelik ve arşiv durumu' `
        -BaseName 'Teams_Yasam_Dongusu' `
        -Columns $teamCols -Summary $teamSummary -Notes $teamNotes `
        -BadgeRules @{ Status = @{ 'Active' = 'ok'; 'Archived' = 'info'; 'Orphaned' = 'bad' }; IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; Archived = @{ 'True' = 'info'; 'False' = '' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No teams found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
