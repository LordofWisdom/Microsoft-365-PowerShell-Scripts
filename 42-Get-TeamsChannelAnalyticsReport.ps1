<#
.SYNOPSIS
    Teams kanallarını listeler.

.DESCRIPTION
    Ekiplerin kanallarını türleriyle yazar. Kanal etkinliğini veya ileti sayısını okumaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER TeamName
    Yalnızca bu addaki ekip.

.PARAMETER PrivateChannelsOnly
    Yalnızca özel kanalları listeler.

.PARAMETER IncludeMemberCounts
    Özel kanalların üye sayısını da okur. Diğer kanal türlerinde sayı boş kalır.

.PARAMETER MinimumMembers
    Üye sayısı bundan az olan veya bilinmeyen kanalları listelemez. -IncludeMemberCounts ile
    kullanın.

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
    .\42-Get-TeamsChannelAnalyticsReport.ps1 -PrivateChannelsOnly -IncludeMemberCounts

    Özel kanalları üye sayılarıyla listeler.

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
    [string]$TeamName,

    [Parameter(Mandatory=$false)]
    [switch]$PrivateChannelsOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeMemberCounts,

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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Teams Channel Analytics Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365TeamChannel -TeamName $TeamName -PrivateChannelsOnly:$PrivateChannelsOnly `
        -IncludeMemberCounts:$IncludeMemberCounts -MinimumMembers $MinimumMembers
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$teamCount = $report.Summary.TeamCount
$totalChannels = $report.Summary.TotalChannels
$privateChannels = $report.Summary.PrivateChannels

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Channel Summary:" -ForegroundColor Green
    Write-Host "  Total Teams: $teamCount" -ForegroundColor White
    Write-Host "  Total Channels: $totalChannels" -ForegroundColor White
    Write-Host "  Private Channels: $privateChannels" -ForegroundColor Yellow
    Write-Host "  Standard Channels: $($totalChannels - $privateChannels)" -ForegroundColor Green

    $chCols = @(
        @{ Name='TeamName'; Label='Ekip adı' },
        @{ Name='TeamId'; Label='Ekip kimliği' },
        @{ Name='ChannelName'; Label='Kanal adı' },
        @{ Name='ChannelType'; Label='Kanal türü' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='MemberCount'; Label='Üye sayısı' },
        @{ Name='IsPrivate'; Label='Özel kanal' },
        @{ Name='ChannelId'; Label='Kanal kimliği' }
    )
    $chSummary = @(
        @{ Label='Ekip'; Value=$teamCount },
        @{ Label='Kanal'; Value=$totalChannels; Tone='info' },
        @{ Label='Özel kanal'; Value=$privateChannels; Tone=$(if ($privateChannels -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Standart kanal'; Value=($totalChannels - $privateChannels); Tone='ok' }
    )
    $chNotes = @(
        'Özel kanalların üyeliklerini düzenli gözden geçirin; gereksiz özel kanallar erişim karmaşası yaratır.',
        'Üye sayısı yalnızca -IncludeMemberCounts ile ve özel/ paylaşılan kanallar için toplanır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Kanal Analizi Raporu' `
        -Subtitle 'Ekip kanalları, türleri ve üye sayıları' `
        -BaseName 'Teams_Kanal_Analizi' `
        -Columns $chCols -Summary $chSummary -Notes $chNotes `
        -BadgeRules @{ ChannelType = @{ 'Standard' = 'info'; 'Private' = 'warn'; 'Shared' = 'warn' }; IsPrivate = @{ 'True' = 'warn'; 'False' = '' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No channels found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
