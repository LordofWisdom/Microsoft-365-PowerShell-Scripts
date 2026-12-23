<#
.SYNOPSIS
    Teams telefon kullanıcılarını listeler.

.DESCRIPTION
    Sesli arama özelliği, hat numarası veya telefon numarası olan kullanıcıları arama ilkeleriyle
    yazar. Arama kayıtlarını okumaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER EnterpriseVoiceOnly
    Yalnızca Enterprise Voice açık kullanıcıları listeler.

.PARAMETER Department
    Departman adında bu metin geçen kullanıcılar.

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
    .\43-Get-TeamsVoiceCallingReport.ps1 -EnterpriseVoiceOnly

    Enterprise Voice açık kullanıcıları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.2+
    Modüller: MicrosoftTeams
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca kurumsal ses (Enterprise Voice) etkin kullanıcılar")]
    [switch]$EnterpriseVoiceOnly,

    [Parameter(Mandatory=$false, HelpMessage="Belirli bir departman (contains)")]
    [string]$Department,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Microsoft Teams oturumunu kapat")]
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
Write-Host "Microsoft Teams Voice Calling Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365TeamsVoiceUser -EnterpriseVoiceOnly:$EnterpriseVoiceOnly -Department $Department
}
catch {
    Write-Host "Error retrieving voice users: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving voice users: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $evCount = @($script:Results | Where-Object { $_.EnterpriseVoiceEnabled }).Count
    $lineCount = @($script:Results | Where-Object { $_.LineURI }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Voice Calling Summary:" -ForegroundColor Green
    Write-Host "  Voice-enabled users: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Enterprise Voice: $evCount" -ForegroundColor White
    Write-Host "  With Line URI: $lineCount" -ForegroundColor White

    $vcCols = @(
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı adı (UPN)' },
        @{ Name='Department'; Label='Departman' },
        @{ Name='EnterpriseVoiceEnabled'; Label='Kurumsal ses' },
        @{ Name='LineURI'; Label='Hat URI' },
        @{ Name='PhoneNumber'; Label='Atanan numaralar' },
        @{ Name='OnlineVoiceRoutingPolicy'; Label='Ses yönlendirme ilkesi' },
        @{ Name='TeamsCallingPolicy'; Label='Arama ilkesi' },
        @{ Name='TenantDialPlan'; Label='Kiracı arama planı' },
        @{ Name='ObjectId'; Label='Nesne kimliği' }
    )
    $vcSummary = @(
        @{ Label='Sesli kullanıcı'; Value=$script:Results.Count },
        @{ Label='Kurumsal ses'; Value=$evCount; Tone='info' },
        @{ Label='Hat URI'; Value=$lineCount; Tone='ok' }
    )
    $vcNotes = @(
        'Enterprise Voice kullanıcıları için arama ilkesi, yönlendirme ilkesi ve arama planı atamalarını düzenli kontrol edin.',
        'Hat URI atanmamış kurumsal ses kullanıcıları arama yapamayabilir; atamaları gözden geçirin.',
        'Boş ilke alanı, kullanıcıya doğrudan ilke atanmadığını (kurum varsayılanının geçerli olduğunu) gösterir. Sesli mesaj durumu Get-CsOnlineUser çıktısından kaldırıldığı için raporda yoktur.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Sesli Arama Raporu' `
        -Subtitle 'Kurumsal ses, hat ve arama ilkesi atamaları' `
        -BaseName 'Teams_Sesli_Arama' `
        -Columns $vcCols -Summary $vcSummary -Notes $vcNotes `
        -BadgeRules @{
            EnterpriseVoiceEnabled = @{ 'True' = 'ok'; 'False' = '' }
        } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No voice-enabled users found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
if ($Disconnect -and (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue)) {
    Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
}
Write-Host "Completed.`n" -ForegroundColor Green
