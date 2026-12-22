<#
.SYNOPSIS
    Exchange Online Protection ilkelerini listeler.

.DESCRIPTION
    İstenmeyen posta, kötü amaçlı yazılım, kimlik avı ve Defender for Office 365 ilkelerini kapsam
    ve öncelikleriyle yazar. Hazır (preset) güvenlik ilkelerinin kuralları okunmaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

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
    .\61-Get-EOPAdvancedConfigReport.ps1

    Koruma ilkelerini raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.6+
    Modüller: ExchangeOnlineManagement
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Exchange oturumunu kapat")]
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

Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
Write-Host "EOP Advanced Configuration Report" -ForegroundColor Green
Write-Host "==================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365EopPolicy
}
catch {
    Write-Host "Error retrieving EOP configuration: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving EOP configuration: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $policyTypes = @($script:Results | Group-Object PolicyType)

    Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
    Write-Host "EOP Configuration Summary:" -ForegroundColor Green
    Write-Host "  Total Records: $($script:Results.Count)" -ForegroundColor White
    $policyTypes | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }

    $eopCols = @(
        @{ Name='PolicyType'; Label='İlke türü' },
        @{ Name='Name'; Label='Ad' },
        @{ Name='IsDefault'; Label='Varsayılan' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='AppliedTo'; Label='Uygulanan' },
        @{ Name='RuleState'; Label='Kural durumu' },
        @{ Name='KeySettings'; Label='Önemli ayarlar' },
        @{ Name='Identity'; Label='Kimlik' }
    )
    $eopSummary = @(
        @{ Label='Kayıt'; Value=$script:Results.Count },
        @{ Label='İlke türü'; Value=$policyTypes.Count; Tone='info' }
    )
    foreach ($t in $policyTypes) {
        $eopSummary += @{ Label=$t.Name; Value=$t.Count; Tone='info' }
    }
    $eopNotes = @(
        'EOP ayarlarını kurumsal güvenlik politikasına göre düzenli gözden geçirin; değişiklikleri test kiracısında deneyin.',
        'Varsayılan ilkeler tüm alıcılara uygulanır; özel ilkelerin öncelik sırasını doğrulayın.',
        'Öncelik ve kapsam, ilkeye bağlı kuraldan okunur. Hazır (preset) güvenlik ilkelerinin kuralları bu raporda okunmaz.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Exchange Online Protection Yapılandırma Raporu' `
        -Subtitle 'Spam, kötü amaçlı yazılım, kimlik avı ve güvenli bağlantı ilkeleri' `
        -BaseName 'EOP_Yapilandirma' `
        -Columns $eopCols -Summary $eopSummary -Notes $eopNotes `
        -BadgeRules @{ PolicyType = @{ 'İçerik filtresi (spam)' = 'info'; 'Giden spam filtresi' = 'info'; 'Kötü amaçlı yazılım filtresi' = 'warn'; 'Güvenli Bağlantılar' = 'ok'; 'Güvenli Ekler' = 'ok'; 'Kimlik avı önleme' = 'warn'; 'Taşıma yapılandırması' = 'info'; 'Kuruluş yapılandırması' = 'info' }; Enabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No EOP configuration found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
