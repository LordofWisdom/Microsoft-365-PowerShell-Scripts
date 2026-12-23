<#
.SYNOPSIS
    Bu bilgisayardan Microsoft 365 adreslerine erişimi sınar.

.DESCRIPTION
    Her adres için DNS çözümlemesi ve TCP bağlantısı dener. Oturum açmaz. Proxy üzerinden erişimi
    sınamaz; yalnızca doğrudan bağlantıyı gösterir.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir.

.PARAMETER Endpoints
    Sınanacak adresler (sunucu:port). Verilmezse sık kullanılan Microsoft 365 adresleri sınanır.

.PARAMETER TimeoutMs
    Bağlantı için beklenecek süre, milisaniye (500-30000). Varsayılan: 3000.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.EXAMPLE
    .\58-Get-NetworkConnectivityReport.ps1

    Varsayılan adresleri sınar.

.EXAMPLE
    .\58-Get-NetworkConnectivityReport.ps1 -Endpoints 'outlook.office365.com:443','graph.microsoft.com:443' -TimeoutMs 5000

    Yalnızca verilen iki adresi sınar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: gerekmez
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Test edilecek uç noktalar (host:port)")]
    [string[]]$Endpoints = @(
        'login.microsoftonline.com:443',
        'graph.microsoft.com:443',
        'outlook.office365.com:443',
        'outlook.office.com:443',
        'teams.microsoft.com:443',
        'manage.microsoft.com:443',
        'api.securitycenter.microsoft.com:443'
    ),

    [Parameter(Mandatory=$false, HelpMessage="Bağlantı zaman aşımı (ms)")]
    [ValidateRange(500, 30000)]
    [int]$TimeoutMs = 3000,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt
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
Write-Host "Microsoft 365 Network Connectivity Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan


$report = Get-M365NetworkConnectivity -Endpoints $Endpoints -TimeoutMs $TimeoutMs
$script:Results = $report.Rows

$okCount = @($script:Results | Where-Object { $_.TcpConnected }).Count
$failCount = $script:Results.Count - $okCount

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Network Connectivity Summary:" -ForegroundColor Green
Write-Host "  Total endpoints: $($script:Results.Count)" -ForegroundColor White
Write-Host "  Reachable: $okCount" -ForegroundColor Green
Write-Host "  Failed: $failCount" -ForegroundColor $(if ($failCount -gt 0) { 'Red' } else { 'Green' })

$netCols = @(
    @{ Name='Endpoint'; Label='Uç nokta' },
    @{ Name='Host'; Label='Sunucu' },
    @{ Name='Port'; Label='Port' },
    @{ Name='IpAddress'; Label='IP adresi' },
    @{ Name='DnsResolved'; Label='DNS çözüldü' },
    @{ Name='TcpConnected'; Label='TCP bağlantısı' },
    @{ Name='LatencyMs'; Label='Gecikme (ms)' },
    @{ Name='Result'; Label='Sonuç' },
    @{ Name='Error'; Label='Hata' }
)
$netSummary = @(
    @{ Label='Uç nokta'; Value=$script:Results.Count },
    @{ Label='Erişilebilir'; Value=$okCount; Tone='ok' },
    @{ Label='Başarısız'; Value=$failCount; Tone=$(if ($failCount -gt 0) { 'bad' } else { 'ok' }) }
)
$netNotes = @(
    'Microsoft 365 hizmetlerine erişim için 443 numaralı TCP portu dışa açık olmalıdır; DNS çözümlemesi de gerekir.',
    'Başarısız uç noktalar için güvenlik duvarı/proxy ve split-tunnel yapılandırmasını kontrol edin.'
)

$null = Export-M365Report -Data $script:Results `
    -Title 'Microsoft 365 Ağ Bağlantısı Raporu' `
    -Subtitle "Uç noktalara DNS ve TCP erişim testi (zaman aşımı: ${TimeoutMs} ms)" `
    -BaseName 'M365_Ag_Baglantisi' `
    -Columns $netCols -Summary $netSummary -Notes $netNotes `
    -BadgeRules @{
        TcpConnected = @{ 'True' = 'ok'; 'False' = 'bad' }
        DnsResolved = @{ 'True' = 'ok'; 'False' = 'bad' }
        Result = @{ 'Başarılı' = 'ok'; 'Bağlantı başarısız' = 'warn'; 'DNS hatası' = 'bad' }
    } `
    -ReadErrors $report.ReadErrors `
    -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

Write-Host "Completed.`n" -ForegroundColor Green
