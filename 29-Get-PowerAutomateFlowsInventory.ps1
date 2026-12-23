<#
.SYNOPSIS
    Power Automate akışlarını listeler.

.DESCRIPTION
    Bütün ortamlardaki akışları durumlarıyla yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER EnvironmentName
    Yalnızca bu ortam. Görünen ad değil, ortam kimliği yazılır (28 numaralı rapora bakın).

.PARAMETER FlowState
    Yalnızca bu durumdaki akışlar. Varsayılan: All.

.PARAMETER EnabledOnly
    Yalnızca etkin akışları listeler.

.PARAMETER IncludeConnections
    Akışın bağlantılarını ve tetikleyicisini de okur. Akış başına ayrı sorgu yapıldığı için süre
    uzar.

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
    .\29-Get-PowerAutomateFlowsInventory.ps1 -EnabledOnly -IncludeConnections

    Etkin akışları bağlantılarıyla listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1
    Modüller: Microsoft.PowerApps.Administration.PowerShell
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [string]$EnvironmentName,

    [Parameter(Mandatory=$false)]
    [ValidateSet("Started","Stopped","Suspended","All")]
    [string]$FlowState = "All",

    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeConnections,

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
Write-Host "Power Automate Flows Inventory Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.PowerApps.Administration.PowerShell")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Power Platform..." -ForegroundColor Cyan
try {
    Connect-M365PowerPlatform
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365PowerAutomateFlow -EnvironmentName $EnvironmentName -FlowState $FlowState `
        -EnabledOnly:$EnabledOnly -IncludeConnections:$IncludeConnections
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}
$script:Results = $report.Rows
$enabledCount = $report.Summary.EnabledCount
$disabledCount = $report.Summary.DisabledCount

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Flow Inventory Summary:" -ForegroundColor Green
    Write-Host "  Total Flows: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Enabled: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled: $disabledCount" -ForegroundColor Yellow

    $flowCols = @(
        @{ Name='FlowName'; Label='Akış adı' },
        @{ Name='FlowId'; Label='Akış kimliği' },
        @{ Name='Environment'; Label='Ortam' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='State'; Label='Durum' },
        @{ Name='CreatedTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedTime'; Label='Son değişiklik' },
        @{ Name='CreatedBy'; Label='Oluşturan (nesne kimliği)' },
        @{ Name='TriggerType'; Label='Tetikleyici' },
        @{ Name='Connections'; Label='Bağlantılar' }
    )
    $flowSummary = @(
        @{ Label='Toplam akış'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $flowNotes = @(
        'Oluşturanı kurumdan ayrılmış akışları düzenli gözden geçirin. Power Platform oluşturan için yalnızca Entra nesne kimliği döndürür; ad ve UPN bu kaynakta yoktur.',
        'Tetikleyici ve bağlantılar yalnızca -IncludeConnections ile, akış başına ayrı çağrıyla okunur; büyük ortamlarda uzun sürebilir.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Automate Akış Envanteri' `
        -Subtitle 'Bulut akışları, oluşturanlar ve tetikleyiciler' `
        -BaseName 'PowerAutomate_Akislar' `
        -Columns $flowCols -Summary $flowSummary -Notes $flowNotes `
        -BadgeRules @{ Enabled = @{ 'True' = 'ok'; 'False' = 'warn' }; State = @{ 'Started' = 'ok'; 'Stopped' = 'warn'; 'Suspended' = 'bad' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No flows found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
