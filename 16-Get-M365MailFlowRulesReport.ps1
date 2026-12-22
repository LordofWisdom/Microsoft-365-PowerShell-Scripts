<#
====================================================================================
Script Name: 16-Get-M365MailFlowRulesReport.ps1
Description: M365 reporting script (pre-release)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (will be validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,
    
    [Parameter(Mandatory=$false)]
    [string]$RuleName,
    
    [Parameter(Mandatory=$false)]
    [switch]$SecurityRulesOnly,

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
Write-Host "Microsoft 365 Mail Flow Rules Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: Ensure ExchangeOnlineManagement module is up to date: Update-Module ExchangeOnlineManagement" -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}


try {
    $report = Get-M365MailFlowRule -EnabledOnly:$EnabledOnly -RuleName $RuleName -SecurityRulesOnly:$SecurityRulesOnly
}
catch {
    Stop-M365Script -Message "Error retrieving transport rules: $_" -ErrorRecord $_
}
$results = $report.Rows
$enabledCount = $report.Summary.EnabledCount
$disabledCount = $report.Summary.DisabledCount

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Mail Flow Rules Summary:" -ForegroundColor Green
    Write-Host "  Total Rules: $($results.Count)" -ForegroundColor White
    Write-Host "  Enabled Rules: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled Rules: $disabledCount" -ForegroundColor Yellow
    Write-Host "  Security-Focused Rules: $(@($results | Where-Object { $_.IsSecurityRule -eq $true }).Count)" -ForegroundColor Cyan
    
    # Category breakdown
    Write-Host "`n  Rules by Category:" -ForegroundColor Cyan
    $results | Group-Object Category | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    $flowCols = @(
        @{ Name='RuleName'; Label='Kural adı' },
        @{ Name='State'; Label='Durum' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='Category'; Label='Kategori' },
        @{ Name='Mode'; Label='Mod' },
        @{ Name='Conditions'; Label='Koşullar' },
        @{ Name='Exceptions'; Label='İstisnalar' },
        @{ Name='Actions'; Label='Eylemler' },
        @{ Name='RuleText'; Label='Kural metni' },
        @{ Name='Comments'; Label='Açıklama' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='WhenChanged'; Label='Son değişiklik' },
        @{ Name='IsSecurityRule'; Label='Güvenlik kuralı' }
    )
    $flowSummary = @(
        @{ Label='Toplam kural'; Value=$results.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Güvenlik odaklı'; Value=@($results | Where-Object { $_.IsSecurityRule -eq $true }).Count; Tone='info' }
    )
    $flowNotes = @('Posta akışı kurallarını düzenli gözden geçirin; gereksiz/devre dışı kuralları temizleyin.',
        'Koşul, istisna ve eylem sütunları yalnızca yaygın ayarları gösterir; kuralın tamamı "Kural metni" sütunundadır. Kategori ve "güvenlik kuralı" bilgisi kural adındaki sözcüklere dayanır.')

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Posta Akışı Kuralları Raporu' `
        -Subtitle 'Transport (mail flow) kuralları ve yapılandırma özeti' `
        -BaseName 'M365_Posta_Akisi_Kurallari' `
        -Columns $flowCols -Summary $flowSummary -Notes $flowNotes `
        -BadgeRules @{ State = @{ 'Enabled' = 'ok'; 'Disabled' = 'warn' }; IsSecurityRule = @{ 'True' = 'info'; 'False' = '' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No mail flow rules found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
