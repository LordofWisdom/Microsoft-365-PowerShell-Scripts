<#
.SYNOPSIS
    Purview saklama ilkelerini ve etiketlerini listeler.

.DESCRIPTION
    Saklama ilkelerini konumlarıyla yazar. Etiketler yalnızca -IncludeLabels ile okunur.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER Workload
    Yalnızca bu konumu kapsayan ilkeler. Varsayılan: All.

.PARAMETER IncludeLabels
    Saklama etiketlerini de okur.

.PARAMETER EnabledOnly
    Yalnızca etkin ilkeleri listeler.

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
    .\35-Get-M365RetentionPoliciesReport.ps1 -IncludeLabels

    İlkeleri ve etiketleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.6+
    Modüller: ExchangeOnlineManagement
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("Exchange","SharePoint","OneDrive","Teams","All")]
    [string]$Workload = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeLabels,

    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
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
Write-Host "M365 Retention Policies and Labels Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance Center..." -ForegroundColor Cyan
try {
    Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365RetentionPolicy -Workload $Workload -IncludeLabels:$IncludeLabels -EnabledOnly:$EnabledOnly
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$policyCount = $report.Summary.PolicyCount
$enabledCount = $report.Summary.EnabledCount
$disabledCount = $report.Summary.DisabledCount
$labelCount = $report.Summary.LabelCount
$labelsFailed = $report.Summary.LabelsFailed

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Retention Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $policyCount" -ForegroundColor White
    Write-Host "  Enabled Policies: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled Policies: $disabledCount" -ForegroundColor Yellow
    if ($IncludeLabels) {
        Write-Host "  Total Labels: $labelCount" -ForegroundColor White
    }

    $retCols = @(
        @{ Name='PolicyName'; Label='İlke / etiket adı' },
        @{ Name='RecordType'; Label='Tür' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Mode'; Label='Mod' },
        @{ Name='Workloads'; Label='İş yükleri' },
        @{ Name='RetentionDuration'; Label='Saklama süresi' },
        @{ Name='RetentionAction'; Label='Saklama eylemi' },
        @{ Name='IsAdaptive'; Label='Uyarlanabilir' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='WhenChanged'; Label='Son değişiklik' }
    )
    $retSummary = @(
        @{ Label='İlke'; Value=$policyCount },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    if ($IncludeLabels) { $retSummary += @{ Label='Etiket'; Value=$(if ($labelsFailed) { 'Okunamadı' } else { $labelCount }); Tone=$(if ($labelsFailed) { 'warn' } else { 'info' }) } }
    $retNotes = @(
        'Saklama ilkelerinin kapsamını ve sürelerini kurumsal uyumluluk gereksinimlerine göre düzenli doğrulayın.',
        'Uyarlanabilir (adaptive) ilkeler dinamik kapsam kullanır; kapsam sorgularını ayrıca inceleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Saklama İlkeleri ve Etiketleri Raporu' `
        -Subtitle 'Saklama ilkeleri, kurallar ve isteğe bağlı saklama etiketleri' `
        -BaseName 'M365_Saklama_Ilkeleri' `
        -Columns $retCols -Summary $retSummary -Notes $retNotes `
        -BadgeRules @{ RecordType = @{ 'Policy' = 'info'; 'Label' = 'info' }; Enabled = @{ 'True' = 'ok'; 'False' = 'warn'; 'N/A' = 'info' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No retention policies found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
