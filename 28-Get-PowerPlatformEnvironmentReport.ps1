<#
.SYNOPSIS
    Power Platform ortamlarını listeler.

.DESCRIPTION
    Ortamların türünü ve özelliklerini yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER EnvironmentType
    Yalnızca bu türdeki ortamlar. Varsayılan: All.

.PARAMETER IncludeResourceCounts
    Her ortamdaki uygulama, akış ve bağlayıcı sayısını da okur. Süre uzar.

.PARAMETER ShowDLPPolicies
    Her ortama uygulanan DLP ilkelerini de yazar.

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
    .\28-Get-PowerPlatformEnvironmentReport.ps1 -IncludeResourceCounts -ShowDLPPolicies

    Ortamları kaynak sayıları ve DLP ilkeleriyle listeler.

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
    [ValidateSet("Production","Sandbox","Trial","Default","All")]
    [string]$EnvironmentType = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeResourceCounts,

    [Parameter(Mandatory=$false)]
    [switch]$ShowDLPPolicies,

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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Power Platform Environment Report Generator" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.PowerApps.Administration.PowerShell")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Power Platform (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Power Platform..." -ForegroundColor Cyan
try {
    Connect-M365PowerPlatform
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Power Platform: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365PowerPlatformEnvironment -EnvironmentType $EnvironmentType `
        -IncludeResourceCounts:$IncludeResourceCounts -ShowDLPPolicies:$ShowDLPPolicies
}
catch {
    Stop-M365Script -Message "Error retrieving environments: $($_.Exception.Message)" -ErrorRecord $_
}
$script:Results = $report.Rows
$productionCount = $report.Summary.ProductionCount
$sandboxCount = $report.Summary.SandboxCount
$trialCount = $report.Summary.TrialCount

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Power Platform Environment Summary:" -ForegroundColor Green
    Write-Host "  Total Environments: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Production Environments: $productionCount" -ForegroundColor Green
    Write-Host "  Sandbox Environments: $sandboxCount" -ForegroundColor Yellow
    Write-Host "  Trial Environments: $trialCount" -ForegroundColor Cyan

    if ($IncludeResourceCounts) {
        Write-Host "`n  Total Resources:" -ForegroundColor Cyan
        Write-Host "    Power Apps: $(($script:Results | Measure-Object -Property PowerAppsCount -Sum).Sum)" -ForegroundColor White
        Write-Host "    Flows: $(($script:Results | Measure-Object -Property FlowsCount -Sum).Sum)" -ForegroundColor White
        Write-Host "    Connectors: $(($script:Results | Measure-Object -Property ConnectorsCount -Sum).Sum)" -ForegroundColor White
    }

    $ppCols = @(
        @{ Name='EnvironmentName'; Label='Ortam adı' },
        @{ Name='EnvironmentId'; Label='Ortam kimliği' },
        @{ Name='Type'; Label='Tür' },
        @{ Name='Region'; Label='Bölge' },
        @{ Name='CreatedTime'; Label='Oluşturulma' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='IsDefault'; Label='Varsayılan' },
        @{ Name='SecurityGroupId'; Label='Güvenlik grubu' },
        @{ Name='PowerAppsCount'; Label='Uygulama sayısı' },
        @{ Name='FlowsCount'; Label='Akış sayısı' },
        @{ Name='ConnectorsCount'; Label='Bağlayıcı sayısı' },
        @{ Name='DLPPolicies'; Label='DLP ilkeleri' },
        @{ Name='InternalState'; Label='Hazırlama durumu' },
        @{ Name='RuntimeState'; Label='Dataverse durumu' },
        @{ Name='LinkedEnvironmentUrl'; Label='Bağlı ortam URL' }
    )
    $ppSummary = @(
        @{ Label='Ortam'; Value=$script:Results.Count },
        @{ Label='Production'; Value=$productionCount; Tone='ok' },
        @{ Label='Sandbox'; Value=$sandboxCount; Tone='info' },
        @{ Label='Trial'; Value=$trialCount; Tone=$(if ($trialCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $ppNotes = @('Ortamları düzenli gözden geçirin; gereksiz Trial/Sandbox ortamlarını kapatın ve güvenlik gruplarını doğrulayın.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Platform Ortam Raporu' `
        -Subtitle 'Ortamlar, kaynak sayıları ve DLP ilkeleri' `
        -BaseName 'PowerPlatform_Ortamlar' `
        -Columns $ppCols -Summary $ppSummary -Notes $ppNotes `
        -BadgeRules @{ Type = @{ 'Production' = 'ok'; 'Sandbox' = 'info'; 'Trial' = 'warn'; 'Default' = 'info' }; IsDefault = @{ 'True' = 'warn'; 'False' = '' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

    Write-Host "GOVERNANCE NOTE:" -ForegroundColor Cyan
    Write-Host "Review environments regularly for compliance and security best practices.`n" -ForegroundColor Yellow
}
else {
    Write-Host "No Power Platform environments found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
