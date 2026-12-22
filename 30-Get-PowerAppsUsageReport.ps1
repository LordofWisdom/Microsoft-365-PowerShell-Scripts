<#
====================================================================================
Script Name: 30-Get-PowerAppsUsageReport.ps1
Description: Power Apps usage, adoption, and analytics report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [string]$EnvironmentName,

    [Parameter(Mandatory=$false)]
    [ValidateSet("Canvas","ModelDriven","SharePoint","All")]
    [string]$AppType = "All",

    [Parameter(Mandatory=$false)]
    [switch]$PublishedOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeSharedUsers,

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
Write-Host "Power Apps Usage and Adoption Report" -ForegroundColor Green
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
    $report = Get-M365PowerApp -EnvironmentName $EnvironmentName -AppType $AppType -PublishedOnly:$PublishedOnly `
        -IncludeSharedUsers:$IncludeSharedUsers
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}
$script:Results = $report.Rows
$canvasCount = $report.Summary.CanvasCount
$modelDrivenCount = $report.Summary.ModelDrivenCount
$tenantWideCount = $report.Summary.TenantWideCount

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Power Apps Summary:" -ForegroundColor Green
    Write-Host "  Total Apps: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Canvas Apps: $canvasCount" -ForegroundColor Cyan
    Write-Host "  Model-Driven Apps: $modelDrivenCount" -ForegroundColor Cyan
    Write-Host "  Published Apps: $(@($script:Results | Where-Object { $_.Published -eq $true }).Count)" -ForegroundColor Green

    if ($IncludeSharedUsers) {
        Write-Host "  Total Shared Users: $(($script:Results | Measure-Object -Property SharedWithCount -Sum).Sum)" -ForegroundColor White
    }

    $appCols = @(
        @{ Name='AppName'; Label='Uygulama adı' },
        @{ Name='AppId'; Label='Uygulama kimliği' },
        @{ Name='Environment'; Label='Ortam' },
        @{ Name='AppType'; Label='Uygulama türü' },
        @{ Name='Owner'; Label='Sahip' },
        @{ Name='OwnerEmail'; Label='Sahip e-postası' },
        @{ Name='CreatedTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedTime'; Label='Son değişiklik' },
        @{ Name='Published'; Label='Yayınlandı' },
        @{ Name='SharedWithCount'; Label='Paylaşım sayısı' },
        @{ Name='SharedWithUsers'; Label='Paylaşılan kişiler' },
        @{ Name='Connections'; Label='Bağlantılar' },
        @{ Name='AppVersion'; Label='Sürüm' },
        @{ Name='Description'; Label='Açıklama' }
    )
    $appSummary = @(
        @{ Label='Toplam uygulama'; Value=$script:Results.Count },
        @{ Label='Canvas'; Value=$canvasCount; Tone='info' },
        @{ Label='Model-driven'; Value=$modelDrivenCount; Tone='info' },
        @{ Label='Yayınlanan'; Value=@($script:Results | Where-Object { $_.Published -eq $true }).Count; Tone='ok' }
    )
    if ($IncludeSharedUsers) {
        $appSummary += @{ Label='Herkesle paylaşılan'; Value=$tenantWideCount; Tone=$(if ($tenantWideCount -gt 0) { 'warn' } else { 'ok' }) }
    }
    $appNotes = @(
        'Sahibi ayrılmış uygulamaları ve geniş paylaşımlı uygulamaları düzenli gözden geçirin.',
        'Paylaşım sayısı rol ataması sayısıdır; bir grup tek atama sayılır ve uygulama sahibinin ataması da listede olabilir.',
        'Microsoft bu cmdlet''i canvas uygulamaları için belgeler; model-driven uygulamalar listede eksik olabilir. Boş "Yayınlandı" alanı, yanıtta yayın durumu bulunmadığını gösterir.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Apps Kullanım ve Benimseme Raporu' `
        -Subtitle 'Uygulamalar, sahipler, paylaşım ve bağlantılar' `
        -BaseName 'PowerApps_Kullanim' `
        -Columns $appCols -Summary $appSummary -Notes $appNotes `
        -BadgeRules @{ Published = @{ 'True' = 'ok'; 'False' = 'warn' }; AppType = @{ 'Canvas' = 'info'; 'ClassicCanvasApp' = 'info'; 'ModelDriven' = 'info' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No apps found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
