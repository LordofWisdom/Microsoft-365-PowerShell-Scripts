<#
====================================================================================
Script Name: 37-Get-M365SensitivityLabelsReport.ps1
Description: Sensitivity labels configuration and publishing report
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
    [switch]$PublishedOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeUsageStats,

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
Write-Host "M365 Sensitivity Labels Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance..." -ForegroundColor Cyan
try {
    Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

# Etiketin korumasi Get-Label ciktisinda ayri alan degildir; LabelActions icinde JSON metinleri olarak gelir:
# {"Type":"encrypt","SubType":null,"Settings":[{"Key":"disabled","Value":"false"},...]}. "disabled=true" olan
# eylem kapalidir. LabelActions hic yoksa ya da cozulemezse sonuc "Bilinmiyor" olur, "Hayir" degil.
function Test-M365LabelAction {
    param($Label, [string[]]$ActionType)
    if (-not $Label.PSObject.Properties['LabelActions']) { return 'Bilinmiyor' }
    try {
        foreach ($json in @(Get-M365PropValue $Label 'LabelActions' | Where-Object { $_ })) {
            $parsed = [string]$json | ConvertFrom-Json -ErrorAction Stop
            foreach ($action in @($parsed)) {
                if ($ActionType -notcontains [string](Get-M365PropValue $action 'Type')) { continue }
                $off = @(Get-M365PropValue $action 'Settings' | Where-Object { [string](Get-M365PropValue $_ 'Key') -eq 'disabled' -and [string](Get-M365PropValue $_ 'Value') -eq 'true' })
                if ($off.Count -eq 0) { return $true }
            }
        }
        return $false
    }
    catch { return 'Bilinmiyor' }
}

$script:Results = @()
$labelTotal = 0
$policiesFailed = $false

try {
    $labels = @(Get-Label -ErrorAction Stop)
    $labelTotal = $labels.Count
    $labelPolicies = @(Invoke-M365Read -Source 'Duyarlılık etiketi ilkeleri (Get-LabelPolicy)' -Failed ([ref]$policiesFailed) -ScriptBlock { Get-LabelPolicy })
    Write-Host "Found $labelTotal label(s), $($labelPolicies.Count) label policy/policies.`n" -ForegroundColor Green

    foreach ($label in $labels) {
        $labelGuid = [string](Get-M365PropValue $label 'Guid')
        $labelKeys = @('Guid', 'ImmutableId', 'Name' | ForEach-Object { [string](Get-M365PropValue $label $_) } | Where-Object { $_ })

        $publishedBy = @(foreach ($p in $labelPolicies) {
            $policyLabels = @(Get-M365PropValue $p 'Labels' | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ })
            if (@($labelKeys | Where-Object { $policyLabels -contains $_ }).Count -gt 0) { [string](Get-M365PropValue $p 'Name') }
        })

        $isPublished = ($publishedBy.Count -gt 0)
        if ($policiesFailed) { $isPublished = 'Okunamadı' }
        if ($PublishedOnly -and -not $isPublished) { continue }

        $script:Results += [PSCustomObject]@{
            LabelName = Get-M365PropValue $label 'DisplayName'
            Description = Get-M365PropValue $label 'Comment'
            IsPublished = $isPublished
            PublishedBy = if ($policiesFailed) { 'Okunamadı' } elseif ($isPublished) { $publishedBy -join '; ' } else { "Not Published" }
            Priority = Get-M365PropValue $label 'Priority'
            EncryptionEnabled = Test-M365LabelAction -Label $label -ActionType 'encrypt'
            ContentMarkingEnabled = Test-M365LabelAction -Label $label -ActionType 'applycontentmarking', 'applywatermarking'
            SiteAndGroupProtectionEnabled = Test-M365LabelAction -Label $label -ActionType 'protectgroup', 'protectsite'
            ParentLabel = Get-M365PropValue $label 'ParentId'
            Tooltip = Get-M365PropValue $label 'Tooltip'
            CreatedBy = Get-M365PropValue $label 'CreatedBy'
            ModifiedBy = Get-M365PropValue $label 'LastModifiedBy'
            WhenCreated = Get-M365PropValue $label 'WhenCreatedUTC'
            LabelId = $labelGuid
        }
    }
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $publishedCount = @($script:Results | Where-Object { $_.IsPublished -is [bool] -and $_.IsPublished }).Count
    $encryptionUnknown = @($script:Results | Where-Object { $_.EncryptionEnabled -is [string] }).Count
    $encryptionCount = if ($encryptionUnknown -gt 0) { 'Bilinmiyor' } else { @($script:Results | Where-Object { $_.EncryptionEnabled -is [bool] -and $_.EncryptionEnabled }).Count }

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Sensitivity Labels Summary:" -ForegroundColor Green
    Write-Host "  Total Labels: $labelTotal" -ForegroundColor White
    Write-Host "  Published Labels: $(if ($policiesFailed) { 'okunamadı' } else { $publishedCount })" -ForegroundColor Green
    Write-Host "  Encryption Enabled: $encryptionCount" -ForegroundColor Cyan

    $labelCols = @(
        @{ Name='LabelName'; Label='Etiket adı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='IsPublished'; Label='Yayınlandı' },
        @{ Name='PublishedBy'; Label='Yayınlandığı ilke' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='EncryptionEnabled'; Label='Şifreleme etkin' },
        @{ Name='ContentMarkingEnabled'; Label='İçerik işaretleme' },
        @{ Name='SiteAndGroupProtectionEnabled'; Label='Site/grup koruması' },
        @{ Name='ParentLabel'; Label='Üst etiket' },
        @{ Name='Tooltip'; Label='İpucu' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='ModifiedBy'; Label='Değiştiren' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='LabelId'; Label='Etiket kimliği' }
    )
    $labelSummary = @(
        @{ Label='Etiket'; Value=$script:Results.Count },
        @{ Label='Yayınlanan'; Value=$(if ($policiesFailed) { 'Okunamadı' } else { $publishedCount }); Tone=$(if ($policiesFailed) { 'warn' } else { 'ok' }) },
        @{ Label='Şifreleme'; Value=$encryptionCount; Tone='info' },
        @{ Label='Yayınlanmayan'; Value=$(if ($policiesFailed) { 'Okunamadı' } else { $script:Results.Count - $publishedCount }); Tone=$(if ($policiesFailed -or ($script:Results.Count - $publishedCount) -gt 0) { 'warn' } else { 'ok' }) }
    )
    $labelNotes = @(
        'Hassasiyet etiketlerini kurumsal bilgi koruma politikasına göre yapılandırın ve yayınlayın.',
        'Yayınlanmayan etiketler kullanıcılar tarafından uygulanamaz; yayın ilkelerini kontrol edin.'
    )
    if ($IncludeUsageStats) {
        $labelNotes += 'Not: Etiket bazında kullanım istatistikleri bu cmdlet setiyle doğrudan alınamaz; Microsoft Purview raporlarını kullanın.'
    }

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Hassasiyet Etiketleri Raporu' `
        -Subtitle 'Hassasiyet etiketleri ve yayın durumu' `
        -BaseName 'M365_Hassasiyet_Etiketleri' `
        -Columns $labelCols -Summary $labelSummary -Notes $labelNotes `
        -BadgeRules @{ IsPublished = @{ 'True' = 'ok'; 'False' = 'warn' }; EncryptionEnabled = @{ 'True' = 'info'; 'False' = '' }; ContentMarkingEnabled = @{ 'True' = 'info'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No labels found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
