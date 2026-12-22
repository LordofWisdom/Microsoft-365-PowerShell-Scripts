<#
.SYNOPSIS
    Microsoft 365 gruplarının süre sonunu listeler.

.DESCRIPTION
    Kiracıdaki grup süre sonu ilkesini ve her grubun kalan gününü yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER ExpiringInDays
    Bitişine bu kadar gün kalan gruplar süresi dolmak üzere sayılır (0-3650). Grupları süzmez.
    Varsayılan: 30.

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
    .\69-Get-M365GroupsExpirationReport.ps1 -ExpiringInDays 60

    60 gün içinde süresi dolacak grupları işaretler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Groups
    Graph izinleri: Directory.Read.All, Group.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateRange(0, 3650)]
    [int]$ExpiringInDays = 30,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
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
Write-Host "Microsoft 365 Groups Expiration Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Groups")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Group.Read.All','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365GroupExpiration -ExpiringInDays $ExpiringInDays
}
catch {
    Write-Host "Error retrieving groups: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving groups: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$groupsTotal = $report.Summary.GroupsTotal
$expiredCount = $report.Summary.ExpiredCount
$expiringCount = $report.Summary.ExpiringCount
$noExpiryCount = $report.Summary.NoExpiryCount
$expirationEnabled = $report.Summary.ExpirationEnabled
$lifetimeDays = $report.Summary.LifetimeDays
$managedGroupTypes = $report.Summary.ManagedGroupTypes
$policyFailed = $report.Summary.PolicyFailed

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Groups Expiration Summary:" -ForegroundColor Green
    Write-Host "  Total Groups: $groupsTotal" -ForegroundColor White
    Write-Host "  Expired Groups: $expiredCount" -ForegroundColor Red
    Write-Host "  Expiring in $ExpiringInDays days: $expiringCount" -ForegroundColor Yellow
    Write-Host "  Without Expiry: $noExpiryCount" -ForegroundColor White

    $grpCols = @(
        @{ Name='GroupName'; Label='Grup adı' },
        @{ Name='GroupType'; Label='Tür' },
        @{ Name='Mail'; Label='E-posta' },
        @{ Name='Visibility'; Label='Görünürlük' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='ExpirationDateTime'; Label='Süre sonu' },
        @{ Name='DaysLeft'; Label='Kalan gün' },
        @{ Name='IsExpired'; Label='Süresi geçmiş' },
        @{ Name='IsExpiring'; Label='Yakında dolacak' },
        @{ Name='HasExpiry'; Label='Süre sonu tanımlı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='GroupId'; Label='Grup kimliği' }
    )
    $grpSummary = @(
        @{ Label='Grup'; Value=$groupsTotal },
        @{ Label='Süresi geçmiş'; Value=$expiredCount; Tone=$(if ($expiredCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Yakında dolacak'; Value=$expiringCount; Tone=$(if ($expiringCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='İlke'; Value=$(if ($policyFailed) { 'Okunamadı' } elseif ($expirationEnabled) { "$lifetimeDays gün ($managedGroupTypes)" } else { 'Kapalı' }); Tone=$(if ($policyFailed) { 'warn' } elseif ($expirationEnabled) { 'ok' } else { 'info' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Grup Süre Sonu Raporu' `
        -Subtitle 'Grup süre sonu ilkesi ve grup bazında kalan süre' `
        -BaseName 'M365_Grup_Sure_Sonu' `
        -Columns $grpCols -Summary $grpSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ IsExpired = @{ 'True' = 'bad'; 'False' = 'ok' }; IsExpiring = @{ 'True' = 'warn'; 'False' = 'ok' }; GroupType = @{ 'Microsoft 365' = 'info'; 'Güvenlik' = 'info'; 'Dağıtım' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No groups found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
