<#
.SYNOPSIS
    SharePoint hub sitelerini listeler.

.DESCRIPTION
    Hub sitelerini ve bu hub'lara site bağlama izni olanları yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER AdminUrl
    SharePoint yönetim merkezi adresi (ör. https://contoso-admin.sharepoint.com). Verilmezse açık
    oturum kullanılır; oturum yoksa adres Microsoft Graph'ten bulunur, bulunamazsa sorulur.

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
    .\73-Get-SharePointHubSitesReport.ps1

    Hub sitelerini raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1
    Modüller: Microsoft.Graph.Authentication, Microsoft.Online.SharePoint.PowerShell
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="SharePoint yönetici URL'si (or. https://contoso-admin.sharepoint.com). Boşsa otomatik bulunur.")]
    [string]$AdminUrl,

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

Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
Write-Host "SharePoint Hub Sites Report" -ForegroundColor Green
Write-Host "==================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Online.SharePoint.PowerShell", "Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to SharePoint Online..." -ForegroundColor Cyan
try {
    Connect-M365SharePoint -AdminUrl $AdminUrl
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Connection failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365SharePointHubSite
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $withPermissions = @($script:Results | Where-Object { $_.PermissionCount -gt 0 }).Count
    $withoutPermissions = $script:Results.Count - $withPermissions

    Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
    Write-Host "Summary:" -ForegroundColor Green
    Write-Host "  Total Hub Sites: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  With Additional Permissions: $withPermissions" -ForegroundColor White
    Write-Host "  Without Additional Permissions: $withoutPermissions" -ForegroundColor Yellow

    $hubCols = @(
        @{ Name='HubTitle'; Label='Hub sitesi adı' },
        @{ Name='HubId'; Label='Hub kimliği' },
        @{ Name='SiteId'; Label='Site kimliği' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='PermissionCount'; Label='İzin sayısı' },
        @{ Name='Permissions'; Label='İzinler' }
    )
    $hubSummary = @(
        @{ Label='Hub sitesi'; Value=$script:Results.Count },
        @{ Label='Ek izinli'; Value=$withPermissions; Tone='info' },
        @{ Label='İzinsiz'; Value=$withoutPermissions; Tone=$(if ($withoutPermissions -gt 0) { 'warn' } else { 'ok' }) }
    )
    $hubNotes = @(
        'Hub siteleri kurumsal gezinme ve arama kapsamını belirler; sayısını ve yapılandırmasını düzenli gözden geçirin.',
        'Hub sitesi izinleri, hub''a bağlanabilecek site sahiplerini belirler.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'SharePoint Hub Siteleri Raporu' `
        -Subtitle 'Hub sitesi envanteri ve izin yapılandırması' `
        -BaseName 'SharePoint_Hub_Siteleri' `
        -Columns $hubCols -Summary $hubSummary -Notes $hubNotes `
        -BadgeRules @{ PermissionCount = @{ '0' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No hub sites found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
