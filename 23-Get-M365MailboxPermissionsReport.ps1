<#
.SYNOPSIS
    Posta kutusu izinlerini listeler.

.DESCRIPTION
    FullAccess, SendAs ve SendOnBehalf izinlerini kime verildiğiyle birlikte yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER UserPrincipalName
    Yalnızca bu posta kutusunun izinleri (ör. ad.soyad@contoso.com). Biçimi bağlanmadan önce
    denetlenir.

.PARAMETER PermissionType
    Yalnızca bu izin türü. Varsayılan: All.

.PARAMETER SharedMailboxesOnly
    Yalnızca paylaşılan posta kutularını inceler. -UserPrincipalName verilirse kullanılmaz.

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
    .\23-Get-M365MailboxPermissionsReport.ps1 -SharedMailboxesOnly -PermissionType FullAccess

    Paylaşılan posta kutularına tam erişimi olanları listeler.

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
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("FullAccess","SendAs","SendOnBehalf","All")]
    [string]$PermissionType = "All",
    
    [Parameter(Mandatory=$false)]
    [switch]$SharedMailboxesOnly,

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

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Mailbox Permissions Audit" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365MailboxPermission -UserPrincipalName $UserPrincipalName -PermissionType $PermissionType `
        -SharedMailboxesOnly:$SharedMailboxesOnly
}
catch {
    Stop-M365Script -Message "Error: $_" -ErrorRecord $_
}
$script:Results = $report.Rows

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Permissions Summary:" -ForegroundColor Green
    Write-Host "  Total Permissions: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  FullAccess: $(@($script:Results | Where-Object { $_.PermissionType -eq 'FullAccess' }).Count)" -ForegroundColor White
    Write-Host "  SendAs: $(@($script:Results | Where-Object { $_.PermissionType -eq 'SendAs' }).Count)" -ForegroundColor White
    Write-Host "  SendOnBehalf: $(@($script:Results | Where-Object { $_.PermissionType -eq 'SendOnBehalf' }).Count)" -ForegroundColor White
    
    $permCols = @(
        @{ Name='Mailbox'; Label='Posta kutusu' },
        @{ Name='MailboxType'; Label='Posta kutusu türü' },
        @{ Name='User'; Label='Yetkili kullanıcı' },
        @{ Name='PermissionType'; Label='İzin türü' },
        @{ Name='AccessRights'; Label='Erişim hakları' },
        @{ Name='IsInherited'; Label='Devralınan' },
        @{ Name='Deny'; Label='Reddet' }
    )
    $permSummary = @(
        @{ Label='Toplam izin'; Value=$script:Results.Count },
        @{ Label='FullAccess'; Value=@($script:Results | Where-Object { $_.PermissionType -eq 'FullAccess' }).Count; Tone='warn' },
        @{ Label='SendAs'; Value=@($script:Results | Where-Object { $_.PermissionType -eq 'SendAs' }).Count; Tone='warn' },
        @{ Label='SendOnBehalf'; Value=@($script:Results | Where-Object { $_.PermissionType -eq 'SendOnBehalf' }).Count; Tone='info' }
    )
    $permNotes = @('Posta kutusu delegasyonlarını gözden geçirin; gereksiz FullAccess/SendAs izinlerini kaldırın.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Posta Kutusu İzinleri Raporu' `
        -Subtitle 'Posta kutusu delegasyonu ve erişim izinleri' `
        -BaseName 'M365_Posta_Kutusu_Izinleri' `
        -Columns $permCols -Summary $permSummary -Notes $permNotes `
        -BadgeRules @{ PermissionType = @{ 'FullAccess' = 'warn'; 'SendAs' = 'warn'; 'SendOnBehalf' = 'info' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No mailbox permissions found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
