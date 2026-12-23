<#
.SYNOPSIS
    Lisans ve rol atama değişikliklerini denetim günlüğünden listeler.

.DESCRIPTION
    Kimin, kime, ne zaman lisans veya rol atadığını ya da kaldırdığını yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER StartDate
    Aralığın başlangıcı. Varsayılan: 30 gün önce. Audit (Standard) kayıtları 180 gün saklar; daha
    eski bir başlangıçta konsolda uyarı, raporda not yer alır.

.PARAMETER EndDate
    Aralığın sonu. Varsayılan: şu an.

.PARAMETER UserPrincipalName
    Lisansı veya rolü değiştirilen kullanıcı.

.PARAMETER AdminUser
    Değişikliği yapan yönetici.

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
    .\21-Audit-M365LicenseAssignmentChanges.ps1

    Son 30 günün değişikliklerini listeler.

.EXAMPLE
    .\21-Audit-M365LicenseAssignmentChanges.ps1 -AdminUser yonetici@contoso.com

    Bir yöneticinin yaptığı değişiklikleri listeler.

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
    [datetime]$StartDate = (Get-Date).AddDays(-30),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [string]$AdminUser,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$script:StartTime = Get-Date

# Display script information
Write-Host "Script: $($MyInvocation.MyCommand.Name)" -ForegroundColor Cyan
Write-Host "Started: $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")" -ForegroundColor Cyan
Write-Host "" -ForegroundColor Cyan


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
Write-Host "Microsoft 365 License Assignment Changes Audit" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Validate dates
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Start date cannot be after end date."
}

$retentionNote = New-M365AuditRetentionNote -StartDate $StartDate

Write-Host "Search range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Cyan

# Connect
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Connection failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365LicenseChange -StartDate $StartDate -EndDate $EndDate -UserPrincipalName $UserPrincipalName `
        -AdminUser $AdminUser
}
catch {
    Stop-M365Script -Message "Search error: $_" -ErrorRecord $_
}
$script:Results = $report.Rows

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Audit Summary:" -ForegroundColor Green
    Write-Host "  Total Changes: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Unique Admins: $(@($script:Results | Select-Object -Unique AdminUser).Count)" -ForegroundColor White
    Write-Host "  Unique Users Affected: $(@($script:Results | Select-Object -Unique TargetUser).Count)" -ForegroundColor White
    
    $licCols = @(
        @{ Name='TimeStamp'; Label='Zaman' },
        @{ Name='AdminUser'; Label='İşlemi yapan' },
        @{ Name='Operation'; Label='İşlem' },
        @{ Name='TargetUser'; Label='Etkilenen kullanıcı' },
        @{ Name='Workload'; Label='İş yükü' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='ResultStatus'; Label='Sonuç' }
    )
    $licSummary = @(
        @{ Label='Toplam değişiklik'; Value=$script:Results.Count },
        @{ Label='Farklı yönetici'; Value=@($script:Results | Select-Object -Unique AdminUser).Count; Tone='info' },
        @{ Label='Etkilenen kullanıcı'; Value=@($script:Results | Select-Object -Unique TargetUser).Count; Tone='info' }
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Lisans Atama Değişiklikleri Denetimi' `
        -Subtitle "Lisans değişiklikleri — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Lisans_Degisiklikleri' `
        -Columns $licCols -Summary $licSummary -Notes @($retentionNote | Where-Object { $_ }) `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No license changes found in the specified period." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread

# Comprehensive cleanup and summary
$script:EndTime = Get-Date
$script:Duration = $script:EndTime - $script:StartTime

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Execution Summary:" -ForegroundColor Green
Write-Host "  Duration: $($script:Duration.TotalSeconds) seconds" -ForegroundColor White
Write-Host "  Results: $($script:Results.Count) items" -ForegroundColor White
Write-Host "  Errors: $(@(Get-M365ReadError).Count)" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Completed.`n" -ForegroundColor Green
