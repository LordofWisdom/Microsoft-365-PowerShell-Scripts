<#
.SYNOPSIS
    Yönetici işlemlerini denetim günlüğünden listeler.

.DESCRIPTION
    Exchange, SharePoint, Teams ve Entra ID'deki yönetim işlemlerini yapan kişi ve tarihle yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER StartDate
    Aralığın başlangıcı. Varsayılan: 7 gün önce. Audit (Standard) kayıtları 180 gün saklar; daha
    eski bir başlangıçta konsolda uyarı, raporda not yer alır.

.PARAMETER EndDate
    Aralığın sonu. Varsayılan: şu an.

.PARAMETER AdminUser
    Yalnızca bu yöneticinin yaptığı işlemler.

.PARAMETER Workload
    Yalnızca bu hizmetteki işlemler. Varsayılan: All.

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
    .\25-Audit-M365AdminActivityReport.ps1 -Workload Exchange

    Son 7 günün Exchange yönetim işlemlerini listeler.

.EXAMPLE
    .\25-Audit-M365AdminActivityReport.ps1 -AdminUser yonetici@contoso.com

    Bir yöneticinin işlemlerini listeler.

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
    [datetime]$StartDate = (Get-Date).AddDays(-7),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [string]$AdminUser,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("AzureActiveDirectory","Exchange","SharePoint","Teams","All")]
    [string]$Workload = "All",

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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Administrator Activity Audit" -ForegroundColor Green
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
    Stop-M365Script -Message "ERROR: Invalid date range."
}

$retentionNote = New-M365AuditRetentionNote -StartDate $StartDate

Write-Host "Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Cyan

# Connect
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365AdminActivity -StartDate $StartDate -EndDate $EndDate -AdminUser $AdminUser -Workload $Workload
}
catch {
    Stop-M365Script -Message "Search error: $_" -ErrorRecord $_
}
$script:Results = $report.Rows

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Admin Activity Summary:" -ForegroundColor Green
    Write-Host "  Total Admin Actions: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Unique Admins: $(@($script:Results | Select-Object -Unique AdminUser).Count)" -ForegroundColor White
    Write-Host "  Unique Operations: $(@($script:Results | Select-Object -Unique Operation).Count)" -ForegroundColor White
    
    Write-Host "`n  Top Admin Operations:" -ForegroundColor Cyan
    $script:Results | Group-Object Operation | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    Write-Host "`n  Top Administrators:" -ForegroundColor Cyan
    $script:Results | Group-Object AdminUser | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count) actions" -ForegroundColor White
    }
    
    $admCols = @(
        @{ Name='TimeStamp'; Label='Zaman' },
        @{ Name='AdminUser'; Label='Yönetici' },
        @{ Name='Operation'; Label='İşlem' },
        @{ Name='Workload'; Label='İş yükü' },
        @{ Name='TargetObject'; Label='Hedef nesne' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='UserAgent'; Label='Tarayıcı/istemci' },
        @{ Name='ResultStatus'; Label='Sonuç' },
        @{ Name='Parameters'; Label='Parametreler' }
    )
    $admSummary = @(
        @{ Label='Yönetici işlemi'; Value=$script:Results.Count },
        @{ Label='Farklı yönetici'; Value=@($script:Results | Select-Object -Unique AdminUser).Count; Tone='info' },
        @{ Label='Farklı işlem'; Value=@($script:Results | Select-Object -Unique Operation).Count; Tone='info' }
    )
    $admNotes = @('Yönetici etkinliklerini yetkisiz değişiklikler açısından düzenli olarak gözden geçirin.')
    if ($retentionNote) { $admNotes += $retentionNote }

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Yönetici Etkinlikleri Denetimi' `
        -Subtitle "Ayrıcalıklı işlemler — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Yonetici_Etkinlikleri' `
        -Columns $admCols -Summary $admSummary -Notes $admNotes `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No admin activities found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
