<#
.SYNOPSIS
    Birleşik denetim günlüğünde arama yapar.

.DESCRIPTION
    Verilen tarih aralığındaki denetim kayıtlarını listeler. Bir aramadan en fazla 50.000 kayıt
    gelir; sınıra ulaşılırsa rapor eksik olarak işaretlenir.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER StartDate
    Aralığın başlangıcı. Varsayılan: 7 gün önce. Audit (Standard) kayıtları 180 gün saklar; daha
    eski bir başlangıçta konsolda uyarı, raporda not yer alır.

.PARAMETER EndDate
    Aralığın sonu. Varsayılan: şu an.

.PARAMETER UserIds
    Yalnızca bu kullanıcının yaptığı işlemler.

.PARAMETER Workload
    Sonuçları hizmete göre süzer. Süzme aramadan sonra yapılır; arama sınırını etkilemez.
    Varsayılan: All.

.PARAMETER Operations
    Yalnızca bu işlem (ör. FileDeleted).

.PARAMETER RecordType
    Yalnızca bu kayıt türü. Exchange ve Skype birden fazla türe karşılık gelir; her tür ayrı aranır.
    Yammer için kabul edilen ad doğrulanamadığından script hatayla durur.

.PARAMETER ResultSize
    Tek sayfada istenen kayıt sayısı (en fazla 5000). Toplam sonucu sınırlamaz. Varsayılan: 5000.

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
    .\08-Search-M365UnifiedAuditLog.ps1 -UserIds ad.soyad@contoso.com

    Bir kullanıcının son 7 gündeki işlemlerini listeler.

.EXAMPLE
    .\08-Search-M365UnifiedAuditLog.ps1 -Operations FileDeleted -StartDate (Get-Date).AddDays(-30)

    Son 30 gündeki dosya silme kayıtlarını listeler.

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
    [string]$UserIds,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("Exchange","SharePoint","OneDrive","AzureActiveDirectory","Yammer","Teams","All")]
    [string]$Workload = "All",
    
    [Parameter(Mandatory=$false)]
    [string]$Operations,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("AzureActiveDirectory","Exchange","SharePoint","OneDrive","Skype","Yammer","SecurityComplianceCenter","ThreatIntelligence","All")]
    [string]$RecordType,
    
    [Parameter(Mandatory=$false)]
    [int]$ResultSize = 5000,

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
Write-Host "Microsoft 365 Unified Audit Log Search Tool" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Validate date range
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Start date cannot be after end date."
}
$dateRangeDays = (New-TimeSpan -Start $StartDate -End $EndDate).Days

$retentionNote = New-M365AuditRetentionNote -StartDate $StartDate

Write-Host "Search Parameters:" -ForegroundColor Cyan
Write-Host "  Start Date: $($StartDate.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor White
Write-Host "  End Date: $($EndDate.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor White
Write-Host "  Date Range: $dateRangeDays days`n" -ForegroundColor White

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online (required for Unified Audit Log access)..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: Ensure ExchangeOnlineManagement module is up to date: Update-Module ExchangeOnlineManagement" -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}


# Baglandiktan sonra, arama yapmadan durulur (collector da ayni degeri reddeder).
if ($RecordType -eq 'Yammer') {
    Stop-M365Script -Message "ERROR: -RecordType Yammer: Viva Engage kayit turunun denetim aramasinda kabul edilen adi dogrulanamadi. -RecordType vermeden arayin; rapordaki 'Kayit turu' sutununu kullanin."
}

try {
    $report = Get-M365AuditLogRecord -StartDate $StartDate -EndDate $EndDate -UserIds $UserIds -Operations $Operations `
        -RecordType $(if ($RecordType) { $RecordType } else { 'All' }) -ResultSize $ResultSize -Workload $Workload
}
catch {
    Stop-M365Script -Message "Error searching audit log: $_" -ErrorRecord $_
}
$results = $report.Rows

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Audit Log Search Summary:" -ForegroundColor Green
    Write-Host "  Total Records Retrieved: $($results.Count)" -ForegroundColor White
    Write-Host "  Unique Users: $(@($results | Select-Object -Unique UserId).Count)" -ForegroundColor White
    Write-Host "  Unique Operations: $(@($results | Select-Object -Unique Operations).Count)" -ForegroundColor White
    Write-Host "  Date Range Searched: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
    
    # Workload breakdown
    Write-Host "`n  Records by Workload:" -ForegroundColor Cyan
    $results | Group-Object Workload | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    $auditCols = @(
        @{ Name='CreationDate'; Label='Zaman' },
        @{ Name='UserIds'; Label='Kullanıcı(lar)' },
        @{ Name='Operations'; Label='İşlem' },
        @{ Name='RecordType'; Label='Kayıt türü' },
        @{ Name='Workload'; Label='İş yükü' },
        @{ Name='UserId'; Label='Kullanıcı kimliği' },
        @{ Name='ObjectId'; Label='Nesne kimliği' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='UserAgent'; Label='Tarayıcı/istemci' },
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='SourceFileName'; Label='Kaynak dosya' },
        @{ Name='DestinationFileName'; Label='Hedef dosya' },
        @{ Name='ItemType'; Label='Öğe türü' },
        @{ Name='EventSource'; Label='Olay kaynağı' },
        @{ Name='ResultStatus'; Label='Sonuç' }
    )
    $auditSummary = @(
        @{ Label='Toplam kayıt'; Value=$results.Count },
        @{ Label='Farklı kullanıcı'; Value=@($results | Select-Object -Unique UserId).Count; Tone='info' },
        @{ Label='Farklı işlem'; Value=@($results | Select-Object -Unique Operations).Count; Tone='info' }
    )

    $auditNotes = @(
        'Denetim kayıtlarının saklama süresi lisansa ve saklama ilkelerine bağlıdır: Audit (Standard) 180 gün; Audit (Premium) 1 yıl ve üzeri. Script tarih aralığını kırpmaz.'
    )
    if ($retentionNote) { $auditNotes += $retentionNote }

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Birleşik Denetim Günlüğü Raporu' `
        -Subtitle "Denetim kaydı araması — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Denetim_Gunlugu' `
        -Columns $auditCols -Summary $auditSummary -Notes $auditNotes `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No audit records found matching the search criteria." -ForegroundColor Yellow
    if ($retentionNote) {
        Write-Host "  Note: part of the range is older than 180 days; records may have expired." -ForegroundColor Yellow
    }
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
