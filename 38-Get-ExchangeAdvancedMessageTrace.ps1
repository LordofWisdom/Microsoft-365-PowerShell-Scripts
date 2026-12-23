<#
.SYNOPSIS
    Exchange Online ileti izleme kayıtlarını listeler.

.DESCRIPTION
    İletinin göndericisini, alıcısını ve teslim durumunu yazar. Microsoft bu veriyi 90 gün tutar;
    daha eski başlangıç tarihi 90 güne çekilir ve rapora yazılır.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER StartDate
    Aralığın başlangıcı. Varsayılan: 7 gün önce.

.PARAMETER EndDate
    Aralığın sonu. Varsayılan: şu an.

.PARAMETER SenderAddress
    Yalnızca bu göndericinin iletileri.

.PARAMETER RecipientAddress
    Yalnızca bu alıcıya giden iletiler.

.PARAMETER Status
    Yalnızca bu teslim durumu. Varsayılan: All.

.PARAMETER MaxResults
    Alınacak en fazla kayıt (1-1000000). Sınıra ulaşılırsa rapor eksik olarak işaretlenir.
    Varsayılan: 50000.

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
    .\38-Get-ExchangeAdvancedMessageTrace.ps1 -SenderAddress ad.soyad@contoso.com -Status Failed

    Bir göndericinin teslim edilemeyen iletilerini listeler.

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
    [string]$SenderAddress,
    
    [Parameter(Mandatory=$false)]
    [string]$RecipientAddress,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("Delivered","Failed","Pending","All")]
    [string]$Status = "All",

    [Parameter(Mandatory=$false, HelpMessage="En fazla kaç ileti kaydı alınsın (aşılırsa rapor eksik olarak işaretlenir)")]
    [ValidateRange(1, 1000000)]
    [int]$MaxResults = 50000,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
Set-StrictMode -Version Latest

# Logging function for consistent output
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet("Info","Warning","Error","Success")]
        [string]$Level = "Info"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $color = switch ($Level) {
        "Info" { "Cyan" }
        "Warning" { "Yellow" }
        "Error" { "Red" }
        "Success" { "Green" }
    }
    Write-Host "[$timestamp] ${Level}: $Message" -ForegroundColor $color
}

$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

$script:StartTime = Get-Date

# Display script information
Write-Host "Script: $($MyInvocation.MyCommand.Name)" -ForegroundColor Cyan
Write-Host "Started: $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")" -ForegroundColor Cyan
Write-Host "" -ForegroundColor Cyan

Write-Host "`n" -NoNewline; Write-Host "="*80 -ForegroundColor Cyan
Write-Host "Exchange Online Advanced Message Trace Report" -ForegroundColor Green
Write-Host "="*80 -ForegroundColor Cyan; Write-Host ""

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
} catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

# Get-MessageTraceV2 (Learn): son 90 gun; sorgu basina en fazla 10 gun ve 5000 sonuc; sayfalama
# yok (cikti zamanlari UTC'dir; sorgu da UTC ile gonderilir), devam sorgusu son kaydin RecipientAddress ve Received degerleriyle
# (-StartingRecipientAddress, -EndDate). Eski Get-MessageTrace kullanimdan kalkiyor.
# >10 gun icin onceden Start-HistoricalSearch cagriliyordu: kiracida is OLUSTURAN bir islem;
# kaldirildi, aralik 10 gunluk pencerelere bolunuyor.
$traceNotes = @()
$oldestAllowed = (Get-Date).AddDays(-90)
if ($StartDate -lt $oldestAllowed) {
    Write-Host "Note: message trace keeps 90 days; start date moved to $($oldestAllowed.ToString('yyyy-MM-dd HH:mm'))." -ForegroundColor Yellow
    $traceNotes += "İleti izleme verisi 90 gün tutulur; başlangıç $($StartDate.ToString('yyyy-MM-dd')) yerine $($oldestAllowed.ToString('yyyy-MM-dd')) olarak kullanıldı."
    $StartDate = $oldestAllowed
}
if ($EndDate -le $StartDate) {
    Stop-M365Script -Message "EndDate ($EndDate) must be after StartDate ($StartDate)."
}
if (-not (Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue)) {
    Stop-M365Script -Message "Get-MessageTraceV2 bulunamadı. ExchangeOnlineManagement modülünü güncelleyin: Update-Module ExchangeOnlineManagement"
}

$dateRange = (New-TimeSpan -Start $StartDate -End $EndDate).Days
Write-Host "Date range: $dateRange days" -ForegroundColor Cyan
Write-Host "Start: $($StartDate.ToString('yyyy-MM-dd HH:mm'))" -ForegroundColor White
Write-Host "End: $($EndDate.ToString('yyyy-MM-dd HH:mm'))`n" -ForegroundColor White


try {
    $report = Get-M365MessageTrace -StartDate $StartDate -EndDate $EndDate -SenderAddress $SenderAddress `
        -RecipientAddress $RecipientAddress -Status $Status -MaxResults $MaxResults
}
catch {
    Stop-M365Script -Message "Error: $_" -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    Write-Host "`n" -NoNewline; Write-Host "="*80 -ForegroundColor Cyan
    Write-Host "Message Trace Summary:" -ForegroundColor Green
    Write-Host "  Total Messages: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Delivered: $(@($script:Results | Where-Object { $_.Status -eq 'Delivered' }).Count)" -ForegroundColor Green
    Write-Host "  Failed: $(@($script:Results | Where-Object { $_.Status -eq 'Failed' }).Count)" -ForegroundColor Red
    
    $mtCols = @(
        @{ Name='Received'; Label='Alınma zamanı' },
        @{ Name='SenderAddress'; Label='Gönderen' },
        @{ Name='RecipientAddress'; Label='Alıcı' },
        @{ Name='Subject'; Label='Konu' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='FromIP'; Label='Kaynak IP' },
        @{ Name='ToIP'; Label='Hedef IP' },
        @{ Name='Size'; Label='Boyut' },
        @{ Name='MessageId'; Label='İleti kimliği' },
        @{ Name='MessageTraceId'; Label='İz kimliği' }
    )
    $mtSummary = @(
        @{ Label='Toplam ileti'; Value=$script:Results.Count },
        @{ Label='Teslim edildi'; Value=@($script:Results | Where-Object { $_.Status -eq 'Delivered' }).Count; Tone='ok' },
        @{ Label='Başarısız'; Value=@($script:Results | Where-Object { $_.Status -eq 'Failed' }).Count; Tone=$(if (@($script:Results | Where-Object { $_.Status -eq 'Failed' }).Count -gt 0) { 'bad' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Exchange Online Gelişmiş İleti İzleme Raporu' `
        -Subtitle "İleti izleme — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'Exchange_Ileti_Izleme' `
        -Columns $mtCols -Summary $mtSummary -Notes (@('Get-MessageTraceV2 zamanları UTC verir; raporda yerel saate çevrilir.') + $traceNotes) `
        -BadgeRules @{ Status = @{ 'Delivered' = 'ok'; 'Failed' = 'bad'; 'Pending' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
} else {
    Write-Host "No messages found." -ForegroundColor Yellow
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
