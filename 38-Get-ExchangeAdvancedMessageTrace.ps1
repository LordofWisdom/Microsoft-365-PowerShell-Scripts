# ====================================================================================
# M365 POWERSHELL REPORTING SCRIPT - PRE-RELEASE (v0.x)
# This script provides comprehensive reporting capabilities for Microsoft 365
# Designed for enterprise environments with proper error handling
# ====================================================================================
#
<#
====================================================================================
Script Name: 38-Get-ExchangeAdvancedMessageTrace.ps1
Description: Exchange Online advanced message trace and delivery report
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
$script:Results = @()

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

$traceList = New-Object System.Collections.Generic.List[object]
$seenTrace = New-Object 'System.Collections.Generic.HashSet[string]'
$traceTruncated = $false
$queryCount = 0
$traceResultSize = 5000

try {
    $windowEnd = $EndDate
    while ($windowEnd -gt $StartDate -and -not $traceTruncated) {
        $windowStart = $windowEnd.AddDays(-10)
        if ($windowStart -lt $StartDate) { $windowStart = $StartDate }

        $traceParams = @{
            StartDate = $windowStart.ToUniversalTime()
            EndDate = $windowEnd.ToUniversalTime()
            ResultSize = $traceResultSize
        }
        if ($SenderAddress) { $traceParams['SenderAddress'] = $SenderAddress }
        if ($RecipientAddress) { $traceParams['RecipientAddress'] = $RecipientAddress }
        if ($Status -ne "All") { $traceParams['Status'] = $Status }

        Write-Host "Querying $($windowStart.ToString('yyyy-MM-dd HH:mm')) - $($windowEnd.ToString('yyyy-MM-dd HH:mm'))..." -ForegroundColor Cyan
        while ($true) {
            $queryCount++
            $batch = @(Get-MessageTraceV2 @traceParams -ErrorAction Stop)
            foreach ($msg in $batch) {
                $key = "$(Get-M365PropValue $msg 'MessageTraceId')|$(Get-M365PropValue $msg 'RecipientAddress')"
                if ($seenTrace.Add($key)) { $traceList.Add($msg) }
            }
            if ($traceList.Count -ge $MaxResults) { $traceTruncated = $true; break }
            if ($batch.Count -lt $traceResultSize) { break }
            # Devam sorgusu: son kaydin alicisi ve alinma zamani (Learn)
            $lastMsg = $batch[$batch.Count - 1]
            $traceParams['EndDate'] = (ConvertFrom-M365ServiceTime (Get-M365PropValue $lastMsg 'Received')).ToUniversalTime()
            $traceParams['StartingRecipientAddress'] = [string](Get-M365PropValue $lastMsg 'RecipientAddress')
            Write-Progress -Activity "Message trace" -Status "$($traceList.Count) records ($queryCount queries)" -PercentComplete -1
        }
        $windowEnd = $windowStart
    }
    Write-Progress -Activity "Message trace" -Completed

    if ($traceTruncated) {
        Add-M365ReadError -Source 'İleti izleme (eksik sonuç)' -Message ("-MaxResults sınırına ({0}) ulaşıldı; daha fazla ileti olabilir. Tarih aralığını daraltın veya -MaxResults değerini artırın." -f $MaxResults)
    }

    Write-Host "Found $($traceList.Count) message(s) in $queryCount quer$(if ($queryCount -eq 1) { 'y' } else { 'ies' }). Processing...`n" -ForegroundColor Green
    $script:Results = foreach ($msg in $traceList) {
        [PSCustomObject]@{
            Received = ConvertFrom-M365ServiceTime (Get-M365PropValue $msg 'Received')
            SenderAddress = Get-M365PropValue $msg 'SenderAddress'
            RecipientAddress = Get-M365PropValue $msg 'RecipientAddress'
            Subject = Get-M365PropValue $msg 'Subject'
            Status = Get-M365PropValue $msg 'Status'
            FromIP = Get-M365PropValue $msg 'FromIP'
            ToIP = Get-M365PropValue $msg 'ToIP'
            Size = Get-M365PropValue $msg 'Size'
            MessageId = Get-M365PropValue $msg 'MessageId'
            MessageTraceId = Get-M365PropValue $msg 'MessageTraceId'
        }
    }
    $script:Results = @($script:Results)
} catch {
    Stop-M365Script -Message "Error: $_" -ErrorRecord $_
}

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
        -Columns $mtCols -Summary $mtSummary -Notes (@('Zaman damgaları UTC''dir (Get-MessageTraceV2).') + $traceNotes) `
        -BadgeRules @{ Status = @{ 'Delivered' = 'ok'; 'Failed' = 'bad'; 'Pending' = 'warn' } } `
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
