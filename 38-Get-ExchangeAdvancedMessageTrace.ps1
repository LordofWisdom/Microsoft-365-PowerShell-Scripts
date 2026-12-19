# ====================================================================================
# M365 POWERSHELL REPORTING SCRIPT - PRODUCTION READY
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
$script:ErrorCount = 0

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
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
} catch {
    Write-Host "Failed: $($_.Exception.Message)" -ForegroundColor Red; exit 1
}

$dateRange = (New-TimeSpan -Start $StartDate -End $EndDate).Days
Write-Host "Date range: $dateRange days" -ForegroundColor Cyan
Write-Host "Start: $($StartDate.ToString('yyyy-MM-dd HH:mm'))" -ForegroundColor White
Write-Host "End: $($EndDate.ToString('yyyy-MM-dd HH:mm'))`n" -ForegroundColor White

$script:Results = @()

try {
    $traceParams = @{
        StartDate = $StartDate
        EndDate = $EndDate
        PageSize = 5000
    }
    
    if ($SenderAddress) { $traceParams.Add("SenderAddress", $SenderAddress) }
    if ($RecipientAddress) { $traceParams.Add("RecipientAddress", $RecipientAddress) }
    if ($Status -ne "All") { $traceParams.Add("Status", $Status) }
    
    if ($dateRange -le 10) {
        Write-Host "Using Get-MessageTrace (last 10 days)..." -ForegroundColor Cyan
        $messages = Get-MessageTrace @traceParams
    } else {
        Write-Host "Using Get-HistoricalSearch (beyond 10 days)..." -ForegroundColor Cyan
        $jobName = "AdvancedTrace_$(Get-Date -Format 'yyyyMMddHHmmss')"
        Start-HistoricalSearch @traceParams -ReportTitle $jobName -ReportType MessageTrace
        Write-Host "Historical search initiated. Job: $jobName" -ForegroundColor Yellow
        Write-Host "Note: Results will be available via email when complete.`n" -ForegroundColor Yellow
        $messages = @()
    }
    
    if ($messages) {
        Write-Host "Found $(@($messages).Count) message(s). Processing...`n" -ForegroundColor Green
        
        foreach ($msg in $messages) {
            $script:Results += [PSCustomObject]@{
                Received = $msg.Received
                SenderAddress = $msg.SenderAddress
                RecipientAddress = $msg.RecipientAddress
                Subject = $msg.Subject
                Status = $msg.Status
                FromIP = $msg.FromIP
                ToIP = $msg.ToIP
                Size = $msg.Size
                MessageId = $msg.MessageId
                MessageTraceId = $msg.MessageTraceId
            }
        }
    }
} catch {
    Write-Host "Error: $_" -ForegroundColor Red
    exit 1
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
        -Columns $mtCols -Summary $mtSummary `
        -BadgeRules @{ Status = @{ 'Delivered' = 'ok'; 'Failed' = 'bad'; 'Pending' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
} else {
    Write-Host "No messages found or historical search queued." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect

# Comprehensive cleanup and summary
$script:EndTime = Get-Date
$script:Duration = $script:EndTime - $script:StartTime

Write-Host "\n====================================================================================\n" -ForegroundColor Cyan
Write-Host "Execution Summary:" -ForegroundColor Green
Write-Host "  Duration: $($script:Duration.TotalSeconds) seconds" -ForegroundColor White
Write-Host "  Results: $($script:Results.Count) items" -ForegroundColor White
Write-Host "  Errors: $script:ErrorCount" -ForegroundColor White
Write-Host "\n====================================================================================\n" -ForegroundColor Cyan
Write-Host "Completed.`n" -ForegroundColor Green
