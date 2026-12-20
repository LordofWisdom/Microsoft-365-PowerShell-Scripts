<#
====================================================================================
Script Name: 8-Search-M365UnifiedAuditLog.ps1
Description: M365 reporting script (pre-release)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (will be validated at runtime)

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
$maxRetentionDays = 90
$dateRangeDays = (New-TimeSpan -Start $StartDate -End $EndDate).Days

if ($dateRangeDays -gt $maxRetentionDays) {
    Write-Host "WARNING: Date range exceeds maximum audit log retention ($maxRetentionDays days)." -ForegroundColor Yellow
    Write-Host "Adjusting start date to $maxRetentionDays days ago.`n" -ForegroundColor Yellow
    $StartDate = (Get-Date).AddDays(-$maxRetentionDays)
}

if ($StartDate -gt $EndDate) {
    Write-Host "ERROR: Start date cannot be after end date." -ForegroundColor Red
    exit
}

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

# Build search parameters
$searchParams = @{
    StartDate = $StartDate
    EndDate = $EndDate
    ResultSize = if ($ResultSize -gt 5000) { 5000 } else { $ResultSize }
}

if ($UserIds) {
    $searchParams.Add("UserIds", $UserIds)
}

if ($Operations) {
    $searchParams.Add("Operations", $Operations)
}

if ($RecordType -and $RecordType -ne "All") {
    $searchParams.Add("RecordType", $RecordType)
}

# Execute search
Write-Host "Searching Unified Audit Log..." -ForegroundColor Cyan
Write-Host "Note: Large searches may take several minutes.`n" -ForegroundColor Yellow

$results = @()
$sessionId = [Guid]::NewGuid().ToString()
$searchParams.Add("SessionId", $sessionId)
$searchParams.Add("SessionCommand", "ReturnLargeSet")

try {
    $totalRecords = 0
    $batchNumber = 1
    
    do {
        Write-Progress -Activity "Searching Audit Logs" -Status "Retrieving batch $batchNumber (Total records: $totalRecords)" -PercentComplete -1
        
        $auditData = Search-UnifiedAuditLog @searchParams
        
        if ($auditData) {
            $totalRecords += @($auditData).Count
            
            foreach ($record in $auditData) {
                try {
                    $auditInfo = $record.AuditData | ConvertFrom-Json
                    
                    $obj = [PSCustomObject]@{
                        CreationDate = $record.CreationDate
                        UserIds = $record.UserIds
                        Operations = $record.Operations
                        RecordType = $record.RecordType
                        Workload = Get-M365PropValue $auditInfo 'Workload'
                        ObjectId = Get-M365PropValue $auditInfo 'ObjectId'
                        UserId = Get-M365PropValue $auditInfo 'UserId'
                        ClientIP = Get-M365PropValue $auditInfo 'ClientIP'
                        UserAgent = Get-M365PropValue $auditInfo 'UserAgent'
                        SiteUrl = Get-M365PropValue $auditInfo 'SiteUrl'
                        SourceFileName = Get-M365PropValue $auditInfo 'SourceFileName'
                        DestinationFileName = Get-M365PropValue $auditInfo 'DestinationFileName'
                        ItemType = Get-M365PropValue $auditInfo 'ItemType'
                        EventSource = Get-M365PropValue $auditInfo 'EventSource'
                        ResultStatus = Get-M365PropValue $auditInfo 'ResultStatus'
                        AuditDataJson = $record.AuditData
                    }
                    
                    # Apply workload filter
                    if ($Workload -eq "All" -or $obj.Workload -eq $Workload) {
                        $results += $obj
                    }
                }
                catch {
                    Write-Warning "Error parsing audit record: $_"
                }
            }
            
            $batchNumber++
        }
        
    } while ($auditData -and @($auditData).Count -eq $searchParams.ResultSize -and $totalRecords -lt 50000)
    
    Write-Progress -Activity "Searching Audit Logs" -Completed
    
    Write-Host "Search completed. Found $totalRecords total audit records.`n" -ForegroundColor Green
}
catch {
    Stop-M365Script -Message "Error searching audit log: $_" -ErrorRecord $_
}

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

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Birleşik Denetim Günlüğü Raporu' `
        -Subtitle "Denetim kaydı araması — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Denetim_Gunlugu' `
        -Columns $auditCols -Summary $auditSummary `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No audit records found matching the search criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
