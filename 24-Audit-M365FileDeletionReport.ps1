<#
====================================================================================
Script Name: 24-Audit-M365FileDeletionReport.ps1
Description: File and Document Deletion Audit Report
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
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [string]$SiteUrl,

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
$script:Results = @()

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
Write-Host "Microsoft 365 File Deletion Audit Report" -ForegroundColor Green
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
    Stop-M365Script -Message "ERROR: Start date after end date."
}

$dateRange = (New-TimeSpan -Start $StartDate -End $EndDate).Days
if ($dateRange -gt 90) {
    Write-Host "WARNING: Adjusting to 90-day limit." -ForegroundColor Yellow
    $StartDate = (Get-Date).AddDays(-90)
}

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

# Search
Write-Host "Searching for file deletion events..." -ForegroundColor Cyan
$script:Results = @()

try {
    $searchParams = @{
        StartDate = $StartDate
        EndDate = $EndDate
        # Learn "Audit log activities" (File and page activities)
        Operations = @('FileDeleted', 'FileRecycled', 'FileDeletedFirstStageRecycleBin', 'FileDeletedSecondStageRecycleBin')
        RecordType = "SharePointFileOperation"
        ResultSize = 5000
    }
    
    if ($UserPrincipalName) {
        $searchParams.Add("UserIds", $UserPrincipalName)
    }
    
    if ($SiteUrl) {
        # -SiteIds site GUID'i bekler; URL ile kisitlama ObjectIds + '*' ile yapilir (Learn: Search-UnifiedAuditLog -ObjectIds)
        $searchParams.Add("ObjectIds", @(($SiteUrl.TrimEnd('/')) + '/*'))
    }
    
    $auditRecords = @((Invoke-M365AuditLogSearch -Parameters $searchParams -Source 'Birleşik denetim günlüğü (dosya silme)').Records)
    
    Write-Host "Found $(@($auditRecords).Count) deletion record(s).`n" -ForegroundColor Green
    
    foreach ($record in $auditRecords) {
        try {
            $auditData = $record.AuditData | ConvertFrom-Json
            
            $script:Results += [PSCustomObject]@{
                TimeStamp = ConvertFrom-M365ServiceTime $record.CreationDate
                User = $record.UserIds
                Operation = $record.Operations
                FileName = Get-M365PropValue $auditData 'SourceFileName'
                FileExtension = Get-M365PropValue $auditData 'SourceFileExtension'
                SiteUrl = Get-M365PropValue $auditData 'SiteUrl'
                SourceRelativeUrl = Get-M365PropValue $auditData 'SourceRelativeUrl'
                ItemType = Get-M365PropValue $auditData 'ItemType'
                ClientIP = Get-M365PropValue $auditData 'ClientIP'
                UserAgent = Get-M365PropValue $auditData 'UserAgent'
                Workload = Get-M365PropValue $auditData 'Workload'
            }
        }
        catch {
            Write-Warning "Parse error: $_"
        }
    }
}
catch {
    Stop-M365Script -Message "Search error: $_" -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Deletion Audit Summary:" -ForegroundColor Green
    Write-Host "  Total Deletions: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Unique Users: $(@($script:Results | Select-Object -Unique User).Count)" -ForegroundColor White
    Write-Host "  Unique Sites: $(@($script:Results | Select-Object -Unique SiteUrl).Count)" -ForegroundColor White
    
    Write-Host "`n  Top Deleters:" -ForegroundColor Cyan
    $script:Results | Group-Object User | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count) files" -ForegroundColor White
    }
    
    $delCols = @(
        @{ Name='TimeStamp'; Label='Zaman' },
        @{ Name='User'; Label='Kullanıcı' },
        @{ Name='Operation'; Label='İşlem' },
        @{ Name='FileName'; Label='Dosya' },
        @{ Name='FileExtension'; Label='Uzantı' },
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='SourceRelativeUrl'; Label='Göreli yol' },
        @{ Name='ItemType'; Label='Öğe türü' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='UserAgent'; Label='Tarayıcı/istemci' },
        @{ Name='Workload'; Label='İş yükü' }
    )
    $delSummary = @(
        @{ Label='Toplam silme'; Value=$script:Results.Count },
        @{ Label='Farklı kullanıcı'; Value=@($script:Results | Select-Object -Unique User).Count; Tone='info' },
        @{ Label='Farklı site'; Value=@($script:Results | Select-Object -Unique SiteUrl).Count; Tone='info' }
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Dosya Silme Denetim Raporu' `
        -Subtitle "Dosya silme/geri dönüşüm olayları — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Dosya_Silme_Denetimi' `
        -Columns $delCols -Summary $delSummary `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No file deletions found." -ForegroundColor Yellow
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
