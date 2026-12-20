<#
====================================================================================
Script Name: 21-Audit-M365LicenseAssignmentChanges.ps1
Description: License Assignment Change Tracking and Audit Report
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
$script:Results = @()
$script:ErrorCount = 0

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

$dateRange = (New-TimeSpan -Start $StartDate -End $EndDate).Days
if ($dateRange -gt 90) {
    Write-Host "WARNING: Audit log retention is 90 days. Adjusting start date." -ForegroundColor Yellow
    $StartDate = (Get-Date).AddDays(-90)
}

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

# Search audit log
Write-Host "Searching license change audit records..." -ForegroundColor Cyan
$script:Results = @()

try {
    $searchParams = @{
        StartDate = $StartDate
        EndDate = $EndDate
        # Learn "Audit log activities" (User / Role administration). Islem adlari nokta ile biter.
        # Onceden Msol cmdlet adlari tek bir virgullu dize olarak veriliyordu: hicbir kayitla eslesmezdi.
        Operations = @('Change user license.', 'Set license properties.', 'Add member to role.', 'Remove member from role.')
        ResultSize = 5000
    }
    
    if ($UserPrincipalName) {
        $searchParams.Add("ObjectIds", $UserPrincipalName)
    }
    
    if ($AdminUser) {
        $searchParams.Add("UserIds", $AdminUser)
    }
    
    $auditRecords = @((Invoke-M365AuditLogSearch -Parameters $searchParams -Source 'Birleşik denetim günlüğü (lisans/rol değişiklikleri)').Records)
    
    Write-Host "Found $(@($auditRecords).Count) audit record(s).`n" -ForegroundColor Green
    
    foreach ($record in $auditRecords) {
        try {
            $auditData = $record.AuditData | ConvertFrom-Json
            
            $script:Results += [PSCustomObject]@{
                TimeStamp = $record.CreationDate
                AdminUser = $record.UserIds
                Operation = $record.Operations
                TargetUser = Get-M365PropValue $auditData 'ObjectId'
                Workload = Get-M365PropValue $auditData 'Workload'
                ClientIP = Get-M365PropValue $auditData 'ClientIP'
                ResultStatus = Get-M365PropValue $auditData 'ResultStatus'
                AuditDataJson = $record.AuditData
            }
        }
        catch {
            Write-Warning "Error parsing record: $_"
        }
    }
}
catch {
    Stop-M365Script -Message "Search error: $_" -ErrorRecord $_
}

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
        -Columns $licCols -Summary $licSummary `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No license changes found in the specified period." -ForegroundColor Yellow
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
