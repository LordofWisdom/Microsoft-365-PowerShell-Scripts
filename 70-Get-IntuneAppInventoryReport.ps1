<#
====================================================================================
Script Name: 70-Get-IntuneAppInventoryReport.ps1
Description: Intune application inventory (managed apps) report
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
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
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
Write-Host "Intune App Inventory Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementApps.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve managed apps
Write-Host "Retrieving Intune managed apps..." -ForegroundColor Cyan
$script:Results = @()
$assignedCount = 0
$unassignedCount = 0
$unreadCount = 0

try {
    $apps = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps')
    $appTotal = $apps.Count

    Write-Host "Found $appTotal app(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($app in $apps) {
        $progressCounter++
        if ($appTotal -gt 0) {
            Write-Progress -Activity "Processing Apps" -Status "App $progressCounter of $appTotal" -PercentComplete (($progressCounter / $appTotal) * 100)
        }

        $odataType = [string](Get-M365PropValue $app '@odata.type')
        $appType = if ($odataType) { $odataType -replace '^#microsoft\.graph\.', '' } else { 'unknown' }

        # v1.0 mobileApp'ta 'isAssigned' yok (yalnizca beta). Atamalar uygulama basina okunur;
        # listede $expand=assignments kullanimi kaldirildi (Learn: mobileApp, mobileAppAssignment-list).
        $appId = [string](Get-M365PropValue $app 'id')
        $isAssigned = 'Okunamadı'
        $assignmentCount = $null
        try {
            $assignmentCount = @(Get-M365GraphAll -Uri "https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps/$appId/assignments").Count
            $isAssigned = $assignmentCount -gt 0
            if ($isAssigned) { $assignedCount++ } else { $unassignedCount++ }
        }
        catch {
            $unreadCount++
            Add-M365ReadError -Source 'Uygulama atamaları (mobileApps/assignments)' -Message $_.Exception.Message
        }

        $obj = [PSCustomObject]@{
            AppName = Get-M365PropValue $app 'displayName'
            AppType = $appType
            Publisher = Get-M365PropValue $app 'publisher'
            CreatedDateTime = Get-M365PropValue $app 'createdDateTime'
            LastModifiedDateTime = Get-M365PropValue $app 'lastModifiedDateTime'
            IsAssigned = $isAssigned
            AssignmentCount = $assignmentCount
            AppId = Get-M365PropValue $app 'id'
        }

        $script:Results += $obj
    }

    Write-Progress -Activity "Processing Apps" -Completed
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Intune App Inventory Summary:" -ForegroundColor Green
    Write-Host "  Total Apps: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Assigned: $assignedCount" -ForegroundColor Green
    Write-Host "  Unassigned: $unassignedCount" -ForegroundColor Yellow

    $script:Results | Group-Object AppType | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }

    $invCols = @(
        @{ Name='AppName'; Label='Uygulama adı' },
        @{ Name='AppType'; Label='Tür' },
        @{ Name='Publisher'; Label='Yayıncı' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='IsAssigned'; Label='Atanmış' },
        @{ Name='AssignmentCount'; Label='Atama sayısı' },
        @{ Name='AppId'; Label='Uygulama kimliği' }
    )
    $invSummary = @(
        @{ Label='Toplam uygulama'; Value=$script:Results.Count },
        @{ Label='Atanmış'; Value=$assignedCount; Tone='ok' },
        @{ Label='Atanmamış'; Value=$unassignedCount; Tone=$(if ($unassignedCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    if ($unreadCount -gt 0) { $invSummary += @{ Label='Ataması okunamayan'; Value=$unreadCount; Tone='warn' } }
    $invNotes = @(
        'Atanmamış uygulamaları ve eski uygulama sürümlerini düzenli gözden geçirin.',
        'Atamalar her uygulama için ayrı okunur (Graph v1.0 mobileApps/{id}/assignments); hariç tutma atamaları da sayılır. Uygulamayı silmeden önce Intune yönetim merkezinden doğrulayın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Uygulama Envanteri' `
        -Subtitle 'Yönetilen uygulamalar, türleri ve atama durumu' `
        -BaseName 'Intune_Uygulama_Envanteri' `
        -Columns $invCols -Summary $invSummary -Notes $invNotes `
        -BadgeRules @{ IsAssigned = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No managed apps found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
