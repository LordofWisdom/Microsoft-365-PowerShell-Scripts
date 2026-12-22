<#
====================================================================================
Script Name: 31-Get-PowerBIWorkspaceReport.ps1
Description: Power BI workspace, dataset, and report inventory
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
    [ValidateSet("Workspace","Group","PersonalGroup","All")]
    [string]$WorkspaceType = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeDatasets,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeReports,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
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
Write-Host "Power BI Workspace and Dataset Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftPowerBIMgmt")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Power BI..." -ForegroundColor Cyan
try {
    Connect-M365PowerBI
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve workspaces
Write-Host "Retrieving Power BI workspaces..." -ForegroundColor Cyan
$script:Results = @()
$orphanedCount = 0
$premiumCount = 0

try {
    $workspaces = @(Get-PowerBIWorkspace -Scope Organization -All)
    $workspaceTotal = $workspaces.Count

    Write-Host "Found $workspaceTotal workspace(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($workspace in $workspaces) {
        $progressCounter++
        if ($workspaceTotal -gt 0) {
            Write-Progress -Activity "Processing Workspaces" -Status "Workspace $progressCounter of $workspaceTotal" -PercentComplete (($progressCounter / $workspaceTotal) * 100)
        }

        $wsType = [string](Get-M365PropValue $workspace 'Type')

        # Filter by type
        if ($WorkspaceType -ne "All" -and $wsType -ne $WorkspaceType) { continue }

        # Check for admins
        $users = @(Get-M365PropValue $workspace 'Users')
        $admins = @($users | Where-Object { (Get-M365PropValue $_ 'AccessRight') -eq "Admin" })
        $isOrphaned = ($admins.Count -eq 0)

        if ($isOrphaned) { $orphanedCount++ }
        if ($OrphanedOnly -and -not $isOrphaned) { continue }

        # Check premium capacity
        $isPremium = [bool](Get-M365PropValue $workspace 'IsOnDedicatedCapacity')
        if ($isPremium) { $premiumCount++ }

        # Get datasets if requested
        $datasetCount = $null
        $datasetNames = "Not Retrieved"
        if ($IncludeDatasets) {
            try {
                $wsId = [string](Get-M365PropValue $workspace 'Id')
                $readFailed = $false
                $datasets = @(Invoke-M365Read -Source 'Çalışma alanı veri kümeleri (Get-PowerBIDataset)' -Failed ([ref]$readFailed) -ScriptBlock { Get-PowerBIDataset -Scope Organization -WorkspaceId $wsId })
                if ($readFailed) {
                    $datasetNames = 'Okunamadı'
                }
                elseif ($datasets.Count -gt 0) {
                    $datasetCount = $datasets.Count
                    $datasetNames = ($datasets | ForEach-Object { Get-M365PropValue $_ 'Name' }) -join "; "
                }
                else {
                    $datasetCount = 0
                    $datasetNames = "None"
                }
            }
            catch {
                $datasetNames = 'Okunamadı'
                Add-M365ReadError -Source 'Çalışma alanı veri kümeleri (Get-PowerBIDataset)' -Message $_.Exception.Message
            }
        }

        # Get reports if requested
        $reportCount = $null
        $reportNames = "Not Retrieved"
        if ($IncludeReports) {
            try {
                $wsId = [string](Get-M365PropValue $workspace 'Id')
                $readFailed = $false
                $reports = @(Invoke-M365Read -Source 'Çalışma alanı raporları (Get-PowerBIReport)' -Failed ([ref]$readFailed) -ScriptBlock { Get-PowerBIReport -Scope Organization -WorkspaceId $wsId })
                if ($readFailed) {
                    $reportNames = 'Okunamadı'
                }
                elseif ($reports.Count -gt 0) {
                    $reportCount = $reports.Count
                    $reportNames = ($reports | ForEach-Object { Get-M365PropValue $_ 'Name' }) -join "; "
                }
                else {
                    $reportCount = 0
                    $reportNames = "None"
                }
            }
            catch {
                $reportNames = 'Okunamadı'
                Add-M365ReadError -Source 'Çalışma alanı raporları (Get-PowerBIReport)' -Message $_.Exception.Message
            }
        }

        # Parse members
        $adminList = ($admins | ForEach-Object { Get-M365PropValue $_ 'UserPrincipalName' }) -join "; "
        $memberCount = $users.Count

        $obj = [PSCustomObject]@{
            WorkspaceName = Get-M365PropValue $workspace 'Name'
            WorkspaceId = Get-M365PropValue $workspace 'Id'
            Type = $wsType
            State = Get-M365PropValue $workspace 'State'
            IsOrphaned = $isOrphaned
            AdminCount = $admins.Count
            Admins = if ($adminList) { $adminList } else { "None" }
            TotalMembers = $memberCount
            DatasetCount = $datasetCount
            Datasets = $datasetNames
            ReportCount = $reportCount
            Reports = $reportNames
            IsPremium = $isPremium
            CapacityId = Get-M365PropValue $workspace 'CapacityId'
            Description = Get-M365PropValue $workspace 'Description'
        }

        $script:Results += $obj
    }

    Write-Progress -Activity "Processing Workspaces" -Completed
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Power BI Workspace Summary:" -ForegroundColor Green
    Write-Host "  Total Workspaces: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Orphaned Workspaces: $orphanedCount" -ForegroundColor Red
    Write-Host "  Premium Workspaces: $premiumCount" -ForegroundColor Cyan

    if ($IncludeDatasets) {
        Write-Host "  Total Datasets: $(($script:Results | Measure-Object -Property DatasetCount -Sum).Sum)" -ForegroundColor White
    }
    if ($IncludeReports) {
        Write-Host "  Total Reports: $(($script:Results | Measure-Object -Property ReportCount -Sum).Sum)" -ForegroundColor White
    }

    if ($orphanedCount -gt 0) {
        Write-Host "WARNING: $orphanedCount orphaned workspace(s) without admins!" -ForegroundColor Red
    }

    $pbiCols = @(
        @{ Name='WorkspaceName'; Label='Çalışma alanı' },
        @{ Name='WorkspaceId'; Label='Kimlik' },
        @{ Name='Type'; Label='Tür' },
        @{ Name='State'; Label='Durum' },
        @{ Name='IsOrphaned'; Label='Yöneticisiz' },
        @{ Name='AdminCount'; Label='Yönetici sayısı' },
        @{ Name='Admins'; Label='Yöneticiler' },
        @{ Name='TotalMembers'; Label='Toplam üye' },
        @{ Name='DatasetCount'; Label='Veri kümesi sayısı' },
        @{ Name='Datasets'; Label='Veri kümeleri' },
        @{ Name='ReportCount'; Label='Rapor sayısı' },
        @{ Name='Reports'; Label='Raporlar' },
        @{ Name='IsPremium'; Label='Premium kapasite' },
        @{ Name='CapacityId'; Label='Kapasite kimliği' },
        @{ Name='Description'; Label='Açıklama' }
    )
    $pbiSummary = @(
        @{ Label='Çalışma alanı'; Value=$script:Results.Count },
        @{ Label='Yöneticisiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Premium'; Value=$premiumCount; Tone='info' }
    )
    $pbiNotes = @('Yöneticisi olmayan çalışma alanlarına derhal bir yönetici atayın; sahipsiz içerik güvenlik ve erişim riski taşır.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power BI Çalışma Alanı Raporu' `
        -Subtitle 'Çalışma alanları, veri kümeleri ve rapor envanteri' `
        -BaseName 'PowerBI_Calisma_Alanlari' `
        -Columns $pbiCols -Summary $pbiSummary -Notes $pbiNotes `
        -BadgeRules @{ IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; IsPremium = @{ 'True' = 'info'; 'False' = '' }; Type = @{ 'Workspace' = 'info'; 'Group' = 'info'; 'PersonalGroup' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No workspaces found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
