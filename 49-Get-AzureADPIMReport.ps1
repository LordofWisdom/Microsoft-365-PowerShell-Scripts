<#
====================================================================================
Script Name: 49-Get-AzureADPIMReport.ps1
Description: Entra ID Privileged Identity Management (PIM) rol atamaları
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izinleri: RoleManagement.Read.Directory, Directory.Read.All

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Atama türü filtresi")]
    [ValidateSet("All","Active","Eligible")]
    [string]$AssignmentType = "All",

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

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Entra ID PIM Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('RoleManagement.Read.Directory','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving role definitions and PIM assignments..." -ForegroundColor Cyan
$script:Results = @()

try {
    $roles = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleDefinitions')
    $roleMap = @{}
    foreach ($r in $roles) {
        $roleId = [string](Get-M365PropValue $r 'id')
        if ($roleId) { $roleMap[$roleId] = [string](Get-M365PropValue $r 'displayName') }
    }

    # v1.0 schedule instance'lari 'principal' iliskisini ancak $expand ile dondurur (Learn: $expand destekli).
    $active = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignmentScheduleInstances?$expand=principal')
    $eligible = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?$expand=principal')

    Write-Host "Found $($active.Count) active, $($eligible.Count) eligible assignment(s).`n" -ForegroundColor Green

    $all = @()
    foreach ($a in $active) {
        $all += [PSCustomObject]@{ Item = $a; Type = 'Active' }
    }
    foreach ($e in $eligible) {
        $all += [PSCustomObject]@{ Item = $e; Type = 'Eligible' }
    }

    $progressCounter = 0
    foreach ($entry in $all) {
        $progressCounter++
        if ($all.Count -gt 0) {
            Write-Progress -Activity "Processing Assignments" -Status "Assignment $progressCounter of $($all.Count)" -PercentComplete (($progressCounter / $all.Count) * 100)
        }

        if ($AssignmentType -ne "All" -and $entry.Type -ne $AssignmentType) { continue }

        $item = $entry.Item
        $roleDefId = [string](Get-M365PropValue $item 'roleDefinitionId')
        $roleName = if ($roleDefId -and $roleMap.ContainsKey($roleDefId)) { $roleMap[$roleDefId] } else { $roleDefId }

        $principal = Get-M365PropValue $item 'principal'
        $principalName = [string](Get-M365PropValue $principal 'displayName')
        if (-not $principalName) { $principalName = [string](Get-M365PropValue $item 'principalId') }
        $principalType = [string](Get-M365PropValue $principal '@odata.type')

        $script:Results += [PSCustomObject]@{
            PrincipalName = $principalName
            PrincipalUPN = Get-M365PropValue $principal 'userPrincipalName'
            PrincipalType = ($principalType -replace '^#microsoft\.graph\.', '')
            RoleName = $roleName
            AssignmentType = $entry.Type
            MemberType = Get-M365PropValue $item 'memberType'
            # Yalnizca aktif atamalarda: Assigned (dogrudan) / Activated (uygunluktan etkinlestirilmis).
            # v1.0 schedule instance'larinda 'status' alani yoktur (Learn: unifiedRoleAssignmentScheduleInstance).
            ActivationType = Get-M365PropValue $item 'assignmentType'
            StartDateTime = Get-M365PropValue $item 'startDateTime'
            EndDateTime = Get-M365PropValue $item 'endDateTime'
            DirectoryScopeId = Get-M365PropValue $item 'directoryScopeId'
            AssignmentId = Get-M365PropValue $item 'id'
        }
    }

    Write-Progress -Activity "Processing Assignments" -Completed
}
catch {
    Write-Host "Error retrieving PIM data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving PIM data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $activeCount = @($script:Results | Where-Object { $_.AssignmentType -eq 'Active' }).Count
    $eligibleCount = @($script:Results | Where-Object { $_.AssignmentType -eq 'Eligible' }).Count
    $permanent = @($script:Results | Where-Object { -not $_.EndDateTime }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "PIM Summary:" -ForegroundColor Green
    Write-Host "  Total assignments: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Active: $activeCount" -ForegroundColor White
    Write-Host "  Eligible: $eligibleCount" -ForegroundColor White
    Write-Host "  Kalıcı (bitiş yok): $permanent" -ForegroundColor Yellow

    $pimCols = @(
        @{ Name='PrincipalName'; Label='Asıl (principal)' },
        @{ Name='PrincipalUPN'; Label='UPN' },
        @{ Name='PrincipalType'; Label='Asıl türü' },
        @{ Name='RoleName'; Label='Rol' },
        @{ Name='AssignmentType'; Label='Atama türü' },
        @{ Name='MemberType'; Label='Üye türü' },
        @{ Name='ActivationType'; Label='Aktif atama türü' },
        @{ Name='StartDateTime'; Label='Başlangıç' },
        @{ Name='EndDateTime'; Label='Bitiş' },
        @{ Name='DirectoryScopeId'; Label='Dizin kapsamı' },
        @{ Name='AssignmentId'; Label='Atama kimliği' }
    )
    $pimSummary = @(
        @{ Label='Atama'; Value=$script:Results.Count },
        @{ Label='Aktif'; Value=$activeCount; Tone='info' },
        @{ Label='Uygun (eligible)'; Value=$eligibleCount; Tone='ok' },
        @{ Label='Kalıcı'; Value=$permanent; Tone=$(if ($permanent -gt 0) { 'warn' } else { 'ok' }) }
    )
    $pimNotes = @(
        'Ayrıcalıklı roller için kalıcı (bitişsiz) atamalar yerine onaylı, süreli PIM atamalarını tercih edin.',
        'Eligible atamaları düzenli gözden geçirin; kullanılmayan uygunlukları kaldırın.',
        '"Aktif atama türü": Assigned = doğrudan atanmış, Activated = uygun atamadan PIM ile etkinleştirilmiş (yalnızca aktif atamalarda dolu). Veri Graph v1.0 roleAssignmentScheduleInstances / roleEligibilityScheduleInstances kaynağındandır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Entra ID PIM Rol Atamaları Raporu' `
        -Subtitle 'Aktif ve uygun (eligible) ayrıcalıklı rol atamaları' `
        -BaseName 'Entra_PIM_Atamalari' `
        -Columns $pimCols -Summary $pimSummary -Notes $pimNotes `
        -BadgeRules @{
            AssignmentType = @{ 'Active' = 'info'; 'Eligible' = 'ok' }
            ActivationType = @{ 'Assigned' = 'info'; 'Activated' = 'warn' }
        } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No PIM assignments found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
