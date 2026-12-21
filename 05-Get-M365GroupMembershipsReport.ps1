<#
====================================================================================
Script Name: 5-Get-M365GroupMembershipsReport.ps1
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
    [string]$GroupDisplayName,
    
    [Parameter(Mandatory=$false)]
    [switch]$IncludeSecurityGroups,
    
    [Parameter(Mandatory=$false)]
    [switch]$ShowGuestMembersOnly,
    
    [Parameter(Mandatory=$false)]
    [switch]$OrphanedGroupsOnly,
    
    [Parameter(Mandatory=$false)]
    [int]$MinimumMemberCount,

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
Write-Host "Microsoft 365 Group Memberships Report Generator" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Groups", "Microsoft.Graph.Users")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("Group.Read.All", "GroupMember.Read.All", "User.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

# Build filter
# Learn (groups-overview): Microsoft 365 grubu groupTypes'ta 'Unified' tasir. Onceki filtre
# (mailEnabled, securityEnabled degil) dagitim listelerini de aliyor, guvenlik ozellikli
# Microsoft 365 gruplarini atliyordu (D-034). -IncludeSecurityGroups tum gruplari getirir.
$filter = "groupTypes/any(c:c eq 'Unified')"
if ($IncludeSecurityGroups) {
    $filter = $null
}

# Retrieve groups
Write-Host "Retrieving Microsoft 365 Groups..." -ForegroundColor Cyan
$results = @()
$orphanedCount = 0
$guestMemberCount = 0

try {
    if ($GroupDisplayName) {
        $groups = Get-MgGroup -Filter "displayName eq $(ConvertTo-M365ODataLiteral $GroupDisplayName)" -All
    }
    elseif ($filter) {
        $groups = Get-MgGroup -Filter $filter -All
    }
    else {
        $groups = Get-MgGroup -All
    }
    
    Write-Host "Found $(@($groups).Count) group(s). Retrieving membership details...`n" -ForegroundColor Green
    
    $progressCounter = 0
    
    foreach ($group in $groups) {
        $progressCounter++
        Write-Progress -Activity "Processing Groups" -Status "Group $progressCounter of $(@($groups).Count): $($group.DisplayName)" -PercentComplete (($progressCounter / @($groups).Count) * 100)
        
        try {
            # Get members
            $members = Get-MgGroupMember -GroupId $group.Id -All
            $memberCount = @($members).Count
            
            # Get owners
            $owners = Get-MgGroupOwner -GroupId $group.Id -All
            $ownerCount = @($owners).Count
            
            # Check for orphaned groups
            $isOrphaned = ($ownerCount -eq 0)
            if ($isOrphaned) {
                $orphanedCount++
            }
            
            # Skip if filters don't match
            if ($OrphanedGroupsOnly -and -not $isOrphaned) {
                continue
            }
            
            if ($MinimumMemberCount -and $memberCount -lt $MinimumMemberCount) {
                continue
            }
            
            # Process members
            $guestMembers = @()
            $memberDetails = @()
            $unreadMembers = 0
            
            foreach ($member in @($members | Where-Object { $_ })) {
                # Ic ice grup, cihaz veya hizmet sorumlusu kullanici olarak okunmaz (404); adi uye kaydindan gelir.
                $otherName = Get-M365NonUserMemberName $member
                if ($otherName) { $memberDetails += $otherName; continue }
                $readFailed = $false
                $memberUser = Invoke-M365Read -Source 'Grup üyesi/sahibi kullanıcı ayrıntıları (Get-MgUser)' -Failed ([ref]$readFailed) -ScriptBlock { Get-MgUser -UserId $member.Id -Property DisplayName, UserPrincipalName, UserType }
                if ($readFailed) { $unreadMembers++; $memberDetails += "$($member.Id) (Okunamadı)" }
                
                if ($memberUser) {
                    $memberDetails += "$($memberUser.DisplayName) ($($memberUser.UserPrincipalName))"
                    
                    if ($memberUser.UserType -eq "Guest") {
                        $guestMembers += $memberUser.UserPrincipalName
                        $guestMemberCount++
                    }
                }
            }
            
            # Skip if showing guest members only
            if ($ShowGuestMembersOnly -and $guestMembers.Count -eq 0 -and $unreadMembers -eq 0) {
                continue
            }
            
            # Process owners
            $ownerDetails = @()
            foreach ($owner in @($owners | Where-Object { $_ })) {
                $otherName = Get-M365NonUserMemberName $owner
                if ($otherName) { $ownerDetails += $otherName; continue }
                $readFailed = $false
                $ownerUser = Invoke-M365Read -Source 'Grup üyesi/sahibi kullanıcı ayrıntıları (Get-MgUser)' -Failed ([ref]$readFailed) -ScriptBlock { Get-MgUser -UserId $owner.Id -Property DisplayName, UserPrincipalName }
                if ($readFailed) { $ownerDetails += "$($owner.Id) (Okunamadı)" }
                if ($ownerUser) {
                    $ownerDetails += "$($ownerUser.DisplayName) ($($ownerUser.UserPrincipalName))"
                }
            }
            
            $obj = [PSCustomObject]@{
                GroupName = $group.DisplayName
                GroupEmail = $group.Mail
                GroupType = Get-M365GroupKind $group
                Description = $group.Description
                MemberCount = $memberCount
                OwnerCount = $ownerCount
                GuestMemberCount = if ($unreadMembers -gt 0) { $null } else { $guestMembers.Count }
                IsOrphaned = $isOrphaned
                Owners = ($ownerDetails -join "; ")
                Members = ($memberDetails -join "; ")
                GuestMembers = (@($guestMembers) + @(if ($unreadMembers -gt 0) { "Okunamadı: $unreadMembers üye" }) -join "; ")
                CreatedDateTime = $group.CreatedDateTime
                Visibility = $group.Visibility
                GroupId = $group.Id
            }
            
            $results += $obj
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen grup' -Message "$($group.DisplayName): $($_.Exception.Message)"
        }
    }
    
    Write-Progress -Activity "Processing Groups" -Completed
}
catch {
    Write-Host "Error retrieving groups: $_" -ForegroundColor Red
    Disconnect-MgGraph | Out-Null
    Stop-M365Script -Message "Error retrieving groups: $_" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Group Membership Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Groups Analyzed: $($results.Count)" -ForegroundColor White
    Write-Host "  Total Members Across All Groups: $(($results | Measure-Object -Property MemberCount -Sum).Sum)" -ForegroundColor White
    Write-Host "  Groups Without Owners (Orphaned): $orphanedCount" -ForegroundColor Yellow
    Write-Host "  Total Guest Members: $(($results | Measure-Object -Property GuestMemberCount -Sum).Sum)" -ForegroundColor White
    Write-Host "  Average Members Per Group: $([math]::Round((($results | Measure-Object -Property MemberCount -Average).Average), 2))" -ForegroundColor White
    
    if ($orphanedCount -gt 0) {
        Write-Host "WARNING: $orphanedCount group(s) without owners!" -ForegroundColor Red
    }

    $groupCols = @(
        @{ Name='GroupName'; Label='Grup adı' },
        @{ Name='GroupEmail'; Label='E-posta' },
        @{ Name='GroupType'; Label='Tür' },
        @{ Name='MemberCount'; Label='Üye sayısı' },
        @{ Name='OwnerCount'; Label='Sahip sayısı' },
        @{ Name='GuestMemberCount'; Label='Konuk üye' },
        @{ Name='IsOrphaned'; Label='Sahipsiz' },
        @{ Name='Visibility'; Label='Görünürlük' },
        @{ Name='CreatedDateTime'; Label='Oluşturma' },
        @{ Name='Owners'; Label='Sahipler' },
        @{ Name='Members'; Label='Üyeler' },
        @{ Name='GuestMembers'; Label='Konuk üyeler' }
    )
    $groupSummary = @(
        @{ Label='Grup'; Value=$results.Count },
        @{ Label='Toplam üye'; Value=([int](($results | Measure-Object -Property MemberCount -Sum).Sum)) },
        @{ Label='Sahipsiz grup'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Konuk üye'; Value=([int](($results | Measure-Object -Property GuestMemberCount -Sum).Sum)) }
    )
    $groupNotes = @()
    if ($orphanedCount -gt 0) { $groupNotes += "Sahibi olmayan $orphanedCount grup var; en az bir sahip atanmalı." }

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Grup Üyelikleri Raporu' `
        -Subtitle 'Microsoft 365 grupları, üye/sahip dağılımı ve konuk erişimi' `
        -BaseName 'M365_Grup_Uyelikleri' `
        -Columns $groupCols -Summary $groupSummary -Notes $groupNotes `
        -BadgeRules @{ IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; GroupType = @{ 'Microsoft 365' = 'info'; 'Security' = 'ok'; 'Mail-Enabled Security' = 'warn'; 'Distribution' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No groups found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
