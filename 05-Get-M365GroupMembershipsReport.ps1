<#
.SYNOPSIS
    Grupların üye, sahip ve konuk sayılarını listeler.

.DESCRIPTION
    Varsayılan olarak Microsoft 365 gruplarını inceler. Sahipsiz grupları işaretler.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER GroupDisplayName
    Yalnızca bu addaki grubu raporlar. Ad tam eşleşmelidir.

.PARAMETER IncludeSecurityGroups
    Microsoft 365 grupları dışındaki grupları da ekler.

.PARAMETER ShowGuestMembersOnly
    Yalnızca konuk üyesi olan grupları listeler. Üyeleri okunamayan gruplar da listede kalır.

.PARAMETER OrphanedGroupsOnly
    Yalnızca sahibi olmayan grupları listeler.

.PARAMETER MinimumMemberCount
    Üye sayısı bundan az olan grupları listelemez.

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
    .\05-Get-M365GroupMembershipsReport.ps1 -OrphanedGroupsOnly

    Sahipsiz Microsoft 365 gruplarını listeler.

.EXAMPLE
    .\05-Get-M365GroupMembershipsReport.ps1 -IncludeSecurityGroups -ShowGuestMembersOnly

    Bütün grup türlerinde konuk üyesi olanları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Groups, Microsoft.Graph.Users
    Graph izinleri: Group.Read.All, GroupMember.Read.All, User.Read.All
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
    $null = Connect-M365GraphService -Scopes @("Group.Read.All", "GroupMember.Read.All", "User.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365GroupMembership -GroupDisplayName $GroupDisplayName -IncludeSecurityGroups:$IncludeSecurityGroups -ShowGuestMembersOnly:$ShowGuestMembersOnly -OrphanedGroupsOnly:$OrphanedGroupsOnly -MinimumMemberCount $MinimumMemberCount
}
catch {
    Write-Host "Error retrieving groups: $_" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving groups: $_" -Quiet -ErrorRecord $_
}

$orphanedCount = $report.Summary.OrphanedCount

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Group Membership Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Groups Analyzed: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Total Members Across All Groups: $(($report.Rows | Measure-Object -Property MemberCount -Sum).Sum)" -ForegroundColor White
    Write-Host "  Groups Without Owners (Orphaned): $orphanedCount" -ForegroundColor Yellow
    Write-Host "  Total Guest Members: $(($report.Rows | Measure-Object -Property GuestMemberCount -Sum).Sum)" -ForegroundColor White
    Write-Host "  Average Members Per Group: $([math]::Round((($report.Rows | Measure-Object -Property MemberCount -Average).Average), 2))" -ForegroundColor White
    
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
        @{ Label='Grup'; Value=$report.Rows.Count },
        @{ Label='Toplam üye'; Value=([int](($report.Rows | Measure-Object -Property MemberCount -Sum).Sum)) },
        @{ Label='Sahipsiz grup'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Konuk üye'; Value=([int](($report.Rows | Measure-Object -Property GuestMemberCount -Sum).Sum)) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Grup Üyelikleri Raporu' `
        -Subtitle 'Microsoft 365 grupları, üye/sahip dağılımı ve konuk erişimi' `
        -BaseName 'M365_Grup_Uyelikleri' `
        -Columns $groupCols -Summary $groupSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; GroupType = @{ 'Microsoft 365' = 'info'; 'Security' = 'ok'; 'Mail-Enabled Security' = 'warn'; 'Distribution' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No groups found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
