<#
.SYNOPSIS
    Entra ID yönetici rolü atamalarını listeler.

.DESCRIPTION
    Varsayılan olarak yalnızca etkin atamaları okur. PIM ile "uygun" atanmış kişiler
    -IncludePIMEligible verilmezse raporda görünmez.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER RoleName
    Yalnızca bu rol. İngilizce rol adı tam yazılmalıdır (ör. 'Exchange Administrator').

.PARAMETER GlobalAdminsOnly
    Yalnızca Global Administrator rolü. -RoleName verilirse etkin atamalarda -RoleName kullanılır.

.PARAMETER IncludePIMEligible
    PIM uygun (eligible) atamaları da ekler. Entra ID P2 gerekir.

.PARAMETER UserPrincipalName
    Yalnızca bu kullanıcıyı raporlar (ör. ad.soyad@contoso.com).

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
    .\14-Get-M365PrivilegedRoleAssignmentsReport.ps1 -GlobalAdminsOnly -IncludePIMEligible

    Etkin ve uygun Global Administrator atamalarını listeler.

.EXAMPLE
    .\14-Get-M365PrivilegedRoleAssignmentsReport.ps1 -RoleName 'Exchange Administrator'

    Exchange yöneticilerini listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Groups, Microsoft.Graph.Identity.DirectoryManagement,
        Microsoft.Graph.Identity.Governance, Microsoft.Graph.Users
    Graph izinleri: Directory.Read.All, RoleManagement.Read.Directory, User.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [string]$RoleName,
    
    [Parameter(Mandatory=$false)]
    [switch]$GlobalAdminsOnly,
    
    [Parameter(Mandatory=$false)]
    [switch]$IncludePIMEligible,
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

Set-StrictMode -Version Latest

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput
$ErrorActionPreference = "Stop"

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Privileged Role Assignments Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    $requiredModules = @("Microsoft.Graph.Identity.DirectoryManagement", "Microsoft.Graph.Users", "Microsoft.Graph.Groups")
    if ($IncludePIMEligible) { $requiredModules += "Microsoft.Graph.Identity.Governance" }
    Assert-M365Modules -Modules $requiredModules
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("RoleManagement.Read.Directory", "Directory.Read.All", "User.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365PrivilegedRoleAssignment -RoleName $RoleName -GlobalAdminsOnly:$GlobalAdminsOnly -IncludePIMEligible:$IncludePIMEligible -UserPrincipalName $UserPrincipalName
}
catch {
    Write-Host "Error retrieving directory roles: $_" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving directory roles: $_" -Quiet -ErrorRecord $_
}

$globalAdminCount = $report.Summary.GlobalAdminCount
$eligibleCount = $report.Summary.EligibleCount
$eligibleGlobalAdminCount = $report.Summary.EligibleGlobalAdminCount
$eligibleFailed = $report.Summary.EligibleFailed

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Privileged Role Assignment Summary:" -ForegroundColor Green
    Write-Host "  Total Role Assignments: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Global Administrators: $globalAdminCount" -ForegroundColor Red
    if ($IncludePIMEligible) {
        Write-Host "  PIM-eligible assignments: $(if ($eligibleFailed) { 'okunamadı' } else { "$eligibleCount (Global Administrator: $eligibleGlobalAdminCount)" })" -ForegroundColor Yellow
    }
    Write-Host "  User Assignments: $(@($report.Rows | Where-Object { $_.MemberType -eq 'User' }).Count)" -ForegroundColor White
    Write-Host "  Group-Based Assignments: $(@($report.Rows | Where-Object { $_.AssignmentType -eq 'Group-Based' }).Count)" -ForegroundColor White
    Write-Host "  Critical Risk Assignments: $(@($report.Rows | Where-Object { $_.RiskLevel -eq 'Critical' }).Count)" -ForegroundColor Red
    
    # Role distribution
    Write-Host "`n  Top 5 Most Assigned Roles:" -ForegroundColor Cyan
    $report.Rows | Group-Object RoleName | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    Write-Host "SECURITY RECOMMENDATION:" -ForegroundColor Red
    Write-Host "Review all privileged role assignments regularly and follow least privilege principles.`n" -ForegroundColor Yellow
    
    # Display sample results
    Write-Host "Sample Results (First 10):" -ForegroundColor Yellow
    $report.Rows | Select-Object -First 10 | Format-Table RoleName, DisplayName, UserPrincipalName, MemberType, RiskLevel -AutoSize
    
    $roleCols = @(
        @{ Name = 'RoleName';          Label = 'Rol' },
        @{ Name = 'DisplayName';       Label = 'Ad Soyad / Grup' },
        @{ Name = 'UserPrincipalName'; Label = 'Kullanıcı adı (UPN)' },
        @{ Name = 'MemberType';        Label = 'Üye türü' },
        @{ Name = 'UserType';          Label = 'Kullanıcı türü' },
        @{ Name = 'AccountEnabled';    Label = 'Hesap aktif' },
        @{ Name = 'AssignmentType';    Label = 'Atama türü' },
        @{ Name = 'IsPrivileged';      Label = 'Ayrıcalıklı' },
        @{ Name = 'RiskLevel';         Label = 'Risk' }
    )
    $criticalCount = @($report.Rows | Where-Object { $_.RiskLevel -eq 'Critical' }).Count
    $roleSummary = @(
        @{ Label = 'Toplam rol ataması';  Value = $report.Rows.Count },
        @{ Label = 'Global Yönetici';     Value = $globalAdminCount; Tone = $(if ($globalAdminCount -gt 5) { 'bad' } elseif ($globalAdminCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label = 'Kritik riskli atama'; Value = $criticalCount;    Tone = $(if ($criticalCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label = 'Farklı rol sayısı';   Value = @($report.Rows | Select-Object -ExpandProperty RoleName -Unique).Count }
    )
    if ($IncludePIMEligible) {
        $roleSummary += @{ Label = 'PIM uygun atama'; Value = $(if ($eligibleFailed) { 'Okunamadı' } else { $eligibleCount }); Tone = $(if ($eligibleFailed) { 'warn' } else { 'info' }) }
        $roleSummary += @{ Label = 'Global Yönetici (PIM uygun)'; Value = $(if ($eligibleFailed) { 'Okunamadı' } else { $eligibleGlobalAdminCount }); Tone = $(if ($eligibleFailed -or $eligibleGlobalAdminCount -gt 0) { 'warn' } else { 'ok' }) }
    }

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Ayrıcalıklı Rol Atamaları Raporu' `
        -Subtitle 'Yönetici rollerine atanmış kullanıcı ve gruplar' `
        -BaseName 'M365_Ayricalikli_Roller' `
        -Columns $roleCols -Summary $roleSummary `
        -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ RiskLevel = @{ 'Critical' = 'bad'; 'High' = 'warn'; 'Medium' = 'info' }; AccountEnabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No role assignments found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "Script completed successfully.`n" -ForegroundColor Green
