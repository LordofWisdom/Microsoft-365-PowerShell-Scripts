<#
====================================================================================
Script Name: 41-Get-AzureADIdentityProtectionReport.ps1
Description: Azure AD Identity Protection policies and risk detections report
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
    [ValidateSet("Low","Medium","High","All")]
    [string]$RiskLevel = "All",
    
    [Parameter(Mandatory=$false)]
    [switch]$IncludeRiskyUsers,
    
    [Parameter(Mandatory=$false)]
    [switch]$IncludeRiskDetections,
    
    [Parameter(Mandatory=$false)]
    [switch]$ShowPolicies,
    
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
Write-Host "Azure AD Identity Protection Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.SignIns")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("IdentityRiskEvent.Read.All", "IdentityRiskyUser.Read.All", "Policy.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

# Initialize results
$script:Results = @()
# $null = sorgulanmadi; okuma basarisizsa $riskyUsersFailed / $detectionsFailed
$riskyUserCount = $null
$riskDetectionCount = $null
$riskyUsersFailed = $false
$detectionsFailed = $false

# Retrieve Identity Protection policies
if ($ShowPolicies) {
    Write-Host "Retrieving Identity Protection policies..." -ForegroundColor Cyan
    
    try {
        # Get user risk policy
        $userRiskPolicy = Invoke-M365Read -Source 'Identity Protection risk ilkeleri (Koşullu Erişim)' -ScriptBlock { Get-MgIdentityConditionalAccessPolicy -Filter "displayName eq 'Identity Protection - User risk policy'" }
        
        if ($userRiskPolicy) {
            $obj = [PSCustomObject]@{
                Type = "User Risk Policy"
                Name = $userRiskPolicy.DisplayName
                State = $userRiskPolicy.State
                RiskLevel = "N/A"
                UserPrincipalName = "N/A"
                DetectionType = "N/A"
                RiskState = "N/A"
                Details = "Policy controls user risk-based access"
                CreatedDateTime = $userRiskPolicy.CreatedDateTime
                ModifiedDateTime = $userRiskPolicy.ModifiedDateTime
            }
            $script:Results += $obj
        }
        
        # Get sign-in risk policy
        $signInRiskPolicy = Invoke-M365Read -Source 'Identity Protection risk ilkeleri (Koşullu Erişim)' -ScriptBlock { Get-MgIdentityConditionalAccessPolicy -Filter "displayName eq 'Identity Protection - Sign-in risk policy'" }
        
        if ($signInRiskPolicy) {
            $obj = [PSCustomObject]@{
                Type = "Sign-in Risk Policy"
                Name = $signInRiskPolicy.DisplayName
                State = $signInRiskPolicy.State
                RiskLevel = "N/A"
                UserPrincipalName = "N/A"
                DetectionType = "N/A"
                RiskState = "N/A"
                Details = "Policy controls sign-in risk-based access"
                CreatedDateTime = $signInRiskPolicy.CreatedDateTime
                ModifiedDateTime = $signInRiskPolicy.ModifiedDateTime
            }
            $script:Results += $obj
        }
        
        Write-Host "Retrieved Identity Protection policies.`n" -ForegroundColor Green
    }
    catch {
        Add-M365ReadError -Source 'Identity Protection risk ilkeleri (Koşullu Erişim)' -Message $_.Exception.Message
    }
}

# Retrieve risky users
if ($IncludeRiskyUsers) {
    Write-Host "Retrieving risky users..." -ForegroundColor Cyan
    
    try {
        $riskyUsers = Get-MgRiskyUser -All -ErrorAction Stop
        $riskyUserCount = @($riskyUsers).Count
        
        Write-Host "Found $riskyUserCount risky user(s).`n" -ForegroundColor Yellow
        
        foreach ($user in $riskyUsers) {
            # Filter by risk level
            if ($RiskLevel -ne "All" -and $user.RiskLevel -ne $RiskLevel.ToLower()) {
                continue
            }
            
            $obj = [PSCustomObject]@{
                Type = "Risky User"
                Name = $user.UserDisplayName
                State = $user.RiskState
                RiskLevel = $user.RiskLevel
                UserPrincipalName = $user.UserPrincipalName
                DetectionType = "N/A"
                RiskState = $user.RiskState
                Details = "User flagged with risk: $($user.RiskDetail)"
                RiskLastUpdatedDateTime = $user.RiskLastUpdatedDateTime
                RiskDetail = $user.RiskDetail
            }
            $script:Results += $obj
        }
    }
    catch {
        $riskyUsersFailed = $true
        Add-M365ReadError -Source 'Riskli kullanıcılar (Get-MgRiskyUser; Entra ID P2)' -Message $_.Exception.Message
        Write-Host "Note: This feature requires Azure AD Premium P2 licensing.`n" -ForegroundColor Yellow
    }
}

# Retrieve risk detections
if ($IncludeRiskDetections) {
    Write-Host "Retrieving risk detections..." -ForegroundColor Cyan
    
    try {
        $riskDetections = Get-MgRiskDetection -All -ErrorAction Stop
        $riskDetectionCount = @($riskDetections).Count
        
        Write-Host "Found $riskDetectionCount risk detection(s).`n" -ForegroundColor Yellow
        
        $progressCounter = 0
        
        foreach ($detection in $riskDetections) {
            $progressCounter++
            Write-Progress -Activity "Processing Risk Detections" -Status "Detection $progressCounter of $riskDetectionCount" -PercentComplete (($progressCounter / $riskDetectionCount) * 100)
            
            # Filter by risk level
            if ($RiskLevel -ne "All" -and $detection.RiskLevel -ne $RiskLevel.ToLower()) {
                continue
            }
            
            $obj = [PSCustomObject]@{
                Type = "Risk Detection"
                Name = $detection.RiskEventType
                State = $detection.RiskState
                RiskLevel = $detection.RiskLevel
                UserPrincipalName = $detection.UserPrincipalName
                DetectionType = $detection.DetectionTimingType
                RiskState = $detection.RiskState
                Details = $detection.AdditionalInfo
                DetectedDateTime = $detection.DetectedDateTime
                Location = if ($detection.Location) { [string]$detection.Location.City } else { '' }
                IPAddress = $detection.IpAddress
                Source = $detection.Source
            }
            $script:Results += $obj
        }
        
        Write-Progress -Activity "Processing Risk Detections" -Completed
    }
    catch {
        $detectionsFailed = $true
        Add-M365ReadError -Source 'Risk algılamaları (Get-MgRiskDetection; Entra ID P2)' -Message $_.Exception.Message
        Write-Host "Note: This feature requires Azure AD Premium P2 licensing.`n" -ForegroundColor Yellow
    }
}

# If no specific options selected, get summary
if (-not $ShowPolicies -and -not $IncludeRiskyUsers -and -not $IncludeRiskDetections) {
    Write-Host "Retrieving Identity Protection summary..." -ForegroundColor Cyan
    
    try {
        # Try to get risky users count
        $riskyUsers = Invoke-M365Read -Source 'Riskli kullanıcılar (Get-MgRiskyUser; Entra ID P2)' -Failed ([ref]$riskyUsersFailed) -ScriptBlock { Get-MgRiskyUser -All }
        if (-not $riskyUsersFailed) {
            $riskyUserCount = @($riskyUsers | Where-Object { $_ }).Count
        }
        
        # Try to get risk detections count
        $riskDetections = Invoke-M365Read -Source 'Risk algılamaları (Get-MgRiskDetection; Entra ID P2)' -Failed ([ref]$detectionsFailed) -ScriptBlock { Get-MgRiskDetection -All }
        if (-not $detectionsFailed) {
            $riskDetectionCount = @($riskDetections | Where-Object { $_ }).Count
        }
        
        $obj = [PSCustomObject]@{
            Type = "Summary"
            Name = "Identity Protection Overview"
            State = "N/A"
            RiskLevel = "N/A"
            UserPrincipalName = "N/A"
            DetectionType = "N/A"
            RiskState = "N/A"
            Details = "Risky Users: $(if ($riskyUsersFailed) { 'Okunamadı' } else { $riskyUserCount }) | Risk Detections: $(if ($detectionsFailed) { 'Okunamadı' } else { $riskDetectionCount })"
            TotalRiskyUsers = $riskyUserCount
            TotalRiskDetections = $riskDetectionCount
        }
        $script:Results += $obj
    }
    catch {
        Add-M365ReadError -Source 'Identity Protection özeti' -Message $_.Exception.Message
    }
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Identity Protection Summary:" -ForegroundColor Green
    Write-Host "  Total Records: $($script:Results.Count)" -ForegroundColor White
    
    if ($IncludeRiskyUsers) {
        Write-Host "  Total Risky Users: $(if ($riskyUsersFailed) { 'okunamadı' } else { $riskyUserCount })" -ForegroundColor Red
        Write-Host "    High Risk: $(@($script:Results | Where-Object { $_.Type -eq 'Risky User' -and $_.RiskLevel -eq 'high' }).Count)" -ForegroundColor Red
        Write-Host "    Medium Risk: $(@($script:Results | Where-Object { $_.Type -eq 'Risky User' -and $_.RiskLevel -eq 'medium' }).Count)" -ForegroundColor Yellow
        Write-Host "    Low Risk: $(@($script:Results | Where-Object { $_.Type -eq 'Risky User' -and $_.RiskLevel -eq 'low' }).Count)" -ForegroundColor Green
    }
    
    if ($IncludeRiskDetections) {
        Write-Host "  Total Risk Detections: $(if ($detectionsFailed) { 'okunamadı' } else { $riskDetectionCount })" -ForegroundColor Yellow
    }
    
    # Export to CSV
    $ipCols = @(
        @{ Name='Type'; Label='Tür' },
        @{ Name='Name'; Label='Ad / olay' },
        @{ Name='State'; Label='Durum' },
        @{ Name='RiskLevel'; Label='Risk düzeyi' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='DetectionType'; Label='Algılama türü' },
        @{ Name='RiskState'; Label='Risk durumu' },
        @{ Name='Details'; Label='Ayrıntı' },
        @{ Name='RiskLastUpdatedDateTime'; Label='Risk son güncelleme' },
        @{ Name='DetectedDateTime'; Label='Algılama zamanı' },
        @{ Name='Location'; Label='Şehir' },
        @{ Name='IPAddress'; Label='IP adresi' },
        @{ Name='Source'; Label='Kaynak' },
        @{ Name='CreatedDateTime'; Label='Oluşturma' },
        @{ Name='ModifiedDateTime'; Label='Son değişiklik' }
    )
    $ipSummary = @(
        @{ Label='Rapordaki kayıt'; Value=$script:Results.Count },
        @{ Label='Riskli kullanıcı'; Value=$(if ($riskyUsersFailed) { 'Okunamadı' } elseif ($null -eq $riskyUserCount) { 'Sorgulanmadı' } else { $riskyUserCount }); Tone=$(if ($riskyUsersFailed) { 'warn' } elseif ($null -eq $riskyUserCount) { 'info' } elseif ($riskyUserCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Risk algılaması'; Value=$(if ($detectionsFailed) { 'Okunamadı' } elseif ($null -eq $riskDetectionCount) { 'Sorgulanmadı' } else { $riskDetectionCount }); Tone=$(if ($detectionsFailed) { 'warn' } elseif ($null -eq $riskDetectionCount) { 'info' } elseif ($riskDetectionCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $ipNotes = @('Riskli kullanıcıları ve algılamaları hemen inceleyin; şüpheli etkinliği araştırın.')
    if ($riskyUserCount -gt 0) { $ipNotes += "$riskyUserCount riskli kullanıcı var (Entra ID P2 gerekir)." }

    $null = Export-M365Report -Data $script:Results `
        -Title 'Azure AD Identity Protection Raporu' `
        -Subtitle 'Risk algılamaları, riskli kullanıcılar ve ilkeler' `
        -BaseName 'AzureAD_Identity_Protection' `
        -Columns $ipCols -Summary $ipSummary -Notes $ipNotes `
        -BadgeRules @{ RiskLevel = @{ 'high' = 'bad'; 'medium' = 'warn'; 'low' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Identity Protection data found." -ForegroundColor Yellow
    Write-Host "Note: This feature requires Azure AD Premium P2 licensing.`n" -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
