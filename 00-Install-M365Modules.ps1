<#
.SYNOPSIS
    Rapor scriptlerinin kullandığı PowerShell modüllerini kurar.

.DESCRIPTION
    Modülleri src\M365Reports\requirements.psd1 dosyasında yazan sürümlerle PowerShell Galerisi'nden
    kurar. Bilgisayardaki başka sürümleri kaldırmaz.
    Modüller her PowerShell için ayrı kurulur: raporları hangi PowerShell ile çalıştıracaksanız bu
    scripti de onunla çalıştırın. İnternet erişimi gerekir. Microsoft 365'e bağlanmaz.

.PARAMETER Category
    Kurulacak modül grubu. All hepsini kurar (varsayılan). Microsoft Graph modülü içeren gruplarda
    Microsoft.Graph.Authentication da kurulur.

.PARAMETER UpdateExisting
    Modülün başka bir sürümü kuruluysa beklenen sürümü de yanına kurar. Verilmezse kurulu modüle
    dokunulmaz.

.PARAMETER SkipPrompts
    Kurulumdan önce onay sormaz.

.PARAMETER Force
    -SkipPrompts ile aynıdır: onay sormaz. Kurulu modülleri yeniden kurmaz.

.EXAMPLE
    .\00-Install-M365Modules.ps1

    Bütün modülleri listeler, onay alır ve kurar.

.EXAMPLE
    .\00-Install-M365Modules.ps1 -Category Exchange -SkipPrompts

    Yalnızca Exchange Online modülünü sormadan kurar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("All","Core","Security","Compliance","Teams","Exchange","SharePoint","PowerPlatform","Intune","Analytics")]
    [string]$Category = "All",

    [Parameter(Mandatory=$false)]
    [switch]$UpdateExisting,

    [Parameter(Mandatory=$false)]
    [switch]$SkipPrompts,

    [Parameter(Mandatory=$false)]
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Initialize script variables
$script:SuccessCount = 0
$script:FailureCount = 0
$script:SkippedCount = 0
$script:UpdatedCount = 0
$script:InstallResults = @()

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "M365 PowerShell Modules - Master Installer" -ForegroundColor Green
Write-Host "Installing dependencies for M365 script collection" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Sabit surumler (IP-11 / SA-05): tam olarak requirements.psd1'deki surumler kurulur.
$requirementsPath = Join-Path $PSScriptRoot 'src\M365Reports\requirements.psd1'
if (-not (Test-Path -LiteralPath $requirementsPath)) {
    Write-Host "ERROR: requirements.psd1 not found: $requirementsPath" -ForegroundColor Red
    exit 1
}
# Import-PowerShellDataFile kullanmayin: PS 7'den baslatilan 5.1 surecinde bulunamiyor.
$pinnedVersions = (Import-LocalizedData -BaseDirectory (Split-Path -Parent $requirementsPath) -FileName 'requirements.psd1').Modules

# Define all required modules organized by category
$moduleCategories = @{
    Core = @(
        "Microsoft.Graph.Authentication",
        "Microsoft.Graph.Users",
        "Microsoft.Graph.Groups",
        "Microsoft.Graph.Reports",
        "Microsoft.Graph.Identity.DirectoryManagement"
    )

    Security = @(
        "Microsoft.Graph.Identity.SignIns",
        "Microsoft.Graph.Identity.Governance",
        "Microsoft.Graph.Applications",
        "Microsoft.Graph.DeviceManagement"
    )

    Compliance = @(
        "ExchangeOnlineManagement"
    )

    Teams = @(
        "MicrosoftTeams"
    )

    Exchange = @(
        "ExchangeOnlineManagement"
    )

    SharePoint = @(
        "Microsoft.Online.SharePoint.PowerShell"
    )

    PowerPlatform = @(
        "Microsoft.PowerApps.Administration.PowerShell",
        "MicrosoftPowerBIMgmt"
    )

    Intune = @(
        "Microsoft.Graph.DeviceManagement"
    )

    Analytics = @(
        "Microsoft.Graph.Reports"
    )
}

# Function to install or update a module
function Install-M365Module {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)]
        [string]$ModuleName,

        [Parameter(Mandatory=$true)]
        [string]$RequiredVersion,

        [Parameter(Mandatory=$false)]
        [bool]$UpdateIfExists = $false
    )

    try {
        $existingModule = Get-Module -ListAvailable -Name $ModuleName -ErrorAction SilentlyContinue |
            Sort-Object Version -Descending |
            Select-Object -First 1

        if ($existingModule) {
            Write-Host "  Found existing version: $($existingModule.Version)" -ForegroundColor Yellow

            # Sabit surum kuruluysa (baska surumlerle yan yana olsa bile) yapacak is yok.
            $hasPinned = @(Get-Module -ListAvailable -Name $ModuleName | Where-Object { $_.Version -eq [version]$RequiredVersion }).Count -gt 0
            if ($existingModule.Version -gt [version]$RequiredVersion) {
                Write-Host "  ⚠ A newer version is installed; PowerShell loads it instead of $RequiredVersion (nothing is removed)" -ForegroundColor Yellow
            }

            if ($UpdateIfExists -and -not $hasPinned) {
                Write-Host "  Installing pinned version $RequiredVersion..." -ForegroundColor Cyan
                Install-Module -Name $ModuleName -RequiredVersion $RequiredVersion -Scope CurrentUser -Repository PSGallery -Force -ErrorAction Stop
                Write-Host "  ✓ Installed version $RequiredVersion" -ForegroundColor Green
                $script:UpdatedCount++

                return [PSCustomObject]@{
                    Module = $ModuleName
                    Status = "Updated"
                    Version = $RequiredVersion
                    Result = "Success"
                }
            }
            elseif (-not $hasPinned) {
                Write-Host "  ⚠ Pinned version is $RequiredVersion (use -UpdateExisting to install it)" -ForegroundColor Yellow
                $script:SkippedCount++

                return [PSCustomObject]@{
                    Module = $ModuleName
                    Status = "Skipped"
                    Version = $existingModule.Version
                    Result = "Different version (pinned: $RequiredVersion)"
                }
            }
            else {
                Write-Host "  ✓ Pinned version already installed" -ForegroundColor Green
                $script:SkippedCount++

                return [PSCustomObject]@{
                    Module = $ModuleName
                    Status = "Skipped"
                    Version = $RequiredVersion
                    Result = "Already Installed"
                }
            }
        }
        else {
            Write-Host "  Installing version $RequiredVersion..." -ForegroundColor Cyan
            # -AllowClobber bilerek yok: komut adi cakisirsa kurulum hatayla durur.
            Install-Module -Name $ModuleName -RequiredVersion $RequiredVersion -Scope CurrentUser -Repository PSGallery -Force -ErrorAction Stop

            $installedVersion = (Get-Module -ListAvailable -Name $ModuleName -ErrorAction Stop |
                Sort-Object Version -Descending |
                Select-Object -First 1).Version
            Write-Host "  ✓ Installed successfully (v$installedVersion)" -ForegroundColor Green
            $script:SuccessCount++

            return [PSCustomObject]@{
                Module = $ModuleName
                Status = "Installed"
                Version = $installedVersion
                Result = "Success"
            }
        }
    }
    catch {
        Write-Host "  ✗ Installation failed: $($_.Exception.Message)" -ForegroundColor Red
        $script:FailureCount++

        return [PSCustomObject]@{
            Module = $ModuleName
            Status = "Failed"
            Version = "N/A"
            Result = $_.Exception.Message
        }
    }
}

# Determine which modules to install based on category
$modulesToInstall = @()

if ($Category -eq "All") {
    foreach ($cat in $moduleCategories.Keys) {
        $modulesToInstall += $moduleCategories[$cat]
    }
    $modulesToInstall = $modulesToInstall | Select-Object -Unique
}
else {
    if ($moduleCategories.ContainsKey($Category)) {
        $modulesToInstall = $moduleCategories[$Category]
    }
    else {
        Write-Host "ERROR: Invalid category '$Category'" -ForegroundColor Red
        exit 1
    }
}

# Graph alt modulleri Authentication'in birebir ayni surumunu ister; her zaman once o kurulur.
$graphAuth = 'Microsoft.Graph.Authentication'
if (@($modulesToInstall | Where-Object { $_ -like 'Microsoft.Graph.*' }).Count -gt 0) {
    $modulesToInstall = @($graphAuth) + @($modulesToInstall | Where-Object { $_ -ne $graphAuth })
}
$modulesToInstall = @($modulesToInstall)

Write-Host "Installation Category: $Category" -ForegroundColor Cyan
Write-Host "Total Modules to Process: $($modulesToInstall.Count)`n" -ForegroundColor White

if (-not $SkipPrompts -and -not $Force) {
    Write-Host "This will install the following modules:" -ForegroundColor Yellow
    $modulesToInstall | ForEach-Object { Write-Host "  - $_ $($pinnedVersions[$_])" -ForegroundColor White }
    Write-Host ""

    $confirm = Read-Host "Do you want to continue? (Y/N)"
    if ($confirm -ne 'Y' -and $confirm -ne 'y') {
        Write-Host "Installation cancelled.`n" -ForegroundColor Yellow
        exit 0
    }
}

Write-Host "`nStarting module installation...`n" -ForegroundColor Cyan

try {
    $progressCounter = 0

    foreach ($moduleName in $modulesToInstall) {
        $progressCounter++
        Write-Progress -Activity "Installing M365 Modules" `
            -Status "Module $progressCounter of $($modulesToInstall.Count): $moduleName" `
            -PercentComplete (($progressCounter / $modulesToInstall.Count) * 100)

        Write-Host "Processing: $moduleName" -ForegroundColor Cyan

        $result = Install-M365Module -ModuleName $moduleName -RequiredVersion $pinnedVersions[$moduleName] -UpdateIfExists $UpdateExisting.IsPresent
        $script:InstallResults += $result

        Write-Host ""
    }

    Write-Progress -Activity "Installing M365 Modules" -Completed
}
catch {
    $script:FailureCount++
    Write-Host "`nCRITICAL ERROR during installation: $($_.Exception.Message)" -ForegroundColor Red
    Write-Progress -Activity "Installing M365 Modules" -Completed
}
finally {
    # Display summary
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Installation Summary:" -ForegroundColor Green
    Write-Host "  Total Modules Processed: $($modulesToInstall.Count)" -ForegroundColor White
    Write-Host "  Newly Installed: $script:SuccessCount" -ForegroundColor Green
    Write-Host "  Updated: $script:UpdatedCount" -ForegroundColor Cyan
    Write-Host "  Already Installed (Skipped): $script:SkippedCount" -ForegroundColor Yellow
    Write-Host "  Failed: $script:FailureCount" -ForegroundColor Red
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

    # Display detailed results
    if ($script:InstallResults.Count -gt 0) {
        Write-Host "Detailed Results:" -ForegroundColor Yellow
        $script:InstallResults | Format-Table Module, Status, Version, Result -AutoSize
    }

    # Display failures if any
    if ($script:FailureCount -gt 0) {
        Write-Host "`nFailed Installations:" -ForegroundColor Red
        $script:InstallResults | Where-Object { $_.Status -eq "Failed" } | ForEach-Object {
            Write-Host "  ✗ $($_.Module)" -ForegroundColor Red
            Write-Host "    Error: $($_.Result)" -ForegroundColor Yellow
        }
    }

    # Provide next steps
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Next Steps:" -ForegroundColor Green
    Write-Host "  1. Modules are now installed and ready to use" -ForegroundColor White
    Write-Host "  2. Run any M365 scripts without module installation prompts" -ForegroundColor White
    Write-Host "  3. To move existing modules to the pinned versions, run with -UpdateExisting" -ForegroundColor White
    Write-Host "`n  Example: .\00-Install-M365Modules.ps1 -UpdateExisting" -ForegroundColor Cyan

    # Module categories reference
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Installation by Category:" -ForegroundColor Green
    Write-Host "  All          - Install all modules (default)" -ForegroundColor White
    Write-Host "  Core         - Microsoft Graph core modules" -ForegroundColor White
    Write-Host "  Security     - Security and identity protection" -ForegroundColor White
    Write-Host "  Compliance   - Compliance and governance" -ForegroundColor White
    Write-Host "  Teams        - Microsoft Teams" -ForegroundColor White
    Write-Host "  Exchange     - Exchange Online" -ForegroundColor White
    Write-Host "  SharePoint   - SharePoint Online" -ForegroundColor White
    Write-Host "  PowerPlatform- Power Apps, Power Automate, Power BI" -ForegroundColor White
    Write-Host "  Intune       - Intune device management" -ForegroundColor White
    Write-Host "  Analytics    - Usage analytics and reporting" -ForegroundColor White
    Write-Host "`n  Example: .\00-Install-M365Modules.ps1 -Category Security" -ForegroundColor Cyan

    # Troubleshooting tips
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Troubleshooting:" -ForegroundColor Yellow
    Write-Host "  • If a command name conflict is reported, remove the conflicting module or install it manually" -ForegroundColor White
    Write-Host "  • Ensure you have internet connectivity" -ForegroundColor White
    Write-Host "  • Check PowerShell execution policy: Get-ExecutionPolicy" -ForegroundColor White
    Write-Host "  • Set execution policy if needed: Set-ExecutionPolicy RemoteSigned -Scope CurrentUser" -ForegroundColor White
    Write-Host "  • For corporate environments, check proxy settings with IT" -ForegroundColor White

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

    if ($script:FailureCount -eq 0) {
        Write-Host "✓ All modules installed successfully!" -ForegroundColor Green
        Write-Host "You're ready to run all M365 PowerShell scripts!`n" -ForegroundColor Green
        exit 0
    }
    else {
        Write-Host "⚠ Some modules failed to install. Review errors above.`n" -ForegroundColor Yellow
        exit 1
    }
}
