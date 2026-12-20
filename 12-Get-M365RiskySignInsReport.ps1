<#
.SYNOPSIS
    Reports on risky sign-ins from Microsoft Entra ID (Azure AD) Identity Protection.

.DESCRIPTION
    Connects to Microsoft Graph and retrieves sign-ins from the Entra ID sign-in
    log (GET /auditLogs/signIns, v1.0) whose riskLevelDuringSignIn is low, medium
    or high, for a given date range. Filtering by risk level, date range and user
    is done server-side. Results are exported as HTML + XLSX via the common output
    layer. The report includes risk level (during sign-in and aggregated), risk
    state, risk detail, risk event types, sign-in time, IP address and location.

    Uses Get-MgAuditLogSignIn from the Microsoft.Graph.Reports module. (Earlier
    versions called Get-MgRiskySignIn, which does not exist in the Graph SDK.)
    Risk properties are only populated for Microsoft Entra ID P2 tenants; other
    tenants receive the value 'hidden'. The script detects this and stops with an
    explicit error instead of reporting "no risky sign-ins".
    The v1.0 signIns list contains interactive user sign-ins only.

.PARAMETER StartDate
    Start of the date range to query. Defaults to 7 days ago.

.PARAMETER EndDate
    End of the date range to query. Defaults to the current date and time.

.PARAMETER RiskLevel
    Filters results by risk level. Valid values: low, medium, high, All. Defaults to All.

.PARAMETER UserPrincipalName
    Limits the report to a single user's sign-ins (e.g. user@contoso.com).

.PARAMETER OutputDirectory
    Folder for the HTML/XLSX report. If omitted, the folder is asked interactively.

.PARAMETER NoPrompt
    Do not ask for a folder; save to the default location.

.PARAMETER Disconnect
    Close the Microsoft Graph session when the script ends.

.EXAMPLE
    .\12-Get-M365RiskySignInsReport.ps1
    Generates a report of all risky sign-ins from the last 7 days.

.EXAMPLE
    .\12-Get-M365RiskySignInsReport.ps1 -RiskLevel high -StartDate (Get-Date).AddDays(-30)
    Reports only high-risk sign-ins from the last 30 days.

.EXAMPLE
    .\12-Get-M365RiskySignInsReport.ps1 -UserPrincipalName user@contoso.com
    Reports risky sign-ins for a single user.

.OUTPUTS
    None. The script writes an HTML and an XLSX report and status information
    to the console.

.NOTES
    Script Name : 12-Get-M365RiskySignInsReport.ps1
    Status      : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
    Requires    : PowerShell 5.1+, Microsoft.Graph.Reports module
    Permissions : AuditLog.Read.All (delegated). Signed-in user needs e.g.
                  Global Reader, Reports Reader or Security Reader.
    Licensing   : Sign-in logs need Entra ID P1/P2; risk details need P2.

.LINK
    https://learn.microsoft.com/graph/api/signin-list?view=graph-rest-1.0
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [datetime]$StartDate = (Get-Date).AddDays(-7),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("low","medium","high","All")]
    [string]$RiskLevel = "All",
    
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
$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Risky Sign-Ins and Identity Protection Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Reports")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

if ($StartDate -ge $EndDate) {
    Stop-M365Script -Message "ERROR: StartDate must be earlier than EndDate."
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
# En az izin: GET /auditLogs/signIns yalnizca AuditLog.Read.All ister.
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @("AuditLog.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving risky sign-ins from the Entra ID sign-in log..." -ForegroundColor Cyan
Write-Host "Date Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Yellow

$results = New-Object System.Collections.Generic.List[object]
$highRiskCount = 0
$mediumRiskCount = 0
$lowRiskCount = 0

try {
    # Graph createdDateTime degerlerini UTC olarak bekler; yerel saat once UTC'ye cevrilir.
    $startUtc = $StartDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $endUtc = $EndDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $baseFilter = "createdDateTime ge $startUtc and createdDateTime le $endUtc"

    if ($UserPrincipalName) {
        # Giris gunlugu UPN'leri kucuk harfle saklar.
        $baseFilter += " and userPrincipalName eq $(ConvertTo-M365ODataLiteral $UserPrincipalName.ToLowerInvariant())"
    }

    # Lisans kontrolu: Entra ID P2 olmayan kiracilarda risk alanlari 'hidden' doner.
    # Bu durumda "riskli giris yok" demek yaniltici olur; acik hata verilir.
    $probe = @(Get-MgAuditLogSignIn -Filter $baseFilter -Top 1 -ErrorAction Stop)
    if ($probe.Count -gt 0 -and [string](Get-M365PropValue $probe[0] 'RiskLevelDuringSignIn') -eq 'hidden') {
        throw "Risk data is hidden for this tenant (riskLevelDuringSignIn = 'hidden'). Microsoft Entra ID P2 is required; risky sign-ins cannot be reported."
    }

    # riskLevelDuringSignIn yalnizca 'eq' filtresini destekler; her duzey ayri sorgulanir.
    $levels = if ($RiskLevel -eq 'All') { @('high', 'medium', 'low') } else { @($RiskLevel.ToLowerInvariant()) }

    foreach ($level in $levels) {
        Write-Host "  Querying risk level '$level'..." -ForegroundColor Gray
        $signIns = @(Get-MgAuditLogSignIn -Filter "$baseFilter and riskLevelDuringSignIn eq $(ConvertTo-M365ODataLiteral $level)" -All -ErrorAction Stop)

        foreach ($signIn in $signIns) {
            switch ($level) {
                'high'   { $highRiskCount++ }
                'medium' { $mediumRiskCount++ }
                'low'    { $lowRiskCount++ }
            }

            $loc = Get-M365PropValue $signIn 'Location'
            $city = [string](Get-M365PropValue $loc 'City')
            $country = [string](Get-M365PropValue $loc 'CountryOrRegion')
            $location = (@($city, $country) | Where-Object { $_ }) -join ', '

            $eventTypes = @(Get-M365PropValue $signIn 'RiskEventTypesV2')
            if (@($eventTypes | Where-Object { $_ }).Count -eq 0) { $eventTypes = @(Get-M365PropValue $signIn 'RiskEventTypes') }

            $results.Add([PSCustomObject]@{
                UserPrincipalName   = Get-M365PropValue $signIn 'UserPrincipalName'
                UserDisplayName     = Get-M365PropValue $signIn 'UserDisplayName'
                RiskLevel           = Get-M365PropValue $signIn 'RiskLevelDuringSignIn'
                RiskLevelAggregated = Get-M365PropValue $signIn 'RiskLevelAggregated'
                RiskState           = Get-M365PropValue $signIn 'RiskState'
                RiskDetail          = Get-M365PropValue $signIn 'RiskDetail'
                RiskEventTypes      = (@($eventTypes | Where-Object { $_ }) -join ', ')
                CreatedDateTime     = Get-M365PropValue $signIn 'CreatedDateTime'
                AppDisplayName      = Get-M365PropValue $signIn 'AppDisplayName'
                IPAddress           = Get-M365PropValue $signIn 'IPAddress'
                Location            = $location
                IsInteractive       = Get-M365PropValue $signIn 'IsInteractive'
                CorrelationId       = Get-M365PropValue $signIn 'CorrelationId'
                UserId              = Get-M365PropValue $signIn 'UserId'
            })
        }
    }

    $results = @($results | Sort-Object CreatedDateTime -Descending)
}
catch {
    Write-Host "Error retrieving risky sign-ins: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: Sign-in logs require Entra ID P1/P2; risk details require Entra ID P2.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving risky sign-ins: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Risky Sign-Ins Report Summary:" -ForegroundColor Green
    Write-Host "  Total Risky Sign-Ins: $($results.Count)" -ForegroundColor White
    Write-Host "  High Risk: $highRiskCount" -ForegroundColor Red
    Write-Host "  Medium Risk: $mediumRiskCount" -ForegroundColor Yellow
    Write-Host "  Low Risk: $lowRiskCount" -ForegroundColor Green
    Write-Host "  Date Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
    
    # Group by risk state
    Write-Host "`n  Risk State Breakdown:" -ForegroundColor Cyan
    $results | Group-Object RiskState | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    # Top risky users
    if ($results.Count -gt 0) {
        Write-Host "`n  Top 5 Users with Risky Sign-Ins:" -ForegroundColor Cyan
        $results | Group-Object UserPrincipalName | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
            Write-Host "    $($_.Name): $($_.Count) risky sign-in(s)" -ForegroundColor Yellow
        }
    }
    
    $riskCols = @(
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='UserDisplayName'; Label='Ad Soyad' },
        @{ Name='RiskLevel'; Label='Giriş anındaki risk' },
        @{ Name='RiskLevelAggregated'; Label='Toplam risk' },
        @{ Name='RiskState'; Label='Risk durumu' },
        @{ Name='RiskDetail'; Label='Risk ayrıntısı' },
        @{ Name='RiskEventTypes'; Label='Risk olay türleri' },
        @{ Name='CreatedDateTime'; Label='Giriş zamanı' },
        @{ Name='AppDisplayName'; Label='Uygulama' },
        @{ Name='IPAddress'; Label='IP adresi' },
        @{ Name='Location'; Label='Konum' },
        @{ Name='IsInteractive'; Label='Etkileşimli' },
        @{ Name='CorrelationId'; Label='İlişki kimliği' }
    )
    $riskSummary = @(
        @{ Label='Toplam riskli giriş'; Value=$results.Count },
        @{ Label='Yüksek risk'; Value=$highRiskCount; Tone=$(if ($highRiskCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Orta risk'; Value=$mediumRiskCount; Tone=$(if ($mediumRiskCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Düşük risk'; Value=$lowRiskCount; Tone='info' }
    )
    $riskNotes = @(
        'Yüksek riskli girişleri hemen inceleyin; ele geçirilmiş hesapları araştırın.',
        'Kaynak: Entra ID oturum açma günlüğü (v1.0, yalnızca etkileşimli kullanıcı girişleri). Saklama süresi lisansa bağlıdır.'
    )
    if ($highRiskCount -gt 0) { $riskNotes += "Bu raporda $highRiskCount yüksek riskli giriş var." }

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Riskli Oturum Açmalar Raporu' `
        -Subtitle "Entra ID Identity Protection — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Riskli_Girisler' `
        -Columns $riskCols -Summary $riskSummary -Notes $riskNotes `
        -BadgeRules @{ RiskLevel = @{ 'high' = 'bad'; 'medium' = 'warn'; 'low' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No risky sign-ins found matching the specified criteria." -ForegroundColor Green
    Write-Host "Date Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
    if ($RiskLevel -ne "All") {
        Write-Host "Risk Level Filter: $RiskLevel" -ForegroundColor White
    }
    if ($UserPrincipalName) {
        Write-Host "User Filter: $UserPrincipalName" -ForegroundColor White
    }
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
