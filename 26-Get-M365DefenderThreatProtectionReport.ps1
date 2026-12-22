<#
====================================================================================
Script Name: 26-Get-M365DefenderThreatProtectionReport.ps1
Description: Microsoft Defender for Office 365 threat protection analytics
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
    [ValidateSet("SafeLinks","SafeAttachments","AntiPhish","All")]
    [string]$ProtectionType = "All",
    
    [Parameter(Mandatory=$false)]
    [string]$RecipientAddress,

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
Write-Host "Microsoft Defender for Office 365 Threat Protection Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Validate date range
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Start date cannot be after end date."
}

$dateRange = (New-TimeSpan -Start $StartDate -End $EndDate).Days
if ($dateRange -gt 90) {
    Write-Host "WARNING: Date range exceeds 90 days. Adjusting start date." -ForegroundColor Yellow
    $StartDate = (Get-Date).AddDays(-90)
}

Write-Host "Search Parameters:" -ForegroundColor Cyan
Write-Host "  Start Date: $($StartDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
Write-Host "  End Date: $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
Write-Host "  Protection Type: $ProtectionType`n" -ForegroundColor White

# Connect to Exchange Online
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve threat protection data
Write-Host "Retrieving Microsoft Defender threat protection data..." -ForegroundColor Cyan
Write-Host "Note: This requires Defender for Office 365 licensing.`n" -ForegroundColor Yellow

$script:Results = @()
$safeLinksCount = 0
$safeAttachmentsCount = 0
$antiPhishCount = 0

try {
    # Get ATP policy information
    Write-Host "Checking ATP policies..." -ForegroundColor Cyan
    
    # Okunamayan ilke/kayit raporda gorunur (Faz 3.5); "ilke yok" sanilmasin.
    $safeLinksPolicy = @(Invoke-M365Read -Source 'Safe Links ilkeleri' -ScriptBlock { Get-SafeLinksPolicy } -Default @())
    $safeAttachmentPolicy = @(Invoke-M365Read -Source 'Safe Attachments ilkeleri' -ScriptBlock { Get-SafeAttachmentPolicy } -Default @())
    $antiPhishPolicy = @(Invoke-M365Read -Source 'Anti-Phish ilkeleri' -ScriptBlock { Get-AntiPhishPolicy } -Default @())
    
    Write-Host "Found $(@($safeLinksPolicy).Count) Safe Links policy/policies" -ForegroundColor Green
    Write-Host "Found $(@($safeAttachmentPolicy).Count) Safe Attachments policy/policies" -ForegroundColor Green
    Write-Host "Found $(@($antiPhishPolicy).Count) Anti-Phish policy/policies`n" -ForegroundColor Green
    
    # Get threat detections from audit log
    Write-Host "Searching for threat detections in audit log..." -ForegroundColor Cyan
    
    # Defender for Office 365 olaylari denetim gunlugunde ayri kayit turleridir (Learn: Management
    # Activity API schema, AuditLogRecordType 28/41/47). Onceden "Operations = AdvancedThreatProtection"
    # araniyordu; boyle bir islem adi yok, sonuc her zaman bos donerdi.
    #   AntiPhish       -> ThreatIntelligence          (e-posta: kimlik avi ve kotu amacli yazilim)
    #   SafeLinks       -> ThreatIntelligenceUrl       (Safe Links tiklama/engelleme)
    #   SafeAttachments -> ThreatIntelligenceAtpContent (SharePoint/OneDrive/Teams dosyalari)
    $recordTypeMap = [ordered]@{ AntiPhish = 'ThreatIntelligence'; SafeLinks = 'ThreatIntelligenceUrl'; SafeAttachments = 'ThreatIntelligenceAtpContent' }
    $urlClickActions = @{ '2' = 'Blockpage'; '3' = 'PendingDetonationPage'; '4' = 'BlockPageOverride'; '5' = 'PendingDetonationPageOverride' }
    $sourceWorkloads = @{ '0' = 'SharePoint Online'; '1' = 'OneDrive for Business'; '2' = 'Microsoft Teams' }
    # AuditData olay zamanlari (MessageTime, TimeOfClick) UTC ISO 8601 metindir; CreationDate ile ayni bicimde gostermek icin yerel saate cevrilir
    $toLocalTime = {
        param($Value)
        $dto = [DateTimeOffset]::MinValue
        if ([DateTimeOffset]::TryParse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$dto)) { $dto.LocalDateTime } else { $Value }
    }
    $auditUnreadable = $false
    $auditRecordCount = 0

    foreach ($protection in @($recordTypeMap.Keys)) {
        if ($ProtectionType -ne 'All' -and $ProtectionType -ne $protection) { continue }
        $recordType = $recordTypeMap[$protection]
        $searchParams = @{ StartDate = $StartDate; EndDate = $EndDate; RecordType = $recordType }
        $src = "Birleşik denetim günlüğü ($recordType)"
        $errorsBefore = @(Get-M365ReadError).Count
        $records = @(Invoke-M365Read -Source $src -ScriptBlock { (Invoke-M365AuditLogSearch -Parameters $searchParams -Source $src).Records } -Default @())
        if (@(Get-M365ReadError).Count -gt $errorsBefore) { $auditUnreadable = $true }
        $auditRecordCount += $records.Count

        foreach ($record in $records) {
            try {
                $auditData = $record.AuditData | ConvertFrom-Json
                $row = [ordered]@{
                    DetectionTime = $record.CreationDate; ProtectionType = $protection
                    RecipientAddress = $null; SenderAddress = $null; Subject = $null; ThreatType = $null
                    Action = $null; FileName = $null; URL = $null
                    DetectionMethod = Get-M365PropValue $auditData 'DetectionMethod'
                    Verdict = $null; ClientIP = $null
                }
                switch ($protection) {
                    'AntiPhish' {
                        $row.RecipientAddress = (@(Get-M365PropValue $auditData 'Recipients') -join '; ')
                        $p2 = Get-M365PropValue $auditData 'P2Sender'
                        $row.SenderAddress = if ($p2) { $p2 } else { Get-M365PropValue $auditData 'P1Sender' }
                        $row.Subject = Get-M365PropValue $auditData 'Subject'
                        $row.ThreatType = Get-M365PropValue $auditData 'ThreatsAndDetectionTech'
                        $row.Action = Get-M365PropValue $auditData 'Delivery Action'
                        $row.Verdict = Get-M365PropValue $auditData 'Verdict'
                        $row.ClientIP = Get-M365PropValue $auditData 'SenderIp'
                        $mt = Get-M365PropValue $auditData 'MessageTime'
                        if ($mt) { $row.DetectionTime = & $toLocalTime $mt }
                    }
                    'SafeLinks' {
                        $row.RecipientAddress = Get-M365PropValue $auditData 'UserId'
                        $row.URL = Get-M365PropValue $auditData 'URL'
                        $act = [string](Get-M365PropValue $auditData 'URLClickAction')
                        $row.Action = if ($urlClickActions.ContainsKey($act)) { $urlClickActions[$act] } else { $act }
                        $row.ClientIP = Get-M365PropValue $auditData 'UserIp'
                        $toc = Get-M365PropValue $auditData 'TimeOfClick'
                        if ($toc) { $row.DetectionTime = & $toLocalTime $toc }
                    }
                    'SafeAttachments' {
                        $row.RecipientAddress = Get-M365PropValue $auditData 'LastModifiedBy'
                        $fd = Get-M365PropValue $auditData 'FileData'
                        # FileData alt alanlari semada listelenmiyor; ham icerik gosterilir (alan adi uydurulmaz)
                        $row.FileName = if ($null -ne $fd) { $fd | ConvertTo-Json -Compress -Depth 4 } else { $null }
                        $wl = [string](Get-M365PropValue $auditData 'SourceWorkload')
                        $row.ThreatType = if ($sourceWorkloads.ContainsKey($wl)) { $sourceWorkloads[$wl] } else { $wl }
                    }
                }

                # -RecipientAddress istemci tarafinda: e-posta olaylarinda alicilar, digerlerinde kullanici
                if ($RecipientAddress -and ([string]$row.RecipientAddress) -notlike "*$RecipientAddress*") { continue }

                switch ($protection) {
                    'SafeLinks' { $safeLinksCount++ }
                    'SafeAttachments' { $safeAttachmentsCount++ }
                    'AntiPhish' { $antiPhishCount++ }
                }
                $script:Results += [PSCustomObject]$row
            }
            catch {
                Write-Warning "Error parsing ATP record: $_"
            }
        }
    }
    $auditRecords = @($script:Results)

    if ($auditRecords) {
        Write-Host "Found $auditRecordCount Defender audit record(s)." -ForegroundColor Green
        Write-Progress -Activity "Processing ATP Detections" -Completed
    }
    else {
        if ($auditUnreadable) {
            Write-Host "Audit log could not be read; ATP detections are unknown (not 'none')." -ForegroundColor Yellow
        } else {
            Write-Host "No ATP detections found in audit log for the specified date range." -ForegroundColor Yellow
        }
        Write-Host "Generating policy configuration report instead...`n" -ForegroundColor Cyan
        
        # Create policy configuration report
        $slRulesFailed = $false
        $slRules = @(Invoke-M365Read -Source 'Safe Links kuralları (Get-SafeLinksRule)' -Failed ([ref]$slRulesFailed) -ScriptBlock { Get-SafeLinksRule })
        foreach ($policy in $safeLinksPolicy) {
            $scope = Get-M365PolicyScope -Policy $policy -Rules $slRules -PolicyProperty 'SafeLinksPolicy' -RulesFailed $slRulesFailed
            $obj = [PSCustomObject]@{
                PolicyType = "SafeLinks"
                PolicyName = Get-M365PropValue $policy 'Name'
                Enabled = Get-M365PropValue $policy 'EnableSafeLinksForEmail'
                TrackClicks = Get-M365PropValue $policy 'TrackClicks'
                AllowClickThrough = Get-M365PropValue $policy 'AllowClickThrough'
                ScanUrls = Get-M365PropValue $policy 'ScanUrls'
                EnableForInternalSenders = Get-M365PropValue $policy 'EnableForInternalSenders'
                Priority = $scope.Priority
                AppliedTo = $scope.AppliedTo
                RuleState = $scope.RuleState
            }
            $script:Results += $obj
        }
        
        $saRulesFailed = $false
        $saRules = @(Invoke-M365Read -Source 'Safe Attachments kuralları (Get-SafeAttachmentRule)' -Failed ([ref]$saRulesFailed) -ScriptBlock { Get-SafeAttachmentRule })
        foreach ($policy in $safeAttachmentPolicy) {
            $scope = Get-M365PolicyScope -Policy $policy -Rules $saRules -PolicyProperty 'SafeAttachmentPolicy' -RulesFailed $saRulesFailed
            $obj = [PSCustomObject]@{
                PolicyType = "SafeAttachments"
                PolicyName = Get-M365PropValue $policy 'Name'
                Enabled = Get-M365PropValue $policy 'Enable'
                Action = Get-M365PropValue $policy 'Action'
                Redirect = Get-M365PropValue $policy 'Redirect'
                RedirectAddress = Get-M365PropValue $policy 'RedirectAddress'
                Priority = $scope.Priority
                AppliedTo = $scope.AppliedTo
                RuleState = $scope.RuleState
            }
            $script:Results += $obj
        }
        
        $apRulesFailed = $false
        $apRules = @(Invoke-M365Read -Source 'Anti-Phish kuralları (Get-AntiPhishRule)' -Failed ([ref]$apRulesFailed) -ScriptBlock { Get-AntiPhishRule })
        foreach ($policy in $antiPhishPolicy) {
            $scope = Get-M365PolicyScope -Policy $policy -Rules $apRules -PolicyProperty 'AntiPhishPolicy' -RulesFailed $apRulesFailed
            $obj = [PSCustomObject]@{
                PolicyType = "AntiPhish"
                PolicyName = Get-M365PropValue $policy 'Name'
                Enabled = Get-M365PropValue $policy 'Enabled'
                EnableMailboxIntelligence = Get-M365PropValue $policy 'EnableMailboxIntelligence'
                EnableSpoofIntelligence = Get-M365PropValue $policy 'EnableSpoofIntelligence'
                PhishThresholdLevel = Get-M365PropValue $policy 'PhishThresholdLevel'
                TargetedUserProtectionAction = Get-M365PropValue $policy 'TargetedUserProtectionAction'
                Priority = $scope.Priority
                AppliedTo = $scope.AppliedTo
                RuleState = $scope.RuleState
            }
            $script:Results += $obj
        }
    }
}
catch {
    Stop-M365Script -Message "Error retrieving threat protection data: $_" -ErrorRecord $_
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Defender for Office 365 Summary:" -ForegroundColor Green
    Write-Host "  Total Records: $($script:Results.Count)" -ForegroundColor White
    
    if ($safeLinksCount -gt 0 -or $safeAttachmentsCount -gt 0 -or $antiPhishCount -gt 0) {
        Write-Host "  Safe Links Detections: $safeLinksCount" -ForegroundColor Yellow
        Write-Host "  Safe Attachments Detections: $safeAttachmentsCount" -ForegroundColor Yellow
        Write-Host "  Anti-Phish Detections: $antiPhishCount" -ForegroundColor Yellow
    }
    
    $defCols = @(
        @{ Name='DetectionTime'; Label='Algılama zamanı' },
        @{ Name='ProtectionType'; Label='Koruma türü' },
        @{ Name='PolicyType'; Label='İlke türü' },
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='RecipientAddress'; Label='Alıcı' },
        @{ Name='SenderAddress'; Label='Gönderen' },
        @{ Name='Subject'; Label='Konu' },
        @{ Name='ThreatType'; Label='Tehdit türü' },
        @{ Name='Action'; Label='Eylem' },
        @{ Name='FileName'; Label='Dosya' },
        @{ Name='URL'; Label='URL' },
        @{ Name='DetectionMethod'; Label='Algılama yöntemi' },
        @{ Name='Verdict'; Label='Karar' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='AppliedTo'; Label='Uygulanan' },
        @{ Name='TrackClicks'; Label='Tıklamaları izle' },
        @{ Name='AllowClickThrough'; Label='Tıklamaya izin' },
        @{ Name='ScanUrls'; Label='URL tara' },
        @{ Name='EnableForInternalSenders'; Label='İç gönderenler için' },
        @{ Name='Redirect'; Label='Yönlendir' },
        @{ Name='RedirectAddress'; Label='Yönlendirme adresi' },
        @{ Name='EnableMailboxIntelligence'; Label='Posta kutusu zekası' },
        @{ Name='EnableSpoofIntelligence'; Label='Spoof zekası' },
        @{ Name='PhishThresholdLevel'; Label='Kimlik avı eşiği' },
        @{ Name='TargetedUserProtectionAction'; Label='Hedefli koruma eylemi' },
        @{ Name='RuleState'; Label='Kural durumu' }
    )
    $defSummary = @(
        @{ Label='Toplam kayıt'; Value=$script:Results.Count },
        @{ Label='Safe Links'; Value=$safeLinksCount; Tone='info' },
        @{ Label='Safe Attachments'; Value=$safeAttachmentsCount; Tone='warn' },
        @{ Label='Anti-Phish'; Value=$antiPhishCount; Tone='warn' }
    )
    $defNotes = @('Defender algılamalarını düzenli inceleyin ve ilkeleri ihtiyaca göre ayarlayın.',
        'İlke satırlarında öncelik ve kapsam, ilkeye bağlı kuraldan okunur. Hazır (preset) güvenlik ilkelerinin kuralları bu raporda okunmaz.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Defender for Office 365 Tehdit Koruması Raporu' `
        -Subtitle 'Safe Links / Safe Attachments / Anti-Phish algılamaları ve ilkeleri' `
        -BaseName 'M365_Defender_Tehdit_Korumasi' `
        -Columns $defCols -Summary $defSummary -Notes $defNotes `
        -BadgeRules @{ ProtectionType = @{ 'SafeLinks' = 'info'; 'SafeAttachments' = 'warn'; 'AntiPhish' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
elseif (@(Get-M365ReadError).Count -gt 0) {
    # Hicbir veri okunamadi: bos bir "temiz" rapor yerine hata ile dur.
    Stop-M365Script -Message "No threat protection data could be read: $((@(Get-M365ReadError) | ForEach-Object { $_.Source }) -join ', ')"
}
else {
    Write-Host "No threat protection data found for the specified criteria." -ForegroundColor Yellow
    Write-Host "Note: Requires Microsoft Defender for Office 365 Plan 1 or 2." -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
