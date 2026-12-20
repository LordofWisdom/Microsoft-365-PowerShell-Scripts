<#
====================================================================================
Script Name: 8-Search-M365UnifiedAuditLog.ps1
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
    [datetime]$StartDate = (Get-Date).AddDays(-7),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [string]$UserIds,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("Exchange","SharePoint","OneDrive","AzureActiveDirectory","Yammer","Teams","All")]
    [string]$Workload = "All",
    
    [Parameter(Mandatory=$false)]
    [string]$Operations,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("AzureActiveDirectory","Exchange","SharePoint","OneDrive","Skype","Yammer","SecurityComplianceCenter","ThreatIntelligence","All")]
    [string]$RecordType,
    
    [Parameter(Mandatory=$false)]
    [int]$ResultSize = 5000,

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
Write-Host "Microsoft 365 Unified Audit Log Search Tool" -ForegroundColor Green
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
$dateRangeDays = (New-TimeSpan -Start $StartDate -End $EndDate).Days

# Saklama suresi lisansa ve ilkeye baglidir; script tarihi kirpmaz (Faz 4.4, IP-10).
# Learn (audit-log-retention-policies): Audit (Standard) 180 gun (17 Ekim 2023 oncesi kayitlar 90 gun);
# Audit (Premium) E5 kullanicilari icin Exchange/SharePoint/OneDrive/Entra kayitlarini 1 yil;
# ozel ilke + 10 yil eklentisiyle 10 yila kadar. Daha eski kayitlar servisten donmez.
$standardRetentionDays = 180
$retentionNote = $null
if ($StartDate -lt (Get-Date).AddDays(-$standardRetentionDays)) {
    Write-Host "WARNING: StartDate is more than $standardRetentionDays days ago." -ForegroundColor Yellow
    Write-Host "  Audit (Standard) keeps records for $standardRetentionDays days; older records are returned only" -ForegroundColor Yellow
    Write-Host "  with Audit (Premium) / retention policies (1 year, up to 10 years with the add-on).`n" -ForegroundColor Yellow
    $retentionNote = "Başlangıç tarihi $standardRetentionDays günden eski. Audit (Standard) kayıtları $standardRetentionDays gün saklar; daha eski kayıtlar yalnızca Audit (Premium) / saklama ilkesi kapsamındaysa döner (1 yıl; eklentiyle 10 yıla kadar). Bu aralıkta kayıt görünmemesi etkinlik olmadığı anlamına gelmeyebilir."
}

Write-Host "Search Parameters:" -ForegroundColor Cyan
Write-Host "  Start Date: $($StartDate.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor White
Write-Host "  End Date: $($EndDate.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor White
Write-Host "  Date Range: $dateRangeDays days`n" -ForegroundColor White

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online (required for Unified Audit Log access)..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: Ensure ExchangeOnlineManagement module is up to date: Update-Module ExchangeOnlineManagement" -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Build search parameters
$searchParams = @{
    StartDate = $StartDate
    EndDate = $EndDate
    ResultSize = if ($ResultSize -gt 5000) { 5000 } else { $ResultSize }
}

if ($UserIds) {
    $searchParams.Add("UserIds", $UserIds)
}

if ($Operations) {
    $searchParams.Add("Operations", $Operations)
}

# Faz 5.2d: -RecordType degerleri AuditLogRecordType adlarina eslenir (Learn, Management Activity API
# schema; Search-UnifiedAuditLog -RecordType <AuditRecordType>, tek deger). "Exchange", "Skype",
# "SecurityComplianceCenter" ve "Yammer" bu listede yok; dogrudan gonderilince arama hata verirdi.
# Birden fazla ture denk gelen deger icin her tur ayri aranir ve sonuclar birlestirilir.
# Parametre degerleri kullanicilarin otomasyonlarina bagli oldugu icin degismedi.
$recordTypeMap = [ordered]@{
    AzureActiveDirectory     = @('AzureActiveDirectory')
    Exchange                 = @('ExchangeAdmin', 'ExchangeItem', 'ExchangeItemGroup')
    SharePoint               = @('SharePoint')
    OneDrive                 = @('OneDrive')
    Skype                    = @('SkypeForBusinessCmdlets', 'SkypeForBusinessPSTNUsage', 'SkypeForBusinessUsersBlocked')
    SecurityComplianceCenter = @('SecurityComplianceCenterEOPCmdlet')
    ThreatIntelligence       = @('ThreatIntelligence')
}
$searchRecordTypes = @($null)
if ($RecordType -and $RecordType -ne "All") {
    if ($RecordType -eq 'Yammer') {
        # Learn'de 22 numarali tur "Viva Engage" (bosluklu) olarak listeleniyor; cmdlet'in kabul ettigi ad dogrulanamadi.
        Stop-M365Script -Message "ERROR: -RecordType Yammer: Viva Engage kayit turunun denetim aramasinda kabul edilen adi dogrulanamadi. -RecordType vermeden arayin; rapordaki 'Kayit turu' sutununu kullanin."
    }
    $searchRecordTypes = @($recordTypeMap[$RecordType])
    Write-Host "  Record types: $($searchRecordTypes -join ', ')" -ForegroundColor White
}

# Execute search
Write-Host "Searching Unified Audit Log..." -ForegroundColor Cyan
Write-Host "Note: Large searches may take several minutes.`n" -ForegroundColor Yellow

$results = New-Object System.Collections.Generic.List[object]

try {
    # Tam sayfalama: ReturnLargeSet + ayni SessionId, sifir sonuca kadar (en fazla 50.000; ortak katman)
    # Kayit turu basina ayri arama (her biri kendi oturumu ve 50.000 siniriyla)
    $auditList = New-Object System.Collections.Generic.List[object]
    $searchIncomplete = $false
    foreach ($rt in $searchRecordTypes) {
        $p = $searchParams.Clone()
        $source = 'Birleşik denetim günlüğü'
        if ($rt) { $p['RecordType'] = $rt; $source = "Birleşik denetim günlüğü ($rt)" }
        $search = Invoke-M365AuditLogSearch -Parameters $p -Source $source -PageSize $searchParams.ResultSize
        foreach ($r in @($search.Records)) { $auditList.Add($r) }
        if ($search.Incomplete) { $searchIncomplete = $true }
    }
    $auditData = $auditList.ToArray()
    $totalRecords = $auditData.Count

    foreach ($record in $auditData) {
        try {
            $auditInfo = $record.AuditData | ConvertFrom-Json

            $obj = [PSCustomObject]@{
                CreationDate = $record.CreationDate
                UserIds = $record.UserIds
                Operations = $record.Operations
                RecordType = $record.RecordType
                Workload = Get-M365PropValue $auditInfo 'Workload'
                ObjectId = Get-M365PropValue $auditInfo 'ObjectId'
                UserId = Get-M365PropValue $auditInfo 'UserId'
                ClientIP = Get-M365PropValue $auditInfo 'ClientIP'
                UserAgent = Get-M365PropValue $auditInfo 'UserAgent'
                SiteUrl = Get-M365PropValue $auditInfo 'SiteUrl'
                SourceFileName = Get-M365PropValue $auditInfo 'SourceFileName'
                DestinationFileName = Get-M365PropValue $auditInfo 'DestinationFileName'
                ItemType = Get-M365PropValue $auditInfo 'ItemType'
                EventSource = Get-M365PropValue $auditInfo 'EventSource'
                ResultStatus = Get-M365PropValue $auditInfo 'ResultStatus'
                AuditDataJson = $record.AuditData
            }

            # Apply workload filter (istemci tarafinda; sunucu limiti filtrelenmemis kayitlarla dolar)
            if ($Workload -eq "All" -or $obj.Workload -eq $Workload) {
                $results.Add($obj)
            }
        }
        catch {
            Write-Warning "Error parsing audit record: $_"
        }
    }

    if ($searchIncomplete) {
        Write-Host "WARNING: audit log search limit reached; results are incomplete. Narrow the date range." -ForegroundColor Yellow
    }

    Write-Host "Search completed. Found $totalRecords total audit records.`n" -ForegroundColor Green
}
catch {
    Stop-M365Script -Message "Error searching audit log: $_" -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Audit Log Search Summary:" -ForegroundColor Green
    Write-Host "  Total Records Retrieved: $($results.Count)" -ForegroundColor White
    Write-Host "  Unique Users: $(@($results | Select-Object -Unique UserId).Count)" -ForegroundColor White
    Write-Host "  Unique Operations: $(@($results | Select-Object -Unique Operations).Count)" -ForegroundColor White
    Write-Host "  Date Range Searched: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
    
    # Workload breakdown
    Write-Host "`n  Records by Workload:" -ForegroundColor Cyan
    $results | Group-Object Workload | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    $auditCols = @(
        @{ Name='CreationDate'; Label='Zaman' },
        @{ Name='UserIds'; Label='Kullanıcı(lar)' },
        @{ Name='Operations'; Label='İşlem' },
        @{ Name='RecordType'; Label='Kayıt türü' },
        @{ Name='Workload'; Label='İş yükü' },
        @{ Name='UserId'; Label='Kullanıcı kimliği' },
        @{ Name='ObjectId'; Label='Nesne kimliği' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='UserAgent'; Label='Tarayıcı/istemci' },
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='SourceFileName'; Label='Kaynak dosya' },
        @{ Name='DestinationFileName'; Label='Hedef dosya' },
        @{ Name='ItemType'; Label='Öğe türü' },
        @{ Name='EventSource'; Label='Olay kaynağı' },
        @{ Name='ResultStatus'; Label='Sonuç' }
    )
    $auditSummary = @(
        @{ Label='Toplam kayıt'; Value=$results.Count },
        @{ Label='Farklı kullanıcı'; Value=@($results | Select-Object -Unique UserId).Count; Tone='info' },
        @{ Label='Farklı işlem'; Value=@($results | Select-Object -Unique Operations).Count; Tone='info' }
    )

    $auditNotes = @(
        'Denetim kayıtlarının saklama süresi lisansa ve saklama ilkelerine bağlıdır: Audit (Standard) 180 gün; Audit (Premium) 1 yıl ve üzeri. Script tarih aralığını kırpmaz.'
    )
    if ($retentionNote) { $auditNotes += $retentionNote }

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Birleşik Denetim Günlüğü Raporu' `
        -Subtitle "Denetim kaydı araması — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Denetim_Gunlugu' `
        -Columns $auditCols -Summary $auditSummary -Notes $auditNotes `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No audit records found matching the search criteria." -ForegroundColor Yellow
    if ($retentionNote) {
        Write-Host "  Note: part of the range is older than $standardRetentionDays days; records may have expired." -ForegroundColor Yellow
    }
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
