function Get-M365AuditLogRecord {
    <#
    .SYNOPSIS
        Birlesik denetim gunlugunde arama yapar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-7),
        [datetime]$EndDate = (Get-Date),
        [string]$UserIds,
        [string]$Operations,
        [ValidateSet("AzureActiveDirectory","Exchange","SharePoint","OneDrive","Skype","Yammer","SecurityComplianceCenter","ThreatIntelligence","All")][string]$RecordType = "All",
        [int]$ResultSize = 5000,
        [ValidateSet("Exchange","SharePoint","OneDrive","AzureActiveDirectory","Yammer","Teams","All")][string]$Workload = "All"
    )
    if ($StartDate -gt $EndDate) { throw 'StartDate cannot be after EndDate.' }
    Clear-M365ReadError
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
            throw "-RecordType Yammer: Viva Engage kayit turunun denetim aramasinda kabul edilen adi dogrulanamadi. -RecordType vermeden arayin; rapordaki 'Kayit turu' sutununu kullanin."
        }
        $searchRecordTypes = @($recordTypeMap[$RecordType])
        Write-Host "  Record types: $($searchRecordTypes -join ', ')" -ForegroundColor White
    }

    # Execute search
    Write-Host "Searching Unified Audit Log..." -ForegroundColor Cyan
    Write-Host "Note: Large searches may take several minutes.`n" -ForegroundColor Yellow

    $rows = New-Object System.Collections.Generic.List[object]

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
                CreationDate = ConvertFrom-M365ServiceTime $record.CreationDate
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
            }

            # Apply workload filter (istemci tarafinda; sunucu limiti filtrelenmemis kayitlarla dolar)
            if ($Workload -eq "All" -or $obj.Workload -eq $Workload) {
                $rows.Add($obj)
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

    return New-M365ReportResult -Rows $rows.ToArray() -Summary ([ordered]@{})
}
