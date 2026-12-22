function Get-M365AdminActivity {
    <#
    .SYNOPSIS
        Yonetici islemlerini denetim gunlugunden toplar.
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
        [string]$AdminUser,
        [ValidateSet("AzureActiveDirectory","Exchange","SharePoint","Teams","All")][string]$Workload = "All"
    )
    if ($StartDate -gt $EndDate) { throw 'StartDate cannot be after EndDate.' }
    Clear-M365ReadError
    # Admin operations list
    # Faz 5.2c: Entra islemleri Learn "Audit log activities" (Role / User administration)
    # adlariyla, sondaki noktayla birlikte. Eski "Set-MsolUser" bir denetim islem adi degildi
    # (hicbir kayitla eslesmezdi); Entra kullanici degisiklikleri "Update user." olarak kaydedilir.
    $adminOps = @(
        "Add member to role.",
        "Remove member from role.",
        "Add user.",
        "Delete user.",
        "Update user.",
        "Reset user password.",
        "Set force change user password.",
        "Change user license.",
        "Set license properties.",
        "Add-RoleGroupMember",
        "Set-Mailbox",
        "Set-User",
        "New-TransportRule",
        "Set-TransportRule",
        "Remove-TransportRule",
        "New-InboundConnector",
        "Set-OrganizationConfig",
        "Set-SharingPolicy",
        "Add-MailboxPermission",
        "Add-RecipientPermission",
        "Set-CASMailbox"
    )

    # Search
    Write-Host "Searching for admin activities..." -ForegroundColor Cyan
    $rows = @()

    $searchParams = @{
        StartDate = $StartDate
        EndDate = $EndDate
        ResultSize = 5000
    }

    if ($AdminUser) {
        $searchParams.Add("UserIds", $AdminUser)
    }

    if ($Workload -ne "All") {
        # Faz 5.2c: -Workload degerleri AuditLogRecordType adi degil (Learn, Management Activity
        # API schema): "Exchange" ve "Teams" diye kayit turu yok; dogrudan gonderilince arama hata verir.
        # Exchange yonetici cmdlet'leri ExchangeAdmin (1); Teams etkinlikleri MicrosoftTeams (25).
        # Teams yonetim merkezi kayitlari (MicrosoftTeamsAdmin, 57) bu secime dahil degildir.
        $recordTypeMap = @{
            AzureActiveDirectory = 'AzureActiveDirectory'
            Exchange             = 'ExchangeAdmin'
            SharePoint           = 'SharePoint'
            Teams                = 'MicrosoftTeams'
        }
        $searchParams.Add("RecordType", $recordTypeMap[$Workload])
    }

    $auditRecords = @((Invoke-M365AuditLogSearch -Parameters $searchParams -Source 'Birleşik denetim günlüğü (yönetici etkinlikleri)').Records)

    Write-Host "Found $(@($auditRecords).Count) audit record(s). Filtering admin activities...`n" -ForegroundColor Green

    foreach ($record in $auditRecords) {
        try {
            $auditData = $record.AuditData | ConvertFrom-Json

            # Filter for admin operations
            $isAdminOp = $false
            foreach ($op in $adminOps) {
                if ($record.Operations -like "*$op*") {
                    $isAdminOp = $true
                    break
                }
            }

            # Faz 5.2c: UserType bir sayi (Self.UserType, Edm.Int32; 2 = Admin). Onceki "Admin" metniyle
            # karsilastirma hicbir kayitta tutmuyordu. Entra yonetici islemleri UserType 0 ile
            # kaydedilir (Learn); onlar yukaridaki islem listesiyle yakalanir.
            $isAdminUser = ([string](Get-M365PropValue $auditData 'UserType')) -eq '2'
            if (-not $isAdminOp -and -not $isAdminUser) {
                continue
            }

            $params = Get-M365PropValue $auditData 'Parameters'
            $rows += [PSCustomObject]@{
                TimeStamp = ConvertFrom-M365ServiceTime $record.CreationDate
                AdminUser = $record.UserIds
                Operation = $record.Operations
                Workload = Get-M365PropValue $auditData 'Workload'
                TargetObject = Get-M365PropValue $auditData 'ObjectId'
                ClientIP = Get-M365PropValue $auditData 'ClientIP'
                UserAgent = Get-M365PropValue $auditData 'UserAgent'
                ResultStatus = Get-M365PropValue $auditData 'ResultStatus'
                Parameters = if ($params) { ($params | ConvertTo-Json -Compress) } else { "N/A" }
            }
        }
        catch {
            Write-Warning "Parse error: $_"
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
