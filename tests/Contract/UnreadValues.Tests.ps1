#requires -Version 5.1
# Okunamayan, istenmeyen veya kaynakta olmayan deger raporda "0", "Yok", "Sahipsiz" ya da uydurma
# bir sayi (999 gun) olarak gorunmemeli (D-016, D-032). Sayi -> bos hucre, durum -> "Okunamadı".
# M365_MOCK_ITEM_READ_FAIL: yetki hatasi verecek okuma komutlari. M365_MOCK_EDGE_CASES=1: tarihsiz
# site/cihaz ve parametre kumesinde olmayan isletim sistemi.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    function script:Fail([string]$Id, [string]$Cmd, [string]$ArgText = '') {
        @{ Id = $Id; Script = $Id.Substring(0, 2); ArgText = $ArgText; MockEnv = @{ M365_MOCK_ITEM_READ_FAIL = $Cmd } }
    }
    function script:Edge([string]$Id, [string]$ArgText = '') {
        @{ Id = $Id; Script = $Id.Substring(0, 2); ArgText = $ArgText; MockEnv = @{ M365_MOCK_EDGE_CASES = '1' } }
    }
    $script:R = Invoke-M365MockScript -Run @(
        (Fail '02' 'Get-MgSubscribedSku' '-InactiveDays 1')
        (Fail '04' 'Get-MailboxStatistics')
        (Fail '05' 'Get-MgUser')
        (Fail '09' 'Get-CalendarProcessing')
        (Fail '13' 'Get-MgUserMemberOf' '-IncludeGroupMemberships')
        (Fail '14' 'Get-MgUser')
        (Fail '14-uye' 'Get-MgDirectoryRoleMember' '-IncludePIMEligible')
        (Fail '14-pim' 'Get-MgRoleManagementDirectoryRoleEligibilityScheduleInstance' '-IncludePIMEligible')
        (Fail '18' 'Get-TeamUser,Get-TeamChannel')
        (Fail '18-sahipsiz' 'Get-TeamUser' '-OrphanedOnly')
        (Fail '19' 'Get-TeamUser,Get-CsTenantFederationConfiguration')
        (Fail '19-konuk' 'Get-TeamUser' '-TeamsWithGuestsOnly')
        (Fail '23' 'Get-MailboxPermission')
        (Fail '27' 'Get-DlpComplianceRule,Get-DlpDetailReport' '-IncludeIncidents')
        (Fail '28' 'Get-AdminPowerApp,Get-AdminDlpPolicy' '-IncludeResourceCounts -ShowDLPPolicies')
        @{ Id = '28-istenmedi'; Script = '28' }
        (Fail '30' 'Get-AdminPowerAppRoleAssignment' '-IncludeSharedUsers')
        (Fail '31' 'Get-PowerBIDataset,Get-PowerBIReport' '-IncludeDatasets -IncludeReports')
        (Fail '35' 'Get-RetentionComplianceRule,Get-ComplianceTag' '-IncludeLabels')
        (Fail '36' 'Get-ComplianceCaseMember,Get-ComplianceSearch,Get-CaseHoldPolicy' '-IncludeHolds')
        (Fail '37' 'Get-LabelPolicy' '-PublishedOnly')
        (Fail '39' 'Get-JournalRule' '-ShowJournalingRules -IncludeArchiveMailboxes')
        (Fail '40' 'Get-MgPolicyAuthorizationPolicy' '-IncludeGuestUsers')
        @{ Id = '40-rol'; Script = '40' }
        (Fail '41' 'Get-MgRiskyUser' '-IncludeRiskyUsers -IncludeRiskDetections')
        (Fail '41-ozet' 'Get-MgRiskyUser')
        (Fail '42' 'Get-TeamChannelUser' '-IncludeMemberCounts')
        (Fail '42-kanal' 'Get-TeamChannel')
        (Fail '44' 'Get-MgDeviceManagementDeviceConfigurationAssignment' '-IncludeAssignments')
        (Fail '51' 'Get-MgDeviceManagementManagedDeviceWindowsProtectionStateDetectedMalwareState' '-IncludeVulnerabilities')
        @{ Id = '51-istenmedi'; Script = '51' }
        (Fail '52' 'Get-MgApplicationOwner' '-OrphanedAppsOnly')
        (Fail '69' 'Get-MgGroupLifecyclePolicy')
        (Fail '74' 'Get-CsTeamsMeetingPolicy')
        (Edge '06'); (Edge '20'); (Edge '32'); (Edge '45'); (Edge '51-edge'); (Edge '65')
        (Edge '32-ios' '-DeviceOS iOS')
        @{ Id = '67'; Script = '67'; ArgText = '-Status cancelled' }
    )
    function script:Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
    # Baslik satirindaki etikete gore hucre dondurur.
    function script:Cell([string]$Id, [string]$RowText, [string]$Label) {
        $rows = @($script:R[$Id].Rows)
        $head = $rows | Where-Object { $_ -contains $Label } | Select-Object -First 1
        $row = $rows | Where-Object { ($_ -join '|') -like "*$RowText*" -and ($_ -notcontains $Label) } | Select-Object -First 1
        if (-not $row) { throw "$Id : satir yok: $RowText" }
        return $row[[array]::IndexOf($head, $Label)]
    }
    function script:Card([string]$Id, [string]$Label) {
        $m = [regex]::Match((Text $Id), '(?s)' + $script:CardPattern.Replace('LABEL', [regex]::Escape($Label)))
        if (-not $m.Success) { throw "$Id : kart yok: $Label" }
        return ($m.Groups['v'].Value -replace '<[^>]+>', '').Trim()
    }
    $script:CardPattern = '<dt>LABEL</dt>\s*<dd>(?<v>.*?)</dd>'
}

Describe 'Okunamayan veri: her rapor uretilir ve kaynagi bildirir' -Tag 'Contract' {
    It '<_>' -ForEach @('02', '05', '13', '14', '14-pim', '18', '19', '27', '28', '30', '31', '35', '36', '37', '39', '40', '41', '41-ozet', '42', '42-kanal', '44', '51', '52', '69', '74') {
        $script:R[$_].Exit | Should -Be 0 -Because $script:R[$_].StdErr
        Text $_ | Should -Match 'Okunamayan kaynak'
    }
}

Describe 'Okunamayan sayi bos, okunamayan durum "Okunamadı"' -Tag 'Contract' {
    It '<Id>: <Row> / <Label> = "<Value>"' -ForEach @(
        @{ Id = '02'; Row = 'ayse@contoso.com'; Label = 'Atanmış lisanslar'; Value = 'Okunamadı' }
        @{ Id = '05'; Row = 'Satış'; Label = 'Konuk üye'; Value = '' }
        @{ Id = '13'; Row = 'partner_example'; Label = 'Grup sayısı'; Value = '' }
        @{ Id = '13'; Row = 'partner_example'; Label = 'Gruplar'; Value = 'Okunamadı' }
        @{ Id = '18'; Row = 'Satış Ekibi'; Label = 'Sahipsiz'; Value = 'Okunamadı' }
        @{ Id = '18'; Row = 'Satış Ekibi'; Label = 'Sahip sayısı'; Value = '' }
        @{ Id = '18'; Row = 'Satış Ekibi'; Label = 'Kanal sayısı'; Value = '' }
        @{ Id = '18'; Row = 'Satış Ekibi'; Label = 'Durum'; Value = 'Okunamadı' }
        @{ Id = '18-sahipsiz'; Row = 'Satış Ekibi'; Label = 'Sahipsiz'; Value = 'Okunamadı' }
        @{ Id = '19'; Row = 'Satış Ekibi'; Label = 'Konuk var'; Value = 'Okunamadı' }
        @{ Id = '19'; Row = 'Satış Ekibi'; Label = 'Konuk sayısı'; Value = '' }
        @{ Id = '19'; Row = 'Satış Ekibi'; Label = 'Harici erişim etkin'; Value = 'Okunamadı' }
        @{ Id = '19'; Row = 'Satış Ekibi'; Label = 'Engelli alan adları'; Value = 'Okunamadı' }
        @{ Id = '19-konuk'; Row = 'Satış Ekibi'; Label = 'Konuk var'; Value = 'Okunamadı' }
        @{ Id = '27'; Row = 'Müşteri Verisi'; Label = 'Kural sayısı'; Value = '' }
        @{ Id = '27'; Row = 'Müşteri Verisi'; Label = 'Eylemler'; Value = 'Okunamadı' }
        @{ Id = '28'; Row = 'Production'; Label = 'Uygulama sayısı'; Value = '' }
        @{ Id = '28'; Row = 'Production'; Label = 'Akış sayısı'; Value = '2' }
        @{ Id = '28'; Row = 'Production'; Label = 'DLP ilkeleri'; Value = 'Okunamadı' }
        @{ Id = '28-istenmedi'; Row = 'Production'; Label = 'Uygulama sayısı'; Value = '' }
        @{ Id = '30'; Row = 'İzin Talep'; Label = 'Paylaşılan kişi sayısı'; Value = '' }
        @{ Id = '30'; Row = 'İzin Talep'; Label = 'Paylaşılan kişiler'; Value = 'Okunamadı' }
        @{ Id = '35'; Row = 'Policy'; Label = 'Saklama süresi'; Value = 'Okunamadı' }
        @{ Id = '36'; Row = 'Dava-2026-01'; Label = 'Üye sayısı'; Value = '' }
        @{ Id = '36'; Row = 'Dava-2026-01'; Label = 'Bekletmeler'; Value = 'Okunamadı' }
        @{ Id = '37'; Row = 'label-1'; Label = 'Yayınlandı'; Value = 'Okunamadı' }
        @{ Id = '42'; Row = 'Private'; Label = 'Üye sayısı'; Value = '' }
        @{ Id = '42-kanal'; Row = 'Satış Ekibi'; Label = 'Kanal adı'; Value = 'Okunamadı' }
        @{ Id = '44'; Row = 'cfg-1'; Label = 'Atama sayısı'; Value = '' }
        @{ Id = '44'; Row = 'cfg-1'; Label = 'Atamalar'; Value = 'Okunamadı' }
        @{ Id = '51'; Row = 'PC-AYSE'; Label = 'Aktif tehdit'; Value = 'Okunamadı' }
        @{ Id = '51'; Row = 'PC-AYSE'; Label = 'Tehdit sayısı'; Value = '' }
        @{ Id = '51-istenmedi'; Row = 'PC-AYSE'; Label = 'Aktif tehdit'; Value = '' }
        @{ Id = '52'; Row = 'obj-1'; Label = 'Sahipsiz'; Value = 'Okunamadı' }
        @{ Id = '52'; Row = 'obj-1'; Label = 'Sahip sayısı'; Value = '' }
    ) { Cell $Id $Row $Label | Should -Be $Value }

    It '<Id> karti <Label> = "<Value>"' -ForEach @(
        @{ Id = '14-pim'; Label = 'PIM uygun atama'; Value = 'Okunamadı' }
        @{ Id = '18'; Label = 'Sahipsiz'; Value = '0' }
        @{ Id = '19'; Label = 'Harici erişim'; Value = 'Okunamadı' }
        @{ Id = '27'; Label = 'Olay'; Value = 'Okunamadı' }
        @{ Id = '35'; Label = 'Etiket'; Value = 'Okunamadı' }
        @{ Id = '37'; Label = 'Yayınlanmayan'; Value = 'Okunamadı' }
        @{ Id = '40'; Label = 'Konuk kullanıcı'; Value = '2' }
        @{ Id = '41'; Label = 'Riskli kullanıcı'; Value = 'Okunamadı' }
        @{ Id = '41-ozet'; Label = 'Riskli kullanıcı'; Value = 'Okunamadı' }
        @{ Id = '51-istenmedi'; Label = 'Aktif tehdit'; Value = 'Sorgulanmadı' }
        @{ Id = '52'; Label = 'Sahipsiz'; Value = '0' }
        @{ Id = '69'; Label = 'İlke'; Value = 'Okunamadı' }
        @{ Id = '74'; Label = 'Toplantı'; Value = 'Okunamadı' }
    ) { Card $Id $Label | Should -Be $Value }
}

Describe 'Okunamadigi icin satir olamayan veri bildirilir' -Tag 'Contract' {
    It '14: ayrintisi okunamayan Global Yonetici raporda kalir ve sayilir' {
        Cell '14' 'Global Administrator' 'Kullanıcı adı (UPN)' | Should -Be 'Okunamadı'
        [int](Card '14' 'Global Yönetici') | Should -BeGreaterOrEqual 1
    }
    It '14: uyeleri okunamayan rol bildirilir' {
        Text '14-uye' | Should -Match 'Okunamadı: Rol üyeleri'
    }
    It '23: izinleri okunamayan kutular bildirilir (rapor olussa da olusmasa da basarisizlik gizlenmez)' {
        $script:R['23'].Exit | Should -Be 0 -Because $script:R['23'].StdErr
        if ($script:R['23'].Files -gt 0) { Text '23' | Should -Match 'Okunamadı: Posta kutusu izinleri' }
    }
}

Describe 'Tarihi olmayan kayitta uydurma gun yok' -Tag 'Contract' {
    It '<Id>: <Label> bos' -ForEach @(
        @{ Id = '06'; Row = 'personal/edge'; Label = 'Değişiklikten gün' }
        @{ Id = '20'; Row = 'sites/edge'; Label = 'Değişiklikten gün' }
        @{ Id = '32'; Row = 'iPad-EDGE'; Label = 'Eşitlemeden gün' }
        @{ Id = '45'; Row = 'iPad-EDGE'; Label = 'Eşitlemeden gün' }
        @{ Id = '51-edge'; Row = 'iPad-EDGE'; Label = 'Görülmeyen gün' }
        @{ Id = '65'; Row = 'sites/edge'; Label = 'Değişiklikten gün' }
    ) {
        $script:R[$Id].Exit | Should -Be 0 -Because $script:R[$Id].StdErr
        Cell $Id $Row $Label | Should -Be ''
        Text $Id | Should -Not -Match '>999<'
    }
    It '32 ve 51: hic esitlenmemis cihaz hareketsiz sayilmaya devam eder' {
        Cell '32' 'iPad-EDGE' 'Hareketsiz' | Should -Be 'Evet'
        Cell '51-edge' 'iPad-EDGE' 'Hareketsiz' | Should -Be 'Evet'
    }
}

Describe 'Parametreyle ayni adli degisken hatalari' -Tag 'Contract' {
    It '32: listede olmayan isletim sistemi raporu durdurmaz' {
        $script:R['32'].Exit | Should -Be 0 -Because $script:R['32'].StdErr
        Cell '32' 'iPad-EDGE' 'İşletim sistemi' | Should -Be 'iPadOS'
    }
    It '32: -DeviceOS filtreler' {
        $script:R['32-ios'].Exit | Should -Be 0 -Because $script:R['32-ios'].StdErr
        Find-M365Row $script:R['32-ios'] 'iPhone-MEHMET' | Should -Not -BeNullOrEmpty
        Find-M365Row $script:R['32-ios'] 'PC-AYSE' | Should -BeNullOrEmpty
    }
    It '67: -Status cancelled calisir' { $script:R['67'].Exit | Should -Be 0 -Because $script:R['67'].StdErr }
}

Describe '40: konuk rolu adi Learn ile ayni' -Tag 'Contract' {
    It 'en kisitli rol "Most Restrictive" olarak gorunur' {
        Text '40-rol' | Should -Match 'Restricted Guest User Access \(Most Restrictive\)'
    }
}
