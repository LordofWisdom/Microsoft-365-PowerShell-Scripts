#requires -Version 5.1
# Power Platform nesnelerinin gercek sekli (D-035). Kaynak: Microsoft.PowerApps.Administration.PowerShell
# 2.0.220 modul kodu (Create*Object) ve Learn (powerplatformforadmins, flowmanagement baglayici belgeleri).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = '27'; Script = '27'; ArgText = '-IncludeIncidents' }
        @{ Id = '27-kaldirildi'; Script = '27'; ArgText = '-IncludeIncidents'; MockEnv = @{ M365_MOCK_DLPDETAIL_RETIRED = '1' } }
        @{ Id = '28'; Script = '28'; ArgText = '-ShowDLPPolicies' }
        @{ Id = '29'; Script = '29' }
        @{ Id = '29-ayrinti'; Script = '29'; ArgText = '-IncludeConnections' }
        @{ Id = '29-durdu'; Script = '29'; ArgText = '-FlowState Stopped' }
        @{ Id = '29-okunamadi'; Script = '29'; ArgText = '-IncludeConnections'; MockEnv = @{ M365_MOCK_ITEM_READ_FAIL = 'Get-AdminFlow -FlowName' } }
        @{ Id = '30'; Script = '30'; ArgText = '-IncludeSharedUsers' }
        @{ Id = '62'; Script = '62' }
    )
    function script:Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
    function script:Row([string]$Id, [string]$RowText) {
        $row = @($script:R[$Id].Rows) | Where-Object { ($_ -join '|') -like "*$RowText*" } | Select-Object -First 1
        if (-not $row) { throw "$Id : satir yok: $RowText" }
        return ($row -join '|')
    }
}

Describe '28: ortam ayrintilari ve DLP kapsami' -Tag 'Contract' {
    It 'bolgeyi, Dataverse durumunu ve ortam adresini okur' {
        $script:R['28'].Exit | Should -Be 0 -Because $script:R['28'].StdErr
        Row '28' 'Prod-2222' | Should -Match 'Europe.*Succeeded.*Ready.*contoso\.crm4\.dynamics\.com'
    }
    It 'yalnizca ortami kapsayan ilkeleri yazar' {
        $prod = Row '28' 'Prod-2222'
        $prod | Should -Match 'Kurumsal DLP; Üretim Ortamı DLP'
        $prod | Should -Not -Match 'Üretim Dışı DLP'
        $test = Row '28' 'Sandbox-3333'
        $test | Should -Match 'Kurumsal DLP; Üretim Dışı DLP'
        $test | Should -Not -Match 'Üretim Ortamı DLP'
    }
}

Describe '29: akis durumu ve ayrintilari' -Tag 'Contract' {
    It 'durumu yazar; istenmeyen ayrintiyi uydurmaz' {
        $script:R['29'].Exit | Should -Be 0 -Because $script:R['29'].StdErr
        Row '29' 'flow-gunluk' | Should -Match 'Started'
        Row '29' 'flow-eski' | Should -Match 'Stopped'
        Text '29' | Should -Not -Match 'Unmanaged'
    }
    It '-FlowState Stopped yalnizca durdurulmus akislari getirir' {
        Row '29-durdu' 'flow-eski' | Should -Match 'Stopped'
        { Row '29-durdu' 'flow-gunluk' } | Should -Throw
    }
    It '-IncludeConnections akisi tek tek okur' {
        Row '29-ayrinti' 'flow-gunluk' | Should -Match 'obj-mehmet.*Recurrence.*Office 365 Outlook'
    }
    It 'ayrinti okunamazsa "None" demez' {
        Row '29-okunamadi' 'flow-gunluk' | Should -Match 'Okunamadı.*Okunamadı'
        Text '29-okunamadi' | Should -Match 'Akış ayrıntısı'
    }
}

Describe '30: uygulama paylasimi' -Tag 'Contract' {
    It 'kiraci geneli paylasimi ve gruplari gosterir' {
        $script:R['30'].Exit | Should -Be 0 -Because $script:R['30'].StdErr
        Row '30' 'app-izin' | Should -Match 'Satış Ekibi \(grup\); Tüm kiracı \(herkes\)'
        Text '30' | Should -Match 'Herkesle paylaşılan'
    }
}

Describe '62: DLP ilkesi kapsami ve baglayici gruplari' -Tag 'Contract' {
    It 'kapsami ortam filtresinden okur' {
        $script:R['62'].Exit | Should -Be 0 -Because $script:R['62'].StdErr
        Row '62' 'dlp-tenant-1' | Should -Match 'Tüm ortamlar\|\|2\|1\|0'
        Row '62' 'dlp-env-1' | Should -Match 'Yalnızca seçili ortamlar\|Prod-2222\|1\|0\|0'
        Row '62' 'dlp-haric-1' | Should -Match 'Seçili ortamlar hariç tümü\|Prod-2222\|0\|1\|1'
    }
}

Describe '27: DLP olaylari' -Tag 'Contract' {
    It 'olay alanlarini Learn adlariyla okur' {
        Row '27' 'musteri.xlsx' | Should -Match 'Müşteri Verisi Koruması.*EXCH.*Kredi Kartı Numarası.*ayse@contoso\.com'
    }
    It 'cmdlet kaldirilmissa nedenini soyler, "0 olay" demez' {
        $script:R['27-kaldirildi'].Exit | Should -Be 0 -Because $script:R['27-kaldirildi'].StdErr
        Text '27-kaldirildi' | Should -Match 'kullanımdan kaldırdı.*Export-ActivityExplorerData'
    }
}
