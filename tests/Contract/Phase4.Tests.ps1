#requires -Version 5.1
# Faz 4 (IP-08): mantik hatalari. Her test, eski kodda yanlis sonuc veren davranisi sinar.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = '01-guid'; Script = '01'; ArgText = '-LicenseSkuId a1111111-1111-1111-1111-111111111111' }
        @{ Id = '01-part'; Script = '01'; ArgText = '-LicenseSkuId SPB' }
        @{ Id = '11-unreg'; Script = '11'; ArgText = '-UnregisteredOnly' }
        @{ Id = '14'; Script = '14' }
        @{ Id = '14-pim'; Script = '14'; ArgText = '-IncludePIMEligible' }
        @{ Id = '14-pim-ga'; Script = '14'; ArgText = '-IncludePIMEligible -GlobalAdminsOnly' }
        @{ Id = '51'; Script = '51' }
        @{ Id = '60'; Script = '60' }
        @{ Id = '69'; Script = '69' }
        @{ Id = '01-single'; Script = '01'; MockEnv = @{ M365_MOCK_SINGLE_SKU = '1' } }
        @{ Id = '02-single'; Script = '02'; MockEnv = @{ M365_MOCK_SINGLE_SKU = '1' } }
        @{ Id = '22-single'; Script = '22'; MockEnv = @{ M365_MOCK_SINGLE_SKU = '1' } }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
}

Describe '01 -LicenseSkuId: GUID veya SkuPartNumber' -Tag 'Contract' {
    It 'SKU GUID ile rapor uretir (onceden bos rapor)' {
        $script:R['01-guid'].Exit | Should -Be 0 -Because $script:R['01-guid'].StdErr
        $script:R['01-guid'].Files | Should -BeGreaterThan 0
        Find-M365Row $script:R['01-guid'] 'SPB' | Should -Not -BeNullOrEmpty
    }
    It 'SkuPartNumber ile de rapor uretir (geriye uyumlu)' {
        $script:R['01-part'].Files | Should -BeGreaterThan 0
        Find-M365Row $script:R['01-part'] 'SPB' | Should -Not -BeNullOrEmpty
    }
    It 'filtre disindaki SKU rapora girmez' {
        Find-M365Row $script:R['01-guid'] 'O365_BUSINESS_PREMIUM' | Should -BeNullOrEmpty
    }
}

Describe '11 -UnregisteredOnly: ozet tum kullanicilari kapsar' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['11-unreg'].Exit | Should -Be 0 -Because $script:R['11-unreg'].StdErr }
    It 'MFA kayitli kullanicilar tabloda yok' {
        @($script:R['11-unreg'].Rows | Where-Object { ($_ -join '|') -match '\|Registered\|' }) | Should -BeNullOrEmpty
    }
    It 'not, incelenen kullanici sayisini filtrelenmis satir sayisindan ayri verir' {
        Get-Text '11-unreg' | Should -Match '-UnregisteredOnly: tabloda yalnızca .* (\d+) kullanıcı var\. Özet kartları incelenen tüm kullanıcıları \((\d+)\) kapsar'
    }
    It 'MFA kayit orani %100 un uzerinde degil' {
        $m = [regex]::Match((Get-Text '11-unreg'), 'MFA kayıt oranı \(%\)</div>\s*<div[^>]*>([\d.,]+)<')
        if ($m.Success) { [double]($m.Groups[1].Value -replace ',', '.') | Should -BeLessOrEqual 100 }
    }
}

Describe '14 PIM uygun atamalar (-IncludePIMEligible)' -Tag 'Contract' {
    It 'varsayilan: PIM satiri yok, not -IncludePIMEligible onerir' {
        $script:R['14'].Exit | Should -Be 0 -Because $script:R['14'].StdErr
        @($script:R['14'].Rows | Where-Object { ($_ -join '|') -match 'Eligible \(PIM\)' }) | Should -BeNullOrEmpty
        Get-Text '14' | Should -Match '-IncludePIMEligible kullanın'
    }
    It '-IncludePIMEligible: uygun Global Yonetici gorunur (onceden parametre yok sayiliyordu)' {
        $script:R['14-pim'].Exit | Should -Be 0 -Because $script:R['14-pim'].StdErr
        $row = Find-M365Row $script:R['14-pim'] 'mehmet@contoso.com'
        $row | Should -Not -BeNullOrEmpty
        ($row -join '|') | Should -Match 'Global Administrator'
        ($row -join '|') | Should -Match 'Eligible \(PIM\)'
    }
    It 'yonetim birimi kapsamli uygun atama kapsami gosterir' {
        $row = @($script:R['14-pim'].Rows | Where-Object { ($_ -join '|') -match 'zeynep@contoso\.com' -and ($_ -join '|') -match 'Eligible' })
        $row.Count | Should -Be 1
        ($row[0] -join '|') | Should -Match 'kapsam: /administrativeUnits/au-1'
    }
    It '-GlobalAdminsOnly tek rol dondugunde de calisir (onceden StrictMode .Count hatasi, exit 1)' {
        $script:R['14-pim-ga'].Exit | Should -Be 0 -Because $script:R['14-pim-ga'].StdErr
    }
    It '-GlobalAdminsOnly uygun atamalara da uygulanir' {
        Find-M365Row $script:R['14-pim-ga'] 'zeynep@contoso.com' | Should -BeNullOrEmpty
        Find-M365Row $script:R['14-pim-ga'] 'mehmet@contoso.com' | Should -Not -BeNullOrEmpty
    }
}

Describe '51 Cihaz riski uyumluluktan turetilmez' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['51'].Exit | Should -Be 0 -Because $script:R['51'].StdErr }
    It 'MTD verisi olmayan cihaz Low degil None gorunur' {
        $row = Find-M365Row $script:R['51'] 'Android-Zeynep'
        ($row -join '|') | Should -Match '\|None\|'
        ($row -join '|') | Should -Not -Match '\|(Low|Medium|High)\|'
    }
    It 'partnerReportedThreatState=highSeverity -> High' {
        ((Find-M365Row $script:R['51'] 'iPhone-MEHMET') -join '|') | Should -Match '\|High\|'
    }
}

Describe '60 Uygulama sahibi siniflandirmasi' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['60'].Exit | Should -Be 0 -Because $script:R['60'].StdErr }
    It '<App> -> <Owner>' -TestCases @(
        @{ App = 'Microsoft Graph'; Owner = 'Microsoft' }
        @{ App = 'Satış API'; Owner = 'Kurum' }
        @{ App = 'Harici CRM Bağlayıcısı'; Owner = 'Üçüncü taraf' }
        @{ App = 'vm-otomasyon'; Owner = 'Bilinmiyor' }
    ) {
        param($App, $Owner)
        ((Find-M365Row $script:R['60'] $App) -join '|') | Should -Match ([regex]::Escape("|$Owner|"))
    }
}

Describe '69 Grup suresi: groupLifecyclePolicies' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['69'].Exit | Should -Be 0 -Because $script:R['69'].StdErr }
    It 'ilke groupLifecyclePolicies kaynagindan okunur' {
        Get-Text '69' | Should -Match '180 gün \(All\)'
    }
    It 'expirationDateTime olmayan grup icin tarih uydurulmaz' {
        ((Find-M365Row $script:R['69'] 'BT Güvenlik') -join '|') | Should -Match 'N/A'
    }
}

Describe 'Tek sonuc donen sorgular (StrictMode .Count)' -Tag 'Contract' {
    It '<Id> tek SKU lu kiracida durmaz' -ForEach @(@{ Id = '01-single' }, @{ Id = '02-single' }, @{ Id = '22-single' }) {
        $script:R[$Id].Exit | Should -Be 0 -Because $script:R[$Id].StdErr
    }
}
