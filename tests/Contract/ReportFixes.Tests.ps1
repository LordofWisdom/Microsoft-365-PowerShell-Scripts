#requires -Version 5.1
# Raporu yaniltan bes davranis: denetim araligi kirpma (21, 24, 25, 26), ileti izleme saat notu (38),
# hub site izin sayisi (73), kota filtresi (04), karantina saatleri (17).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $quota = @{ M365_MOCK_QUOTA_CASES = '1' }
    $old = '-StartDate (Get-Date).AddDays(-200)'
    $mid = '-StartDate (Get-Date).AddDays(-120)'
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        foreach ($id in '21', '24', '25', '26') {
            @{ Id = "$id-old"; Script = $id; ArgText = $old }
            @{ Id = "$id-mid"; Script = $id; ArgText = $mid }
        }
        @{ Id = '38'; Script = '38' }
        @{ Id = '73'; Script = '73'; MockEnv = @{ M365_MOCK_EDGE_CASES = '1' } }
        @{ Id = '04'; Script = '04'; MockEnv = $quota }
        @{ Id = '04-warn'; Script = '04'; ArgText = '-QuotaWarningOnly'; MockEnv = $quota }
        @{ Id = '17'; Script = '17' }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
    function script:Get-Row([string]$Id, [string]$Pattern) { @($script:R[$Id].Rows | Select-Object -Skip 1 | Where-Object { ($_ -join '|') -match $Pattern }) }
}

Describe 'Denetim raporlari tarih araligini kirpmaz' -Tag 'Contract' {
    It '<_>: 200 gun once verilen baslangic tarihi korunur ve saklama notu yazilir' -ForEach '21', '24', '25', '26' {
        $r = $script:R["$_-old"]
        $r.Exit | Should -Be 0 -Because $r.StdErr
        $r.StdOut | Should -Match ([regex]::Escape((Get-Date).AddDays(-200).ToString('yyyy-MM-dd')))
        $r.StdOut | Should -Match 'more than 180 days ago'
        Get-Text "$_-old" | Should -Match 'Audit \(Standard\) kayıtları 180 gün saklar'
    }
    It '<_>: 120 gun once verilen baslangic tarihi korunur, saklama notu yazilmaz' -ForEach '21', '24', '25', '26' {
        $r = $script:R["$_-mid"]
        $r.Exit | Should -Be 0 -Because $r.StdErr
        $r.StdOut | Should -Match ([regex]::Escape((Get-Date).AddDays(-120).ToString('yyyy-MM-dd')))
        Get-Text "$_-mid" | Should -Not -Match 'Audit \(Standard\) kayıtları'
    }
}

Describe 'Saat, izin ve kota degerleri' -Tag 'Contract' {
    It '38: yerel saate cevrilen zamanlar icin UTC denmez' {
        $t = Get-Text '38'
        $t | Should -Not -Match 'Zaman damgaları UTC'
        $t | Should -Match 'yerel saate çevrilir'
    }
    It '73: izin listesi bos ya da null olan hub icin sayi 0, izin None' {
        foreach ($hub in 'İK Merkezi', 'Null İzinli') {
            $row = @(Get-Row '73' $hub)
            $row.Count | Should -Be 1
            ($row[0] -join '|') | Should -Match '\|0\|None'
        }
    }
    It '04: -QuotaWarningOnly yalnizca Warning ve Critical kutulari listeler' {
        $script:R['04-warn'].Exit | Should -Be 0 -Because $script:R['04-warn'].StdErr
        @(Get-Row '04-warn' 'uyari@contoso\.com').Count | Should -Be 1
        @(Get-Row '04-warn' 'dolu@contoso\.com').Count | Should -Be 1
        @(Get-Row '04-warn' 'sinirsiz@contoso\.com').Count | Should -Be 0
        @(Get-Row '04-warn' 'kotasiz@contoso\.com').Count | Should -Be 0
    }
    It '04: okunamayan kota "Unlimited" gosterilmez, okuma hatasi olarak yazilir' {
        foreach ($id in '04', '04-warn') { Get-Text $id | Should -Match 'Posta kutusu kotası' }
        (@(Get-Row '04' 'kotasiz@contoso\.com')[0] -join '|') | Should -Not -Match 'Unlimited'
        (@(Get-Row '04' 'sinirsiz@contoso\.com')[0] -join '|') | Should -Match 'Unlimited'
    }
    It '17: saat diliminin belgelenmedigi raporda yazar' {
        Get-Text '17' | Should -Match 'saat dilimini belirtmiyor'
    }
}
