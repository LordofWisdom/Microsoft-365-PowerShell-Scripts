#requires -Version 5.1
# Faz 3.5: okunamayan veri raporda gorunur olmali; "bulgu yok" gibi gosterilmemeli.
# M365_MOCK_READ_ERRORS=1: kullanici 3 icin MFA yontemleri, 'ik' sitesi icin harici kullanicilar,
# Safe Links ilkeleri ve birlesik denetim gunlugu okunamaz.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $e = @{ M365_MOCK_READ_ERRORS = '1' }
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = '11'; Script = '11'; MockEnv = $e }
        @{ Id = '07'; Script = '07'; MockEnv = $e }
        @{ Id = '26'; Script = '26'; MockEnv = $e }
        @{ Id = '18'; Script = '18'; MockEnv = $e }
        @{ Id = '41'; Script = '41'; MockEnv = $e }
        @{ Id = '61'; Script = '61'; MockEnv = $e }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
}

Describe '11 MFA: okunamayan kullanici' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['11'].Exit | Should -Be 0 -Because $script:R['11'].StdErr }
    It 'okunamayan kullanici "Not Registered" degil "Unknown" gorunur' {
        $row = Find-M365Row $script:R['11'] 'zeynep@contoso.com'
        $row | Should -Not -BeNullOrEmpty
        ($row -join '|') | Should -Match 'Unknown'
        ($row -join '|') | Should -Not -Match 'Not Registered'
    }
    It 'rapor "Okunamayan kaynak" karti ve notu icerir' {
        $t = Get-Text '11'
        $t | Should -Match 'Okunamayan kaynak'
        $t | Should -Match 'Okunamadı: MFA yöntemleri \(1 kullanıcı'
    }
}

Describe '07 SharePoint harici paylasim: okunamayan site' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['07'].Exit | Should -Be 0 -Because $script:R['07'].StdErr }
    It 'okunamayan site Unknown satiri olarak gorunur' {
        $row = Find-M365Row $script:R['07'] 'sites/ik'
        $row | Should -Not -BeNullOrEmpty
        ($row -join '|') | Should -Match 'Okunamadı'
        $row[-1] | Should -Be 'Unknown'
    }
    It 'okunabilen sitenin verisi korunur' {
        Find-M365Row $script:R['07'] 'partner@example.com' | Should -Not -BeNullOrEmpty
    }
}

Describe '26 Defender: okunamayan ilke ve denetim gunlugu' -Tag 'Contract' {
    It 'rapor uretir (okunabilen ilkelerle)' { $script:R['26'].Exit | Should -Be 0 -Because $script:R['26'].StdErr }
    It 'okunamayan kaynaklar notlarda listelenir' {
        $t = Get-Text '26'
        $t | Should -Match 'Okunamadı: Safe Links ilkeleri'
        $t | Should -Match 'Okunamadı: Birleşik denetim günlüğü'
    }
    It 'okunabilen ilkeler raporda kalir' {
        Get-Text '26' | Should -Match 'Default AntiPhish'
    }
}

Describe 'Invoke-M365Read ile tasinan okumalar (18, 41, 61)' -Tag 'Contract' {
    It '<_> rapor uretmeye devam eder' -ForEach @('18', '41', '61') {
        $script:R[$_].Exit | Should -Be 0 -Because $script:R[$_].StdErr
        $script:R[$_].Files | Should -BeGreaterOrEqual 2
    }
    It '18: oge basina okuma hatalari tek kayitta toplanir (2 ekip)' {
        Get-Text '18' | Should -Match 'Okunamadı: Ekip kanalları \(Get-TeamChannel\) \(2 kez; ilk hata\)'
    }
    It '41: P2 olmayan kiracida riskli kullanicilar okunamadi olarak gorunur' {
        Get-Text '41' | Should -Match 'Okunamadı: Riskli kullanıcılar'
    }
    It '61: okunamayan ilke listesi raporda gorunur, digerleri korunur' {
        $t = Get-Text '61'
        $t | Should -Match 'Okunamadı: İstenmeyen posta \(gelen\) ilkeleri'
        $t | Should -Match 'Okunamayan kaynak'
    }
}
