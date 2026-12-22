#requires -Version 5.1
# Faz 4.6 (IP-18): 11 -UseRegistrationReport (opt-in) tek toplu sorgu ile okur; varsayilan
# kullanici basina okuma degismez. 75: '+=' birikimi kaldirildi.
# Mock Learn'i taklit eder: userRegistrationDetails devre disi kullaniciyi (Mehmet, '2')
# listelemez; g2 rapora henuz girmemis kullaniciyi temsil eder.
# Sutunlar: Ad|UPN|Hesap aktif|Tur|MFA durumu|Yontemler|Yontem sayisi|Telefon|Authenticator|FIDO2|Risk

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '11'; Script = '11' }
        @{ Id = '11-rep'; Script = '11'; ArgText = '-UseRegistrationReport' }
        @{ Id = '11-rep-readerr'; Script = '11'; ArgText = '-UseRegistrationReport'; MockEnv = @{ M365_MOCK_READ_ERRORS = '1' } }
        @{ Id = '11-rep-fail'; Script = '11'; ArgText = '-UseRegistrationReport'; MockEnv = @{ M365_MOCK_REGDETAILS_FAIL = '1' } }
        @{ Id = '11-rep-priv'; Script = '11'; ArgText = '-UseRegistrationReport -PrivilegedUsersOnly' }
        @{ Id = '75'; Script = '75' }
    )
    function script:Get-Row([string]$Id, [string]$Pattern) { @($script:R[$Id].Rows | Select-Object -Skip 1 | Where-Object { ($_ -join '|') -match $Pattern }) }
    function script:Get-DataRowCount([string]$Id) { @($script:R[$Id].Rows | Select-Object -Skip 1).Count }
}

Describe '11 -UseRegistrationReport: toplu kayit raporu' -Tag 'Contract' {
    It 'rapor uretir ve ayni kullanici kumesini listeler' {
        $script:R['11-rep'].Exit | Should -Be 0 -Because $script:R['11-rep'].StdErr
        Get-DataRowCount '11-rep' | Should -Be (Get-DataRowCount '11')
    }
    It 'MFA durumu isMfaRegistered alanindan gelir; yontemler methodsRegistered listesidir' {
        @(Get-Row '11-rep' 'ayse@contoso\.com\|Evet\|Member\|Registered\|microsoftAuthenticatorPush; mobilePhone\|2\|').Count | Should -Be 1
        @(Get-Row '11-rep' 'zeynep@contoso\.com\|Evet\|Member\|Not Registered\|email\|').Count | Should -Be 1
        @(Get-Row '11-rep' 'partner_example\.com.*\|Registered\|softwareOneTimePasscode\|').Count | Should -Be 1
    }
    It 'yontem basina sayi turetilmez: telefon / Authenticator / FIDO2 hucreleri bos' {
        $row = @(Get-Row '11-rep' 'ayse@contoso\.com')[0]
        @($row[7], $row[8], $row[9]) | ForEach-Object { $_ | Should -BeNullOrEmpty }
    }
    It 'raporda olmayan (devre disi) kullanici Unknown olur, "MFA yok" sayilmaz' {
        @(Get-Row '11-rep' 'mehmet@contoso\.com\|Hay.r\|Member\|Unknown\|').Count | Should -Be 1
        $script:R['11-rep'].Html | Should -Match '2 kullan.c. kay.t raporunda yok'
    }
    It 'kaynak, gecikme ve bos sayi sutunlari raporda aciklanir' {
        $script:R['11-rep'].Html | Should -Match '-UseRegistrationReport: MFA durumu'
        $script:R['11-rep'].Html | Should -Match '36 saate kadar'
    }
    It 'kullanici basina yontem okumasi yapilmaz (o okumanin hatasi rapora yansimaz)' {
        $script:R['11-rep-readerr'].Exit | Should -Be 0 -Because $script:R['11-rep-readerr'].StdErr
        @(Get-Row '11-rep-readerr' 'zeynep@contoso\.com\|Evet\|Member\|Not Registered\|').Count | Should -Be 1
        $script:R['11-rep-readerr'].Html | Should -Not -Match 'MFA y.ntemleri \('
    }
    It 'kayit raporu okunamazsa sessizce kullanici basina okumaya donmez, 1 ile durur' {
        $script:R['11-rep-fail'].Exit | Should -Be 1
        $script:R['11-rep-fail'].Files | Should -Be 0
    }
    It '-PrivilegedUsersOnly ile birlikte calisir' {
        $script:R['11-rep-priv'].Exit | Should -Be 0 -Because $script:R['11-rep-priv'].StdErr
        @(Get-Row '11-rep-priv' 'mehmet@contoso\.com').Count | Should -Be 0
        @(Get-Row '11-rep-priv' 'ayse@contoso\.com\|.*\|Registered\|').Count | Should -Be 1
    }
}

Describe '11 varsayilan davranis degismedi' -Tag 'Contract' {
    It 'yontem basina sayilar dolu (kullanici basina okuma)' {
        $script:R['11'].Exit | Should -Be 0 -Because $script:R['11'].StdErr
        $row = @(Get-Row '11' 'ayse@contoso\.com')[0]
        $row[8] | Should -Be '1'
        $script:R['11'].Html | Should -Not -Match '-UseRegistrationReport'
    }
}

Describe '75 Kimlik dogrulama yontemleri' -Tag 'Contract' {
    It 'her kayit bir satir (birikim degisikligi sonrasi)' {
        $script:R['75'].Exit | Should -Be 0 -Because $script:R['75'].StdErr
        Get-DataRowCount '75' | Should -Be 4
    }
    It 'gecikme ve devre disi hesap siniri notta' {
        $script:R['75'].Html | Should -Match '36 saate kadar'
        $script:R['75'].Html | Should -Match 'Devre d'
    }
}
