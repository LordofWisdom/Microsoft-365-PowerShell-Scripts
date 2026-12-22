#requires -Version 5.1
# Faz 5 (IP-15 / SA-03): rapor koruma, gercek bir rapor scriptiyle uctan uca.
# Siniflandirma etiketi her raporda; esitlenen klasore yazilan rapor uyari notu tasir.
# Test ciktisi %TEMP% altina yazilir; OneDrive* ortam degiskeni %TEMP%'e ayarlanarak esitleme taklit edilir.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $tempRoot = [IO.Path]::GetTempPath().TrimEnd('\')
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '01'; Script = '01'; MockEnv = @{ OneDrive = ''; OneDriveCommercial = ''; OneDriveConsumer = '' } }
        @{ Id = '01-label'; Script = '01'; MockEnv = @{ M365_REPORT_CLASSIFICATION = 'Kurum <Gizli>'; OneDrive = ''; OneDriveCommercial = ''; OneDriveConsumer = '' } }
        @{ Id = '01-sync'; Script = '01'; MockEnv = @{ OneDriveCommercial = $tempRoot } }
        @{ Id = '08'; Script = '08'; MockEnv = @{ OneDrive = ''; OneDriveCommercial = ''; OneDriveConsumer = '' } }
        @{ Id = '08-redact'; Script = '08'; MockEnv = @{ M365_REPORT_REDACT = '1'; OneDrive = ''; OneDriveCommercial = ''; OneDriveConsumer = '' } }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
}

Describe 'Rapor koruma (IP-15): rapor scripti' -Tag 'Contract' {
    It 'rapor varsayilan siniflandirma etiketini tasir' {
        $script:R['01'].Exit | Should -Be 0 -Because $script:R['01'].StdErr
        Get-Text '01' | Should -Match '<p class="classif" role="note">Gizli – İç Kullanım</p>'
        Get-Text '01' | Should -Match 'Sınıflandırma'
    }
    It 'M365_REPORT_CLASSIFICATION kurum etiketini kullanir ve HTML olarak kacirir' {
        $script:R['01-label'].Html | Should -Match 'Kurum &lt;Gizli&gt;'
        $script:R['01-label'].Html | Should -Not -Match 'Kurum <Gizli>'
    }
    It 'esitlenmeyen klasorde esitleme uyarisi yazmaz' {
        Get-Text '01' | Should -Not -Match 'OneDrive ile eşitlenen'
    }
    It 'OneDrive ile esitlenen klasore yazilan rapor uyari notu tasir; rapor yine uretilir' {
        $script:R['01-sync'].Exit | Should -Be 0 -Because $script:R['01-sync'].StdErr
        $script:R['01-sync'].Files | Should -BeGreaterThan 0
        Get-Text '01-sync' | Should -Match 'DİKKAT: Rapor OneDrive ile eşitlenen bir klasöre kaydedildi'
    }
}

Describe 'Rapor maskeleme (IP-15 / SA-09, Faz 5.1b): 08 denetim gunlugu' -Tag 'Contract' {
    It 'varsayilan raporda UPN ve IP acik; ham AuditData JSON''u yok' {
        $script:R['08'].Exit | Should -Be 0 -Because $script:R['08'].StdErr
        Get-Text '08' | Should -Match 'ayse@contoso\.com'
        Get-Text '08' | Should -Match '203\.0\.113\.5'
        Get-Text '08' | Should -Not -Match '"Workload":'
    }
    It 'M365_REPORT_REDACT=1 ile UPN ve IP maskelenir, rapor bunu bildirir' {
        $script:R['08-redact'].Exit | Should -Be 0 -Because $script:R['08-redact'].StdErr
        $t = Get-Text '08-redact'
        # Ust bilgideki calistiran hesap (kiraci satiri) bilerek maskelenmez (D-026); geri kalan her yer maskeli.
        $t | Should -Match '<dd>admin@contoso\.com  \|'
        $body = $t -replace '<dd>admin@contoso\.com  \|[^<]*</dd>', ''
        $body | Should -Not -Match '(ayse|mehmet|zeynep|admin)@contoso\.com'
        $t | Should -Not -Match '203\.0\.113\.5|10\.0\.0\.5'
        $t | Should -Match 'kisi-\d{4}@contoso\.com'
        $t | Should -Match '203\.0\.x\.x'
        $t | Should -Match 'Maskeleme'
    }
    It 'maskeleme satir sayisini degistirmez' {
        @($script:R['08-redact'].Rows).Count | Should -Be @($script:R['08'].Rows).Count
    }
}
