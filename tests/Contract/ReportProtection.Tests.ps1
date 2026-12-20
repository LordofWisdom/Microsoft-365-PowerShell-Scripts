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
