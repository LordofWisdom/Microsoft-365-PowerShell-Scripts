#requires -Version 5.1
# Cikis kodu sozlesmesi (IP-20, secenek C): varsayilan 'exit 1'; M365_THROW_ON_ERROR=1 ile throw.
# Her iki modda da '-File' ile calistirilan surecin cikis kodu 1 olmalidir.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = 'exit'; Script = '12'; MockEnv = @{ M365_MOCK_RISK_HIDDEN = '1' } }
        @{ Id = 'throw'; Script = '12'; MockEnv = @{ M365_MOCK_RISK_HIDDEN = '1'; M365_THROW_ON_ERROR = '1' } }
        @{ Id = 'throw-ok'; Script = '01'; MockEnv = @{ M365_THROW_ON_ERROR = '1' } }
    )
}

Describe 'Cikis kodu sozlesmesi' -Tag 'Contract' {
    It 'varsayilan mod: exit 1, hata akisi bos' {
        $r = $script:R['exit']
        $r.Exit | Should -Be 1
        $r.StdErr | Should -BeNullOrEmpty
    }
    It 'throw modu: surec yine exit 1 verir ve hata mesaji hata akisina duser' {
        $r = $script:R['throw']
        $r.Exit | Should -Be 1
        $r.StdErr | Should -Match 'P2'
    }
    It 'throw modu basarili calismayi etkilemez' {
        $r = $script:R['throw-ok']
        $r.Exit | Should -Be 0 -Because $r.StdErr
        $r.Files | Should -BeGreaterOrEqual 2
    }
}
