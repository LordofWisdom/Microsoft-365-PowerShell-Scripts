#requires -Version 5.1
# Faz 1 (P0) duzeltmelerinin kabul testleri. tools\testing\Test-Phase1Scenarios.ps1'in Pester karsiligi.
# Her script ayri surecte, _Common\dev\mocks.ps1 ile calisir; gercek tenant'a baglanilmaz.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = '12-all'; Script = '12' }
        @{ Id = '12-high'; Script = '12'; ArgText = '-RiskLevel high' }
        @{ Id = '12-hidden'; Script = '12'; MockEnv = @{ M365_MOCK_RISK_HIDDEN = '1' } }
        @{ Id = '10-delegated'; Script = '10' }
        @{ Id = '10-apponly'; Script = '10'; ArgText = '-StartDate (Get-Date).AddDays(-60)'; MockEnv = @{ M365_MOCK_APPONLY = '1' } }
        @{ Id = '55-default'; Script = '55' }
        @{ Id = '55-experimental'; Script = '55'; ArgText = '-Experimental' }
        @{ Id = '56-wellbeing'; Script = '56'; ArgText = '-IncludeWellbeingMetrics' }
        @{ Id = '11'; Script = '11' }
        @{ Id = '03-cases'; Script = '03'; MockEnv = @{ M365_MOCK_FWD_CASES = '1' } }
    )
    function script:Get-Run([string]$Id) { $script:R[$Id] }
    function script:Format-Run($r) { "exit=$($r.Exit) files=$($r.Files) stderr=$($r.StdErr)" }
}

Describe '12 Riskli girisler (Get-MgAuditLogSignIn, v1.0)' -Tag 'Contract' {
    It 'tum duzeylerde rapor uretir' {
        $r = Get-Run '12-all'
        $r.Exit | Should -Be 0 -Because (Format-Run $r)
        $r.Files | Should -BeGreaterOrEqual 2
    }
    It 'high ve medium girisleri icerir, none icermez' {
        $h = (Get-Run '12-all').Html
        $h | Should -Match 'Azure Portal'
        $h | Should -Match 'Exchange Online'
        $h | Should -Not -Match 'Office 365'
    }
    It '-RiskLevel high yalnizca high girisleri dondurur' {
        $h = (Get-Run '12-high').Html
        $h | Should -Match 'Azure Portal'
        $h | Should -Not -Match 'Exchange Online'
    }
    It 'P2 olmayan tenant (hidden): exit 1, rapor yok' {
        $r = Get-Run '12-hidden'
        $r.Exit | Should -Be 1 -Because (Format-Run $r)
        $r.Files | Should -Be 0
    }
}

Describe '10 Teams callRecords (yalnizca app-only)' -Tag 'Contract' {
    It 'delegated oturumda acik hatayla durur' {
        $r = Get-Run '10-delegated'
        $r.Exit | Should -Be 1 -Because (Format-Run $r)
        $r.Files | Should -Be 0
    }
    It 'app-only oturumda rapor uretir (60 gun 30 gune kirpilir)' {
        $r = Get-Run '10-apponly'
        $r.Exit | Should -Be 0 -Because (Format-Run $r)
        $r.Files | Should -BeGreaterOrEqual 2
    }
}

Describe '55 Compliance Manager (varsayilan devre disi)' -Tag 'Contract' {
    It 'varsayilan olarak exit 1 ile durur' {
        $r = Get-Run '55-default'
        $r.Exit | Should -Be 1 -Because (Format-Run $r)
        $r.Files | Should -Be 0
    }
    It '-Experimental ile rapor uretir' {
        $r = Get-Run '55-experimental'
        $r.Exit | Should -Be 0 -Because (Format-Run $r)
        $r.Files | Should -BeGreaterOrEqual 2
    }
}

Describe '56 Viva Insights (kisi bazli metrik yok)' -Tag 'Contract' {
    It '-IncludeWellbeingMetrics verilse de rapor uretir' {
        $r = Get-Run '56-wellbeing'
        $r.Exit | Should -Be 0 -Because (Format-Run $r)
        $r.Files | Should -BeGreaterOrEqual 2
    }
    It 'kisi bazli tukenmislik / iyilik kolonu icermez' {
        $h = (Get-Run '56-wellbeing').Html
        $h | Should -Not -Match 'Tükenmişlik riski'
        $h | Should -Not -Match 'İyilik puanı'
    }
}

Describe '11 MFA durumu' -Tag 'Contract' {
    It 'StrictMode altinda rapor uretir' {
        $r = Get-Run '11'
        $r.Exit | Should -Be 0 -Because (Format-Run $r)
        $r.Files | Should -BeGreaterOrEqual 2
    }
}

Describe '03 Dis yonlendirme siniflandirmasi' -Tag 'Contract' {
    It 'rapor uretir' {
        $r = Get-Run '03-cases'
        $r.Exit | Should -Be 0 -Because (Format-Run $r)
    }
    It '<Mailbox> -> <Risk> (<Neden>)' -TestCases @(
        @{ Mailbox = 'taklit@contoso.com'; Risk = 'High'; Neden = 'kotucontoso.com taklit alan adi' }
        @{ Mailbox = 'kisi@contoso.com'; Risk = 'High'; Neden = 'ForwardingAddress -> dis MailContact' }
        @{ Mailbox = 'iki@contoso.com'; Risk = 'Internal'; Neden = 'ikinci kabul edilen alan adi' }
        @{ Mailbox = 'hata@contoso.com'; Risk = 'Unknown'; Neden = 'Get-InboxRule hata verdi' }
        @{ Mailbox = 'ex@contoso.com'; Risk = 'High'; Neden = '[EX:] -> dis kontak' }
        @{ Mailbox = 'ic@contoso.com'; Risk = 'Internal'; Neden = 'ic adres' }
        @{ Mailbox = 'ayse@contoso.com'; Risk = 'High'; Neden = 'dis adres' }
    ) {
        param($Mailbox, $Risk)
        $row = Find-M365Row (Get-Run '03-cases') $Mailbox
        $row | Should -Not -BeNullOrEmpty -Because "$Mailbox satiri raporda olmali"
        $row[-1] | Should -Be $Risk
    }
}
