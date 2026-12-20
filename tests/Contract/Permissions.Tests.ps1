#requires -Version 5.1
# Faz 5.2 (IP-12): izin daraltmasiyla birlikte duzeltilen alan okumasi, gercek rapor scriptiyle.
# 34, kosullu erisim sonucunu SDK'daki AppliedConditionalAccessPolicies alanindan okur.
# Eski kod var olmayan ConditionalAccessPolicies alanini okuyordu (gercek SDK nesnesinde StrictMode hatasi).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '34'; Script = '34' }
        @{ Id = '01-app'; Script = '01'; MockEnv = @{ M365_GRAPH_CLIENT_ID = 'aaaaaaaa-1111-2222-3333-444444444444'; M365_GRAPH_TENANT_ID = 'contoso.onmicrosoft.com' } }
        @{ Id = '01-badapp'; Script = '01'; MockEnv = @{ M365_GRAPH_CLIENT_ID = 'benim-uygulamam' } }
        @{ Id = '40'; Script = '40' }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
}

Describe 'Graph izinleri (IP-12): rapor scripti' -Tag 'Contract' {
    It '34 uygulanan kosullu erisim ilkesinin adini ve sonucunu raporlar' {
        $script:R['34'].Exit | Should -Be 0 -Because $script:R['34'].StdErr
        Get-Text '34' | Should -Match 'Yöneticiler için MFA \(success\)'
    }
    It 'M365_GRAPH_CLIENT_ID ile rapor uretilir' {
        $script:R['01-app'].Exit | Should -Be 0 -Because $script:R['01-app'].StdErr
        $script:R['01-app'].Files | Should -BeGreaterThan 0
    }
    It 'gecersiz M365_GRAPH_CLIENT_ID ile script 1 ile durur ve rapor uretmez' {
        $script:R['01-badapp'].Exit | Should -Be 1
        $script:R['01-badapp'].Files | Should -Be 0
    }
}

Describe '40 dis kimlikler ilkesi (Faz 5.2b): yalnizca beta, okunmaz' -Tag 'Contract' {
    It '40 calisir; ayrilma ayari uydurulmaz, okunamadi olarak raporlanir' {
        $script:R['40'].Exit | Should -Be 0 -Because $script:R['40'].StdErr
        $html = Get-Text '40'
        $html | Should -Match 'Dış kullanıcıların kiracıdan ayrılması'
        $html | Should -Match 'Okunamadı \(yalnızca Graph beta\)'
        $html | Should -Match 'externalIdentitiesPolicy\) yalnızca Graph beta'
        $html | Should -Not -Match 'Allow External Identities'
    }
}
