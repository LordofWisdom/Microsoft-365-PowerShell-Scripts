#requires -Version 5.1
# IP-17 (app-only oturum) ve Entra raporlarindaki lisans / risk ilkesi duzeltmeleri, gercek rapor scriptleriyle.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $cert = @{ M365_GRAPH_CLIENT_ID = 'aaaaaaaa-1111-2222-3333-444444444444'; M365_GRAPH_TENANT_ID = 'contoso.onmicrosoft.com'; M365_GRAPH_CERT_THUMBPRINT = 'A1B2C3D4E5F60718293A4B5C6D7E8F9001122334'; M365_MOCK_APPROLES = 'User.Read.All,LicenseAssignment.Read.All' }
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '01-cert'; Script = '01'; MockEnv = $cert }
        @{ Id = '75-cert'; Script = '75'; MockEnv = $cert }
        @{ Id = '01-badcert'; Script = '01'; MockEnv = @{ M365_GRAPH_CERT_THUMBPRINT = 'A1B2' } }
        @{ Id = '10-mi'; Script = '10'; MockEnv = @{ M365_GRAPH_MANAGED_IDENTITY = '1' } }
        @{ Id = '01-unknown'; Script = '01'; MockEnv = @{ M365_MOCK_SINGLE_SKU = '1' } }
        @{ Id = '22-cost'; Script = '22'; ArgText = '-ShowCostEstimates' }
        @{ Id = '41-pol'; Script = '41'; ArgText = '-ShowPolicies' }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
}

Describe 'App-only Graph oturumu (IP-17)' -Tag 'Contract' {
    It 'sertifika ayariyla 01 rapor uretir; ust bilgide uygulama kimligi yazar' {
        $script:R['01-cert'].Exit | Should -Be 0 -Because $script:R['01-cert'].StdErr
        Get-Text '01-cert' | Should -Match 'Uygulama: aaaaaaaa-1111-2222-3333-444444444444'
    }
    It 'uygulamada olmayan izin konsolda uyarilir, rapor yine uretilir' {
        $script:R['75-cert'].Exit | Should -Be 0 -Because $script:R['75-cert'].StdErr
        $script:R['75-cert'].StdOut | Should -Match 'UYARI.*AuditLog\.Read\.All'
    }
    It 'gecersiz parmak iziyle 1 ile durur, rapor uretmez' {
        $script:R['01-badcert'].Exit | Should -Be 1
        $script:R['01-badcert'].Files | Should -Be 0
    }
    It '10 yonetilen kimlikle app-only oturumu kendisi acar' {
        $script:R['10-mi'].Exit | Should -Be 0 -Because $script:R['10-mi'].StdErr
        $script:R['10-mi'].Files | Should -BeGreaterThan 0
    }
}

Describe 'Lisans ve risk ilkesi duzeltmeleri' -Tag 'Contract' {
    It '01 kiraci SKU listesinde olmayan atamayi dusurmez' {
        $script:R['01-unknown'].Exit | Should -Be 0 -Because $script:R['01-unknown'].StdErr
        Get-Text '01-unknown' | Should -Match 'Bilinmeyen lisans'
    }
    It '22 maliyetin dogrulanmamis tahmin oldugunu yazar' {
        Get-Text '22-cost' | Should -Match 'güncel fiyatları ve sözleşmenizdeki fiyatla karşılaştırılmamıştır'
    }
    It '41 risk ilkesini adindan degil kosulundan bulur' {
        $script:R['41-pol'].Exit | Should -Be 0 -Because $script:R['41-pol'].StdErr
        $text = Get-Text '41-pol'
        $text | Should -Match 'Yüksek kullanıcı riski'
        $text | Should -Match 'User Risk Policy'
        $text | Should -Not -Match 'Yöneticiler için MFA'
    }
}
