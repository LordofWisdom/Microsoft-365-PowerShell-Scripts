#requires -Version 5.1
# Faz 5.3 (IP-21 / SA-11): girdi dogrulama ve filtre kacisi, gercek rapor scriptleriyle.
# Mock'lar, gercek hizmet gibi, kapanmamis tek tirnakli filtreyi reddeder (Learn: kacissiz ' sozdizimi hatasidir).
# Get-SPOSite mock'u Learn'deki kurali uygular: Template baska bir ozellikle birlestirilemez.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '02-quote'; Script = '02'; ArgText = "-Department `"O'Neil`"" }
        @{ Id = '05-quote'; Script = '05'; ArgText = "-GroupDisplayName `"Ali'nin Ekibi`"" }
        @{ Id = '14-quote'; Script = '14'; ArgText = "-RoleName `"Ali's Role`"" }
        @{ Id = '03-quote'; Script = '03'; ArgText = "-UserPrincipalName `"o'brien@contoso.com`"" }
        @{ Id = '04-quote'; Script = '04'; ArgText = "-UserPrincipalName `"o'brien@contoso.com`"" }
        @{ Id = '23-quote'; Script = '23'; ArgText = "-UserPrincipalName `"o'brien@contoso.com`"" }
        @{ Id = '34-quote'; Script = '34'; ArgText = "-UserPrincipalName `"o'brien@contoso.com`"" }
        @{ Id = '12-quote'; Script = '12'; ArgText = "-UserPrincipalName `"o'brien@contoso.com`"" }
        @{ Id = '04-bad'; Script = '04'; ArgText = '-UserPrincipalName ayse' }
        @{ Id = '06-bad'; Script = '06'; ArgText = '-UserPrincipalName ayse@contoso' }
        @{ Id = '23-bad'; Script = '23'; ArgText = "-UserPrincipalName `"x' -or Name -like '*`"" }
        @{ Id = '34-bad'; Script = '34'; ArgText = '-UserPrincipalName "ayse @contoso.com"' }
        @{ Id = '06-upn'; Script = '06'; ArgText = '-UserPrincipalName ayse@contoso.com' }
        @{ Id = '06-other'; Script = '06'; ArgText = '-UserPrincipalName mehmet@contoso.com' }
        @{ Id = '53-zero'; Script = '53'; ArgText = '-DaysBack 0' }
        @{ Id = '52-neg'; Script = '52'; ArgText = '-ExpiringInDays -5' }
        @{ Id = '13-zero'; Script = '13'; ArgText = '-InactiveDays 0' }
        @{ Id = '52-zero'; Script = '52'; ArgText = '-ExpiringInDays 0' }
    )
}

Describe 'Filtre kacisi (Faz 5.3): tek tirnak iceren deger sorguyu bozmaz' -Tag 'Contract' {
    It '<Id> basariyla calisir' -ForEach @(
        @{ Id = '02-quote' }, @{ Id = '05-quote' }, @{ Id = '14-quote' }, @{ Id = '03-quote' },
        @{ Id = '04-quote' }, @{ Id = '23-quote' }, @{ Id = '34-quote' }, @{ Id = '12-quote' }
    ) {
        $script:R[$Id].StdErr | Should -Not -Match 'Unbalanced quotes'
        $script:R[$Id].Exit | Should -Be 0 -Because $script:R[$Id].StdErr
    }
}

Describe 'UPN dogrulama (Faz 5.3)' -Tag 'Contract' {
    It '<Id> gecersiz UPN ile rapor uretmeden 1 ile durur' -ForEach @(
        @{ Id = '04-bad' }, @{ Id = '06-bad' }, @{ Id = '23-bad' }, @{ Id = '34-bad' }
    ) {
        $script:R[$Id].Exit | Should -Be 1
        $script:R[$Id].Files | Should -Be 0
    }
}

Describe '06 OneDrive: sahip istemcide suzulur (Faz 5.3)' -Tag 'Contract' {
    It 'verilen kullanicinin OneDrive''ini raporlar' {
        $script:R['06-upn'].Exit | Should -Be 0 -Because $script:R['06-upn'].StdErr
        [System.Net.WebUtility]::HtmlDecode($script:R['06-upn'].Html) | Should -Match 'personal/ayse_contoso_com'
    }
    It 'OneDrive''i olmayan kullanici icin baska kullanicinin alanini gostermez' {
        $script:R['06-other'].Exit | Should -Be 0 -Because $script:R['06-other'].StdErr
        $script:R['06-other'].Html | Should -Not -Match 'personal/ayse_contoso_com'
    }
}

Describe 'Gun parametresi siniri (Faz 5.3)' -Tag 'Contract' {
    It '<Id> gecersiz gun degeriyle rapor uretmez ve parametreyi bildirir' -ForEach @(
        @{ Id = '53-zero'; Param = 'DaysBack' }, @{ Id = '52-neg'; Param = 'ExpiringInDays' }, @{ Id = '13-zero'; Param = 'InactiveDays' }
    ) {
        $script:R[$Id].Files | Should -Be 0
        $script:R[$Id].StdErr | Should -Match $Param
    }
    It '52 -ExpiringInDays 0 gecerlidir (yalnizca suresi dolmuslar)' {
        $script:R['52-zero'].Exit | Should -Be 0 -Because $script:R['52-zero'].StdErr
        $script:R['52-zero'].Files | Should -BeGreaterThan 0
    }
}
