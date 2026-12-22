#requires -Version 5.1
# Teams nesnelerinin gercek sekli (D-035). Kaynak: MicrosoftTeams 8.1.0 turleri ve Learn (get-csonlineuser).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = '18'; Script = '18' }
        @{ Id = '43'; Script = '43' }
        @{ Id = '64'; Script = '64' }
        @{ Id = '64-magaza'; Script = '64'; ArgText = '-DistributionMethod store' }
    )
    function script:Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
    function script:Row([string]$Id, [string]$RowText) {
        $row = @($script:R[$Id].Rows) | Where-Object { ($_ -join '|') -like "*$RowText*" } | Select-Object -First 1
        if (-not $row) { throw "$Id : satir yok: $RowText" }
        return ($row -join '|')
    }
}

Describe 'Teams nesne alanlari' -Tag 'Contract' {
    It '43 numarayi, ilke adlarini ve nesne kimligini yazar' {
        $script:R['43'].Exit | Should -Be 0 -Because $script:R['43'].StdErr
        $row = Row '43' 'ayse@contoso.com'
        $row | Should -Match '\+901234567890 \(Primary\)\|TR-Yonlendirme\|\|TR-DialPlan\|11111111-2222-3333-4444-555555555551'
        $row | Should -Not -Match '@\{|Authority'
    }
    It '43 yalnizca numarasi olan kullaniciyi da listeler, sessiz kullaniciyi listelemez' {
        Row '43' 'mehmet@contoso.com' | Should -Match 'Private\)\|\|SadeceToplanti'
        { Row '43' 'admin@contoso.com|' } | Should -Throw
    }
    It '64 "global" uygulamayi magaza sayar' {
        Row '64-magaza' 'app-t2' | Should -Match 'store'
    }
    It '<Id> kaynagi olmayan sutunu gostermez' -ForEach @(
        @{ Id = '18'; Rx = '>Ekip yaşı|>Oluşturulma<' }
        @{ Id = '43'; Rx = '>Sesli mesaj<|>Arama planı<' }
        @{ Id = '64'; Rx = '>Sürüm<|>Ekleyen<' }
    ) {
        $script:R[$Id].Exit | Should -Be 0 -Because $script:R[$Id].StdErr
        Text $Id | Should -Not -Match $Rx
    }
}
