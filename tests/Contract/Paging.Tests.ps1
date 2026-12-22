#requires -Version 5.1
# Faz 4.3 (IP-07): sayfalama. Sinir asildiginda sessiz kesinti olmamali.
# Mock'lar Learn'deki sinirlari uygular: SPO PageSize <= 50; karantina Page/PageSize 1..1000;
# Get-MessageTraceV2 10 gun / 5000 sonuc; denetim gunlugu ReturnLargeSet oturumu.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $p = @{ M365_MOCK_PAGING = '1' }
    $script:R = Invoke-M365MockScript -TimeoutSeconds 400 -Run @(
        @{ Id = '07'; Script = '07'; MockEnv = $p }
        @{ Id = '17'; Script = '17'; MockEnv = $p }
        @{ Id = '38-7d'; Script = '38'; MockEnv = $p }
        @{ Id = '38-21d'; Script = '38'; MockEnv = $p; ArgText = '-StartDate (Get-Date).AddDays(-21)' }
        @{ Id = '38-max'; Script = '38'; MockEnv = $p; ArgText = '-MaxResults 3000' }
        @{ Id = '24'; Script = '24'; MockEnv = @{ M365_MOCK_AUDIT_COUNT = '7000' } }
        @{ Id = '08-trunc'; Script = '08'; MockEnv = @{ M365_MOCK_AUDIT_COUNT = '1200'; M365_MOCK_AUDIT_REPORTED_TOTAL = '60000' }; ArgText = '-ResultSize 500' }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
    function script:Count-Rows([string]$Id, [string]$Pattern) { @($script:R[$Id].Rows | Where-Object { ($_ -join '|') -match $Pattern }).Count }
}

Describe '07 Get-SPOExternalUser: 50 kayitlik sayfalar' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['07'].Exit | Should -Be 0 -Because $script:R['07'].StdErr }
    It '120 harici kullanicinin hepsi raporda (onceden en fazla 50)' {
        Count-Rows '07' 'Doğrudan harici kullanıcı' | Should -Be 120
    }
}

Describe '17 Get-QuarantineMessage: -Page dongusu' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['17'].Exit | Should -Be 0 -Because $script:R['17'].StdErr }
    It '2300 iletinin hepsi raporda (onceden en fazla 1000)' {
        Count-Rows '17' '@example\.(com|net)' | Should -Be 2300
    }
}

Describe '38 Get-MessageTraceV2' -Tag 'Contract' {
    It '7 gun: 5000 sinirinin altinda tek sorgu, tum kayitlar' {
        $script:R['38-7d'].Exit | Should -Be 0 -Because $script:R['38-7d'].StdErr
        Count-Rows '38-7d' 'alici\d@contoso\.com' | Should -Be 4200
    }
    It '21 gun: 10 gunluk pencereler + StartingRecipientAddress ile 12000 kaydin hepsi (onceden Start-HistoricalSearch)' {
        $script:R['38-21d'].Exit | Should -Be 0 -Because $script:R['38-21d'].StdErr
        Count-Rows '38-21d' 'alici\d@contoso\.com' | Should -Be 12000
    }
    It '-MaxResults asilinca rapor eksik olarak isaretlenir' {
        $script:R['38-max'].Exit | Should -Be 0 -Because $script:R['38-max'].StdErr
        Get-Text '38-max' | Should -Match 'İleti izleme \(eksik sonuç\)'
    }
    It "zamanlarin UTC'den yerel saate cevrildigi notta yazar" {
        Get-Text '38-7d' | Should -Match 'zamanları UTC verir; raporda yerel saate çevrilir'
    }
}

Describe 'Denetim gunlugu: ReturnLargeSet oturumu (ortak katman)' -Tag 'Contract' {
    It '24: 7000 kaydin hepsi (onceden ilk 5000)' {
        $script:R['24'].Exit | Should -Be 0 -Because $script:R['24'].StdErr
        Count-Rows '24' 'dosya\d+\.docx' | Should -Be 7000
    }
    It '08: hizmetin bildirdigi toplam alinandan buyukse rapor eksik olarak isaretlenir' {
        $script:R['08-trunc'].Exit | Should -Be 0 -Because $script:R['08-trunc'].StdErr
        $t = Get-Text '08-trunc'
        $t | Should -Match 'Birleşik denetim günlüğü \(eksik sonuç\)'
        $t | Should -Match 'hizmetin bildirdiği toplam: 60000'
    }
}
