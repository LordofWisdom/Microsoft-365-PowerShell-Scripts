#requires -Version 5.1
# Exchange / Purview raporlari: mock nesneler Learn'deki alan ve parametre adlarini kullanir (16, 17, 26, 35, 36, 37, 39, 61).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $q = @{ M365_MOCK_QUARANTINE_TYPES = '1' }
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '16'; Script = '16' }
        @{ Id = '17'; Script = '17'; MockEnv = $q }
        @{ Id = '17-phish'; Script = '17'; MockEnv = $q; ArgText = '-ThreatType Phish' }
        @{ Id = '35'; Script = '35' }
        @{ Id = '35-spo'; Script = '35'; ArgText = '-Workload SharePoint' }
        @{ Id = '36'; Script = '36' }
        @{ Id = '37'; Script = '37' }
        @{ Id = '39'; Script = '39'; ArgText = '-ShowJournalingRules' }
        @{ Id = '61'; Script = '61' }
        @{ Id = '44'; Script = '44'; ArgText = '-IncludeAssignments' }
        @{ Id = '39-unread'; Script = '39'; ArgText = '-ShowJournalingRules'; MockEnv = @{ M365_MOCK_ITEM_READ_FAIL = 'Get-JournalRule' } }
        @{ Id = '27'; Script = '27' }
        @{ Id = '48'; Script = '48' }
        @{ Id = '26'; Script = '26'; ArgText = '-RecipientAddress yok@contoso.com' }
    )
    function script:Get-Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
    function script:Get-Row([string]$Id, [string]$Contains) { @([regex]::Matches((Get-Text $Id), '(?s)<tr>.*?</tr>') | ForEach-Object Value | Where-Object { $_ -match [regex]::Escape($Contains) })[0] }
}

Describe 'Exchange ve Purview nesneleri' -Tag 'Contract' {
    It '<_> rapor uretir' -ForEach '16', '17', '17-phish', '35', '35-spo', '36', '37', '39', '61', '26', '27', '48' {
        $script:R[$_].Exit | Should -Be 0 -Because $script:R[$_].StdErr
        Get-Text $_ | Should -Not -Match 'Okunamayan kaynak'
    }
    It '16: CC eylemi ve kural metni gorunur' {
        $row = Get-Row '16' 'İmza ekle'
        $row | Should -Match 'CC: disari@example\.com'
        $row | Should -Match 'Take the following actions'
    }
    It '17: her karantina nedeni taninir, "Unknown" kalmaz' {
        $t = Get-Text '17'
        $t | Should -Not -Match '>Unknown<'
        foreach ($s in 'Bulk', 'Blocked File Type', 'Mail Flow Rule', 'DLP', 'Malware (SharePoint/OneDrive/Teams)', 'High Confidence Phish') { $t | Should -Match ([regex]::Escape($s)) }
    }
    It '17: -ThreatType Phish yuksek guvenli kimlik avini da kapsar' {
        $t = Get-Text '17-phish'
        $t | Should -Match 'HighConfPhish@example\.org'
        $t | Should -Match '"?Phish@example\.org'
        $t | Should -Not -Match 'bad@example\.net|TransportRule@example\.org'
    }
    It '35: konumlar -DistributionDetail ile okunur; Microsoft 365 Groups gorunur' {
        Get-Row '35' 'Kurumsal Saklama' | Should -Match 'Exchange, SharePoint, OneDrive, Microsoft 365 Groups'
    }
    It '35: -Workload filtresi dogru ilkeyi birakir' {
        Get-Text '35-spo' | Should -Match 'Kurumsal Saklama'
        Get-Text '35-spo' | Should -Not -Match 'Teams Saklama'
    }
    It '36: eDiscovery Premium davalari da listelenir' { Get-Text '36' | Should -Match 'Premium-2026-02' }
    It '37: sifreleme LabelActions icinden okunur; disabled=true olan eylem kapali sayilir' {
        ([regex]::Matches((Get-Row '37' 'label-1'), '>Evet<')).Count | Should -Be 3   # yayinlandi, sifreleme, isaretleme
        ([regex]::Matches((Get-Row '37' 'label-2'), '>Evet<')).Count | Should -Be 1   # yalnizca yayinlandi
    }
    It '<_>: oncelik ve kapsam ilkeye bagli kuraldan okunur' -ForEach '61', '26' {
        $row = Get-Row $_ 'Default SafeLinks'
        $row | Should -Match 'Etki alanı: contoso\.com; Hariç alıcı: istisna@contoso\.com'
        $row | Should -Match '>Enabled<'
        Get-Row $_ 'Default SafeAttachments' | Should -Match '>Disabled<'
        Get-Text $_ | Should -Match 'Varsayılan \(başka ilkenin'
        Get-Text $_ | Should -Not -Match 'Policy Active'
    }
    It '27: hassas bilgi turleri hashtable ve gruplu bicimden okunur; Endpoint konumu gorunur' {
        Get-Row '27' 'Müşteri Verisi Koruması' | Should -Match 'Kredi Kartı Numarası; Türkiye Kimlik Numarası'
        $row = Get-Row '27' 'Test DLP'
        $row | Should -Match '>Hassas Bilgi<'
        $row | Should -Match 'Teams, Endpoint'
    }
    It '27: ilkeyi son degistiren LastModifiedBy alanindan okunur' {
        Get-Row '27' 'Müşteri Verisi Koruması' | Should -Match 'admin@contoso\.com</td>\s*<td[^>]*>degistiren@contoso\.com'
    }
    It '48: atanan ve engellenen segmentler Learn alan adlarindan okunur' {
        Get-Row '48' 'Satış - Araştırma' | Should -Match '>Satış</td>\s*<td[^>]*>Araştırma<'
    }
    It 'okunamayan veri yuzunden rapor cikmazsa script 1 ile biter (39)' {
        $script:R['39-unread'].Exit | Should -Be 1
        $script:R['39-unread'].Html | Should -BeNullOrEmpty
    }
    It '44: profil turu ve atama hedefi SDK nesnesinin AdditionalProperties sozlugunden okunur' {
        Get-Text '44' | Should -Not -Match '>unknown<'
        Get-Text '44' | Should -Match '>allDevicesAssignmentTarget<'
        Get-Text '44' | Should -Match '>grp-mobil<'
    }
    It '61: Safe Links etkinligi ve RejectDirectSend dogru kaynaktan okunur' {
        Get-Row '61' 'Default SafeLinks' | Should -Match '>Evet<'
        Get-Row '61' 'RejectDirectSend' | Should -Match 'Kuruluş yapılandırması'
    }
}
