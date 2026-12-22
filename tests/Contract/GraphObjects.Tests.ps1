#requires -Version 5.1
# Graph SDK nesnelerinin gercek davranisi (D-033):
#  - $select verilmezse kullanicinin yalnizca temel alanlari doner (Learn: user-list)
#  - ic ice nesneler hic $null olmaz; "ayarli mi" sorusu IsEnabled ile yanitlanir
#  - onPremisesProvisioningError alanlari: category, propertyCausingError, value

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = '15'; Script = '15' }
        @{ Id = '40'; Script = '40'; ArgText = '-IncludeGuestUsers -DetailedOutput' }
        @{ Id = '05'; Script = '05'; MockEnv = @{ M365_MOCK_EDGE_CASES = '1' } }
        @{ Id = '05-hepsi'; Script = '05'; ArgText = '-IncludeSecurityGroups'; MockEnv = @{ M365_MOCK_EDGE_CASES = '1' } }
        @{ Id = '69'; Script = '69'; MockEnv = @{ M365_MOCK_EDGE_CASES = '1' } }
        @{ Id = '13'; Script = '13'; ArgText = '-IncludeGroupMemberships' }
        @{ Id = '34'; Script = '34' }
        @{ Id = '33'; Script = '33' }
        @{ Id = '53'; Script = '53' }
        @{ Id = '70'; Script = '70' }
        @{ Id = '70-okunamadi'; Script = '70'; MockEnv = @{ M365_MOCK_ITEM_READ_FAIL = 'mobileApps/assignments' } }
        @{ Id = '54'; Script = '54' }
        @{ Id = '54-hata'; Script = '54'; MockEnv = @{ M365_MOCK_EDGE_CASES = '1' } }
        @{ Id = '54-yalniz'; Script = '54'; ArgText = '-ErrorsOnly'; MockEnv = @{ M365_MOCK_EDGE_CASES = '1' } }
        @{ Id = '54-okunamadi'; Script = '54'; MockEnv = @{ M365_MOCK_ITEM_READ_FAIL = 'Get-MgGroup' } }
    )
    function script:Text([string]$Id) { [System.Net.WebUtility]::HtmlDecode($script:R[$Id].Html) }
    function script:Row([string]$Id, [string]$RowText) {
        $row = @($script:R[$Id].Rows) | Where-Object { ($_ -join '|') -like "*$RowText*" } | Select-Object -First 1
        if (-not $row) { throw "$Id : satir yok: $RowText" }
        return ($row -join '|')
    }
}

Describe '15: kosullu erisim denetimleri' -Tag 'Contract' {
    It 'ayarlanmamis oturum denetimini var gibi gostermez' {
        $script:R['15'].Exit | Should -Be 0 -Because $script:R['15'].StdErr
        Row '15' 'Yöneticiler için MFA' | Should -Not -Match 'Sign-in Frequency|Persistent Browser|Cloud App Security|App Enforced'
        Text '15' | Should -Not -Match 'Cloud App Security|App Enforced'
    }
    It 'ayarli oturum denetimini degeriyle gosterir' {
        $row = Row '15' 'Rapor modu ilkesi'
        $row | Should -Match 'Sign-in Frequency \(4 hours\)'
        $row | Should -Match 'Persistent Browser \(never\)'
    }
    It 'kimlik dogrulama gucu ve kullanim kosullarini erisim denetimi sayar' {
        $row = Row '15' 'Eski ilke'
        $row | Should -Match 'Authentication strength: Phishing-resistant MFA'
        $row | Should -Match 'Terms of use: tou-1'
    }
    It 'konuk kapsamini ve konum/platform istisnalarini gosterir' {
        Row '15' 'Rapor modu ilkesi' | Should -Match 'Guests/external: b2bCollaborationGuest'
        foreach ($label in 'Hariç platformlar', 'Dahil konumlar', 'Hariç konumlar') { Text '15' | Should -Match $label }
    }
}

Describe '40: konuk ayrintilari' -Tag 'Contract' {
    It 'hesap durumunu Graph''tan ister' {
        $script:R['40'].Exit | Should -Be 0 -Because $script:R['40'].StdErr
        Row '40' 'partner_example' | Should -Match 'Evet|True'
    }
    It 'okunmayan son oturumu "Never" diye yazmaz' {
        Text '40' | Should -Not -Match 'Last Sign-In: Never'
        Text '40' | Should -Match '13 numaralı rapor'
    }
}

Describe '05, 69: grup turu groupTypes ile belirlenir' -Tag 'Contract' {
    It '05 varsayilanda yalnizca Microsoft 365 gruplarini, guvenlik ozellikli olani da listeler' {
        $script:R['05'].Exit | Should -Be 0 -Because $script:R['05'].StdErr
        Row '05' 'Proje Ekibi' | Should -Match '\|Microsoft 365\|'
        Text '05' | Should -Not -Match 'Duyuru Listesi'
    }
    It '05 -IncludeSecurityGroups dagitim listesini dogru adlandirir' {
        Row '05-hepsi' 'Duyuru Listesi' | Should -Match '\|Distribution\|'
        Row '05-hepsi' 'BT Güvenlik' | Should -Match '\|Security\|'
    }
    It '69 dagitim listesini Microsoft 365 grubu saymaz' {
        $script:R['69'].Exit | Should -Be 0 -Because $script:R['69'].StdErr
        Row '69' 'Duyuru Listesi' | Should -Match '\|Dağıtım\|'
        Row '69' 'Proje Ekibi' | Should -Match '\|Microsoft 365\|'
    }
}

Describe '13: konugun gruplari' -Tag 'Contract' {
    It 'grup adini AdditionalProperties icinden okur, dizin rolunu grup saymaz' {
        $script:R['13'].Exit | Should -Be 0 -Because $script:R['13'].StdErr
        Text '13' | Should -Match 'Satış Ekibi'
        Text '13' | Should -Not -Match 'Rapor Okuyucusu'
    }
}

Describe '34: uygulanan kosullu erisim' -Tag 'Contract' {
    It 'notApplied sonucunu "uygulanan" saymaz ama satirda gosterir' {
        Text '34' | Should -Match '(?s)<dt>KA ilkesi uygulanan</dt>\s*<dd>1<'
        Row '34' 'mehmet@contoso.com' | Should -Match 'Rapor modu ilkesi \(notApplied\)'
    }
}

Describe '33: Windows ilkeleri yalnizca beta' -Tag 'Contract' {
    It 'iOS ve Android ilkeleri yine raporlanir, Windows "Okunamadı" gorunur' {
        $script:R['33'].Exit | Should -Be 0 -Because $script:R['33'].StdErr
        Row '33' 'iOS Kurumsal MAM' | Should -Match 'iOS'
        Row '33' 'Android Kurumsal MAM' | Should -Match 'Android'
        Row '33' 'yalnızca Graph beta' | Should -Match 'Windows'
    }
}

Describe '53: cozulen olay isResolved ile belirlenir' -Tag 'Contract' {
    It 'inceleme raporu yayimlanmis olayi aktif saymaz' {
        Text '53' | Should -Match '(?s)<dt>Aktif</dt>\s*<dd>1<'
    }
}

Describe '70: uygulama atamalari' -Tag 'Contract' {
    It 'atamayi assignments ucundan okur' {
        $script:R['70'].Exit | Should -Be 0 -Because $script:R['70'].StdErr
        Text '70' | Should -Match '(?s)<dt>Atanmış</dt>\s*<dd>2<'
        Text '70' | Should -Match '(?s)<dt>Atanmamış</dt>\s*<dd>1<'
    }
    It 'okunamayan atamayi "atanmamis" saymaz' {
        Row '70-okunamadi' 'Kurumsal VPN' | Should -Match 'Okunamadı'
        Text '70-okunamadi' | Should -Match '(?s)<dt>Atanmamış</dt>\s*<dd>0<'
        Text '70-okunamadi' | Should -Match 'Okunamayan kaynak'
    }
}

Describe '54: esitleme hatalari' -Tag 'Contract' {
    It 'esitleme alanlarini doldurur' {
        $script:R['54'].Exit | Should -Be 0 -Because $script:R['54'].StdErr
        Row '54' 'ayse@contoso.com' | Should -Match 'contoso\.local'
    }
    It 'hatayi -DaysBack disinda kalsa da gosterir (<_>)' -ForEach @('54-hata', '54-yalniz') {
        $script:R[$_].Exit | Should -Be 0 -Because $script:R[$_].StdErr
        Row $_ 'zeynep@contoso.com' | Should -Match 'PropertyConflict - ProxyAddresses: SMTP:zeynep@contoso\.com'
    }
    It 'hatali grubu -IncludeSyncDetails olmadan da gosterir' {
        Row '54-hata' 'BT Güvenlik' | Should -Match 'PropertyConflict'
        Text '54-hata' | Should -Not -Match 'Satış Ekibi'
    }
    It 'okunamayan grupta "Hatali 0" demez' {
        Text '54-okunamadi' | Should -Match '(?s)<dt>Hatalı</dt>\s*<dd>[^0-9]*Okunamadı'
    }
}
