#requires -Version 5.1
# Faz 4.4 (IP-10): beta -> v1.0 gecisleri, 08 saklama suresi, 10 participants_v2.
# Mock v1.0 semasini taklit eder: $expand olmadan iliski gelmez, Prefer basligi olmadan
# sentinel sonrasi enum uyeleri 'unknownFutureValue' doner, kullanimdan kalkan callRecord
# alanlari (organizer, participants) bos doner. Kaynaklar: Microsoft Learn (Graph v1.0).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '47'; Script = '47' }
        @{ Id = '71'; Script = '71' }
        @{ Id = '49'; Script = '49' }
        @{ Id = '59'; Script = '59' }
        @{ Id = '59-enabled'; Script = '59'; ArgText = '-EnabledOnly' }
        @{ Id = '63'; Script = '63' }
        @{ Id = '67'; Script = '67' }
        @{ Id = '67-cancelled'; Script = '67'; ArgText = '-Status cancelled' }
        @{ Id = '68'; Script = '68'; ArgText = '-IncludeHidden' }
        @{ Id = '10'; Script = '10'; MockEnv = @{ M365_MOCK_APPONLY = '1' } }
        @{ Id = '10-ext'; Script = '10'; ArgText = '-ExternalParticipantsOnly'; MockEnv = @{ M365_MOCK_APPONLY = '1' } }
        @{ Id = '10-fail'; Script = '10'; MockEnv = @{ M365_MOCK_APPONLY = '1'; M365_MOCK_CALL_PARTICIPANTS_FAIL = '1' } }
        @{ Id = '08-old'; Script = '08'; ArgText = '-StartDate (Get-Date).AddDays(-200)' }
    )
    function script:Get-Row([string]$Id, [string]$Pattern) { @($script:R[$Id].Rows | Select-Object -Skip 1 | Where-Object { ($_ -join '|') -match $Pattern }) }
    function script:Get-DataRowCount([string]$Id) { @($script:R[$Id].Rows | Select-Object -Skip 1).Count }
    function script:Get-Header([string]$Id) { (@($script:R[$Id].Rows)[0]) -join '|' }
}

Describe '47 Insider Risk: v1.0 alerts_v2, detectionSource + Prefer basligi' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['47'].Exit | Should -Be 0 -Because $script:R['47'].StdErr }
    It 'IRM uyarilari gelir (Prefer basligi olmadan detectionSource unknownFutureValue olurdu)' {
        Get-DataRowCount '47' | Should -Be 2
        @(Get-Row '47' 'alert-1').Count | Should -Be 1
        @(Get-Row '47' 'alert-3').Count | Should -Be 1
    }
    It 'DLP ve Defender for Endpoint uyarilari insider raporuna girmez' {
        @(Get-Row '47' 'alert-4|alert-5').Count | Should -Be 0
    }
    It 'tespit kaynagi microsoftInsiderRiskManagement gorunur' {
        @(Get-Row '47' '\|microsoftInsiderRiskManagement\|').Count | Should -Be 2
    }
}

Describe '71 Cloud Apps: v1.0, serviceSource sunucu filtresi' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['71'].Exit | Should -Be 0 -Because $script:R['71'].StdErr }
    It 'yalnizca microsoftDefenderForCloudApps uyarisi gelir' {
        Get-DataRowCount '71' | Should -Be 1
        @(Get-Row '71' 'alert-2').Count | Should -Be 1
    }
}

Describe '49 PIM: v1.0 schedule instance, $expand=principal' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['49'].Exit | Should -Be 0 -Because $script:R['49'].StdErr }
    It 'principal adlari dolu (onceden $expand yoktu; v1.0 principal dondurmez)' {
        @(Get-Row '49' '^Admin\|admin@contoso\.com\|user\|Global Administrator').Count | Should -Be 1
        @(Get-Row '49' '\|group\|User Administrator\|Eligible').Count | Should -Be 1
    }
    It 'etkinlestirilmis aktif atama Activated olarak gorunur' {
        @(Get-Row '49' 'Exchange Administrator\|Active\|Direct\|Activated').Count | Should -Be 1
    }
    It "v1.0'da olmayan 'status' sutunu yok" {
        Get-Header '49' | Should -Not -Match '\|Durum\|'
    }
}

Describe '59 Yedekleme: v1.0 protectionPolicies' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['59'].Exit | Should -Be 0 -Because $script:R['59'].StdErr }
    It 'is yuku @odata.type ile ayrilir' {
        @(Get-Row '59' '^Exchange Online\|').Count | Should -Be 1
        @(Get-Row '59' '^SharePoint Online\|').Count | Should -Be 1
        @(Get-Row '59' '^OneDrive for Business\|').Count | Should -Be 1
    }
    It 'saklama retentionSettings (interval -> period) kaynagindan okunur' {
        @(Get-Row '59' '^Exchange Online\|.*R/P1W -> P1Y').Count | Should -Be 1
    }
    It 'olusturan uygulama ise uygulama adi yazilir' {
        @(Get-Row '59' '^SharePoint Online\|.*Microsoft Enhanced Restore').Count | Should -Be 1
    }
    It '-EnabledOnly activeWithErrors ilkeyi tutar, inactive ilkeyi eler' {
        $script:R['59-enabled'].Exit | Should -Be 0 -Because $script:R['59-enabled'].StdErr
        Get-DataRowCount '59-enabled' | Should -Be 2
        @(Get-Row '59-enabled' '\|inactive\|').Count | Should -Be 0
    }
}

Describe '63 Erisim incelemeleri: v1.0 definitions' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['63'].Exit | Should -Be 0 -Because $script:R['63'].StdErr }
    It 'aciklama descriptionForAdmins alanindan okunur' {
        @(Get-Row '63' 'ar-1$').Count | Should -Be 1
        (@(Get-Row '63' 'ar-1$')[0] -join '|') | Should -Match 'konuk eri'
    }
    It 'liste yanitinda olmayan ornek sayisi sutunu yok' {
        Get-Header '63' | Should -Not -Match 'rnek say'
    }
}

Describe '67 Saldiri simulasyonu: v1.0 simulation' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['67'].Exit | Should -Be 0 -Because $script:R['67'].StdErr }
    It 'olusturan emailIdentity.displayName, yoksa email' {
        @(Get-Row '67' '\|Admin\|.*sim-1$').Count | Should -Be 1
        @(Get-Row '67' '\|admin@contoso\.com\|.*sim-3$').Count | Should -Be 1
    }
    It 'sentinel sonrasi teknik (oAuthConsentGrant) adiyla gelir' {
        @(Get-Row '67' '\|oAuthConsentGrant\|').Count | Should -Be 1
    }
    It "-Status cancelled geriye uyumlu: v1.0 'canceled' kaydini dondurur" {
        $script:R['67-cancelled'].Exit | Should -Be 0 -Because $script:R['67-cancelled'].StdErr
        Get-DataRowCount '67-cancelled' | Should -Be 1
        @(Get-Row '67-cancelled' '\|canceled\|').Count | Should -Be 1
    }
}

Describe '68 Erisim paketleri: v1.0, $expand=catalog' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['68'].Exit | Should -Be 0 -Because $script:R['68'].StdErr }
    It "katalog adi ve kimligi dolu (v1.0'da catalogId yok)" {
        @(Get-Row '68' '\|cat-1\|.*ap-1$').Count | Should -Be 1
        @(Get-Row '68' '\|cat-2\|.*ap-2$').Count | Should -Be 1
    }
}

Describe '10 Teams callRecords: organizer_v2 ve participants_v2' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['10'].Exit | Should -Be 0 -Because $script:R['10'].StdErr }
    It 'duzenleyici organizer_v2 den okunur (eski organizer bos)' {
        @(Get-Row '10' '^call-2\|peerToPeer\|Admin\|').Count | Should -Be 1
    }
    It 'katilimci ve harici katilimci sayisi participants_v2 den okunur (eski participants bos)' {
        $row = @(Get-Row '10' '^call-1\|')
        $row.Count | Should -Be 1
        $row[0][6] | Should -Be '3'
        $row[0][7] | Should -Be '1'
    }
    It '-ExternalParticipantsOnly yalnizca guest katilimli cagriyi dondurur' {
        $script:R['10-ext'].Exit | Should -Be 0 -Because $script:R['10-ext'].StdErr
        Get-DataRowCount '10-ext' | Should -Be 1
        @(Get-Row '10-ext' '^call-1\|').Count | Should -Be 1
    }
    It 'katilimcilari okunamayan kayit 0 degil bos gorunur ve okuma hatasi raporda' {
        $script:R['10-fail'].Exit | Should -Be 0 -Because $script:R['10-fail'].StdErr
        $row = @(Get-Row '10-fail' '^call-2\|')
        $row.Count | Should -Be 1
        $row[0][6] | Should -Be ''
        $row[0][7] | Should -Be ''
        $script:R['10-fail'].Html | Should -Match 'callRecords participants_v2'
    }
}

Describe '08 Denetim gunlugu: saklama suresi kirpilmaz' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['08-old'].Exit | Should -Be 0 -Because $script:R['08-old'].StdErr }
    It 'baslangic tarihi 90 gune kirpilmaz (onceden 90 gun once)' {
        $expected = (Get-Date).AddDays(-200).ToString('yyyy-MM-dd')
        $script:R['08-old'].Html | Should -Match ([regex]::Escape($expected))
    }
    It '180 gunden eski aralik icin saklama notu raporda' {
        $script:R['08-old'].Html | Should -Match 'Audit \(Standard\) kay'
    }
}
