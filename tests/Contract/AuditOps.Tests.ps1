#requires -Version 5.1
# Faz 4.3b: denetim gunlugu islem adlari ve kayit turleri Learn ile uyumlu olmali.
# Mock, Operations / RecordType / ObjectIds filtrelerini sunucu gibi uygular; yanlis ad bos rapor verir.
# Kaynak: Learn "Audit log activities" (sondaki nokta dahil) ve Office 365 Management Activity API semasi.

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '21'; Script = '21' }
        @{ Id = '24'; Script = '24' }
        @{ Id = '24-site'; Script = '24'; ArgText = '-SiteUrl https://contoso.sharepoint.com/sites/satis' }
        @{ Id = '26'; Script = '26' }
        @{ Id = '26-links'; Script = '26'; ArgText = '-ProtectionType SafeLinks' }
        @{ Id = '26-rcpt'; Script = '26'; ArgText = '-RecipientAddress ayse@contoso.com' }
        @{ Id = '25'; Script = '25' }
        @{ Id = '25-exch'; Script = '25'; ArgText = '-Workload Exchange' }
        @{ Id = '25-teams'; Script = '25'; ArgText = '-Workload Teams' }
        @{ Id = '08-exch'; Script = '08'; ArgText = '-RecordType Exchange' }
        @{ Id = '08-aad'; Script = '08'; ArgText = '-RecordType AzureActiveDirectory' }
        @{ Id = '08-skype'; Script = '08'; ArgText = '-RecordType Skype' }
        @{ Id = '08-scc'; Script = '08'; ArgText = '-RecordType SecurityComplianceCenter' }
        @{ Id = '08-yammer'; Script = '08'; ArgText = '-RecordType Yammer' }
    )
    function script:Get-Row([string]$Id, [string]$Pattern) { @($script:R[$Id].Rows | Select-Object -Skip 1 | Where-Object { ($_ -join '|') -match $Pattern }) }
    function script:Get-DataRowCount([string]$Id) { @($script:R[$Id].Rows | Select-Object -Skip 1).Count }
}

Describe '21 lisans/rol degisiklikleri: Entra islem adlari' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['21'].Exit | Should -Be 0 -Because $script:R['21'].StdErr }
    It "'Change user license.' kaydi raporda" { @(Get-Row '21' 'Change user license\.').Count | Should -Be 1 }
    It "'Add member to role.' kaydi raporda" { @(Get-Row '21' 'Add member to role\.').Count | Should -Be 1 }
}

Describe '25 yonetici etkinlikleri: islem adlari, kayit turu, UserType (Faz 5.2c)' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['25'].Exit | Should -Be 0 -Because $script:R['25'].StdErr }
    It "Entra 'Update user.' kaydi (UserType 0) islem adiyla raporda" { @(Get-Row '25' 'Update user\.').Count | Should -Be 1 }
    It "listede olmayan Exchange yonetici cmdlet'i UserType 2 ile raporda" { @(Get-Row '25' 'Set-AdminAuditLogConfig').Count | Should -Be 1 }
    It 'yonetici olmayan kayitlar (UserType 0, listede yok) raporda degil' {
        @(Get-Row '25' 'MailboxLogin|FileAccessed|FileDeleted').Count | Should -Be 0
        Get-DataRowCount '25' | Should -Be 5
    }
    It '-Workload Exchange gecerli kayit turuyle (ExchangeAdmin) arar' {
        $script:R['25-exch'].Exit | Should -Be 0 -Because $script:R['25-exch'].StdErr
        Get-DataRowCount '25-exch' | Should -Be 2
        @(Get-Row '25-exch' 'Set-Mailbox').Count | Should -Be 1
    }
    It '-Workload Teams gecerli kayit turuyle (MicrosoftTeams) arar, hata vermez' {
        $script:R['25-teams'].Exit | Should -Be 0 -Because $script:R['25-teams'].StdErr
    }
}

Describe '08 -RecordType: AuditLogRecordType adlari (Faz 5.2d)' -Tag 'Contract' {
    It '-RecordType Exchange, ExchangeAdmin + ExchangeItem + ExchangeItemGroup ile ayri aranip birlestirilir' {
        $script:R['08-exch'].Exit | Should -Be 0 -Because $script:R['08-exch'].StdErr
        Get-DataRowCount '08-exch' | Should -Be 3
        @(Get-Row '08-exch' 'MailboxLogin').Count | Should -Be 1
        @(Get-Row '08-exch' 'Set-Mailbox').Count | Should -Be 1
        @(Get-Row '08-exch' 'FileAccessed|Change user license').Count | Should -Be 0
    }
    It '-RecordType AzureActiveDirectory yalnizca Entra kayitlarini dondurur' {
        $script:R['08-aad'].Exit | Should -Be 0 -Because $script:R['08-aad'].StdErr
        Get-DataRowCount '08-aad' | Should -Be 3
    }
    It '-RecordType Skype ve SecurityComplianceCenter gecerli turlerle arar, hata vermez' {
        $script:R['08-skype'].Exit | Should -Be 0 -Because $script:R['08-skype'].StdErr
        $script:R['08-scc'].Exit | Should -Be 0 -Because $script:R['08-scc'].StdErr
    }
    It '-RecordType Yammer (tur adi dogrulanamadi) acik hatayla durur, rapor uretmez' {
        $script:R['08-yammer'].Exit | Should -Be 1
        $script:R['08-yammer'].Files | Should -Be 0
    }
}

Describe '24 silinen dosyalar: SharePoint islem adlari ve site filtresi' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['24'].Exit | Should -Be 0 -Because $script:R['24'].StdErr }
    It 'FileDeletedFirstStageRecycleBin kaydi raporda' {
        @(Get-Row '24' 'FileDeletedFirstStageRecycleBin').Count | Should -Be 1
    }
    It '-SiteUrl yalnizca o sitenin kaydini dondurur (ObjectIds + /*)' {
        $script:R['24-site'].Exit | Should -Be 0 -Because $script:R['24-site'].StdErr
        Get-DataRowCount '24-site' | Should -Be 1
        @(Get-Row '24-site' 'sites/satis/').Count | Should -Be 1
    }
}

Describe '26 Defender: ThreatIntelligence kayit turleri' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['26'].Exit | Should -Be 0 -Because $script:R['26'].StdErr }
    It 'AntiPhish (ThreatIntelligence): alici, gonderen, karar ve teslim eylemi' {
        $row = @(Get-Row '26' '\|AntiPhish\|')
        $row.Count | Should -Be 1
        $t = $row[0] -join '|'
        $t | Should -Match 'ayse@contoso\.com'
        $t | Should -Match 'fatura@kotu\.example'
        $t | Should -Match '\|Phish\|'
        $t | Should -Match '\|Blocked\|'
    }
    It 'SafeLinks (ThreatIntelligenceUrl): URL ve URLClickAction adi' {
        $t = @(Get-Row '26' '\|SafeLinks\|.*kotu\.example/giris')[0] -join '|'
        $t | Should -Match 'mehmet@contoso\.com'
        $t | Should -Match '\|Blockpage\|'
    }
    It 'SafeAttachments (ThreatIntelligenceAtpContent): FileData ham icerik, SourceWorkload adi' {
        $t = @(Get-Row '26' '\|SafeAttachments\|.*zararli\.docm')[0] -join '|'
        $t | Should -Match 'zeynep@contoso\.com'
        $t | Should -Match '\|SharePoint Online\|'
    }
    It '-ProtectionType SafeLinks yalnizca URL olayini dondurur' {
        $script:R['26-links'].Exit | Should -Be 0 -Because $script:R['26-links'].StdErr
        Get-DataRowCount '26-links' | Should -Be 1
        @(Get-Row '26-links' '\|SafeLinks\|.*Blockpage').Count | Should -Be 1
    }
    It '-RecipientAddress istemci tarafinda alicilara uygulanir' {
        $script:R['26-rcpt'].Exit | Should -Be 0 -Because $script:R['26-rcpt'].StdErr
        Get-DataRowCount '26-rcpt' | Should -Be 1
        @(Get-Row '26-rcpt' '\|AntiPhish\|.*ayse@contoso\.com').Count | Should -Be 1
    }
}
