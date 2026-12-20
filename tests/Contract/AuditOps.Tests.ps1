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
    )
    function script:Get-Row([string]$Id, [string]$Pattern) { @($script:R[$Id].Rows | Select-Object -Skip 1 | Where-Object { ($_ -join '|') -match $Pattern }) }
    function script:Get-DataRowCount([string]$Id) { @($script:R[$Id].Rows | Select-Object -Skip 1).Count }
}

Describe '21 lisans/rol degisiklikleri: Entra islem adlari' -Tag 'Contract' {
    It 'rapor uretir' { $script:R['21'].Exit | Should -Be 0 -Because $script:R['21'].StdErr }
    It "'Change user license.' kaydi raporda" { @(Get-Row '21' 'Change user license\.').Count | Should -Be 1 }
    It "'Add member to role.' kaydi raporda" { @(Get-Row '21' 'Add member to role\.').Count | Should -Be 1 }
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
