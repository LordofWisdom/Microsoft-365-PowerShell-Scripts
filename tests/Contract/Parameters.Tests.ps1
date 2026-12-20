#requires -Version 5.1
# Faz 4.5 (IP-09): kullanilmayan parametreler. Veri kaynagi olanlar uygulanir (09 -Location /
# -MinimumCapacity, 11 -PrivilegedUsersOnly); kaynagi olmayanlar kaldirilmaz, verilirse uyari ve
# rapor notu ile "etkisiz" olarak gorunur (09 -ReportDays, 18 -InactiveDays, 55, 56, 57).
# Mock: Get-Place kimlige gore konum/kapasite dondurur; roleAssignments yalnizca
# $expand=principal ile principal dondurur (Learn: List unifiedRoleAssignments).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -TimeoutSeconds 300 -Run @(
        @{ Id = '09'; Script = '09' }
        @{ Id = '09-loc'; Script = '09'; ArgText = '-Location Merkez' }
        @{ Id = '09-city'; Script = '09'; ArgText = '-Location Ankara' }
        @{ Id = '09-loc-cap'; Script = '09'; ArgText = '-Location Merkez -MinimumCapacity 15' }
        @{ Id = '09-none'; Script = '09'; ArgText = '-MinimumCapacity 500' }
        @{ Id = '09-days'; Script = '09'; ArgText = '-ReportDays 60' }
        @{ Id = '11'; Script = '11' }
        @{ Id = '11-priv'; Script = '11'; ArgText = '-PrivilegedUsersOnly' }
        @{ Id = '11-priv-fail'; Script = '11'; ArgText = '-PrivilegedUsersOnly'; MockEnv = @{ M365_MOCK_ROLEASSIGN_FAIL = '1' } }
        @{ Id = '11-priv-grpfail'; Script = '11'; ArgText = '-PrivilegedUsersOnly'; MockEnv = @{ M365_MOCK_ROLEGROUP_FAIL = '1' } }
        @{ Id = '18'; Script = '18' }
        @{ Id = '18-days'; Script = '18'; ArgText = '-InactiveDays 30' }
        @{ Id = '55-exp'; Script = '55'; ArgText = '-Experimental -Status Active -DetailedOutput' }
        @{ Id = '56'; Script = '56'; ArgText = '-TopUsers 5 -DetailedAnalytics' }
        @{ Id = '57'; Script = '57'; ArgText = '-DetailedBreakdown' }
    )
    function script:Get-Row([string]$Id, [string]$Pattern) { @($script:R[$Id].Rows | Select-Object -Skip 1 | Where-Object { ($_ -join '|') -match $Pattern }) }
    function script:Get-DataRowCount([string]$Id) { @($script:R[$Id].Rows | Select-Object -Skip 1).Count }
}

Describe '09 Toplanti odalari: -Location ve -MinimumCapacity uygulanir' -Tag 'Contract' {
    It 'filtresiz: uc posta kutusu' {
        $script:R['09'].Exit | Should -Be 0 -Because $script:R['09'].StdErr
        Get-DataRowCount '09' | Should -Be 3
        $script:R['09'].Html | Should -Not -Match 'Filtre:'
    }
    It '-Location bina adiyla eslesir (Merkez: ayse + ic)' {
        $script:R['09-loc'].Exit | Should -Be 0 -Because $script:R['09-loc'].StdErr
        Get-DataRowCount '09-loc' | Should -Be 2
        @(Get-Row '09-loc' 'satis@contoso\.com').Count | Should -Be 0
        $script:R['09-loc'].Html | Should -Match 'Filtre:'
    }
    It '-Location sehir adiyla eslesir (Ankara: yalnizca satis)' {
        Get-DataRowCount '09-city' | Should -Be 1
        @(Get-Row '09-city' 'satis@contoso\.com').Count | Should -Be 1
    }
    It '-MinimumCapacity konumla birlikte uygulanir (Merkez + en az 15: yalnizca ic)' {
        Get-DataRowCount '09-loc-cap' | Should -Be 1
        @(Get-Row '09-loc-cap' 'ic@contoso\.com').Count | Should -Be 1
    }
    It 'hicbir oda eslesmezse rapor uretilmez ve hata verilmez' {
        $script:R['09-none'].Exit | Should -Be 0 -Because $script:R['09-none'].StdErr
        $script:R['09-none'].Files | Should -Be 0
    }
    It '-ReportDays etkisiz olarak raporda gorunur, satirlar degismez' {
        $script:R['09-days'].Exit | Should -Be 0 -Because $script:R['09-days'].StdErr
        Get-DataRowCount '09-days' | Should -Be 3
        $script:R['09-days'].Html | Should -Match 'Etkisiz parametre: -ReportDays'
    }
}

Describe '11 MFA: -PrivilegedUsersOnly etkin rol atamalarina gore suzer' -Tag 'Contract' {
    It 'filtresiz rapor rol atamasi olmayan kullaniciyi da icerir' {
        $script:R['11'].Exit | Should -Be 0 -Because $script:R['11'].StdErr
        @(Get-Row '11' 'mehmet@contoso\.com').Count | Should -Be 1
    }
    It 'dogrudan rol atanan kullanicilar ve rol atanmis grubun uyesi gelir' {
        $script:R['11-priv'].Exit | Should -Be 0 -Because $script:R['11-priv'].StdErr
        @(Get-Row '11-priv' 'ayse@contoso\.com').Count | Should -Be 1
        @(Get-Row '11-priv' 'zeynep@contoso\.com').Count | Should -Be 1
    }
    It 'rol atamasi olmayan kullanicilar elenir' {
        @(Get-Row '11-priv' 'mehmet@contoso\.com').Count | Should -Be 0
        @(Get-Row '11-priv' 'danisman_example\.org').Count | Should -Be 0
    }
    It 'filtrenin kapsami (PIM uygun atamalar haric) raporda yazar' {
        $script:R['11-priv'].Html | Should -Match '-PrivilegedUsersOnly: yaln'
    }
    It 'rol atamalari okunamazsa filtresiz rapor uretmez, 1 ile durur' {
        $script:R['11-priv-fail'].Exit | Should -Be 1
        $script:R['11-priv-fail'].Files | Should -Be 0
    }
    It 'grup uyeleri okunamazsa grup uyesi eksik kalir ve okuma hatasi raporda gorunur' {
        $script:R['11-priv-grpfail'].Exit | Should -Be 0 -Because $script:R['11-priv-grpfail'].StdErr
        @(Get-Row '11-priv-grpfail' 'zeynep@contoso\.com').Count | Should -Be 0
        @(Get-Row '11-priv-grpfail' 'ayse@contoso\.com').Count | Should -Be 1
        $script:R['11-priv-grpfail'].Html | Should -Match 'transitiveMembers'
    }
}

Describe 'Etkisiz parametreler raporda gorunur (18, 55, 56, 57)' -Tag 'Contract' {
    It '18 -InactiveDays verilmezse not yok' {
        $script:R['18'].Exit | Should -Be 0 -Because $script:R['18'].StdErr
        $script:R['18'].Html | Should -Not -Match 'Etkisiz parametre'
    }
    It '18 -InactiveDays etkisiz olarak bildirilir' {
        $script:R['18-days'].Exit | Should -Be 0 -Because $script:R['18-days'].StdErr
        $script:R['18-days'].Html | Should -Match 'Etkisiz parametre: -InactiveDays'
    }
    It '55 -Status ve -DetailedOutput etkisiz olarak bildirilir' {
        $script:R['55-exp'].Exit | Should -Be 0 -Because $script:R['55-exp'].StdErr
        $script:R['55-exp'].Html | Should -Match 'Etkisiz parametre: -Status'
        $script:R['55-exp'].Html | Should -Match 'Etkisiz parametre: -DetailedOutput'
    }
    It '56 -TopUsers ve -DetailedAnalytics etkisiz olarak bildirilir' {
        $script:R['56'].Exit | Should -Be 0 -Because $script:R['56'].StdErr
        $script:R['56'].Html | Should -Match 'Etkisiz parametre: -DetailedAnalytics'
        $script:R['56'].Html | Should -Match 'Etkisiz parametre: -TopUsers'
    }
    It '57 -DetailedBreakdown etkisiz olarak bildirilir' {
        $script:R['57'].Exit | Should -Be 0 -Because $script:R['57'].StdErr
        $script:R['57'].Html | Should -Match 'Etkisiz parametre: -DetailedBreakdown'
    }
}
