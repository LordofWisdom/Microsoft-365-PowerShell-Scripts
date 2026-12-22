#requires -Version 5.1
# Collector birim testleri (Faz 6.1). Graph komutlari sahte; ag veya tenant gerektirmez.

BeforeAll {
    . (Join-Path $PSScriptRoot '..\..\_Common\M365-ReportOutput.ps1')
    # SDK kurulu olsa da gercek komut yuklenmesin.
    function Get-MgUser { param($Filter, [switch]$All, $Property) }
    function Get-MgUserMemberOf { param($UserId, [switch]$All) }
    function Get-MgAuditLogSignIn { param($Filter, [switch]$All, $Top) }
    function Get-MgGroup { param([switch]$All, $Property) }
    function Get-MgGroupLifecyclePolicy { param([switch]$All) }
    Mock Write-Host { }
    Mock Write-Progress { }
}

Describe 'Get-M365GuestUser' -Tag 'Unit' {
    BeforeAll {
        Set-StrictMode -Version Latest
        function New-TestGuest($Id, $Days, $Enabled) {
            [pscustomobject]@{ Id = $Id; DisplayName = "K$Id"; UserPrincipalName = "k$Id@contoso.com"; AccountEnabled = $Enabled
                SignInActivity = [pscustomobject]@{ LastSignInDateTime = $(if ($null -ne $Days) { (Get-Date).AddDays(-$Days) }) } }
        }
        Mock Get-MgUser { New-TestGuest '1' 5 $true; New-TestGuest '2' 200 $false; New-TestGuest '3' $null $true }
    }
    It 'satirlari ve sayilari dondurur' {
        $r = Get-M365GuestUser
        $r.PSObject.TypeNames | Should -Contain 'M365Reports.ReportResult'
        $r.Rows.Count | Should -Be 3
        $r.Summary.GuestTotal | Should -Be 3
        $r.Summary.InactiveCount | Should -Be 2
        $r.Summary.DisabledCount | Should -Be 1
        $r.ReadErrors.Count | Should -Be 0
        Should -Invoke Get-MgUser -ParameterFilter { $Filter -eq "userType eq 'Guest'" -and $All }
    }
    It '-InactiveOnly satirlari suzer, toplam konuk sayisini korur' {
        $r = Get-M365GuestUser -InactiveOnly
        @($r.Rows.UserId) | Should -Be @('2', '3')
        $r.Summary.GuestTotal | Should -Be 3
    }
    It 'tek ve sifir sonucta Rows yine dizidir' {
        Mock Get-MgUser { New-TestGuest '1' 5 $true }
        $one = Get-M365GuestUser
        , $one.Rows | Should -BeOfType [object[]]
        $one.Rows.Count | Should -Be 1
        (Get-M365GuestUser -InactiveOnly).Rows.Count | Should -Be 0
    }
    It 'okunamayan grup uyeligi ReadErrors icinde gorunur ve sonraki cagriya tasinmaz' {
        Mock Get-MgUserMemberOf { throw 'yetki yok' }
        $r = Get-M365GuestUser -IncludeGroupMemberships -WarningAction SilentlyContinue 3>$null
        $r.ReadErrors.Count | Should -Be 1
        $r.ReadErrors[0].Count | Should -Be 3
        (Get-M365GuestUser).ReadErrors.Count | Should -Be 0
        $r.ReadErrors.Count | Should -Be 1 -Because 'onceki sonuc degismemeli'
    }
    It 'kullanici listesi okunamazsa hata firlatir' {
        Mock Get-MgUser { throw 'Forbidden' }
        { Get-M365GuestUser } | Should -Throw '*Forbidden*'
    }
}

Describe 'UTC zamanla yerel saat karsilastirmasi' -Tag 'Unit' {
    # Yalnizca saat dilimi UTC olmayan makinede ayirt eder; UTC makinede eski kod da gecer.
    BeforeAll { Set-StrictMode -Version Latest }
    It '13: son oturumdan gecen gun UTC farki kadar kaymaz' {
        $hours = if ([TimeZoneInfo]::Local.GetUtcOffset([datetime]::Now) -ge [timespan]::Zero) { 23.5 } else { 24.5 }
        $script:SignIn = [datetime]::UtcNow.AddHours(-$hours)
        Mock Get-MgUser { [pscustomobject]@{ Id = '1'; DisplayName = 'K'; UserPrincipalName = 'k@contoso.com'; AccountEnabled = $true; SignInActivity = [pscustomobject]@{ LastSignInDateTime = $script:SignIn } } }
        (Get-M365GuestUser).Rows[0].DaysSinceSignIn | Should -Be ([math]::Floor($hours / 24))
    }
    It '69: bir saat once dolan grup doldu, bir saat sonra dolacak grup dolmadi sayilir' {
        Mock Get-MgGroupLifecyclePolicy { }
        Mock Get-MgGroup {
            foreach ($h in -1, 1) { [pscustomobject]@{ Id = "g$h"; DisplayName = "G$h"; GroupTypes = @('Unified'); MailEnabled = $true; SecurityEnabled = $false; ExpirationDateTime = [datetime]::UtcNow.AddHours($h) } }
        }
        $s = (Get-M365GroupExpiration).Summary
        $s.ExpiredCount | Should -Be 1
        $s.ExpiringCount | Should -Be 1
    }
}

Describe 'Get-M365RiskySignIn' -Tag 'Unit' {
    BeforeAll {
        Set-StrictMode -Version Latest
        Mock Get-MgAuditLogSignIn {
            $lvl = if ($Filter -match "riskLevelDuringSignIn eq '(\w+)'") { $Matches[1] } else { 'none' }
            $n = @{ high = 1; medium = 2; low = 0; none = 1 }[$lvl]
            for ($i = 0; $i -lt $n; $i++) { [pscustomobject]@{ UserPrincipalName = "$lvl$i@contoso.com"; RiskLevelDuringSignIn = $lvl; CreatedDateTime = [datetime]'2026-01-01' + [timespan]::FromHours($(if ($lvl -eq 'high') { 1 } else { 5 + $i })) } }
        }
    }
    It 'duzeyleri sayar ve satirlari yeniden eskiye siralar' {
        $r = Get-M365RiskySignIn
        $r.Summary.Total | Should -Be 3
        $r.Summary.High | Should -Be 1
        $r.Summary.Medium | Should -Be 2
        $r.Summary.Low | Should -Be 0
        @($r.Rows.UserPrincipalName) | Should -Be @('medium1@contoso.com', 'medium0@contoso.com', 'high0@contoso.com')
        $r.Notes[-1] | Should -Match '1 yüksek riskli'
    }
    It '-RiskLevel yalnizca o duzeyi sorgular' {
        (Get-M365RiskySignIn -RiskLevel medium).Rows.Count | Should -Be 2
        Should -Invoke Get-MgAuditLogSignIn -Times 0 -Exactly -ParameterFilter { $Filter -match "eq 'high'" }
    }
    It 'risk alani gizliyse (P2 yok) bos sonuc yerine hata firlatir' {
        Mock Get-MgAuditLogSignIn { [pscustomobject]@{ RiskLevelDuringSignIn = 'hidden' } }
        { Get-M365RiskySignIn } | Should -Throw '*P2*'
    }
    It 'gecersiz girdide sorgu yapmadan hata firlatir (exit degil): <Case>' -ForEach @(
        @{ Case = 'UPN'; Params = @{ UserPrincipalName = "x' or 1 eq 1" } }
        @{ Case = 'tarih'; Params = @{ StartDate = [datetime]'2026-02-01'; EndDate = [datetime]'2026-01-01' } }
    ) {
        { Get-M365RiskySignIn @Params } | Should -Throw
        Should -Invoke Get-MgAuditLogSignIn -Times 0 -Exactly
    }
}

Describe 'Export-M365Report -ReadErrors' -Tag 'Unit' {
    BeforeEach {
        Clear-M365ReadError
        Add-M365ReadError -Source 'BaskaRapor' -Message 'x' 3>$null
        $script:ExpArgs = @{ Data = @([pscustomobject]@{ A = 1 }); Title = 'T'; BaseName = 'T'; OutputDirectory = "$TestDrive\o"; NoPrompt = $true; Formats = 'Html' }
    }
    AfterAll { Clear-M365ReadError }
    It 'verilmezse son okumalarin hatalarini yazar' {
        [IO.File]::ReadAllText((Export-M365Report @script:ExpArgs).Html) | Should -Match 'BaskaRapor'
    }
    It 'bos verilirse baska raporun hatalarini yazmaz' {
        [IO.File]::ReadAllText((Export-M365Report @script:ExpArgs -ReadErrors @()).Html) | Should -Not -Match 'BaskaRapor|Okunamayan'
    }
    It 'verilen hatalari yazar' {
        $html = [IO.File]::ReadAllText((Export-M365Report @script:ExpArgs -ReadErrors @([pscustomobject]@{ Source = 'BuRapor'; Message = 'm'; Count = 1 })).Html)
        $html | Should -Match 'BuRapor'
        $html | Should -Not -Match 'BaskaRapor'
    }
}
