#requires -Version 5.1
# Modul bagimliliklari (IP-11 / SA-05): rapor scriptleri eksik modulu kendiliginden kurmaz;
# 00 yalnizca requirements.psd1'deki surumleri kurar. Gercek galeriye baglanilmaz (Install-Module sahte).

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    $script:R = Invoke-M365MockScript -Run @(
        @{ Id = 'missing'; Script = '52'; MockEnv = @{ M365_MOCK_MODULE_MISSING = 'Microsoft.Graph.Applications'; M365_THROW_ON_ERROR = '1' } }
        @{ Id = 'optin'; Script = '52'; MockEnv = @{ M365_MOCK_MODULE_MISSING = 'Microsoft.Graph.Applications'; M365_AUTO_INSTALL_MODULES = '1' } }
        @{ Id = '14'; Script = '14'; MockEnv = @{ M365_MOCK_MODULE_MISSING = 'Microsoft.Graph.Groups'; M365_THROW_ON_ERROR = '1' } }
    )
    $root = Get-M365RepoRoot
    $script:Pins = if (Test-Path -LiteralPath (Join-Path $root 'src\M365Reports\requirements.psd1')) { (Import-PowerShellDataFile -LiteralPath (Join-Path $root 'src\M365Reports\requirements.psd1')).Modules } else { @{} }

    # 00'i ayri surecte, sahte Get-Module / Install-Module / Update-Module ile calistirir.
    function Invoke-TestInstaller([string]$ArgText, [string]$Installed = '', [string]$FailOn = '') {
        $base = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $body = @"
`$global:TestMods = @{}
foreach (`$x in ('$Installed' -split ',' | Where-Object { `$_ })) { `$n, `$v = `$x -split '='; `$global:TestMods[`$n] = @([version]`$v) }
function global:Get-Module { param(`$Name, [switch]`$ListAvailable, `$ErrorAction) foreach (`$v in @(`$global:TestMods[`$Name])) { if (`$v) { [pscustomobject]@{ Name = `$Name; Version = `$v } } } }
function global:Install-Module { param(`$Name, `$RequiredVersion, `$Scope, `$Repository, [switch]`$Force, [switch]`$AllowClobber, `$ErrorAction)
    Add-Content -LiteralPath '$base.log' -Value "`$Name=`$RequiredVersion clobber=`$AllowClobber"
    if (`$Name -eq '$FailOn') { throw 'sahte kurulum hatasi' }
    `$global:TestMods[`$Name] = @(`$global:TestMods[`$Name]) + @([version]`$(if (`$RequiredVersion) { `$RequiredVersion } else { '99.0.0' })) }
function global:Update-Module { param(`$Name, [switch]`$Force, `$ErrorAction) Add-Content -LiteralPath '$base.log' -Value "UPDATE `$Name" }
& '$((Join-Path $root '00-Install-M365Modules.ps1').Replace("'", "''"))' -SkipPrompts $ArgText
exit `$LASTEXITCODE
"@
        [IO.File]::WriteAllText("$base.ps1", $body, (New-Object Text.UTF8Encoding($true)))
        $null = & (Get-M365TestEngine) -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$base.ps1" 2>&1
        [pscustomobject]@{ Exit = $LASTEXITCODE; Log = @(if (Test-Path -LiteralPath "$base.log") { Get-Content -LiteralPath "$base.log" }) }
    }
}

Describe 'Eksik modul (IP-11)' -Tag 'Contract' {
    It 'rapor scripti 1 ile durur, rapor yazmaz ve hicbir sey kurmaz' {
        $r = $script:R['missing']
        $r.Exit | Should -Be 1
        $r.Files | Should -Be 0
        $r.StdErr | Should -Not -Match 'MOCK-INSTALL'
        $r.StdErr | Should -Match 'Microsoft\.Graph\.Applications'
        ($r.StdErr -replace '\s+', '') | Should -Match '00-Install-M365Modules\.ps1'
    }
    It 'M365_AUTO_INSTALL_MODULES=1 ile sabit surumu kurup devam eder' {
        $r = $script:R['optin']
        $r.StdErr | Should -Match ([regex]::Escape("MOCK-INSTALL Microsoft.Graph.Applications $($script:Pins['Microsoft.Graph.Applications']) CurrentUser PSGallery clobber=False"))
        $r.Exit | Should -Be 0
        $r.Files | Should -BeGreaterOrEqual 2
    }
    It '14 kullandigi Microsoft.Graph.Groups modulunu de denetler' {
        $script:R['14'].Exit | Should -Be 1
        $script:R['14'].StdErr | Should -Match 'Microsoft\.Graph\.Groups'
    }
}

Describe '00-Install-M365Modules (IP-11)' -Tag 'Contract' {
    It 'tum modulleri sabit surumle, Authentication once olacak sekilde kurar' {
        $r = Invoke-TestInstaller ''
        $r.Exit | Should -Be 0
        $r.Log[0] | Should -BeLike 'Microsoft.Graph.Authentication=*'
        @($r.Log | Sort-Object) | Should -Be @($script:Pins.Keys | ForEach-Object { "$_=$($script:Pins[$_]) clobber=False" } | Sort-Object)
    }
    It 'tek kategoride de Graph icin once Authentication kurar' {
        $r = Invoke-TestInstaller '-Category Intune'
        @($r.Log | ForEach-Object { ($_ -split '=')[0] }) | Should -Be @('Microsoft.Graph.Authentication', 'Microsoft.Graph.DeviceManagement')
    }
    It 'farkli surum kuruluysa dokunmaz; -UpdateExisting ile sabit surumu kurar' {
        (Invoke-TestInstaller '-Category Teams' 'MicrosoftTeams=1.0.0').Log | Should -BeNullOrEmpty
        $r = Invoke-TestInstaller '-Category Teams -UpdateExisting' 'MicrosoftTeams=1.0.0'
        $r.Exit | Should -Be 0
        $r.Log | Should -Be "MicrosoftTeams=$($script:Pins['MicrosoftTeams']) clobber=False"
    }
    It 'sabit surum zaten kuruluysa -UpdateExisting ile de yeniden kurmaz' {
        (Invoke-TestInstaller '-Category Teams -UpdateExisting' "MicrosoftTeams=$($script:Pins['MicrosoftTeams'])").Log | Should -BeNullOrEmpty
    }
    It 'kurulum hatasinda 1 doner' {
        (Invoke-TestInstaller '-Category Teams' '' 'MicrosoftTeams').Exit | Should -Be 1
    }
}
