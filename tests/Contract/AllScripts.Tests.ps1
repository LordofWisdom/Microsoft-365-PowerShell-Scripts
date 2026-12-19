#requires -Version 5.1
# Tum numarali rapor scriptlerinin mock'larla taramasi (tools\testing\Invoke-MockSweep.ps1'in Pester karsiligi).
# Basari olcutu: exit 0 ve en az 2 dosya (HTML + XLSX). Belgelenmis istisnalar asagida.
# Haric: 00 (modul kurar) ve 58 (gercek ag baglantisi kurar).

BeforeDiscovery {
    Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
    # Varsayilan parametrelerle bilerek exit 1 veren scriptler (bkz. documentation/DECISIONS.md D-002, D-003).
    $expectedStop = @{
        '10' = 'callRecords yalnizca app-only; mock varsayilani delegated oturum'
        '55' = 'Compliance Manager varsayilan olarak devre disi (-Experimental gerekir)'
    }
    $script:Cases = foreach ($f in Get-M365ReportScript) {
        $id = $f.Name.Substring(0, 2)
        @{ Id = $id; Name = $f.Name; Stops = $expectedStop.ContainsKey($id); Reason = $(if ($expectedStop.ContainsKey($id)) { $expectedStop[$id] } else { '' }) }
    }
}

Describe 'Tum scriptler mock taramasi' -Tag 'Contract', 'Sweep' {
    BeforeAll {
        Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
        $runs = foreach ($f in Get-M365ReportScript) { @{ Id = $f.Name.Substring(0, 2); Script = $f.Name.Substring(0, 2) } }
        $script:R = Invoke-M365MockScript -Run @($runs)
    }

    It '<Name> rapor uretir' -ForEach @($script:Cases | Where-Object { -not $_.Stops }) {
        $r = $script:R[$Id]
        $r.Exit | Should -Be 0 -Because "exit=$($r.Exit) files=$($r.Files) stderr=$($r.StdErr)"
        $r.Files | Should -BeGreaterOrEqual 2
    }

    It '<Name> belgelenmis bicimde durur: <Reason>' -ForEach @($script:Cases | Where-Object { $_.Stops }) {
        $r = $script:R[$Id]
        $r.Exit | Should -Be 1 -Because "exit=$($r.Exit) files=$($r.Files)"
        $r.Files | Should -Be 0
    }
}
