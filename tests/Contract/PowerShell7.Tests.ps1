#requires -Version 5.1
# SharePoint ve Power Platform raporlari PowerShell 7'de veri okumadan durur ve 5.1'e yonlendirir (docs/compatibility.md).
# Alt surec pwsh'dir; PowerShell 7 kurulu degilse atlanir. Gercek tenant'a baglanilmaz.

BeforeDiscovery {
    $script:HasPwsh = [bool](Get-Command pwsh -CommandType Application -ErrorAction SilentlyContinue)
}

Describe 'SharePoint ve Power Platform raporlari PowerShell 7''de durur' -Tag 'Contract' -Skip:(-not $script:HasPwsh) {
    BeforeAll {
        Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
        $script:R = Invoke-M365MockScript -Run @(foreach ($id in '06', '07', '20', '28', '29', '30', '62', '65', '73') { @{ Id = $id; Script = $id; Engine = 'pwsh' } })
    }
    It '<_>: 1 ile biter, rapor yazmaz, 5.1''i soyler' -ForEach @('06', '07', '20', '28', '29', '30', '62', '65', '73') {
        $r = $script:R[$_]
        $r.Exit | Should -Be 1 -Because "stderr=$($r.StdErr)"
        $r.Files | Should -Be 0
        "$($r.StdOut)$($r.StdErr)" | Should -Match 'Windows PowerShell 5\.1'
    }
}
