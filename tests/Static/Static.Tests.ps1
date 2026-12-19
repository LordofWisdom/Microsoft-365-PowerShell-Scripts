#requires -Version 5.1
# Statik kontroller: sozdizimi, kodlama, script deseni, PSScriptAnalyzer.
# Hicbir script calistirilmaz.

BeforeDiscovery {
    $root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
    $script:AllFiles = foreach ($f in Get-ChildItem -LiteralPath $root -Recurse -File |
            Where-Object { $_.Extension -in '.ps1', '.psm1', '.psd1' -and $_.FullName -notmatch '\\\.git\\' }) {
        @{ Path = $f.FullName; Name = $f.FullName.Substring($root.Length + 1) }
    }
    $script:ReportScripts = foreach ($f in Get-ChildItem -LiteralPath $root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' }) {
        @{ Path = $f.FullName; Name = $f.Name }
    }
    $script:HasPssa = [bool](Get-Module -ListAvailable -Name PSScriptAnalyzer)
}

Describe 'Sozdizimi ve kodlama' -Tag 'Static' {
    It '<Name> sozdizimi hatasi icermez' -ForEach $script:AllFiles {
        $tokens = $null; $errors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
        @($errors | ForEach-Object { "$($_.Extent.StartLineNumber): $($_.Message)" }) | Should -BeNullOrEmpty
    }
    It '<Name> UTF-8 BOM ile kaydedilmis (PS 5.1 Turkce karakterleri ancak BOM ile dogru okur)' -ForEach $script:AllFiles {
        $b = [System.IO.File]::ReadAllBytes($Path)
        ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) | Should -BeTrue
    }
}

Describe 'Rapor scripti deseni' -Tag 'Static' {
    It '<Name> [CmdletBinding()] ve Set-StrictMode kullanir' -ForEach $script:ReportScripts {
        $text = [System.IO.File]::ReadAllText($Path)
        $text | Should -Match '\[CmdletBinding\('
        $text | Should -Match 'Set-StrictMode\s+-Version'
    }
    It '<Name> var olmayan Get-MgRiskySignIn cmdlet''ini cagirmaz' -ForEach $script:ReportScripts {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
        $calls = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) |
            ForEach-Object { $_.GetCommandName() }
        @($calls) | Should -Not -Contain 'Get-MgRiskySignIn'
    }
}

Describe 'PSScriptAnalyzer' -Tag 'Static' {
    It 'Error duzeyinde bulgu yok (ayarlar: PSScriptAnalyzerSettings.psd1)' -Skip:(-not $script:HasPssa) {
        $root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        $settings = Join-Path $root 'PSScriptAnalyzerSettings.psd1'
        # Not: ayar dosyasindaki Severity, -Severity parametresini ezer; bu yuzden sonuc burada suzulur.
        $found = @(Invoke-ScriptAnalyzer -Path $root -Recurse -Settings $settings |
                Where-Object { "$($_.Severity)" -eq 'Error' -or "$($_.Severity)" -eq 'ParseError' })
        @($found | ForEach-Object { "$($_.ScriptName):$($_.Line) $($_.RuleName)" }) | Should -BeNullOrEmpty
    }
}
