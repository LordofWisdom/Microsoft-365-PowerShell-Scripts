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
    It '<Name> ortak katman yuklendikten sonra exit 1 / ciplak exit yerine Stop-M365Script kullanir (IP-20)' -ForEach @($script:ReportScripts | Where-Object { $_.Name -notlike '00-*' }) {
        $lines = [System.IO.File]::ReadAllLines($Path)
        $dot = [array]::FindIndex($lines, [Predicate[string]] { param($l) $l -match '^\s*\.\s+\$script:CommonOutput\s*$' })
        $dot | Should -BeGreaterOrEqual 0 -Because 'ortak katman dot-source edilmeli'
        $bad = for ($i = $dot + 1; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '\bexit\s+1\b' -or $lines[$i] -match '^\s*exit\s*$') { "$($i + 1): $($lines[$i].Trim())" } }
        @($bad) | Should -BeNullOrEmpty
    }
    It '<Name> veri okumalarinda -ErrorAction SilentlyContinue kullanmaz (Faz 3.5; Invoke-M365Read)' -ForEach $script:ReportScripts {
        # Izin verilenler: oturum kapatma, komut varligi yoklamasi, baglam/modul yoklamasi (veri degil).
        $allowed = 'Disconnect-|Get-Command|Get-MgContext|Get-Module'
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -match 'SilentlyContinue' -and $_ -notmatch $allowed })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> OData tarih filtresinde yerel saati "Z" ile etiketlemez (Faz 4, TA-15)' -ForEach $script:ReportScripts {
        # 'Z' bicim dizgesinde saati UTC'ye cevirmez; once ToUniversalTime() gerekir.
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -match "\.ToString\(['""]yyyy-MM-ddTHH:mm:ssZ['""]\)" -and $_ -notmatch 'ToUniversalTime\(\)\.ToString' })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> kullanimdan kalkan Get-MessageTrace ve is olusturan Start-HistoricalSearch kullanmaz (Faz 4.3)' -ForEach $script:ReportScripts {
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -notmatch '^\s*#' -and ($_ -match '\bGet-MessageTrace\b(?!V2|Detail)' -or $_ -match '\bStart-HistoricalSearch\b') })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> Graph beta ucu kullanmaz; yalnizca 55 (-Experimental, v1.0 karsiligi yok) haric (Faz 4.4, IP-10)' -ForEach @($script:ReportScripts | Where-Object { $_.Name -notlike '55-*' }) {
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -notmatch '^\s*#' -and $_ -match 'graph\.microsoft\.com/beta/' })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> her parametreyi kullanir ya da Register-M365IgnoredParameter ile etkisiz bildirir (Faz 4.5, IP-09)' -ForEach $script:ReportScripts {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
        $pb = $ast.ParamBlock
        $declared = @(if ($pb) { $pb.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath } })
        # Param blogu disindaki degisken kullanimlari
        $used = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true) |
                Where-Object { -not $pb -or $_.Extent.StartOffset -lt $pb.Extent.StartOffset -or $_.Extent.StartOffset -gt $pb.Extent.EndOffset } |
                ForEach-Object { $_.VariablePath.UserPath })
        # Etkisiz olarak bildirilen adlar: Register-M365IgnoredParameter cagrisindaki 'Ad = ...' anahtarlari
        $registered = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Register-M365IgnoredParameter' }, $true) |
                ForEach-Object { [regex]::Matches($_.Extent.Text, '(?m)^\s*(\w+)\s*=') | ForEach-Object { $_.Groups[1].Value } })
        @($declared | Where-Object { $_ -notin $used -and $_ -notin $registered }) | Should -BeNullOrEmpty
    }
    It '<Name> Search-UnifiedAuditLog u yalnizca ortak sayfalama yardimcisiyla cagirir (Faz 4.3)' -ForEach $script:ReportScripts {
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -notmatch '^\s*#' -and $_ -match '\bSearch-UnifiedAuditLog\b' })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> basliginda eski "Production Ready" ifadesi yok' -ForEach $script:ReportScripts {
        [System.IO.File]::ReadAllText($Path) | Should -Not -Match '(?i)production[ -]ready'
    }
    It '<Name> basliginda on surum etiketi var' -ForEach $script:ReportScripts {
        [System.IO.File]::ReadAllText($Path) | Should -Match 'Pre-release \(v0\.x\)'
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
