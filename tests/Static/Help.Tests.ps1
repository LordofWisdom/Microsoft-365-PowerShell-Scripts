#requires -Version 5.1
# Yorum tabanli yardim (Get-Help): metin script ile ayni seyi anlatmali.
# Eski basliklar olmayan ozellikleri (CSV ciktisi, -UseRPSSession vb.) anlatiyordu; bu testler
# parametreleri, ornekleri, modulleri ve izinleri kodla karsilastirir. Hicbir script calistirilmaz.

BeforeDiscovery {
    $root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
    $script:HelpScripts = foreach ($f in Get-ChildItem -LiteralPath $root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' }) {
        @{ Path = $f.FullName; Name = $f.Name; Id = $f.Name.Substring(0, 2) }
    }
}

BeforeAll {
    $script:HelpRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
    # Windows PowerShell 5.1 BOM'suz JSON'u ANSI okur; kodlama acikca verilir.
    $json = [System.IO.File]::ReadAllText((Join-Path $script:HelpRoot 'src\M365Reports\reports.json'), [System.Text.Encoding]::UTF8)
    $script:HelpCatalog = @{}
    foreach ($r in ($json | ConvertFrom-Json)) { $script:HelpCatalog[$r.Id] = $r }

    function Get-ScriptHelpInfo([string]$Path) {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        [pscustomobject]@{ Ast = $ast; Help = $ast.GetHelpContent(); Parameters = @($ast.ParamBlock.Parameters) }
    }
}

Describe 'Yardim metni' -Tag 'Static' {
    Context '<Name>' -ForEach $script:HelpScripts {
        BeforeAll { $info = Get-ScriptHelpInfo $Path }

        It 'ozet, aciklama ve ornek var' {
            $info.Help | Should -Not -BeNullOrEmpty
            $info.Help.Synopsis | Should -Not -BeNullOrEmpty
            $info.Help.Description | Should -Not -BeNullOrEmpty
            @($info.Help.Examples).Count | Should -BeGreaterThan 0
        }

        It 'her parametre anlatilir, olmayan parametre anlatilmaz' {
            $declared = @($info.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath.ToUpperInvariant() } | Sort-Object)
            $documented = @($info.Help.Parameters.Keys | ForEach-Object { $_.ToUpperInvariant() } | Sort-Object)
            ($documented -join ',') | Should -Be ($declared -join ',')
            @($info.Help.Parameters.Values | Where-Object { [string]::IsNullOrWhiteSpace($_) }).Count | Should -Be 0
        }

        It 'etkisiz ve kaldirilmis parametreler yardimda da oyle yazar' {
            foreach ($p in $info.Parameters) {
                if ($p.Extent.Text -notmatch 'HelpMessage\s*=\s*"(ETKİSİZ|KALDIRILDI)') { continue }
                $name = $p.Name.VariablePath.UserPath
                $info.Help.Parameters[$name.ToUpperInvariant()] | Should -MatchExactly '^(Etkisiz|Kaldırıldı)' -Because $name
            }
        }

        It 'ornekler calisir durumda: script adi, parametreler ve degerler gecerli' {
            foreach ($e in @($info.Help.Examples)) {
                $line = @($e -split "`r?`n" | Where-Object { $_.Trim() })[0].Trim()
                $errors = $null
                $ex = [System.Management.Automation.Language.Parser]::ParseInput($line, [ref]$null, [ref]$errors)
                @($errors).Count | Should -Be 0 -Because $line
                $cmd = $ex.Find({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)
                $cmd.GetCommandName() | Should -Be ".\$Name" -Because $line
                $elements = @($cmd.CommandElements)
                for ($i = 1; $i -lt $elements.Count; $i++) {
                    $el = $elements[$i]
                    if ($el -isnot [System.Management.Automation.Language.CommandParameterAst]) { continue }
                    $param = @($info.Parameters | Where-Object { $_.Name.VariablePath.UserPath -eq $el.ParameterName })
                    $param.Count | Should -Be 1 -Because "$line : -$($el.ParameterName)"
                    $isSwitch = @($param[0].Attributes | Where-Object { "$($_.TypeName)" -eq 'switch' }).Count -gt 0
                    $next = if ($i + 1 -lt $elements.Count) { $elements[$i + 1] } else { $null }
                    $hasValue = $null -ne $next -and $next -isnot [System.Management.Automation.Language.CommandParameterAst]
                    $hasValue | Should -Be (-not $isSwitch) -Because "$line : -$($el.ParameterName)"
                    $set = @($param[0].Attributes | Where-Object { "$($_.TypeName)" -eq 'ValidateSet' })
                    if ($set.Count -gt 0) {
                        @($set[0].PositionalArguments | ForEach-Object { $_.Value }) | Should -Contain $next.Value -Because $line
                    }
                }
            }
        }

        It 'notlardaki moduller ve izinler reports.json ile ayni' {
            if (-not $script:HelpCatalog.ContainsKey($Id)) { return }   # 00: kurulum scripti
            $entry = $script:HelpCatalog[$Id]
            # Notlardaki liste satirlara bolunebilir; bosluklar tek bosluga indirilir.
            $notes = ($info.Help.Notes -replace '\s+', ' ')
            $modules = if (@($entry.Modules).Count -gt 0) { @($entry.Modules) -join ', ' } else { 'gerekmez' }
            $scopes = if (@($entry.GraphScopes).Count -gt 0) { @($entry.GraphScopes) -join ', ' } else { 'kullanılmaz' }
            $notes.Contains("Modüller: $modules") | Should -BeTrue -Because "$modules"
            $notes.Contains("Graph izinleri: $scopes") | Should -BeTrue -Because "$scopes"
        }
    }
}

Describe 'Belgeler' -Tag 'Static' {
    BeforeAll {
        $script:DocRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        $script:Compat = [IO.File]::ReadAllText((Join-Path $script:DocRoot 'docs\compatibility.md'), [Text.Encoding]::UTF8)
        # '01, 02, 10-15' -> 01 02 10 11 ... (tablodaki aralik isareti U+2013)
        function Get-CompatRows {
            foreach ($line in ($script:Compat -split "`r?`n" | Where-Object { $_ -match '^\|\s*\d\d' })) {
                $c = @($line.Trim('|') -split '\|' | ForEach-Object { $_.Trim() })
                $ids = foreach ($part in ($c[0] -split ',\s*')) {
                    $a, $b = $part -split [string][char]0x2013
                    if ($b) { [int]$a..[int]$b | ForEach-Object { '{0:00}' -f $_ } } else { $a }
                }
                [pscustomobject]@{ Ids = @($ids); Module = $c[1].Trim('`'); Version = $c[2] }
            }
        }
    }
    It 'uyumluluk tablosu her raporu bir kez, dogru modulle listeler' {
        $rows = @(Get-CompatRows)
        $ids = @($rows | ForEach-Object { $_.Ids } | Sort-Object)
        ($ids -join ',') | Should -Be ((1..75 | ForEach-Object { '{0:00}' -f $_ }) -join ',')
        foreach ($row in $rows) {
            foreach ($id in $row.Ids) {
                $modules = @($script:HelpCatalog[$id].Modules)
                if ($modules.Count -eq 0) { $row.Module | Should -Be 'Modül gerekmez' -Because $id; continue }
                @($modules | Where-Object { $_ -like $row.Module }).Count | Should -BeGreaterThan 0 -Because "$id : $($row.Module)"
            }
        }
    }
    It 'uyumluluk tablosundaki surumler requirements.psd1 ile ayni' {
        $pins = (Import-LocalizedData -BaseDirectory (Join-Path $script:DocRoot 'src\M365Reports') -FileName 'requirements.psd1').Modules
        foreach ($row in @(Get-CompatRows | Where-Object { $_.Module -ne 'Modül gerekmez' })) {
            $versions = @($pins.Keys | Where-Object { $_ -like $row.Module } | ForEach-Object { $pins[$_] } | Sort-Object -Unique)
            $versions | Should -Be $row.Version -Because $row.Module
        }
    }
    It '<_> icindeki goreli baglantilar var olan dosyaya gider' -ForEach @('README.md', 'CONTRIBUTING.md', 'docs/compatibility.md') {
        $file = Join-Path $script:DocRoot $_
        $bad = foreach ($m in [regex]::Matches([IO.File]::ReadAllText($file, [Text.Encoding]::UTF8), '\]\(([^)#\s]+)(#[^)\s]*)?\)')) {
            $target = $m.Groups[1].Value
            if ($target -match '^(https?|mailto):') { continue }
            if (-not (Test-Path -LiteralPath (Join-Path (Split-Path $file) $target))) { $target }
        }
        @($bad) | Should -BeNullOrEmpty
    }
}
