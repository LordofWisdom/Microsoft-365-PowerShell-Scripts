#requires -Version 5.1
# Gercek kiraci ciktisindaki alan adlariyla karsilastirma (field-reference.psd1, ScubaGear CC0-1.0).
# Amac: raporun gercekte olmayan bir alani okumasini ve mock'un onu doldurup hatayi gizlemesini yakalamak.
# Hicbir rapor calistirilmaz; mock'lar ayri bir runspace'te yuklenir.

BeforeDiscovery {
    $root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
    $reference = Import-LocalizedData -BaseDirectory $PSScriptRoot -FileName 'field-reference.psd1'

    # Bir script icinde, referanstaki cmdlet'lerin dondurdugu nesnelerden okunan alanlari bulur.
    function Get-FieldRead {
        param([string]$Path, [string[]]$Cmdlet)
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
        $find = { param($Node, [type]$Type) @($Node.FindAll({ param($n) $n -is $Type }.GetNewClosure(), $true)) }
        $callIn = { param($Node) @(& $find $Node ([System.Management.Automation.Language.CommandAst]) | ForEach-Object { $_.GetCommandName() } | Where-Object { $Cmdlet -contains $_ })[0] }
        $constants = { param($Node) @(& $find $Node ([System.Management.Automation.Language.StringConstantExpressionAst]) | ForEach-Object Value) }
        $varName = { param($Node) if ($Node -is [System.Management.Automation.Language.VariableExpressionAst]) { $Node.VariablePath.UserPath } }

        # Atamalar: $x = ... Get-Xxx ...
        $assigned = @(foreach ($a in (& $find $ast ([System.Management.Automation.Language.AssignmentStatementAst]))) {
                $v = & $varName $a.Left
                # $rules = @($rules | Where-Object ...) ayni nesneleri tasir
                $from = if ($a.Right.Extent.Text -match '^@?\(?\$(\w+)\s*(\||\)|$)') { $Matches[1] }
                if ($v) { @{ Var = $v; Cmdlet = (& $callIn $a.Right); From = $from; At = $a.Extent.EndOffset } }
            })
        foreach ($a in $assigned) {
            if (-not $a.Cmdlet -and $a.From) {
                $prev = @($assigned | Where-Object { $_.Var -eq $a.From -and $_.At -lt $a.At } | Sort-Object { $_.At })[-1]
                if ($prev) { $a.Cmdlet = $prev.Cmdlet }
            }
        }
        $source = { param($Name, $At) $hit = @($assigned | Where-Object { $_.Var -eq $Name -and $_.At -le $At } | Sort-Object { $_.At })[-1]; if ($hit) { $hit.Cmdlet } }

        # Kapsamlar: tek nesne degiskeni (atamadan sonrasi) ve foreach degiskeni (govde)
        $scopes = @(foreach ($a in $assigned) { if ($a.Cmdlet) { @{ Var = $a.Var; Cmdlet = $a.Cmdlet; From = $a.At; To = $ast.Extent.EndOffset } } })
        $loops = & $find $ast ([System.Management.Automation.Language.ForEachStatementAst])
        foreach ($l in $loops) {
            $over = @(& $find $l.Condition ([System.Management.Automation.Language.VariableExpressionAst]))[0]
            if (-not $over) { continue }
            $c = & $source $over.VariablePath.UserPath $l.Extent.StartOffset
            if ($c) { $scopes += @{ Var = $l.Variable.VariablePath.UserPath; Cmdlet = $c; From = $l.Body.Extent.StartOffset; To = $l.Body.Extent.EndOffset } }
        }
        # En dar kapsam gecerlidir: 26 ve 61 ayni degisken adini birkac dongude kullanir.
        $owner = {
            param($Name, $At)
            $hit = @($scopes | Where-Object { $_.Var -eq $Name -and $_.From -le $At -and $At -le $_.To } | Sort-Object { $_.To - $_.From })[0]
            if ($hit) { $hit.Cmdlet }
        }
        $emit = { param($C, $F, $Node) if ($C -and $F) { [pscustomobject]@{ Cmdlet = $C; Field = $F; Line = $Node.Extent.StartLineNumber } } }

        foreach ($cmd in (& $find $ast ([System.Management.Automation.Language.CommandAst]))) {
            $e = @($cmd.CommandElements)
            # Get-M365PropValue $x 'Alan' (ve ayni imzali yardimcilar)
            if ($e.Count -ge 3 -and (& $varName $e[1])) {
                $c = & $owner (& $varName $e[1]) $cmd.Extent.StartOffset
                if ($c) {
                    if ($e[2] -is [System.Management.Automation.Language.StringConstantExpressionAst]) { & $emit $c $e[2].Value $cmd }
                    else {
                        # Alan adi bir donguden geliyor: foreach ($f in 'A','B') ya da foreach ($x in @(@{ Name = 'A' }))
                        $loopVar = @(& $find $e[2] ([System.Management.Automation.Language.VariableExpressionAst]))[0]
                        $loop = @($loops | Where-Object { $loopVar -and $_.Variable.VariablePath.UserPath -eq $loopVar.VariablePath.UserPath -and $_.Extent.StartOffset -le $cmd.Extent.StartOffset -and $cmd.Extent.EndOffset -le $_.Extent.EndOffset })[-1]
                        if ($loop) {
                            $tables = & $find $loop.Condition ([System.Management.Automation.Language.HashtableAst])
                            $names = if ($tables) { foreach ($t in $tables) { foreach ($kv in $t.KeyValuePairs) { if ($kv.Item1.Extent.Text -eq 'Name') { & $constants $kv.Item2 } } } } else { & $constants $loop.Condition }
                            foreach ($n in $names) { & $emit $c $n $cmd }
                        }
                    }
                }
            }
            # -Policy $x -Properties @(...) ve -Rules $r -PolicyProperty 'Alan'
            $named = @{}
            for ($i = 1; $i -lt $e.Count - 1; $i++) { if ($e[$i] -is [System.Management.Automation.Language.CommandParameterAst]) { $named[$e[$i].ParameterName] = $e[$i + 1] } }
            if ($named['Policy'] -and $named['Properties']) {
                $c = & $owner (& $varName $named['Policy']) $cmd.Extent.StartOffset
                foreach ($n in (& $constants $named['Properties'])) { & $emit $c $n $cmd }
            }
            if ($named['Rules'] -and $named['PolicyProperty']) {
                $c = & $source (& $varName $named['Rules']) $cmd.Extent.StartOffset
                foreach ($n in @('Priority', 'State') + @(& $constants $named['PolicyProperty'])) { & $emit $c $n $cmd }
            }
        }
        # $x.Alan
        foreach ($m in (& $find $ast ([System.Management.Automation.Language.MemberExpressionAst]))) {
            $v = & $varName $m.Expression
            if ($v -and $m -isnot [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $m.Member.Extent.Text -notin 'Count', 'Length') {
                & $emit (& $owner $v $m.Extent.StartOffset) $m.Member.Extent.Text $m
            }
        }
        # Get-Xxx | ForEach-Object { $_.Alan } (yalnizca ilk halka; sonrakiler baska nesne alir)
        foreach ($p in (& $find $ast ([System.Management.Automation.Language.PipelineAst]))) {
            if ($p.PipelineElements.Count -lt 2 -or $p.PipelineElements[0] -isnot [System.Management.Automation.Language.CommandAst]) { continue }
            $c = $p.PipelineElements[0].GetCommandName()
            if ($Cmdlet -notcontains $c) { continue }
            foreach ($m in (& $find $p.PipelineElements[1] ([System.Management.Automation.Language.MemberExpressionAst]))) {
                if ((& $varName $m.Expression) -eq '_') { & $emit $c $m.Member.Extent.Text $m }
            }
        }
    }

    $files = @(Get-ChildItem -LiteralPath $root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' }) +
        @(Get-ChildItem -LiteralPath (Join-Path $root 'src\M365Reports\Collectors') -Recurse -File -Filter '*.ps1')
    $pattern = '\b(' + (@($reference.Fields.Keys) -join '|') + ')\b'
    $files = @($files | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -match $pattern })
    # Collector'daki okuma, onu cagiran numarali raporun okumasidir.
    $scriptText = @{}
    foreach ($s in Get-ChildItem -LiteralPath $root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' }) { $scriptText[$s.Name.Substring(0, 2)] = [System.IO.File]::ReadAllText($s.FullName) }
    $reportId = {
        param($File)
        if ($File.Name -match '^(\d\d)-') { return $Matches[1] }
        @($scriptText.Keys | Where-Object { $scriptText[$_] -match "\b$($File.BaseName)\b" })[0]
    }
    $script:ReadCases = foreach ($f in $files) {
        $id = & $reportId $f
        foreach ($g in @(Get-FieldRead -Path $f.FullName -Cmdlet @($reference.Fields.Keys) | Group-Object Cmdlet)) {
            @{ Name = $f.Name; Report = $id; Cmdlet = $g.Name; Reads = @($g.Group) }
        }
    }
    $script:MockCases = foreach ($c in @($reference.Fields.Keys | Sort-Object)) { @{ Cmdlet = $c } }
    $script:Pairs = @{ Found = @($script:ReadCases | ForEach-Object { "$($_.Report) $($_.Cmdlet)" } | Sort-Object) }
}

BeforeAll {
    $script:Reference = Import-LocalizedData -BaseDirectory $PSScriptRoot -FileName 'field-reference.psd1'

    # Mock'lar gercek komut adlarini golgeler; bu surece degil ayri bir runspace'e yuklenir.
    $mocks = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..\_Common\dev\mocks.ps1')).Path
    $ps = [powershell]::Create()
    try {
        $null = $ps.AddScript({
                param($MockPath, $Names)
                . $MockPath
                $result = @{}
                foreach ($n in $Names) {
                    $rows = if ($n -eq 'Get-DlpComplianceRule') { foreach ($p in @(Get-DlpCompliancePolicy)) { Get-DlpComplianceRule -Policy $p.Name } } else { & $n }
                    $result[$n] = @($rows | Where-Object { $null -ne $_ } | ForEach-Object { $_.PSObject.Properties.Name } | Select-Object -Unique)
                }
                $result
            }).AddArgument($mocks).AddArgument(@($script:Reference.Fields.Keys))
        $script:MockFields = @($ps.Invoke())[-1]
        $script:MockErrors = @($ps.Streams.Error | ForEach-Object { "$_" })
    }
    finally { $ps.Dispose() }
}

Describe 'Alan adlari gercek kiraci ciktisinda var' -Tag 'Static' {
    It '<Name>: <Cmdlet> nesnesinden okunan alanlar var' -ForEach $script:ReadCases {
        $known = $script:Reference.Fields[$Cmdlet]
        @($Reads | Where-Object { $known -notcontains $_.Field } | ForEach-Object { "satir $($_.Line): $($_.Field)" } | Select-Object -Unique) | Should -BeNullOrEmpty
    }
    It 'mock <Cmdlet> gercekte olmayan alan dondurmez (D-033)' -ForEach $script:MockCases {
        $script:MockErrors | Should -BeNullOrEmpty
        $script:MockFields.ContainsKey($Cmdlet) | Should -BeTrue
        $known = $script:Reference.Fields[$Cmdlet]
        @($script:MockFields[$Cmdlet] | Where-Object { $known -notcontains $_ }) | Should -BeNullOrEmpty
    }
    It 'tarama beklenen rapor / cmdlet ciftlerini buluyor (bos yere gecmesin)' -ForEach @($script:Pairs) {
        $expected = @(
            '03 Get-AcceptedDomain'
            '16 Get-TransportRule'
            '19 Get-CsTenantFederationConfiguration'
            '26 Get-AntiPhishPolicy'
            '26 Get-AntiPhishRule'
            '26 Get-SafeAttachmentPolicy'
            '26 Get-SafeAttachmentRule'
            '26 Get-SafeLinksPolicy'
            '26 Get-SafeLinksRule'
            '27 Get-DlpCompliancePolicy'
            '27 Get-DlpComplianceRule'
            '61 Get-AntiPhishPolicy'
            '61 Get-AntiPhishRule'
            '61 Get-HostedContentFilterPolicy'
            '61 Get-HostedContentFilterRule'
            '61 Get-MalwareFilterPolicy'
            '61 Get-MalwareFilterRule'
            '61 Get-SafeAttachmentPolicy'
            '61 Get-SafeAttachmentRule'
            '61 Get-SafeLinksPolicy'
            '61 Get-SafeLinksRule'
            '61 Get-TransportConfig'
            '74 Get-CsTeamsMeetingPolicy'
        )
        $Found | Should -Be $expected
    }
    It 'README kanit tablosu her raporu bir kez sayar ve gercek cikti satirlari taramayla ayni' -ForEach @($script:Pairs) {
        $root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        $section = [regex]::Match([System.IO.File]::ReadAllText((Join-Path $root 'README.md')), '(?s)### Kanıt düzeyi(.*?)### Script tablosu').Groups[1].Value
        $rows = @($section -split '\r?\n' | Where-Object { $_ -match '^\| \*\*' })
        $ids = { param($Lines) @($Lines | ForEach-Object { [regex]::Matches($_, '`(\d\d)`') } | ForEach-Object { $_.Groups[1].Value } | Sort-Object) }
        $reports = @(Get-ChildItem -LiteralPath $root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' -and $_.Name -notmatch '^(00|58)-' } | ForEach-Object { $_.Name.Substring(0, 2) } | Sort-Object)
        & $ids $rows | Should -Be $reports
        & $ids @($rows | Where-Object { $_ -match 'gerçek örnek çıktı' }) | Should -Be @($Found | ForEach-Object { $_.Substring(0, 2) } | Sort-Object -Unique)
    }
}
