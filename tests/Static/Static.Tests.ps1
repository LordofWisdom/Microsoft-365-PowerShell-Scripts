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
    # Collector'lar (Faz 6): rapor kodu buraya tasindikca icerik kurallari onlari da kapsar.
    $script:Collectors = foreach ($f in Get-ChildItem -LiteralPath (Join-Path $root 'src\M365Reports\Collectors') -Recurse -File -Filter '*.ps1') {
        @{ Path = $f.FullName; Name = $f.Name; Function = $f.BaseName }
    }
    $script:ReportCode = @($script:ReportScripts) + @($script:Collectors)
    $script:HasPssa = [bool](Get-Module -ListAvailable -Name PSScriptAnalyzer)
    $script:HasGraphSdk = [bool](Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)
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
    It '<Name> son cagrisi Close-M365Session -FailIfUnread' -ForEach @($script:ReportScripts | Where-Object { $_.Name -notmatch '^(00|58)-' }) {
        [System.IO.File]::ReadAllText($Path) | Should -Match '(?m)^Close-M365Session -Disconnect:\$Disconnect -FailIfUnread\r?$'
    }
    It '<Name> var olmayan Get-MgRiskySignIn cmdlet''ini cagirmaz' -ForEach $script:ReportCode {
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
    It '<Name> veri okumalarinda -ErrorAction SilentlyContinue kullanmaz (Faz 3.5; Invoke-M365Read)' -ForEach $script:ReportCode {
        # Izin verilenler: oturum kapatma, komut varligi yoklamasi, baglam/modul yoklamasi (veri degil).
        $allowed = 'Disconnect-|Get-Command|Get-MgContext|Get-Module'
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -match 'SilentlyContinue' -and $_ -notmatch $allowed })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> OData tarih filtresinde yerel saati "Z" ile etiketlemez (Faz 4, TA-15)' -ForEach $script:ReportCode {
        # 'Z' bicim dizgesinde saati UTC'ye cevirmez; once ToUniversalTime() gerekir.
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -match "\.ToString\(['""]yyyy-MM-ddTHH:mm:ssZ['""]\)" -and $_ -notmatch 'ToUniversalTime\(\)\.ToString' })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> kullanimdan kalkan Get-MessageTrace ve is olusturan Start-HistoricalSearch kullanmaz (Faz 4.3)' -ForEach $script:ReportCode {
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -notmatch '^\s*#' -and ($_ -match '\bGet-MessageTrace\b(?!V2|Detail)' -or $_ -match '\bStart-HistoricalSearch\b') })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> Graph beta ucu kullanmaz; yalnizca 55 (-Experimental, v1.0 karsiligi yok) haric (Faz 4.4, IP-10)' -ForEach @($script:ReportCode | Where-Object { $_.Name -notlike '55-*' }) {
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
    It '<Name> Search-UnifiedAuditLog u yalnizca ortak sayfalama yardimcisiyla cagirir (Faz 4.3)' -ForEach $script:ReportCode {
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -notmatch '^\s*#' -and $_ -match '\bSearch-UnifiedAuditLog\b' })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> ham denetim JSON''unu (AuditData) rapor nesnesine koymaz (Faz 5.1b, SA-09)' -ForEach $script:ReportCode {
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -notmatch '^\s*#' -and ($_ -match '=\s*\$\w+\.AuditData\s*;?\s*$' -or $_ -match '\bAuditDataJson\b') })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> filtre metnine degiskeni kacissiz koymaz (Faz 5.3, SA-11)' -ForEach $script:ReportCode {
        # OData/OPATH karsilastirmasinda tirnak icinde degisken yasak; ConvertTo-M365ODataLiteral / ConvertTo-M365OPathLiteral kullanin.
        $bad = @([System.IO.File]::ReadAllLines($Path) | Where-Object { $_ -notmatch '^\s*#' -and $_ -match "(?i)\s-?(eq|ne|like|notlike)\s+'\$" })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> gun parametrelerinde ValidateRange var (Faz 5.3)' -ForEach $script:ReportScripts {
        # Etkisiz (Register-M365IgnoredParameter) gun parametreleri haric: verilmeleri zaten yalnizca uyari uretir.
        $ignored = @{ '09' = @('ReportDays'); '18' = @('InactiveDays') }
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        $missing = @()
        if ($ast.ParamBlock) {
            foreach ($p in $ast.ParamBlock.Parameters) {
                $pname = $p.Name.VariablePath.UserPath
                if ($p.StaticType -ne [int] -or $pname -notmatch 'Days') { continue }
                if ($ignored[$Name.Substring(0, 2)] -contains $pname) { continue }
                $range = @($p.Attributes | Where-Object { $_.TypeName.Name -eq 'ValidateRange' })
                if ($range.Count -eq 0 -or [int]$range[0].PositionalArguments[0].Value -lt 0) { $missing += $pname }
            }
        }
        $missing | Should -BeNullOrEmpty
    }
    It '<Name> filtreye giden UPN''yi dogrular (Faz 5.3)' -ForEach @($script:ReportScripts | Where-Object { $_.Name.Substring(0, 2) -in '03', '04', '06', '12', '23', '34' }) {
        [System.IO.File]::ReadAllText($Path) | Should -Match 'Assert-M365UserPrincipalName \$UserPrincipalName'
    }
    It '<Name> ValidateSet parametresini ayni adli (harf duyarsiz) degiskenle ezmez (D-032)' -ForEach $script:ReportCode {
        # Kisit degiskende kalir: listede olmayan bir deger atanirsa script calisirken durur (32: iPadOS).
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        $sets = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] }, $true) |
                Where-Object { @($_.Attributes | Where-Object { $_.TypeName.Name -eq 'ValidateSet' }).Count -gt 0 } |
                ForEach-Object { $_.Name.VariablePath.UserPath })
        $bad = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.VariableExpressionAst] }, $true) |
                Where-Object { $sets -contains $_.Left.VariablePath.UserPath } | ForEach-Object { "$($_.Extent.StartLineNumber): $($_.Extent.Text)" })
        $bad | Should -BeNullOrEmpty
    }
    It '<Name> bilinmeyen gun sayisi icin 999 yazmaz (D-016)' -ForEach $script:ReportCode {
        [System.IO.File]::ReadAllText($Path) | Should -Not -Match '(\{|=|\n)\s*999\s*(\}|\r|\n)'
    }
    It '<Name> okuma hatasini yutan catch icermez (D-032)' -ForEach $script:ReportCode {
        # Hata ya scripti durdurur, ya Add-M365ReadError ile rapora girer, ya da asagida gerekcelidir.
        $allowed = @(
            '^Get-M365ExternalForwarding.*Get-Recipient'                  # satirda "cozulemedi", Harici sayilir
            '^Get-M365ExternalForwarding.*ruleReadError'                  # satirda "Okunamadı", ozet karti var
            '^Get-M365SharePointExternalSharing.*unreadSites'              # dongu sonunda Add-M365ReadError
            '^10-.*\$ctx = \$null'                 # baglam yoksa ileride acik hata
            '^Get-M365MfaStatus.*firstReadError'    # dongu sonunda Add-M365ReadError
        )
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        $bad = foreach ($c in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CatchClauseAst] }, $true)) {
            $body = $c.Body.Extent.Text
            if ($body -match 'Stop-M365Script|Add-M365ReadError|\bthrow\b') { continue }
            $calls = @($c.Parent.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) |
                    ForEach-Object { $_.GetCommandName() } | Where-Object { $_ -match '^(Get|Search|Invoke|Find)-' -and $_ -notmatch '^Get-(M365(Prop|OwnerName|DomainList)|Date|Command|Random|Module|InstalledModule|Content|Item)' } | Sort-Object -Unique)
            if ($calls.Count -eq 0) { continue }
            $id = '{0} [{1}] {2}' -f $Name, ($calls -join ','), ($body -replace '\s+', ' ')
            if (@($allowed | Where-Object { $id -match $_ }).Count -eq 0) { "$($c.Extent.StartLineNumber): $id" }
        }
        @($bad) | Should -BeNullOrEmpty
    }
    It '<Name> yalnizca Graph v1.0''da var olan uclari cagirir (D-034)' -ForEach @($script:ReportCode | Where-Object { [System.IO.File]::ReadAllText($_.Path) -match 'graph\.microsoft\.com/v1\.0/' }) {
        if (-not (Get-Command Find-MgGraphCommand -ErrorAction SilentlyContinue)) { Set-ItResult -Skipped -Because 'Microsoft.Graph.Authentication kurulu degil'; return }
        # SDK metadata'sinda bu yolla bulunmayan, Learn v1.0 belgesinde olan uclar
        $documented = @('/communications/callRecords', '/oauth2PermissionGrants', '/reports/getOneDriveUsageStorage')
        $text = [System.IO.File]::ReadAllText($Path)
        $uris = foreach ($m in [regex]::Matches($text, 'graph\.microsoft\.com/v1\.0(/[^"''?\s]+)')) { $m.Groups[1].Value -replace '\$\([^)]*\)', '{id}' -replace '\$\w+', '{id}' -replace '\(period=.*$', '' }
        # 33: $graphBase/$Kind
        $uris = @($uris) + @([regex]::Matches($text, "-Kind '(\w+)'") | ForEach-Object { "/deviceAppManagement/$($_.Groups[1].Value)" })
        $bad = foreach ($u in ($uris | Sort-Object -Unique)) {
            if ($documented -contains $u) { continue }
            $found = $null
            try { $found = @(Find-MgGraphCommand -Uri $u -ApiVersion v1.0 -ErrorAction Stop) } catch { $found = $null }
            if (-not $found) { try { $found = @(Find-MgGraphCommand -Uri "$u(period='{period}')" -ApiVersion v1.0 -ErrorAction Stop) } catch { $found = $null } }
            if (-not $found) { $u }
        }
        @($bad) | Should -BeNullOrEmpty
    }
    It '<Name> Get-MgUser icin -Property verir (D-033)' -ForEach @($script:ReportCode | Where-Object { [System.IO.File]::ReadAllText($_.Path) -match 'Get-MgUser\b' }) {
        # Learn user-list: $select yoksa AccountEnabled, onPremises*, CreatedDateTime vb. bos doner.
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        $bad = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-MgUser' }, $true) |
                Where-Object { $_.Extent.Text -notmatch '-Property\b' } | ForEach-Object { $_.Extent.StartLineNumber })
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

Describe 'Graph izinleri (IP-12)' -Tag 'Static' {
    BeforeAll {
        $script:Root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        # Microsoft Learn permissions reference'ta var olan delegated izinler (Faz 5.2'de denetlendi).
        # Yeni izin eklerken once Learn'de dogrulayin, sonra buraya ve docs\permissions.md'ye ekleyin.
        $script:KnownScopes = @(
            'AccessReview.Read.All', 'Application.Read.All', 'AttackSimulation.Read.All',
            'AuditLog.Read.All', 'BackupRestore-Configuration.Read.All', 'CallRecords.Read.All', 'ComplianceManager.Read.All',
            'DelegatedPermissionGrant.Read.All', 'DeviceManagementApps.Read.All',
            'DeviceManagementConfiguration.Read.All', 'DeviceManagementManagedDevices.Read.All',
            'Directory.Read.All', 'EntitlementManagement.Read.All', 'Group.Read.All', 'GroupMember.Read.All',
            'IdentityRiskEvent.Read.All', 'IdentityRiskyUser.Read.All', 'LicenseAssignment.Read.All',
            'Organization.Read.All', 'Policy.Read.All', 'Reports.Read.All', 'RoleManagement.Read.Directory',
            'SecurityAlert.Read.All', 'SecurityEvents.Read.All', 'ServiceHealth.Read.All',
            'User.Read.All', 'UserAuthenticationMethod.Read.All'
        )
        # Script basina istenen izinler: Connect-M365GraphService -Scopes argumanindaki dizeler;
        # arguman degiskense o degiskene yapilan atamalardaki dizeler (11: $mfaScopes).
        function Get-TestScriptScope([string]$Path) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
            $out = @()
            $cmds = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Connect-M365GraphService' }, $true)
            foreach ($c in $cmds) {
                $els = @($c.CommandElements)
                for ($i = 1; $i -lt $els.Count; $i++) {
                    if ($els[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $els[$i].ParameterName -eq 'Scopes') {
                        $arg = $els[$i + 1]
                        $nodes = @($arg)
                        if ($arg -is [System.Management.Automation.Language.VariableExpressionAst]) {
                            $vn = $arg.VariablePath.UserPath
                            $nodes = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq "`$$vn" }, $true))
                        }
                        foreach ($nd in $nodes) {
                            $out += @($nd.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $true) | ForEach-Object { $_.Value })
                        }
                    }
                }
            }
            @($out | Sort-Object -Unique)
        }
        # docs\permissions.md matrisinden script numarasi -> izinler (yalnizca "Izinler" sutunu).
        $script:DocScopes = @{}
        foreach ($line in [IO.File]::ReadAllLines((Join-Path $script:Root 'docs\permissions.md'))) {
            if ($line -notmatch '^\|\s*(\d\d(?:,\s*\d\d)*)\s*\|([^|]*)\|') { continue }
            $ids = $Matches[1] -split ',\s*'
            $scopes = @([regex]::Matches($Matches[2], '`([^`]+)`') | ForEach-Object { $_.Groups[1].Value })
            foreach ($id in $ids) { $script:DocScopes[$id] = $scopes }
        }
    }

    It 'her rapor scripti yalnizca Learn''de var olan izinleri ister (ornek: DeviceAppManagement.Read.All yoktur)' {
        $bad = foreach ($f in Get-ChildItem -LiteralPath $script:Root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' }) {
            foreach ($s in Get-TestScriptScope $f.FullName) {
                if ($script:KnownScopes -notcontains $s) { "$($f.Name): $s" }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }
    It 'docs\permissions.md her Graph scriptinin izinlerini birebir listeler' {
        $diff = foreach ($f in Get-ChildItem -LiteralPath $script:Root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' }) {
            $have = @(Get-TestScriptScope $f.FullName)
            if ($have.Count -eq 0) { continue }
            $id = $f.Name.Substring(0, 2)
            if (-not $script:DocScopes.ContainsKey($id)) { "$id belgede yok"; continue }
            $doc = @($script:DocScopes[$id] | Sort-Object -Unique)
            if (($have -join ',') -ne ($doc -join ',')) { "$id script=[$($have -join ',')] belge=[$($doc -join ',')]" }
        }
        @($diff) | Should -BeNullOrEmpty
    }
    It 'Directory.Read.All yalnizca gerekcesi belgelenen scriptlerde istenir' {
        $allowed = @('11', '13', '14', '49', '54', '60', '69')
        $extra = foreach ($f in Get-ChildItem -LiteralPath $script:Root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' }) {
            if ((Get-TestScriptScope $f.FullName) -contains 'Directory.Read.All' -and $allowed -notcontains $f.Name.Substring(0, 2)) { $f.Name }
        }
        @($extra) | Should -BeNullOrEmpty
    }
    It '34 oturum acma kaydinda SDK''daki AppliedConditionalAccessPolicies alanini okur' {
        $text = [IO.File]::ReadAllText((Join-Path $script:Root 'src\M365Reports\Collectors\Entra\Get-M365ConditionalAccessSignIn.ps1'))
        $text | Should -Match "'AppliedConditionalAccessPolicies'"
        $text | Should -Not -Match '\$signIn\.ConditionalAccessPolicies'
        [IO.File]::ReadAllText((Join-Path $script:Root '_Common\dev\mocks.ps1')) | Should -Not -Match '(?m)^\s*ConditionalAccessPolicies\s*='
    }
}

Describe 'Graph SDK cmdlet varligi (Faz 5.2b)' -Tag 'Static' {
    BeforeAll {
        $script:Root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        # Rapor scriptlerinde cagrilan ve mocks.ps1'de tanimlanan *-Mg* komutlari (yorumlar haric, AST).
        function Get-TestMgName([string]$Path, [switch]$Definitions) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
            if ($Definitions) {
                $names = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object { $_.Name }
            }
            else {
                $names = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() }
            }
            @($names | Where-Object { $_ -match '^[A-Za-z]+-Mg[A-Za-z]+$' } | Sort-Object -Unique)
        }
    }
    It '40 SDK''da olmayan Get-MgPolicyExternalIdentitiesPolicy''yi cagirmaz, mock da tanimlamaz' {
        Get-TestMgName (Join-Path $script:Root 'src\M365Reports\Collectors\Entra\Get-M365ExternalCollaboration.ps1') | Should -Not -Contain 'Get-MgPolicyExternalIdentitiesPolicy'
        Get-TestMgName (Join-Path $script:Root '_Common\dev\mocks.ps1') -Definitions | Should -Not -Contain 'Get-MgPolicyExternalIdentitiesPolicy'
    }
    It 'rapor scriptlerindeki ve mock''lardaki her *-Mg* komutu Graph SDK''da vardir (Find-MgGraphCommand)' -Skip:(-not $script:HasGraphSdk) {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        $auth = @(Get-Command -Module Microsoft.Graph.Authentication | ForEach-Object { $_.Name })
        $names = @(Get-ChildItem -LiteralPath $script:Root -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' } | ForEach-Object { Get-TestMgName $_.FullName })
        $names += @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'src\M365Reports\Collectors') -Recurse -File -Filter '*.ps1' | ForEach-Object { Get-TestMgName $_.FullName })
        $names += Get-TestMgName (Join-Path $script:Root '_Common\dev\mocks.ps1') -Definitions
        $missing = foreach ($n in ($names | Sort-Object -Unique)) {
            if ($auth -contains $n) { continue }
            try { $null = Find-MgGraphCommand -Command $n -ErrorAction Stop } catch { $n }
        }
        @($missing) | Should -BeNullOrEmpty
    }
}

Describe 'Guvenlik politikasi (SECURITY.md, Faz 5.5)' -Tag 'Static' {
    BeforeAll {
        $script:SecRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        $script:SecPath = Join-Path $script:SecRoot 'SECURITY.md'
        $script:SecText = if (Test-Path -LiteralPath $script:SecPath) { [IO.File]::ReadAllText($script:SecPath, [Text.Encoding]::UTF8) } else { '' }
        # GitHub baslik capasi (README'nin github.com'daki ciktisiyla dogrulandi, 2026-12-21): kucuk harf,
        # harf/isaret/rakam/bosluk/tire/alt cizgi disindakiler atilir, bosluk -> tire. JavaScript toLowerCase
        # gibi 'I-noktali' (U+0130) -> 'i' + U+0307: "Kimlik Dogrulama ve Izinler" -> kimlik-doğrulama-ve-i̇zinler.
        function Get-TestMdAnchor([string]$Heading) {
            $h = $Heading.Trim().Replace([string][char]0x130, 'i' + [char]0x307)
            ($h.ToLowerInvariant() -replace '[^\p{L}\p{M}\p{Nd}\s_-]', '') -replace '\s', '-'
        }
        function Get-TestMdAnchors([string]$File) {
            @([IO.File]::ReadAllLines($File, [Text.Encoding]::UTF8) | Where-Object { $_ -match '^#{1,6}\s+' } |
                ForEach-Object { Get-TestMdAnchor ($_ -replace '^#{1,6}\s+', '') })
        }
    }
    It 'depo kokunde SECURITY.md var (GitHub: kok, .github veya docs)' {
        Test-Path -LiteralPath $script:SecPath | Should -BeTrue
    }
    It 'zorunlu bolumleri icerir: <Heading>' -ForEach @(
        @{ Heading = 'English summary' }
        @{ Heading = 'Desteklenen sürümler' }
        @{ Heading = 'Güvenlik açığı bildirme' }
        @{ Heading = 'Kapsam' }
        @{ Heading = 'Bildirimden sonra' }
    ) {
        $script:SecText | Should -Match ('(?m)^#{2,3}\s+' + [regex]::Escape($Heading) + '\s*$')
    }
    It 'GitHub gizli bildirim kanalini ve Microsoft hizmetleri icin MSRC''yi gosterir' {
        $script:SecText | Should -Match 'Report a vulnerability'
        $script:SecText | Should -Match 'https://msrc\.microsoft\.com/create-report'
        $script:SecText | Should -Match 'security/advisories'
    }
    It 'e-posta adresi yayimlamaz (kanal yalnizca GitHub gizli bildirim, D-029)' {
        $script:SecText | Should -Not -Match '[\w.+-]+@[\w-]+\.[\w.-]+'
    }
    It 'goreli baglantilar var olan dosya ve basliga gider' {
        $bad = foreach ($m in [regex]::Matches($script:SecText, '\]\(([^)\s]+)\)')) {
            $target = $m.Groups[1].Value
            if ($target -match '^(https?|mailto):') { continue }
            $file, $anchor = $target -split '#', 2
            $full = if ($file) { Join-Path $script:SecRoot ($file -replace '/', '\') } else { $script:SecPath }
            if (-not (Test-Path -LiteralPath $full)) { "$target (dosya yok)"; continue }
            if ($anchor -and ((Get-TestMdAnchors $full) -notcontains [Uri]::UnescapeDataString($anchor))) { "$target (baslik yok)" }
        }
        @($bad) | Should -BeNullOrEmpty
    }
    It 'README icindeki baslik baglantilari GitHub capasina gider (ornek: I-noktali basliklar)' {
        $readme = Join-Path $script:SecRoot 'README.md'
        $anchors = Get-TestMdAnchors $readme
        $bad = foreach ($m in [regex]::Matches([IO.File]::ReadAllText($readme, [Text.Encoding]::UTF8), '\]\(#([^)\s]+)\)')) {
            $a = [Uri]::UnescapeDataString($m.Groups[1].Value)
            if ($anchors -notcontains $a) { "#$a" }
        }
        @($bad | Sort-Object -Unique) | Should -BeNullOrEmpty
    }
    It 'README katki bolumu guvenlik aciklarini SECURITY.md''ye yonlendirir' {
        [IO.File]::ReadAllText((Join-Path $script:SecRoot 'README.md'), [Text.Encoding]::UTF8) | Should -Match '\]\(SECURITY\.md\)'
    }
}

Describe 'Modul bagimliliklari (IP-11 / SA-05)' -Tag 'Static' {
    BeforeAll {
        $script:DepRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        $script:PinPath = Join-Path $script:DepRoot 'src\M365Reports\requirements.psd1'
        $script:Pins = if (Test-Path -LiteralPath $script:PinPath) { (Import-PowerShellDataFile -LiteralPath $script:PinPath).Modules } else { @{} }
        # Collector adi -> cagirdigi *-Mg* komutlari; ince scriptin modul denetimine eklenir (Faz 6).
        $script:CollectorCalls = @{}
        foreach ($f in Get-ChildItem -LiteralPath (Join-Path $script:DepRoot 'src\M365Reports\Collectors') -Recurse -File -Filter '*.ps1') {
            $cAst = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
            $script:CollectorCalls[$f.BaseName] = @($cAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ -match '^[A-Za-z]+-Mg[A-Za-z]+$' })
        }
        # Script -> bildirdigi moduller (Assert-M365Modules cagrisi ve $requiredModules atamalari) ve cagirdigi *-Mg* komutlari.
        $script:Declared = @{}; $script:MgCalls = @{}
        foreach ($f in Get-ChildItem -LiteralPath $script:DepRoot -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' -and $_.Name -notlike '00-*' }) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
            $cmds = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
            $src = @($cmds | Where-Object { $_.GetCommandName() -eq 'Assert-M365Modules' })
            $src += @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$requiredModules' }, $true))
            $id = $f.Name.Substring(0, 2)
            $script:Declared[$id] = @($src | ForEach-Object { $_.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -ne 'BareWord' }, $true) } | ForEach-Object { $_.Value } | Sort-Object -Unique)
            $called = @($cmds | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
            $called += @($called | Where-Object { $script:CollectorCalls.ContainsKey($_) } | ForEach-Object { $script:CollectorCalls[$_] })
            $script:MgCalls[$id] = @($called | Where-Object { $_ -match '^[A-Za-z]+-Mg[A-Za-z]+$' } | Sort-Object -Unique)
        }
        $script:AllDeclared = @($script:Declared.Values | ForEach-Object { $_ } | Sort-Object -Unique)
    }
    It 'requirements.psd1 tam olarak scriptlerin bildirdigi modulleri listeler' {
        $script:AllDeclared.Count | Should -BeGreaterThan 0
        @($script:Pins.Keys | Sort-Object) | Should -Be $script:AllDeclared
    }
    It 'her surum tam surumdur ve tum Microsoft.Graph.* modulleri ayni surumdedir' {
        $script:Pins.Count | Should -BeGreaterThan 0
        foreach ($k in $script:Pins.Keys) { $script:Pins[$k] | Should -Match '^\d+(\.\d+){2,3}$' -Because $k }
        @($script:Pins.Keys | Where-Object { $_ -like 'Microsoft.Graph.*' } | ForEach-Object { $script:Pins[$_] } | Sort-Object -Unique).Count | Should -Be 1
    }
    It '00 kategorileri requirements.psd1 ile ayni modulleri kapsar' {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:DepRoot '00-Install-M365Modules.ps1'), [ref]$tokens, [ref]$errors)
        $cat = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$moduleCategories' }, $true)
        $names = @($cat.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -ne 'BareWord' }, $true) | ForEach-Object { $_.Value } | Sort-Object -Unique)
        $names | Should -Be @($script:Pins.Keys | Sort-Object)
    }
    It 'Import-PowerShellDataFile kullanilmaz (PS 7''den baslatilan 5.1 surecinde bulunamiyor)' {
        $bad = foreach ($f in @(Get-ChildItem -LiteralPath $script:DepRoot -Filter '*.ps1') + @(Get-ChildItem -LiteralPath (Join-Path $script:DepRoot 'src') -Recurse -File -Filter '*.ps*1')) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
            foreach ($c in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Import-PowerShellDataFile' }, $true)) { "$($f.Name):$($c.Extent.StartLineNumber)" }
        }
        @($bad) | Should -BeNullOrEmpty
    }
    It 'Install-Module cagrilari -RequiredVersion kullanir, -AllowClobber kullanmaz; Update-Module yok' {
        $bad = foreach ($p in '00-Install-M365Modules.ps1', 'src\M365Reports\Core\ReportOutput.ps1') {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:DepRoot $p), [ref]$tokens, [ref]$errors)
            foreach ($c in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in 'Install-Module', 'Update-Module' }, $true)) {
                if ($c.GetCommandName() -eq 'Update-Module' -or $c.Extent.Text -notmatch '-RequiredVersion' -or $c.Extent.Text -match '-AllowClobber') { "${p}:$($c.Extent.StartLineNumber)" }
            }
        }
        @($bad) | Should -BeNullOrEmpty
    }
    It 'scriptler cagirdiklari *-Mg* komutlarinin modulunu bildirir' -Skip:(-not $script:HasGraphSdk) {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        $auth = @(Get-Command -Module Microsoft.Graph.Authentication | ForEach-Object { $_.Name })
        $map = @{}
        foreach ($n in ($script:MgCalls.Values | ForEach-Object { $_ } | Sort-Object -Unique)) {
            if ($auth -contains $n) { continue }
            $map[$n] = 'Microsoft.Graph.' + @(Find-MgGraphCommand -Command $n -ApiVersion v1.0 -ErrorAction Stop)[0].Module
        }
        $bad = foreach ($id in $script:MgCalls.Keys) {
            foreach ($n in $script:MgCalls[$id]) { if ($map.ContainsKey($n) -and $script:Declared[$id] -notcontains $map[$n]) { "${id}: $n -> $($map[$n])" } }
        }
        @($bad) | Should -BeNullOrEmpty
    }
}

Describe 'Modul yapisi (Faz 6, D-031)' -Tag 'Static' {
    BeforeAll {
        $script:ModRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..\src\M365Reports')).Path
        $script:Manifest = Import-PowerShellDataFile -LiteralPath (Join-Path $script:ModRoot 'M365Reports.psd1')
    }
    It 'modul lisansi depo lisansiyla aynidir ve iki telif sahibini de tasir (MIT)' {
        $read = { param($p) [System.IO.File]::ReadAllText($p) -replace '\r', '' }
        $text = & $read (Join-Path $script:ModRoot 'LICENSE')
        $text | Should -BeExactly (& $read (Join-Path $script:ModRoot '..\..\LICENSE'))
        foreach ($owner in 'Ryan Adams', 'Mustafa Gültekin') {
            $text | Should -Match ('Copyright \(c\) 2026 ' + $owner)
            $script:Manifest.Copyright | Should -Match $owner
        }
    }
    It 'paket bilgileri PowerShell Gallery kurallarina uyar' {
        $script:Manifest.ModuleVersion | Should -Match '^\d+\.\d+\.\d+$'
        $ps = $script:Manifest.PrivateData.PSData
        if ($ps.ContainsKey('Prerelease')) { $ps.Prerelease | Should -Match '^-?[0-9A-Za-z]+$' }   # nokta ve + kabul edilmez
        foreach ($k in 'LicenseUri', 'ProjectUri', 'ReleaseNotes') { $ps[$k] | Should -Match '^https://github\.com/LordofWisdom/' }
        @($ps.Tags | Where-Object { $_ -match '\s' }).Count | Should -Be 0
        $script:Manifest.Author | Should -Not -BeNullOrEmpty
        $script:Manifest.Description | Should -Not -BeNullOrEmpty
        # Klasor oldugu gibi paketlenir: beklenmeyen dosya galeriye gitmemeli.
        @(Get-ChildItem -LiteralPath $script:ModRoot | ForEach-Object { $_.Name } | Sort-Object) -join ',' |
            Should -Be 'Collectors,Core,LICENSE,M365Reports.psd1,M365Reports.psm1,README.md,reports.json,requirements.psd1'
        @(Get-ChildItem -LiteralPath $script:ModRoot -Recurse -File | Where-Object { $_.Extension -notin '.ps1', '.psm1', '.psd1', '.json', '.md', '' }).Count | Should -Be 0
    }
    It 'modul belgesindeki komutlar genel API''dedir' {
        $doc = [IO.File]::ReadAllText((Join-Path $script:ModRoot 'README.md'))
        $names = @([regex]::Matches($doc, '\b(?:Get|Connect|Close|Export)-M365\w+') | ForEach-Object { $_.Value } | Sort-Object -Unique)
        $names.Count | Should -BeGreaterThan 3
        foreach ($n in $names) { $script:Manifest.FunctionsToExport | Should -Contain $n }
    }
    It 'genel API sabittir: yeni ya da kaldirilan fonksiyon bilerek degistirilmeli' {
        @($script:Manifest.FunctionsToExport | Sort-Object) | Should -Be @(
            'Close-M365Session',
            'Connect-M365Compliance',
            'Connect-M365ExchangeOnline',
            'Connect-M365GraphService',
            'Connect-M365PowerBI',
            'Connect-M365PowerPlatform',
            'Connect-M365SharePoint',
            'Export-M365Report',
            'Get-M365AccessPackage',
            'Get-M365AccessReview',
            'Get-M365AdminActivity',
            'Get-M365AppProtectionPolicy',
            'Get-M365AppRegistration',
            'Get-M365AttackSimulation',
            'Get-M365AuditLogRecord',
            'Get-M365AuthenticationRegistration',
            'Get-M365BackupPolicy',
            'Get-M365CloudAppAlert',
            'Get-M365CommunicationCompliancePolicy',
            'Get-M365ConditionalAccessPolicy',
            'Get-M365ConditionalAccessSignIn',
            'Get-M365DefenderDevice',
            'Get-M365DeviceCompliance',
            'Get-M365DeviceConfigurationProfile',
            'Get-M365DlpPolicy',
            'Get-M365EDiscoveryCase',
            'Get-M365EopPolicy',
            'Get-M365ExternalCollaboration',
            'Get-M365ExternalForwarding',
            'Get-M365FileDeletion',
            'Get-M365GroupExpiration',
            'Get-M365GroupMembership',
            'Get-M365GuestUser',
            'Get-M365HybridIdentity',
            'Get-M365IdentityRisk',
            'Get-M365InactiveUser',
            'Get-M365InformationBarrierPolicy',
            'Get-M365InsiderRiskAlert',
            'Get-M365JournalArchive',
            'Get-M365LicenseChange',
            'Get-M365LicenseUsage',
            'Get-M365MailboxDatabase',
            'Get-M365MailboxPermission',
            'Get-M365MailboxSize',
            'Get-M365MailFlowRule',
            'Get-M365ManagedDevice',
            'Get-M365MessageTrace',
            'Get-M365MfaStatus',
            'Get-M365MobileApp',
            'Get-M365NetworkConnectivity',
            'Get-M365OneDriveUsage',
            'Get-M365PimAssignment',
            'Get-M365PowerApp',
            'Get-M365PowerAutomateFlow',
            'Get-M365PowerBIWorkspace',
            'Get-M365PowerPlatformDlpPolicy',
            'Get-M365PowerPlatformEnvironment',
            'Get-M365PrivilegedRoleAssignment',
            'Get-M365QuarantineMessage',
            'Get-M365RetentionPolicy',
            'Get-M365RiskySignIn',
            'Get-M365RoomMailbox',
            'Get-M365SecureScore',
            'Get-M365SensitivityLabel',
            'Get-M365ServiceHealthIssue',
            'Get-M365ServicePrincipalPermission',
            'Get-M365SharePointExternalSharing',
            'Get-M365SharePointHubSite',
            'Get-M365SharePointInactiveSite',
            'Get-M365SharePointSite',
            'Get-M365TeamChannel',
            'Get-M365TeamExternalAccess',
            'Get-M365TeamLifecycle',
            'Get-M365TeamsAppCatalog',
            'Get-M365TeamsCallRecord',
            'Get-M365TeamsPolicy',
            'Get-M365TeamsVoiceUser',
            'Get-M365ThreatProtection',
            'Get-M365UnusedLicense',
            'Get-M365UsageAnalytics',
            'Get-M365UserLicense',
            'Get-M365VivaAdoption'
        )
    }
    It 'RequiredModules yok: her rapor yalnizca kendi modullerini denetler' {
        $script:Manifest.ContainsKey('RequiredModules') | Should -BeFalse
    }
    It 'uyumluluk katmani fonksiyon tanimlamaz' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:ModRoot '..\..\_Common\M365-ReportOutput.ps1'), [ref]$null, [ref]$null)
        @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) | Should -BeNullOrEmpty
    }
    It '<Name> dosya adiyla ayni tek fonksiyonu tanimlar, disa acilir ve sonuc nesnesi dondurur' -ForEach $script:Collectors {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        @($ast.EndBlock.Statements | ForEach-Object { $_.Name }) | Should -Be @($Function)
        $script:Manifest.FunctionsToExport | Should -Contain $Function
        @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() }) | Should -Contain 'New-M365ReportResult'
    }
    It '<Name> her parametresini kullanir ve numarali script hepsini iletir' -ForEach $script:Collectors {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        $pb = $ast.EndBlock.Statements[0].Body.ParamBlock
        $declared = @($pb.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        $used = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true) |
                Where-Object { $_.Extent.StartOffset -gt $pb.Extent.EndOffset } | ForEach-Object { $_.VariablePath.UserPath })
        @($declared | Where-Object { $_ -notin $used }) | Should -BeNullOrEmpty -Because 'etkisiz parametre'

        $root = Join-Path $script:ModRoot '..\..'
        $callers = @(Get-ChildItem -LiteralPath $root -Filter '*.ps1' | Where-Object { [IO.File]::ReadAllText($_.FullName) -match "\b$Function\b" })
        $callers.Count | Should -Be 1 -Because 'her collector bir numarali rapora aittir'
        $cAst = [System.Management.Automation.Language.Parser]::ParseFile($callers[0].FullName, [ref]$null, [ref]$null)
        $call = $cAst.Find({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq $Function }, $true)
        $passed = @($call.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
        @($declared | Where-Object { $_ -notin $passed }) | Should -BeNullOrEmpty -Because 'iletilmeyen parametre scriptte sessizce etkisiz kalir'
        # Script artik kendisi veri okumaz; yardimda yazan izinler scriptin istedigi izinlerdir.
        # Izinli Get-*: yerel bilgi, oturum baglami, okuma hatasi listesi ve collector'in kendisi.
        $callerCommands = @($cAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        @($callerCommands | Where-Object { $_ -match '^Get-|-Mg[A-Z]|^Invoke-(M365|Mg|RestMethod|WebRequest)|^Search-' } |
            Where-Object { $_ -notin @('Get-Date', 'Get-Command', 'Get-MgContext', 'Get-M365ReadError', 'Get-M365PropValue', 'Get-M365SkuName', $Function) }) | Should -BeNullOrEmpty
        # Yardimda yazan baglanti komutlari scriptin kullandiklariyla ayni olmali.
        $helpText = [regex]::Match([IO.File]::ReadAllText($Path), '(?s)<#.*?#>').Value
        $connects = @([regex]::Matches($helpText, '\bConnect-(M365\w+|MicrosoftTeams)') | ForEach-Object { $_.Value } | Sort-Object -Unique)
        $used = @($callerCommands | Where-Object { $_ -match '^Connect-' } | Sort-Object -Unique)
        ($connects -join ',') | Should -Be ($used -join ',')
        $scopeLine = [regex]::Match([IO.File]::ReadAllText($Path), '(?m)Connect-M365GraphService -Scopes (.+)$').Groups[1].Value
        $scopes = @([regex]::Matches($scopeLine, '[A-Za-z]+(\.[A-Za-z]+)+') | ForEach-Object { $_.Value })
        if ($connects -contains 'Connect-M365GraphService') { $scopes.Count | Should -BeGreaterThan 0 }
        $callerText = [IO.File]::ReadAllText($callers[0].FullName)
        @($scopes | Where-Object { $callerText -notmatch [regex]::Escape($_) }) | Should -BeNullOrEmpty
    }
    It '<Name> cagiranin oturumunu kapatmaz, soru sormaz, baglanmaz, dosya yazmaz' -ForEach $script:Collectors {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
        @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ExitStatementAst] }, $true)) | Should -BeNullOrEmpty
        $calls = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        @($calls | Where-Object { $_ -match '^(Stop-M365Script|Assert-M365|Read-Host$|Connect-|Disconnect-|Close-M365|Export-)' }) | Should -BeNullOrEmpty
    }
}

Describe 'Rapor katalogu (Faz 6.8)' -Tag 'Static' {
    BeforeAll {
        $script:CatRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
        $script:CatFile = Join-Path $script:CatRoot 'src\M365Reports\reports.json'
        # PS 5.1'de ConvertFrom-Json diziyi tek nesne olarak verir; once degiskene alinir.
        $parsed = [IO.File]::ReadAllText($script:CatFile) | ConvertFrom-Json
        $script:Catalog = @($parsed)
        $script:CatById = @{}
        foreach ($r in $script:Catalog) { $script:CatById[$r.Id] = $r }
        $script:CatScripts = @(Get-ChildItem -LiteralPath $script:CatRoot -Filter '*.ps1' | Where-Object { $_.Name -match '^\d\d-' -and $_.Name -notlike '00-*' } | Sort-Object Name)
        $script:CatCollectors = @{}
        foreach ($f in Get-ChildItem -LiteralPath (Join-Path $script:CatRoot 'src\M365Reports\Collectors') -Recurse -File -Filter '*.ps1') { $script:CatCollectors[$f.BaseName] = $f.Directory.Name }
        # Script numarasi -> AST'ten okunan baglanti komutlari, moduller, cagrilan collector ve rapor basligi
        $script:CatActual = @{}
        foreach ($f in $script:CatScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
            $cmds = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
            $names = @($cmds | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
            $src = @($cmds | Where-Object { $_.GetCommandName() -eq 'Assert-M365Modules' })
            $src += @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$requiredModules' }, $true))
            $title = $null
            foreach ($c in @($cmds | Where-Object { $_.GetCommandName() -eq 'Export-M365Report' })) {
                $els = @($c.CommandElements)
                for ($i = 1; $i -lt $els.Count - 1; $i++) { if ($els[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $els[$i].ParameterName -eq 'Title') { $title = $els[$i + 1].Value } }
            }
            $script:CatActual[$f.Name.Substring(0, 2)] = [pscustomobject]@{
                Title = $title
                Function = @($names | Where-Object { $script:CatCollectors.ContainsKey($_) } | Sort-Object -Unique)
                Connect = @($names | Where-Object { $_ -match '^Connect-(M365|MicrosoftTeams$)' } | Sort-Object -Unique)
                Modules = @($src | ForEach-Object { $_.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -ne 'BareWord' }, $true) } | ForEach-Object { $_.Value } | Sort-Object -Unique)
            }
        }
        $script:CatDocScopes = @{}
        foreach ($line in [IO.File]::ReadAllLines((Join-Path $script:CatRoot 'docs\permissions.md'))) {
            if ($line -notmatch '^\|\s*(\d\d(?:,\s*\d\d)*)\s*\|([^|]*)\|') { continue }
            $ids = $Matches[1] -split ',\s*'
            $scopes = @([regex]::Matches($Matches[2], '`([^`]+)`') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
            foreach ($id in $ids) { $script:CatDocScopes[$id] = $scopes }
        }
    }
    It 'her rapor scripti katalogda bir kez ve dosya adiyla yer alir' {
        @($script:Catalog | ForEach-Object { $_.Script }) | Should -Be @($script:CatScripts | ForEach-Object { $_.Name })
        @($script:Catalog | Where-Object { $_.Id -ne $_.Script.Substring(0, 2) }) | Should -BeNullOrEmpty
    }
    It 'baslik, baglanti komutu ve moduller scriptle aynidir' {
        $diff = foreach ($r in $script:Catalog) {
            $a = $script:CatActual[$r.Id]
            if ($r.Title -cne $a.Title) { "$($r.Id) Title" }
            if ((@($r.Connect) -join ',') -ne ($a.Connect -join ',')) { "$($r.Id) Connect: $($a.Connect -join ',')" }
            if ((@($r.Modules) -join ',') -ne ($a.Modules -join ',')) { "$($r.Id) Modules: $($a.Modules -join ',')" }
        }
        @($diff) | Should -BeNullOrEmpty
    }
    It 'fonksiyon ve hizmet modulle aynidir; fonksiyonu olmayan tek rapor 55''tir' {
        $diff = foreach ($r in $script:Catalog) {
            $a = $script:CatActual[$r.Id]
            if (([string]$r.Function) -ne ($a.Function -join ',')) { "$($r.Id) Function: $($a.Function -join ',')" }
            elseif ($r.Function -and $r.Service -ne $script:CatCollectors[$r.Function]) { "$($r.Id) Service" }
        }
        @($diff) | Should -BeNullOrEmpty
        @($script:Catalog | Where-Object { -not $_.Function } | ForEach-Object { $_.Id }) | Should -Be @('55')
        @($script:Catalog | Where-Object { $_.Function } | ForEach-Object { $_.Function } | Sort-Object) | Should -Be @($script:CatCollectors.Keys | Sort-Object)
    }
    It 'Graph izinleri docs\permissions.md ile, moduller requirements.psd1 ile aynidir' {
        $diff = foreach ($r in $script:Catalog) {
            $doc = @(if ($script:CatDocScopes.ContainsKey($r.Id)) { $script:CatDocScopes[$r.Id] })
            if ((@($r.GraphScopes) -join ',') -ne ($doc -join ',')) { "$($r.Id) katalog=[$(@($r.GraphScopes) -join ',')] belge=[$($doc -join ',')]" }
        }
        @($diff) | Should -BeNullOrEmpty
        $pins = (Import-PowerShellDataFile -LiteralPath (Join-Path $script:CatRoot 'src\M365Reports\requirements.psd1')).Modules
        @($script:Catalog | ForEach-Object { $_.Modules } | Sort-Object -Unique) | Should -Be @($pins.Keys | Sort-Object)
    }
}

Describe 'CI butun testleri calistirir' -Tag 'Static' {
    BeforeAll {
        Import-Module (Join-Path $PSScriptRoot '..\TestHelpers.psm1') -Force
        $script:All = @((Get-M365TestFile).FullName)
        $yml = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\.github\workflows\ci.yml'))
        $script:Jobs = @([regex]::Matches($yml, "shell: (\w+), suite: ([\w-]+), tags: '([^']*)', part: '([^']*)'") | ForEach-Object {
                [pscustomobject]@{ Shell = $_.Groups[1].Value; Suite = $_.Groups[2].Value; Tags = $_.Groups[3].Value; Part = $_.Groups[4].Value }
            })
    }
    It 'her test dosyasi <Count> parcanin tam olarak birindedir' -ForEach @(@{ Count = 2 }, @{ Count = 3 }, @{ Count = 5 }) {
        $seen = @(foreach ($i in 1..$Count) { (Get-M365TestFile -Part "$i/$Count").FullName })
        ($seen | Sort-Object) -join '|' | Should -Be (($script:All | Sort-Object) -join '|')
    }
    It 'gecersiz parca reddedilir: <_>' -ForEach @('0/3', '4/3', '3', 'a/b') {
        { Get-M365TestFile -Part $_ } | Should -Throw
    }
    It '5.1 isleri Unit, Static ve Contract etiketlerinin tamamini calistirir' {
        $ps5 = @($script:Jobs | Where-Object { $_.Shell -eq 'powershell' })
        @($ps5 | Where-Object { $_.Tags -eq 'Unit,Static' -and -not $_.Part }).Count | Should -Be 1
        $parts = @($ps5 | Where-Object { $_.Tags -eq 'Contract' } | ForEach-Object { $_.Part })
        $total = [int]($parts[0] -split '/')[1]
        ($parts | Sort-Object) -join ',' | Should -Be ((1..$total | ForEach-Object { "$_/$total" }) -join ',')
    }
    It 'her test blogu CI''da calisan bir etiket tasir' {
        foreach ($f in $script:All) {
            foreach ($m in [regex]::Matches([IO.File]::ReadAllText($f), '(?m)^Describe .+$')) {
                $m.Value | Should -Match "-Tag .*'(Unit|Static|Contract)'" -Because $f
            }
        }
    }
}
