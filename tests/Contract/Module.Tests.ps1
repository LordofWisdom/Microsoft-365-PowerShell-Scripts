#requires -Version 5.1
# Modul ayri surecte, mock'larla ice aktarilir (Faz 6.1). Gercek tenant'a baglanilmaz.

BeforeAll {
    $script:Root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
    $script:Engine = if ($env:M365_TEST_ENGINE) { $env:M365_TEST_ENGINE } else { 'powershell.exe' }
    function Invoke-TestChild([string[]]$Body, [string]$Name) {
        $file = Join-Path $TestDrive "$Name.ps1"
        [IO.File]::WriteAllLines($file, $Body, (New-Object Text.UTF8Encoding($true)))
        $ErrorActionPreference = 'Continue'   # PS 5.1: 2>&1 ile gelen stderr 'Stop' altinda hata firlatir
        $out = & $script:Engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $file 2>&1
        [pscustomobject]@{ Exit = $LASTEXITCODE; Text = ($out | Out-String) }
    }
}

Describe 'M365Reports modulu (Faz 6.1)' -Tag 'Contract' {
    BeforeAll {
        $q = $script:Root.Replace("'", "''")
        $rep = (Join-Path $TestDrive 'rapor').Replace("'", "''")
        $script:Run = Invoke-TestChild -Name 'modul' -Body @(
            "Set-Location -LiteralPath '$q'"
            '. .\_Common\dev\mocks.ps1'
            '$ErrorActionPreference = ''Stop'''
            'Import-Module .\src\M365Reports\M365Reports.psd1'
            '"EXPORT=" + ((Get-Command Export-M365Report).Module.ExportedFunctions.Keys -join '','')'
            '"CORE=" + [bool](Get-Command Stop-M365Script -ErrorAction SilentlyContinue)'
            '$null = Connect-M365GraphService -Scopes ''User.Read.All'''
            '$g = Get-M365GuestUser -InactiveOnly'
            '"GUEST=$($g.Rows.Count)/$($g.Summary.GuestTotal)"'
            '"RISK=" + (Get-M365RiskySignIn).Rows.Count'
            "`$f = Export-M365Report -Data `$g.Rows -Title 'T' -BaseName 'T' -Notes `$g.Notes -ReadErrors `$g.ReadErrors -OutputDirectory '$rep' -NoPrompt"
            '"FILES=" + ((Test-Path $f.Html) -and (Test-Path $f.Xlsx))'
            '$env:M365_MOCK_RISK_HIDDEN = ''1'''
            'try { $null = Get-M365RiskySignIn; ''HIDDEN=yok'' } catch { ''HIDDEN=hata'' }'
            '"SON"'
        )
    }
    It 'yalnizca genel API''yi acar' {
        $script:Run.Text | Should -Match 'EXPORT=\S*Get-M365GuestUser'
        $script:Run.Text | Should -Match 'CORE=False'
    }
    It 'collector satir ve filtre oncesi toplam dondurur' {
        $script:Run.Text | Should -Match 'GUEST=(\d+)/(\d+)'
        $null = $script:Run.Text -match 'GUEST=(\d+)/(\d+)'
        [int]$Matches[2] | Should -BeGreaterThan ([int]$Matches[1])
        $script:Run.Text | Should -Match 'RISK=[1-9]'
    }
    It 'modulden HTML ve XLSX uretilir' { $script:Run.Text | Should -Match 'FILES=True' }
    It 'collector hatasi cagiranin oturumunu kapatmaz' {
        $script:Run.Text | Should -Match 'HIDDEN=hata'
        $script:Run.Text | Should -Match 'SON'
        $script:Run.Exit | Should -Be 0
    }
}

# Galeriden kuruldugunda depo yoktur: yalnizca modul klasoru, PSModulePath uzerinden adla yuklenir.
Describe 'Modul depo olmadan calisir (paket)' -Tag 'Contract' {
    BeforeAll {
        $modules = Join-Path $TestDrive 'Modules'
        $manifest = Import-LocalizedData -BaseDirectory (Join-Path $script:Root 'src\M365Reports') -FileName 'M365Reports.psd1'
        $target = Join-Path $modules "M365Reports\$($manifest.ModuleVersion)"
        $null = New-Item -ItemType Directory -Force -Path $target
        Copy-Item -Path (Join-Path $script:Root 'src\M365Reports\*') -Destination $target -Recurse
        $rep = (Join-Path $TestDrive 'paket-rapor').Replace("'", "''")
        $script:Pkg = Invoke-TestChild -Name 'paket' -Body @(
            "Set-Location -LiteralPath '$($TestDrive.ToString().Replace("'", "''"))'"
            ". '$($script:Root.Replace("'", "''"))\_Common\dev\mocks.ps1'"
            "`$env:PSModulePath = '$($modules.Replace("'", "''"));' + `$env:PSModulePath"
            'Import-Module M365Reports -ErrorAction Stop'
            '"YER=" + (Split-Path -Leaf (Split-Path -Parent (Get-Command Get-M365GuestUser).Module.Path))'
            '$null = Connect-M365GraphService -Scopes ''User.Read.All'''
            '$g = Get-M365GuestUser'
            "`$f = Export-M365Report -Data `$g.Rows -Title 'T' -BaseName 'T' -Notes `$g.Notes -ReadErrors `$g.ReadErrors -OutputDirectory '$rep' -NoPrompt"
            '"DOSYA=$($g.Rows.Count)/" + ((Test-Path $f.Html) -and (Test-Path $f.Xlsx))'
        )
        $script:Version = $manifest.ModuleVersion
    }
    It 'adla yuklenir ve rapor uretir' {
        $script:Pkg.Text | Should -Match "YER=$([regex]::Escape($script:Version))"
        $script:Pkg.Text | Should -Match 'DOSYA=[1-9]\d*/True'
    }
}

BeforeDiscovery {
    $collectorDir = Join-Path $PSScriptRoot '..\..\src\M365Reports\Collectors'
    $script:Services = @(Get-ChildItem -LiteralPath $collectorDir -Directory | ForEach-Object { @{ Service = $_.Name } })
}

Describe 'Collectorlar modulden: <Service>' -Tag 'Contract' -ForEach $script:Services {
    BeforeAll {
        $q = $script:Root.Replace("'", "''")
        $script:Run = Invoke-TestChild -Name "collector-$Service" -Body @(
            "Set-Location -LiteralPath '$q'"
            '$env:M365_MOCK_APPONLY = ''1'''
            '. .\_Common\dev\mocks.ps1'
            '$ErrorActionPreference = ''Stop'''
            'Import-Module .\src\M365Reports\M365Reports.psd1'
            "foreach (`$f in Get-ChildItem '.\src\M365Reports\Collectors\$Service\*.ps1') {"
            '    try {'
            # 58'in collector'i gercek ag baglantisi dener; testte yalnizca bu makinenin kapali bir portu sinanir
            '        $a = if ($f.BaseName -eq ''Get-M365NetworkConnectivity'') { @{ Endpoints = ''localhost:1''; TimeoutMs = 500 } } else { @{} }'
            '        $r = & $f.BaseName @a 6>$null 3>$null'
            '        "R|$($f.BaseName)|$(@($r).Count)|$($r.PSObject.TypeNames[0])|$($r.Rows.Count)|$($r.Summary.GetType().Name)|$($r.ReadErrors.Count)"'
            '    } catch { "R|$($f.BaseName)|HATA|$($_.Exception.Message)" }'
            '}'
        )
        $script:Names = @(Get-ChildItem -LiteralPath (Join-Path $script:Root "src\M365Reports\Collectors\$Service") -Filter '*.ps1' | ForEach-Object { $_.BaseName })
    }
    It 'her collector tek bir sonuc nesnesi, satir ve ozet dondurur; okunamayan kaynak yok' {
        $lines = @($script:Run.Text -split "`r?`n" | Where-Object { $_ -like 'R|*' })
        $lines.Count | Should -Be $script:Names.Count
        @($lines | Where-Object { $_ -notmatch '^R\|[\w-]+\|1\|M365Reports\.ReportResult\|[1-9]\d*\|OrderedDictionary\|0$' }) | Should -BeNullOrEmpty
    }
}

Describe 'Uyumluluk katmani (Faz 6.1)' -Tag 'Contract' {
    It 'src klasoru kopyalanmamissa script acik bir mesajla 1 ile durur' {
        $dst = Join-Path $TestDrive 'kopya'
        $null = New-Item -ItemType Directory -Path "$dst\_Common" -Force
        Copy-Item -LiteralPath (Join-Path $script:Root '13-Get-M365GuestUsersAuditReport.ps1') -Destination $dst
        Copy-Item -LiteralPath (Join-Path $script:Root '_Common\M365-ReportOutput.ps1') -Destination "$dst\_Common"
        $ErrorActionPreference = 'Continue'   # PS 5.1: 2>&1 ile gelen stderr 'Stop' altinda hata firlatir
        $out = & $script:Engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$dst\13-Get-M365GuestUsersAuditReport.ps1" -NoPrompt 2>&1
        $LASTEXITCODE | Should -Be 1
        (($out | Out-String) -replace '\s+', ' ') | Should -Match "src"
    }
}
