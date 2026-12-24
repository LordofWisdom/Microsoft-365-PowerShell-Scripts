#requires -Version 5.1
<#
.SYNOPSIS
    Pester testleri icin ortak yardimcilar.

.DESCRIPTION
    Rapor scriptleri 'exit' kullandigi icin her script AYRI bir PowerShell surecinde,
    source\_Common\dev\mocks.ps1 yuklenmis olarak calistirilir. Gercek tenant'a baglanilmaz.

    Motor: varsayilan powershell.exe (Windows PowerShell 5.1; scriptlerin birincil hedefi).
    M365_TEST_ENGINE ortam degiskeni ile degistirilebilir (or. 'pwsh').
    SharePoint ve Power Platform raporlari PowerShell 7'de bilerek durur; onlar motor ne olursa olsun 5.1 ile calistirilir.
    Tek bir calistirmanin motoru Run icindeki Engine ile secilir (PowerShell7.Tests.ps1).
#>

Set-StrictMode -Version Latest

$script:RepoRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path

function Get-M365RepoRoot { $script:RepoRoot }

# Yalnizca Windows PowerShell 5.1 ile calisan raporlar (docs/compatibility.md)
$script:DesktopOnly = @('06', '07', '20', '28', '29', '30', '62', '65', '73')

function Get-M365TestEngine {
    if ($env:M365_TEST_ENGINE) { return $env:M365_TEST_ENGINE }
    return 'powershell.exe'
}

function Get-M365ReportScript {
    <# Numarali rapor scriptlerini dondurur. 00 (modul kurulumu) ve 58 (gercek ag baglantisi) haric. #>
    param([string[]]$Exclude = @('00', '58'))
    Get-ChildItem -LiteralPath $script:RepoRoot -Filter '*.ps1' |
        Where-Object { $_.Name -match '^(\d\d)-' -and $Exclude -notcontains $Matches[1] } |
        Sort-Object Name
}

function ConvertFrom-M365HtmlTable {
    <# HTML rapordaki tablo satirlarini hucre dizileri olarak dondurur (etiketler temizlenir, HTML cozulur). #>
    param([string]$Html)
    if (-not $Html) { return @() }
    $rows = foreach ($m in [regex]::Matches($Html, '<tr[^>]*>(.*?)</tr>', 'Singleline')) {
        $cells = @(foreach ($c in [regex]::Matches($m.Groups[1].Value, '<t[dh][^>]*>(.*?)</t[dh]>', 'Singleline')) {
                [System.Net.WebUtility]::HtmlDecode(($c.Groups[1].Value -replace '<[^>]+>', '').Trim())
            })
        , $cells
    }
    return @($rows)
}

function Get-M365TestFile {
    <#
    .SYNOPSIS
        Test dosyalarini dondurur; Part verilirse yalnizca o parcayi (CI'da paralel isler icin).
    .DESCRIPTION
        Dosyalar yola gore siralanip sirayla dagitilir: her dosya tam olarak bir parcaya duser ve yeni
        dosya kendiliginden bir parcaya girer.
    .PARAMETER Part
        'parca/toplam', or. '2/3'.
    #>
    param([string]$Part)
    $files = @(Get-ChildItem -LiteralPath (Join-Path $script:RepoRoot 'tests') -Filter '*.Tests.ps1' -Recurse -File | Sort-Object FullName)
    if (-not $Part) { return $files }
    if ($Part -notmatch '^([1-9]\d*)/([1-9]\d*)$') { throw "Gecersiz parca: '$Part'. Bicim: 2/3" }
    $index = [int]$Matches[1]; $count = [int]$Matches[2]
    if ($index -gt $count) { throw "Gecersiz parca: '$Part'. Parca numarasi toplamdan buyuk olamaz." }
    return @(for ($i = $index - 1; $i -lt $files.Count; $i += $count) { $files[$i] })
}

function Invoke-M365MockScript {
    <#
    .SYNOPSIS
        Bir veya daha fazla scripti mock'larla, paralel olarak calistirir.
    .PARAMETER Run
        Her biri @{ Id = 'benzersiz-ad'; Script = '12'; ArgText = '-RiskLevel high'; MockEnv = @{ M365_MOCK_X = '1' }; Engine = 'pwsh' }
        ArgText ham PowerShell metnidir (test kodu guvenilir kabul edilir).
    .OUTPUTS
        Id -> @{ Id; Script; Exit; Files; Html; Rows; StdErr } sozlugu.
    #>
    param(
        [Parameter(Mandatory)][hashtable[]]$Run,
        [int]$Throttle = [Math]::Max(2, [Environment]::ProcessorCount),
        [int]$TimeoutSeconds = 180
    )
    $engine = Get-M365TestEngine
    $pending = New-Object System.Collections.Queue
    foreach ($r in $Run) { $pending.Enqueue($r) }
    $active = New-Object System.Collections.ArrayList
    $results = @{}

    $finish = {
        param($job)
        $code = if ($job.TimedOut) { -999 } else { $job.Proc.ExitCode }
        $html = Get-ChildItem -LiteralPath $job.Out -Filter *.html -ErrorAction SilentlyContinue | Select-Object -First 1
        $text = if ($html) { [IO.File]::ReadAllText($html.FullName) } else { '' }
        $files = @(Get-ChildItem -LiteralPath $job.Out -ErrorAction SilentlyContinue).Count
        $err = ''
        if (Test-Path -LiteralPath "$($job.Out).err") {
            $err = (@(Get-Content -LiteralPath "$($job.Out).err" -Encoding UTF8 | Where-Object { $_ -match '\S' }) -join "`n").Trim()
        }
        $stdOut = if (Test-Path -LiteralPath "$($job.Out).out") { [IO.File]::ReadAllText("$($job.Out).out") } else { '' }
        Remove-Item -LiteralPath $job.Out, $job.Runner, "$($job.Out).out", "$($job.Out).err" -Recurse -Force -ErrorAction SilentlyContinue
        $results[$job.Spec.Id] = [pscustomobject]@{
            Id = $job.Spec.Id; Script = $job.Spec.Script; Exit = $code; Files = $files
            Html = $text; Rows = (ConvertFrom-M365HtmlTable $text); StdErr = $err; StdOut = $stdOut
        }
    }

    while ($pending.Count -gt 0 -or $active.Count -gt 0) {
        while ($pending.Count -gt 0 -and $active.Count -lt $Throttle) {
            $spec = $pending.Dequeue()
            $file = Get-ChildItem -LiteralPath $script:RepoRoot -Filter ("{0}-*.ps1" -f $spec.Script) | Select-Object -First 1
            if (-not $file) { throw "Script bulunamadi: $($spec.Script)" }
            $out = Join-Path ([IO.Path]::GetTempPath()) ('m365-test-' + [guid]::NewGuid().ToString('N').Substring(0, 10))
            $runner = "$out.ps1"
            $body = New-Object System.Collections.Generic.List[string]
            if ($spec.ContainsKey('MockEnv') -and $spec.MockEnv) {
                foreach ($k in $spec.MockEnv.Keys) { $body.Add("`$env:$k = '$(([string]$spec.MockEnv[$k]).Replace("'", "''"))'") }
            }
            $body.Add("Set-Location -LiteralPath '$($script:RepoRoot.Replace("'", "''"))'")
            $body.Add('. .\_Common\dev\mocks.ps1')
            $argText = if ($spec.ContainsKey('ArgText')) { [string]$spec.ArgText } else { '' }
            $body.Add("& '.\$($file.Name)' -NoPrompt -OutputDirectory '$out' $argText")
            $body.Add('exit $LASTEXITCODE')
            [IO.File]::WriteAllLines($runner, $body, (New-Object Text.UTF8Encoding($true)))
            $runEngine = if ($spec.ContainsKey('Engine')) { $spec.Engine } elseif ($script:DesktopOnly -contains $spec.Script) { 'powershell.exe' } else { $engine }
            $p = Start-Process -FilePath $runEngine `
                -ArgumentList @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', "`"$runner`"") `
                -PassThru -WindowStyle Hidden -RedirectStandardOutput "$out.out" -RedirectStandardError "$out.err"
            $null = $p.Handle   # PS 5.1: handle onbellege alinmazsa ExitCode bos doner
            $null = $active.Add([pscustomobject]@{
                    Spec = $spec; Proc = $p; Out = $out; Runner = $runner
                    Deadline = (Get-Date).AddSeconds($TimeoutSeconds); TimedOut = $false
                })
        }
        foreach ($job in @($active)) {
            if ($job.Proc.HasExited) {
                $job.Proc.WaitForExit()
                & $finish $job
                $active.Remove($job)
            }
            elseif ((Get-Date) -gt $job.Deadline) {
                try { $job.Proc.Kill() } catch { Write-Verbose "Kill: $($_.Exception.Message)" }
                $job.TimedOut = $true
                & $finish $job
                $active.Remove($job)
            }
        }
        if ($active.Count -gt 0) { Start-Sleep -Milliseconds 150 }
    }
    return $results
}

function Find-M365Row {
    <# Hucrelerinden biri $Text iceren ilk satiri dondurur. #>
    param($Result, [string]$Text)
    foreach ($row in @($Result.Rows)) {
        if (($row -join '|') -like "*$Text*") { return , $row }
    }
    return $null
}

Export-ModuleMember -Function Get-M365RepoRoot, Get-M365TestEngine, Get-M365ReportScript, Get-M365TestFile, ConvertFrom-M365HtmlTable, Invoke-M365MockScript, Find-M365Row
