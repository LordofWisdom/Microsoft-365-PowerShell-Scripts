#requires -Version 5.1
# Ortak cikti katmani (_Common\M365-ReportOutput.ps1) icin birim testleri.
# Ag, Graph veya tenant gerektirmez; dosyalar TestDrive'a yazilir.

BeforeAll {
    $script:Common = Join-Path $PSScriptRoot '..\..\_Common\M365-ReportOutput.ps1'
    . $script:Common
}

Describe 'Get-M365PropValue' -Tag 'Unit' {
    It 'var olan ozelligi dondurur' {
        Get-M365PropValue ([pscustomobject]@{ A = 5 }) 'A' | Should -Be 5
    }
    It 'olmayan ozellikte StrictMode altinda hata vermeden $null dondurur' {
        Set-StrictMode -Version Latest
        Get-M365PropValue ([pscustomobject]@{ A = 5 }) 'Yok' | Should -BeNullOrEmpty
    }
    It '$null nesnede $null dondurur' {
        Get-M365PropValue $null 'A' | Should -BeNullOrEmpty
    }
}

Describe 'Get-M365PropPath' -Tag 'Unit' {
    BeforeAll {
        $script:Obj = [pscustomobject]@{
            Internal = [pscustomobject]@{
                properties = [pscustomobject]@{ creator = [pscustomobject]@{ displayName = 'Ayşe' } }
                list       = @([pscustomobject]@{ v = 'ilk' }, [pscustomobject]@{ v = 'ikinci' })
                empty      = @()
            }
        }
    }
    It 'noktali yolu izler' {
        Get-M365PropPath $script:Obj 'Internal.properties.creator.displayName' | Should -Be 'Ayşe'
    }
    It 'sayisal indeksle dizi elemanina iner' {
        Get-M365PropPath $script:Obj 'Internal.list.1.v' | Should -Be 'ikinci'
    }
    It 'indeks verilmezse listenin ilk elemanini kullanir' {
        Get-M365PropPath $script:Obj 'Internal.list.v' | Should -Be 'ilk'
    }
    It 'eksik ara nesnede $null dondurur' {
        Get-M365PropPath $script:Obj 'Internal.yok.displayName' | Should -BeNullOrEmpty
    }
    It 'aralik disi indekste ve bos listede $null dondurur' {
        Get-M365PropPath $script:Obj 'Internal.list.9.v' | Should -BeNullOrEmpty
        Get-M365PropPath $script:Obj 'Internal.empty.v' | Should -BeNullOrEmpty
    }
}

Describe 'ConvertTo-M365Cell' -Tag 'Unit' {
    It 'bool degerini Evet/Hayir yapar' {
        (ConvertTo-M365Cell $true).Text | Should -Be 'Evet'
        (ConvertTo-M365Cell $false).Text | Should -Be 'Hayır'
    }
    It 'tarihi sayisal (OADate) hucre olarak isaretler' {
        $c = ConvertTo-M365Cell ([datetime]'2026-12-08 14:35')
        $c.Kind | Should -Be 'd'
        $c.Text | Should -Be '2026-12-08 14:35'
    }
    It 'sayiyi n turunde ve kultur bagimsiz siralama anahtariyla dondurur' {
        $c = ConvertTo-M365Cell 1234.5
        $c.Kind | Should -Be 'n'
        $c.Sort | Should -Be '1234.5'
    }
    It 'diziyi noktali virgulle birlestirir' {
        (ConvertTo-M365Cell @('a', 'b')).Text | Should -Be 'a; b'
    }
    It '$null icin bos metin dondurur' {
        (ConvertTo-M365Cell $null).Text | Should -Be ''
    }
}

Describe 'Resolve-M365OutputDirectory' -Tag 'Unit' {
    BeforeAll {
        $script:SelfDesk = Join-Path $TestDrive 'self'
        $script:OtherDesk = Join-Path $TestDrive 'other'
        $null = New-Item -ItemType Directory -Force -Path $script:SelfDesk, $script:OtherDesk
        $script:SavedReportDir = $env:M365_REPORT_DIR
        $script:SavedDeliver = $env:M365_DELIVER_TO_INTERACTIVE_USER
    }
    BeforeEach {
        $env:M365_REPORT_DIR = $null
        $env:M365_DELIVER_TO_INTERACTIVE_USER = $null
        # "Farkli kullanici olarak calistir": surec hesabi ile oturum kullanicisi farkli.
        Mock Get-M365InteractiveUser {
            if ($ProcessUserOnly) { [pscustomobject]@{ Name = 'ADMIN\yonetici'; Sid = 'S-1-5-21-1'; Desktop = $script:SelfDesk; Documents = $script:SelfDesk; Downloads = $script:SelfDesk } }
            else { [pscustomobject]@{ Name = 'PC\kullanici'; Sid = 'S-1-5-21-2'; Desktop = $script:OtherDesk; Documents = $script:OtherDesk; Downloads = $script:OtherDesk } }
        }
        Mock Save-M365ReportSettings { }
        Mock Write-Host { }
    }
    AfterAll {
        $env:M365_REPORT_DIR = $script:SavedReportDir
        $env:M365_DELIVER_TO_INTERACTIVE_USER = $script:SavedDeliver
    }

    It 'varsayilan hedef scripti calistiran hesaptir (SA-02)' {
        (Resolve-M365OutputDirectory -NoPrompt).Path | Should -Be $script:SelfDesk
    }
    It 'oturum kullanicisina yalnizca M365_DELIVER_TO_INTERACTIVE_USER=1 ile yazar' {
        $env:M365_DELIVER_TO_INTERACTIVE_USER = '1'
        (Resolve-M365OutputDirectory -NoPrompt).Path | Should -Be $script:OtherDesk
    }
    It '-OutputDirectory verildiginde onu kullanir ve klasoru olusturur' {
        $target = Join-Path $TestDrive 'yeni\alt'
        (Resolve-M365OutputDirectory -OutputDirectory $target -NoPrompt).Path | Should -Be $target
        Test-Path -LiteralPath $target | Should -BeTrue
    }
    It 'M365_REPORT_DIR ortam degiskenini kullanir' {
        $env:M365_REPORT_DIR = Join-Path $TestDrive 'env-hedef'
        (Resolve-M365OutputDirectory -NoPrompt).Path | Should -Be $env:M365_REPORT_DIR
    }
    It '-NoPrompt ile ayar dosyasina yazmaz' {
        $null = Resolve-M365OutputDirectory -NoPrompt
        Should -Invoke Save-M365ReportSettings -Times 0 -Exactly
    }
}

Describe 'Export-M365Report' -Tag 'Unit' {
    BeforeAll {
        Mock Get-M365TenantInfo { 'test.onmicrosoft.com' }
        Mock Save-M365ReportSettings { }
        Mock Write-Host { }
        $script:Out = Join-Path $TestDrive 'rapor'
        $rows = @(
            [pscustomobject]@{ Ad = '<script>alert(1)</script>'; Durum = 'Aktif'; Boyut = 1234567 },
            [pscustomobject]@{ Ad = 'Çağrı Öztürk & "Şirket"'; Durum = 'Pasif'; Boyut = 5 }
        )
        $script:Res = Export-M365Report -Data $rows -Title 'Test <Rapor>' -BaseName 'M365 Test:Rapor' `
            -Columns @(@{ Name = 'Ad'; Label = 'Ad' }, @{ Name = 'Durum'; Label = 'Durum' }, 'Boyut') `
            -Summary @(@{ Label = 'Toplam'; Value = 2 }) -BadgeRules @{ Durum = @{ Aktif = 'ok'; Pasif = 'bad' } } `
            -OutputDirectory $script:Out -NoPrompt -NoOpen
        $script:Html = [IO.File]::ReadAllText($script:Res.Html)
    }

    It 'HTML ve XLSX dosyalarini uretir' {
        Test-Path -LiteralPath $script:Res.Html | Should -BeTrue
        Test-Path -LiteralPath $script:Res.Xlsx | Should -BeTrue
    }
    It 'dosya adindaki gecersiz karakterleri temizler' {
        Split-Path -Leaf $script:Res.Html | Should -Match '^M365_Test_Rapor_\d{4}-\d{2}-\d{2}_\d{4}\.html$'
    }
    It 'hucre ve baslik icerigini HTML olarak kacirir (XSS yok)' {
        $script:Html | Should -Not -Match '<script>alert'
        $script:Html | Should -Match '&lt;script&gt;alert\(1\)&lt;/script&gt;'
        $script:Html | Should -Match 'Test &lt;Rapor&gt;'
    }
    It 'Turkce karakterleri korur (HTML cozuldukten sonra)' {
        # .NET Framework HtmlEncode, 160-255 araligini (Ç, Ö, ü) &#NNN; olarak yazar; tarayici dogru gosterir.
        [System.Net.WebUtility]::HtmlDecode($script:Html) | Should -Match 'Çağrı Öztürk & "Şirket"'
    }
    It 'rozet kuralini uygular' {
        $script:Html | Should -Match 'badge ok'
        $script:Html | Should -Match 'badge bad'
    }
    It 'XLSX gecerli bir ZIP paketidir ve sheet1 icerir' {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::OpenRead($script:Res.Xlsx)
        try { @($zip.Entries.FullName) | Should -Contain 'xl/worksheets/sheet1.xml' }
        finally { $zip.Dispose() }
    }
    It 'bos veriyle de rapor uretir' {
        $r = Export-M365Report -Data @() -Title 'Bos' -BaseName 'Bos' -OutputDirectory $script:Out -NoPrompt -NoOpen
        Test-Path -LiteralPath $r.Html | Should -BeTrue
    }
}

Describe 'Stop-M365Script (IP-20)' -Tag 'Unit' {
    BeforeAll {
        $script:SavedThrow = $env:M365_THROW_ON_ERROR
        $script:CommonPath = (Resolve-Path -LiteralPath $script:Common).Path
        $script:Engine = (Get-Process -Id $PID).Path
    }
    AfterAll { $env:M365_THROW_ON_ERROR = $script:SavedThrow }
    BeforeEach { Mock Write-Host { } }

    It 'varsayilan modda sureci verilen cikis koduyla sonlandirir' {
        $env:M365_THROW_ON_ERROR = $null
        $cmd = ". '$($script:CommonPath.Replace("'", "''"))'; Stop-M365Script -Message 'hata' -ExitCode 3; 'buraya-gelmemeli'"
        $out = & $script:Engine -NoProfile -NonInteractive -Command $cmd 2>&1
        $LASTEXITCODE | Should -Be 3
        ($out -join "`n") | Should -Not -Match 'buraya-gelmemeli'
    }
    It 'M365_THROW_ON_ERROR=1 ile mesajli istisna firlatir' {
        $env:M365_THROW_ON_ERROR = '1'
        { Stop-M365Script -Message "`n  Baglanti kurulamadi" } | Should -Throw -ExpectedMessage 'Baglanti kurulamadi'
    }
    It 'throw modunda cikis kodunu ve ozgun hatayi korur' {
        $env:M365_THROW_ON_ERROR = '1'
        $orig = try { throw 'ozgun' } catch { $_ }
        $caught = try { Stop-M365Script -Message 'sarmalayan' -ExitCode 2 -ErrorRecord $orig } catch { $_ }
        $caught.Exception.Message | Should -Be 'sarmalayan'
        $caught.Exception.InnerException.Message | Should -Be 'ozgun'
        $caught.Exception.Data['M365ExitCode'] | Should -Be 2
    }
    It 'mesaj yoksa genel bir mesaj kullanir' {
        $env:M365_THROW_ON_ERROR = '1'
        { Stop-M365Script } | Should -Throw -ExpectedMessage '*cikis kodu 1*'
    }
    It '-Quiet mesaji ekrana yeniden yazmaz' {
        $env:M365_THROW_ON_ERROR = '1'
        $caught = try { Stop-M365Script -Message 'x' -Quiet } catch { $_ }
        $caught.Exception.Message | Should -Be 'x'
        Should -Invoke Write-Host -Times 0 -Exactly
    }
}

Describe 'Okunamayan veri gorunurlugu (Faz 3.5)' -Tag 'Unit' {
    BeforeEach {
        $script:M365ReadErrors.Clear()
        Mock Write-Warning { }
        Mock Write-Host { }
        Mock Save-M365ReportSettings { }
        Mock Get-M365TenantInfo { '' }
    }
    It 'Invoke-M365Read basarili okumada veriyi dondurur ve hata kaydetmez' {
        @(Invoke-M365Read -Source 'x' -ScriptBlock { 1, 2 }) | Should -Be @(1, 2)
        @(Get-M365ReadError).Count | Should -Be 0
    }
    It 'Invoke-M365Read hatada -Default dondurur ve kaynagi kaydeder' {
        $r = Invoke-M365Read -Source 'Safe Links ilkeleri' -ScriptBlock { throw 'yetki yok' } -Default 'varsayilan'
        $r | Should -Be 'varsayilan'
        (Get-M365ReadError)[0].Source | Should -Be 'Safe Links ilkeleri'
        (Get-M365ReadError)[0].Message | Should -Be 'yetki yok'
    }
    It 'Invoke-M365Read sonlandirmayan hatalari da yakalar' {
        $null = Invoke-M365Read -Source 'yazma' -ScriptBlock { Write-Error 'sonlandirmayan' }
        @(Get-M365ReadError).Count | Should -Be 1
    }
    It 'Export-M365Report okunamayan kaynaklari ozet kartina ve notlara ekler' {
        Add-M365ReadError -Source 'Denetim gunlugu' -Message 'rol eksik'
        $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'T' -Summary @(@{ Label = 'Toplam'; Value = 1 }) `
            -OutputDirectory (Join-Path $TestDrive 'okuma') -NoPrompt -NoOpen -Formats Html
        $h = [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html))
        $h | Should -Match 'Okunamayan kaynak'
        $h | Should -Match 'Okunamadı: Denetim gunlugu - rol eksik'
        $h | Should -Match 'Toplam'
    }
    It 'Ayni kaynaktaki tekrarlanan hatalar tek kayitta sayilir' {
        Add-M365ReadError -Source 'Ekip kanallari' -Message 'ilk'
        Add-M365ReadError -Source 'Ekip kanallari' -Message 'ikinci'
        $e = @(Get-M365ReadError)
        $e.Count | Should -Be 1
        $e[0].Count | Should -Be 2
        $e[0].Message | Should -Be 'ilk'
    }
    It 'Okuma hatasi yoksa rapora kart eklemez' {
        $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'T2' `
            -OutputDirectory (Join-Path $TestDrive 'okuma2') -NoPrompt -NoOpen -Formats Html
        [IO.File]::ReadAllText($r.Html) | Should -Not -Match 'Okunamayan kaynak'
    }
}
