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
    It 'Invoke-M365Read hatada -Default yoksa bos dizi verir (@() icinde hayalet $null oge yok)' {
        @(Invoke-M365Read -Source 'x' -ScriptBlock { throw 'yetki yok' }).Count | Should -Be 0
        $single = Invoke-M365Read -Source 'x' -ScriptBlock { throw 'yetki yok' }
        $null -eq $single | Should -BeTrue
    }
    It 'Invoke-M365Read -Failed okunamadi ile bos sonucu ayirir' {
        $failed = $false
        $null = @(Invoke-M365Read -Source 'x' -Failed ([ref]$failed) -ScriptBlock { throw 'yetki yok' })
        $failed | Should -BeTrue
        $null = @(Invoke-M365Read -Source 'x' -Failed ([ref]$failed) -ScriptBlock { @() })
        $failed | Should -BeFalse
    }
    It 'Close-M365Session rapor yazilmadan okuma hatasi kaldiysa uyarir' {
        $script:M365ReportWritten = $false
        Mock Write-Host { }
        Close-M365Session
        Should -Invoke Write-Host -Times 0 -ParameterFilter { "$Object" -like '*rapor oluşturulmadı*' }
        Add-M365ReadError -Source 'Akislar' -Message 'yetki yok' 3>$null
        Close-M365Session
        Should -Invoke Write-Host -Times 1 -Exactly -ParameterFilter { "$Object" -like '*rapor oluşturulmadı*' }
        $script:M365ReportWritten = $true
        Close-M365Session
        Should -Invoke Write-Host -Times 1 -Exactly -ParameterFilter { "$Object" -like '*rapor oluşturulmadı*' }
        $script:M365ReportWritten = $false
    }
    It 'Get-M365NonUserMemberName yalnizca kullanici olmayan uyeye ad verir' {
        Get-M365NonUserMemberName ([pscustomobject]@{ Id = '1'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.user'; displayName = 'A' } }) | Should -BeNullOrEmpty
        Get-M365NonUserMemberName ([pscustomobject]@{ Id = '1' }) | Should -BeNullOrEmpty
        Get-M365NonUserMemberName ([pscustomobject]@{ Id = 'g'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.group'; displayName = 'Alt' } }) | Should -Be 'Alt [group]'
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

Describe 'Rapor koruma (IP-15 / SA-03)' -Tag 'Unit' {
    BeforeAll {
        $script:SavedOneDrive = $env:OneDrive
        $script:SavedOneDriveCommercial = $env:OneDriveCommercial
        $script:SavedOneDriveConsumer = $env:OneDriveConsumer
        $script:SavedClassif = $env:M365_REPORT_CLASSIFICATION
        $script:SavedShared = $script:M365SharedReportDir
        $script:SelfSid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        Mock Get-M365TenantInfo { 'test.onmicrosoft.com' }
        Mock Save-M365ReportSettings { }
        Mock Write-Host { }

        function script:Add-TestRule([string]$Path, [string]$Sid, [string]$Inherit, [string]$Type = 'Allow', [string]$Rights = 'ReadAndExecute') {
            # Sifirdan DACL; Set-M365DirectoryAcl ile yazilir (Set-Acl korumali klasorde SeSecurityPrivilege ister).
            $acl = New-Object System.Security.AccessControl.DirectorySecurity
            $acl.SetAccessRuleProtection($true, $false)
            foreach ($existing in (Get-Acl -LiteralPath $Path).GetAccessRules($true, $false, [System.Security.Principal.SecurityIdentifier])) { $acl.AddAccessRule($existing) }
            $id = New-Object System.Security.Principal.SecurityIdentifier $Sid
            $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule($id, $Rights, $Inherit, 'None', $Type)))
            Set-M365DirectoryAcl -Path $Path -Acl $acl
        }
    }
    BeforeEach {
        $env:OneDrive = $null; $env:OneDriveCommercial = $null; $env:OneDriveConsumer = $null
        $env:M365_REPORT_CLASSIFICATION = $null
    }
    AfterAll {
        $env:OneDrive = $script:SavedOneDrive
        $env:OneDriveCommercial = $script:SavedOneDriveCommercial
        $env:OneDriveConsumer = $script:SavedOneDriveConsumer
        $env:M365_REPORT_CLASSIFICATION = $script:SavedClassif
        $script:M365SharedReportDir = $script:SavedShared
    }

    Context 'Siniflandirma' {
        It 'varsayilan etiket "Gizli – İç Kullanım"' {
            Get-M365ReportClassification | Should -Be 'Gizli – İç Kullanım'
        }
        It 'M365_REPORT_CLASSIFICATION ile kurum etiketi verilebilir' {
            $env:M365_REPORT_CLASSIFICATION = '  Kurum Gizli  '
            Get-M365ReportClassification | Should -Be 'Kurum Gizli'
        }
    }

    Context 'New-M365ProtectedDirectory' {
        It 'devralmasi kapali, yalnizca calistiran hesap + Administrators + SYSTEM erisimli klasor olusturur' {
            $p = Join-Path $TestDrive 'korumali'
            New-M365ProtectedDirectory -Path $p | Should -BeTrue
            $acl = Get-Acl -LiteralPath $p
            $acl.AreAccessRulesProtected | Should -BeTrue
            $sids = @($acl.GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier]) | ForEach-Object { $_.IdentityReference.Value } | Sort-Object -Unique)
            $sids | Should -Be (@($script:SelfSid, 'S-1-5-18', 'S-1-5-32-544') | Sort-Object -Unique)
            @(Get-M365BroadAccessPrincipal -Path $p).Count | Should -Be 0
        }
        It 'var olan klasorun izinlerine dokunmaz' {
            $p = Join-Path $TestDrive 'mevcut'
            $null = New-Item -ItemType Directory -Path $p
            $before = (Get-Acl -LiteralPath $p).Sddl
            New-M365ProtectedDirectory -Path $p | Should -BeFalse
            (Get-Acl -LiteralPath $p).Sddl | Should -Be $before
        }
    }

    Context 'Get-M365BroadAccessPrincipal' {
        BeforeEach {
            $script:Dir = Join-Path $TestDrive ('acl-' + [guid]::NewGuid().ToString('N'))
            $null = New-M365ProtectedDirectory -Path $script:Dir
        }
        It 'dosyalara gecen Authenticated Users okuma iznini bulur' {
            Add-TestRule $script:Dir 'S-1-5-11' 'ContainerInherit, ObjectInherit'
            Get-M365BroadAccessPrincipal -Path $script:Dir | Should -Contain 'Authenticated Users'
        }
        It 'Everyone ve Users gruplarini bulur' {
            Add-TestRule $script:Dir 'S-1-1-0' 'ObjectInherit'
            Add-TestRule $script:Dir 'S-1-5-32-545' 'ContainerInherit, ObjectInherit'
            $r = @(Get-M365BroadAccessPrincipal -Path $script:Dir)
            $r | Should -Contain 'Everyone'
            $r | Should -Contain 'Users'
        }
        It 'yalnizca klasore uygulanan (dosyaya gecmeyen) izni saymaz' {
            Add-TestRule $script:Dir 'S-1-5-11' 'None'
            @(Get-M365BroadAccessPrincipal -Path $script:Dir).Count | Should -Be 0
        }
        It 'Deny kuralini ve okuma icermeyen izni saymaz' {
            # Anonymous: genis grup ama calistiran hesabi kapsamaz (Everyone reddi TestDrive temizligini kilitler).
            Add-TestRule $script:Dir 'S-1-5-7' 'ContainerInherit, ObjectInherit' 'Deny'
            Add-TestRule $script:Dir 'S-1-5-11' 'ContainerInherit, ObjectInherit' 'Allow' 'CreateFiles'
            @(Get-M365BroadAccessPrincipal -Path $script:Dir).Count | Should -Be 0
        }
    }

    Context 'Get-M365SyncRoot' {
        It 'OneDrive kokunun altindaki yolu bulur' {
            $root = Join-Path $TestDrive 'OneDrive - Contoso'
            $env:OneDriveCommercial = $root
            Get-M365SyncRoot -Path (Join-Path $root 'Desktop\Raporlar') -Sid $script:SelfSid | Should -Be $root
        }
        It 'ayni onekle baslayan kardes klasoru esitlenmis saymaz' {
            $env:OneDrive = Join-Path $TestDrive 'OneDrive'
            Get-M365SyncRoot -Path (Join-Path $TestDrive 'OneDriveYedek\Rapor') -Sid $script:SelfSid | Should -BeNullOrEmpty
        }
        It 'baska bir hesabin raporunda surecin OneDrive ortam degiskenini kullanmaz' {
            $root = Join-Path $TestDrive 'OneDrive - Yonetici'
            $env:OneDrive = $root
            Get-M365SyncRoot -Path (Join-Path $root 'Desktop') -Sid 'S-1-5-21-0-0-0-9999' | Should -BeNullOrEmpty
        }
    }

    Context 'Initialize-M365ReportDirectory' {
        It 'paylasilan rapor klasorunu (C:\IT-Raporlar) korumali olusturur' {
            $script:M365SharedReportDir = Join-Path $TestDrive 'IT-Raporlar'
            Initialize-M365ReportDirectory -Path $script:M365SharedReportDir
            (Get-Acl -LiteralPath $script:M365SharedReportDir).AreAccessRulesProtected | Should -BeTrue
        }
        It 'baska yollarda klasor olusturmaz' {
            $script:M365SharedReportDir = Join-Path $TestDrive 'IT-Raporlar2'
            $p = Join-Path $TestDrive 'ozel-klasor'
            Initialize-M365ReportDirectory -Path $p
            Test-Path -LiteralPath $p | Should -BeFalse
        }
    }

    Context 'Export-M365Report' {
        It 'HTML ve XLSX siniflandirma etiketini icerir (XLSX: sayfa ust bilgisi)' {
            $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'Sinif' `
                -OutputDirectory (Join-Path $TestDrive 'sinif') -NoPrompt -NoOpen
            $html = [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html))
            $html | Should -Match '<p class="classif" role="note">Gizli – İç Kullanım</p>'
            $html | Should -Match 'Sınıflandırma'
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $zip = [IO.Compression.ZipFile]::OpenRead($r.Xlsx)
            try {
                foreach ($e in @('xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml')) {
                    $sr = New-Object IO.StreamReader($zip.GetEntry($e).Open())
                    try { $sr.ReadToEnd() | Should -Match '<oddHeader>&amp;CGizli – İç Kullanım</oddHeader>' } finally { $sr.Dispose() }
                }
            } finally { $zip.Dispose() }
        }
        It 'ust bilgi koduna denk gelen "&" karakterini kacirir' {
            $env:M365_REPORT_CLASSIFICATION = 'A&B'
            $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'Amp' `
                -OutputDirectory (Join-Path $TestDrive 'amp') -NoPrompt -NoOpen -Formats Xlsx
            $zip = [IO.Compression.ZipFile]::OpenRead($r.Xlsx)
            try {
                $sr = New-Object IO.StreamReader($zip.GetEntry('xl/worksheets/sheet2.xml').Open())
                try { $sr.ReadToEnd() | Should -Match '<oddHeader>&amp;CA&amp;&amp;B</oddHeader>' } finally { $sr.Dispose() }
            } finally { $zip.Dispose() }
        }
        It 'korumali klasorde koruma uyarisi yazmaz' {
            $p = Join-Path $TestDrive 'temiz'
            $null = New-M365ProtectedDirectory -Path $p
            $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'Temiz' -OutputDirectory $p -NoPrompt -NoOpen -Formats Html
            [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html)) | Should -Not -Match 'DİKKAT: Rapor'
        }
        It 'OneDrive ile esitlenen klasorde rapora ve konsola uyari yazar' {
            $root = Join-Path $TestDrive 'OneDrive - Contoso'
            $env:OneDriveCommercial = $root
            $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'Sync' `
                -OutputDirectory (Join-Path $root 'Desktop') -NoPrompt -NoOpen -Formats Html
            [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html)) | Should -Match 'OneDrive ile eşitlenen bir klasöre kaydedildi'
            Should -Invoke Write-Host -ParameterFilter { "$Object" -match 'OneDrive ile eşitlenen' }
        }
        It 'genis erisimli klasorde rapora uyari yazar' {
            $p = Join-Path $TestDrive 'genis'
            $null = New-M365ProtectedDirectory -Path $p
            Add-TestRule $p 'S-1-5-11' 'ContainerInherit, ObjectInherit' 'Allow' 'Modify'
            $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'Genis' -OutputDirectory $p -NoPrompt -NoOpen -Formats Html
            [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html)) | Should -Match 'geniş bir grup okuyabilir \(Authenticated Users\)'
        }
    }
}

Describe 'Graph baglanti secenekleri (IP-12 / SA-04)' -Tag 'Unit' {
    BeforeAll {
        # Gercek SDK yuklenmeden: ayni adli fonksiyonlar cmdlet'leri golgeler, Pester bunlari mock'lar.
        function Connect-MgGraph { param($Scopes, $ClientId, $TenantId, [switch]$NoWelcome) }
        function Get-MgContext { param($ErrorAction) }
        $script:SavedCid = $env:M365_GRAPH_CLIENT_ID
        $script:SavedTid = $env:M365_GRAPH_TENANT_ID
    }
    AfterAll {
        $env:M365_GRAPH_CLIENT_ID = $script:SavedCid
        $env:M365_GRAPH_TENANT_ID = $script:SavedTid
    }
    BeforeEach {
        $env:M365_GRAPH_CLIENT_ID = $null
        $env:M365_GRAPH_TENANT_ID = $null
    }

    It 'ortam degiskeni yoksa ClientId/TenantId gondermez' {
        Mock Get-MgContext { $null }
        Mock Connect-MgGraph { }
        $null = Connect-M365GraphService -Scopes @('User.Read.All') 6>$null
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter {
            $null -eq $ClientId -and $null -eq $TenantId -and (@($Scopes) -join ',') -eq 'User.Read.All'
        }
    }
    It 'M365_GRAPH_CLIENT_ID ve M365_GRAPH_TENANT_ID Connect-MgGraph''e iletilir' {
        $env:M365_GRAPH_CLIENT_ID = ' AAAAAAAA-1111-2222-3333-444444444444 '
        $env:M365_GRAPH_TENANT_ID = 'contoso.onmicrosoft.com'
        Mock Get-MgContext { $null }
        Mock Connect-MgGraph { }
        $null = Connect-M365GraphService -Scopes @('User.Read.All') 6>$null
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter {
            $ClientId -eq 'aaaaaaaa-1111-2222-3333-444444444444' -and $TenantId -eq 'contoso.onmicrosoft.com'
        }
    }
    It 'gecersiz ClientId ile baglanmadan hata verir' {
        $env:M365_GRAPH_CLIENT_ID = 'benim-uygulamam'
        Mock Get-MgContext { $null }
        Mock Connect-MgGraph { }
        { Connect-M365GraphService -Scopes @('User.Read.All') 6>$null } | Should -Throw '*M365_GRAPH_CLIENT_ID*'
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
    }
    It 'gecersiz TenantId ile hata verir' {
        $env:M365_GRAPH_TENANT_ID = 'contoso tenant'
        { Get-M365GraphConnectionOption } | Should -Throw '*M365_GRAPH_TENANT_ID*'
    }
    It 'ayni uygulamayla acik oturum yeniden kullanilir' {
        $env:M365_GRAPH_CLIENT_ID = 'aaaaaaaa-1111-2222-3333-444444444444'
        Mock Get-MgContext { [pscustomobject]@{ Account = 'a@contoso.com'; ClientId = 'aaaaaaaa-1111-2222-3333-444444444444'; TenantId = 't'; Scopes = @('User.Read.All') } }
        Mock Connect-MgGraph { }
        $null = Connect-M365GraphService -Scopes @('User.Read.All') 6>$null
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
    }
    It 'farkli uygulamayla acik oturum yeniden kullanilmaz' {
        $env:M365_GRAPH_CLIENT_ID = 'aaaaaaaa-1111-2222-3333-444444444444'
        Mock Get-MgContext { [pscustomobject]@{ Account = 'a@contoso.com'; ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'; TenantId = 't'; Scopes = @('User.Read.All') } }
        Mock Connect-MgGraph { }
        $null = Connect-M365GraphService -Scopes @('User.Read.All') 6>$null
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $ClientId -eq 'aaaaaaaa-1111-2222-3333-444444444444' }
    }
    It 'farkli kiraci GUID''i ile acik oturum yeniden kullanilmaz' {
        $env:M365_GRAPH_TENANT_ID = '11111111-2222-3333-4444-555555555555'
        Mock Get-MgContext { [pscustomobject]@{ Account = 'a@contoso.com'; ClientId = 'x'; TenantId = '99999999-2222-3333-4444-555555555555'; Scopes = @('User.Read.All') } }
        Mock Connect-MgGraph { }
        $null = Connect-M365GraphService -Scopes @('User.Read.All') 6>$null
        Should -Invoke Connect-MgGraph -Times 1 -Exactly
    }
}

Describe 'Uygulama kimligiyle Graph oturumu (IP-17)' -Tag 'Unit' {
    BeforeAll {
        function Connect-MgGraph { param($Scopes, $ClientId, $TenantId, $CertificateThumbprint, [switch]$Identity, $ContextScope, [switch]$NoWelcome) }
        function Get-MgContext { param($ErrorAction) }
        $script:EnvNames = 'M365_GRAPH_CLIENT_ID', 'M365_GRAPH_TENANT_ID', 'M365_GRAPH_CERT_THUMBPRINT', 'M365_GRAPH_MANAGED_IDENTITY'
        $script:SavedEnv = @{}
        foreach ($n in $script:EnvNames) { $script:SavedEnv[$n] = [Environment]::GetEnvironmentVariable($n) }
        $script:Thumb = 'A1B2C3D4E5F60718293A4B5C6D7E8F9001122334'
        $script:AppId = 'aaaaaaaa-1111-2222-3333-444444444444'
        function script:Set-CertEnv {
            $env:M365_GRAPH_CLIENT_ID = $script:AppId; $env:M365_GRAPH_TENANT_ID = 'contoso.onmicrosoft.com'
            $env:M365_GRAPH_CERT_THUMBPRINT = $script:Thumb
        }
    }
    AfterAll { foreach ($n in $script:EnvNames) { [Environment]::SetEnvironmentVariable($n, $script:SavedEnv[$n]) } }
    BeforeEach {
        foreach ($n in $script:EnvNames) { [Environment]::SetEnvironmentVariable($n, $null) }
        Mock Connect-MgGraph { }
        Mock Write-Host { }
        Mock Get-MgContext { $null }
    }
    It 'sertifika: ClientId, TenantId ve parmak izi iletilir; -Scopes gonderilmez; oturum surecle sinirlidir' {
        Set-CertEnv
        $env:M365_GRAPH_CERT_THUMBPRINT = [char]0x200E + 'a1 b2 c3 d4 e5 f6 07 18 29 3a 4b 5c 6d 7e 8f 90 01 12 23 34'
        $null = Connect-M365GraphService -Scopes @('User.Read.All')
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter {
            $CertificateThumbprint -ceq $script:Thumb -and $ClientId -eq $script:AppId -and $TenantId -eq 'contoso.onmicrosoft.com' -and $null -eq $Scopes -and $ContextScope -eq 'Process'
        }
    }
    It 'yonetilen kimlik: -Identity; kiraci iletilmez; kullanici atamali kimligin ClientId degeri iletilir' {
        $env:M365_GRAPH_MANAGED_IDENTITY = '1'; $env:M365_GRAPH_CLIENT_ID = $script:AppId; $env:M365_GRAPH_TENANT_ID = 'contoso.onmicrosoft.com'
        $null = Connect-M365GraphService -Scopes @('User.Read.All')
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $Identity -and $ClientId -eq $script:AppId -and $null -eq $TenantId -and $null -eq $Scopes }
    }
    It 'gecersiz ya da eksik ayar baglanmadan durur: <Name>' -ForEach @(
        @{ Name = 'kisa parmak izi'; Set = @{ M365_GRAPH_CERT_THUMBPRINT = 'A1B2' }; Match = '*parmak izi*' }
        @{ Name = 'istemci kimligi yok'; Set = @{ M365_GRAPH_CERT_THUMBPRINT = 'A1B2C3D4E5F60718293A4B5C6D7E8F9001122334' }; Match = '*M365_GRAPH_CLIENT_ID*' }
        @{ Name = 'ikisi birden'; Set = @{ M365_GRAPH_CERT_THUMBPRINT = 'A1B2C3D4E5F60718293A4B5C6D7E8F9001122334'; M365_GRAPH_MANAGED_IDENTITY = '1' }; Match = '*birlikte*' }
        @{ Name = 'taninmayan deger'; Set = @{ M365_GRAPH_MANAGED_IDENTITY = 'evet' }; Match = '*1 veya 0*' }
    ) {
        foreach ($k in $Set.Keys) { [Environment]::SetEnvironmentVariable($k, $Set[$k]) }
        { Connect-M365GraphService -Scopes @('User.Read.All') } | Should -Throw $Match
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
    }
    It 'acik kullanici oturumu uygulama oturumu yerine kullanilmaz' {
        Set-CertEnv
        Mock Get-MgContext { [pscustomobject]@{ Account = 'a@contoso.com'; AuthType = 'Delegated'; ClientId = $script:AppId; TenantId = 't'; Scopes = @('User.Read.All') } }
        $null = Connect-M365GraphService -Scopes @('User.Read.All')
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $CertificateThumbprint -eq $script:Thumb }
    }
    It 'acik app-only oturumda izin eksikse etkilesimli oturum denenmez, izin adi uyarida yazar' {
        Mock Get-MgContext { [pscustomobject]@{ Account = $null; AuthType = 'AppOnly'; ClientId = 'x'; CertificateThumbprint = $null; TenantId = 't'; Scopes = @('Directory.Read.All') } }
        $null = Connect-M365GraphService -Scopes @('User.Read.All')
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
        Should -Invoke Write-Host -ParameterFilter { "$Object" -like '*UYARI*User.Read.All*' }
    }
    It 'rapor ust bilgisi app-only oturumda uygulama kimligini yazar' {
        Mock Get-MgContext { [pscustomobject]@{ Account = $null; AuthType = 'AppOnly'; ClientId = $script:AppId; TenantId = 't-1' } }
        Get-M365TenantInfo | Should -Be "Uygulama: $($script:AppId)  |  t-1"
    }
}

# Get-ConnectionInformation iki oturum turunu birlikte dondurur; IsEopSession yalnizca Purview oturumunda True'dur (Learn).
Describe 'Exchange ve Purview oturumlari birbirinin yerine kullanilmaz' -Tag 'Unit' {
    BeforeAll {
        # Gercek modul yuklenmesin: Mock komutun var olmasini ister.
        function Get-ConnectionInformation { param($ErrorAction) }
        function Connect-ExchangeOnline { param([switch]$ShowBanner, $ErrorAction) }
        function Connect-IPPSSession { param([switch]$ShowBanner, $ErrorAction) }
        $script:Exo = [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://outlook.office365.com'; IsEopSession = $false }
        $script:Eop = [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://nam12b.ps.compliance.protection.outlook.com'; IsEopSession = $true }
        # IsEopSession alani olmayan modul surumu: adres yeterli olmali
        $script:EopOld = [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://nam12b.ps.compliance.protection.outlook.com' }
        $script:ExoBroken = [pscustomobject]@{ State = 'Broken'; ConnectionUri = 'https://outlook.office365.com'; IsEopSession = $false }
    }
    BeforeEach {
        Mock Connect-ExchangeOnline { }
        Mock Connect-IPPSSession { }
    }
    It '<Name>: Exchange <Exo>, Purview <Eop> yeni oturum' -ForEach @(
        @{ Name = 'acik oturum yok'; Open = @(); Exo = 1; Eop = 1 }
        @{ Name = 'yalnizca Exchange acik'; Open = @('Exo'); Exo = 0; Eop = 1 }
        @{ Name = 'yalnizca Purview acik'; Open = @('Eop'); Exo = 1; Eop = 0 }
        @{ Name = 'yalnizca Purview acik (eski modul)'; Open = @('EopOld'); Exo = 1; Eop = 0 }
        @{ Name = 'ikisi de acik'; Open = @('Eop', 'Exo'); Exo = 0; Eop = 0 }
        @{ Name = 'Exchange oturumu kopmus'; Open = @('ExoBroken'); Exo = 1; Eop = 1 }
    ) {
        $script:OpenSessions = @($Open | ForEach-Object { Get-Variable -Name $_ -Scope Script -ValueOnly })
        Mock Get-ConnectionInformation { $script:OpenSessions }
        Connect-M365ExchangeOnline 6>$null
        Connect-M365Compliance 6>$null
        Should -Invoke Connect-ExchangeOnline -Times $Exo -Exactly
        Should -Invoke Connect-IPPSSession -Times $Eop -Exactly
    }
}

# Sartlar Microsoft Learn'den (docs/compatibility.md). SharePoint: modul PowerShell 7'de -UseWindowsPowerShell ister.
Describe 'PowerShell surumu modulun sartina uymuyorsa rapor durur' -Tag 'Unit' {
    BeforeAll {
        # Gercek moduller yuklenmesin: Mock komutun var olmasini ister.
        function Connect-SPOService { param($Url, $ErrorAction) }
        function Connect-ExchangeOnline { param([switch]$ShowBanner, $ErrorAction) }
        function Connect-IPPSSession { param([switch]$ShowBanner, $ErrorAction) }
        function Get-ConnectionInformation { param($ErrorAction) }
        function Get-AdminPowerAppEnvironment { param($ErrorAction) throw 'oturum yok' }
        function Add-PowerAppsAccount { param($ErrorAction) }
        $script:ModuleName = @{
            SPO = 'Microsoft.Online.SharePoint.PowerShell'; PowerApps = 'Microsoft.PowerApps.Administration.PowerShell'
            Teams = 'MicrosoftTeams'; EXO = 'ExchangeOnlineManagement'; Graph = 'Microsoft.Graph.Users'; PowerBI = 'MicrosoftPowerBIMgmt'
        }
    }
    BeforeEach {
        Mock Write-Host { }
        foreach ($c in 'Connect-SPOService', 'Connect-ExchangeOnline', 'Connect-IPPSSession', 'Get-ConnectionInformation', 'Add-PowerAppsAccount') { Mock $c { } }
        $script:Installed = '99.0.0'; $script:Loaded = $null
        Mock Get-Module { if ($script:Installed) { [pscustomobject]@{ Name = $Name; Version = [version]$script:Installed } } } -ParameterFilter { $ListAvailable }
        Mock Get-Module { if ($script:Loaded) { [pscustomobject]@{ Name = $Name; Version = [version]$script:Loaded } } } -ParameterFilter { -not $ListAvailable }
    }
    It '<Module> <Installed> (yuklu: <Loaded>), PowerShell <Ps>: durur = <Stops>' -ForEach @(
        @{ Module = 'SPO'; Installed = '16.0'; Loaded = ''; Ps = '5.1'; Stops = $false }
        @{ Module = 'SPO'; Installed = '16.0'; Loaded = ''; Ps = '7.7'; Stops = $true }
        @{ Module = 'PowerApps'; Installed = '2.0'; Loaded = ''; Ps = '5.1'; Stops = $false }
        @{ Module = 'PowerApps'; Installed = '2.0'; Loaded = ''; Ps = '7.7'; Stops = $true }
        @{ Module = 'Teams'; Installed = '8.1.0'; Loaded = ''; Ps = '7.1'; Stops = $true }
        @{ Module = 'Teams'; Installed = '8.1.0'; Loaded = ''; Ps = '7.2'; Stops = $false }
        @{ Module = 'EXO'; Installed = '3.11.1'; Loaded = ''; Ps = '5.1'; Stops = $false }
        @{ Module = 'EXO'; Installed = '3.11.1'; Loaded = ''; Ps = '7.5'; Stops = $true }
        @{ Module = 'EXO'; Installed = '3.10.0'; Loaded = ''; Ps = '7.5'; Stops = $true }
        @{ Module = 'EXO'; Installed = '3.11.1'; Loaded = ''; Ps = '7.6'; Stops = $false }
        @{ Module = 'EXO'; Installed = '3.9.2'; Loaded = ''; Ps = '7.5'; Stops = $false }      # eski modul 7.4 ve 7.5'te calisir
        @{ Module = 'EXO'; Installed = '3.11.1'; Loaded = '3.9.2'; Ps = '7.5'; Stops = $false } # oturumda yuklu olan gecerlidir
        @{ Module = 'Graph'; Installed = '2.42.0'; Loaded = ''; Ps = '7.0'; Stops = $false }
        @{ Module = 'PowerBI'; Installed = '1.3.84'; Loaded = ''; Ps = '7.0'; Stops = $false }
    ) {
        $script:Installed = $Installed; $script:Loaded = $Loaded; $script:Ps = $Ps
        Mock Get-M365PowerShellVersion { [version]$script:Ps }
        $run = { Assert-M365Modules -Modules @($script:ModuleName[$Module]) }
        if ($Stops) { $run | Should -Throw -ExpectedMessage "*PowerShell $Ps*Windows PowerShell 5.1*00-Install-M365Modules.ps1*" }
        else { $run | Should -Not -Throw }
    }
    It 'Exchange modulu kurulu degilse sabit surumun sarti gecerlidir; once kurdurup sonra durmaz' {
        $script:Installed = $null
        Mock Get-M365PowerShellVersion { [version]'7.5' }
        { Assert-M365Modules -Modules @('ExchangeOnlineManagement') } | Should -Throw -ExpectedMessage '*7.6*'
    }
    It 'modulden kullanimda <Command> da baglanmadan durur' -ForEach @(
        @{ Command = 'Connect-M365SharePoint'; Splat = @{ AdminUrl = 'https://contoso-admin.sharepoint.com' }; Inner = 'Connect-SPOService' }
        @{ Command = 'Connect-M365PowerPlatform'; Splat = @{}; Inner = 'Add-PowerAppsAccount' }
        @{ Command = 'Connect-M365ExchangeOnline'; Splat = @{}; Inner = 'Connect-ExchangeOnline' }
        @{ Command = 'Connect-M365Compliance'; Splat = @{}; Inner = 'Connect-IPPSSession' }
    ) {
        Mock Get-M365PowerShellVersion { [version]'7.5' }
        { & $Command @Splat } | Should -Throw -ExpectedMessage '*Windows PowerShell 5.1*'
        Should -Invoke $Inner -Times 0 -Exactly
        Mock Get-M365PowerShellVersion { [version]'5.1' }
        & $Command @Splat
        Should -Invoke $Inner -Times 1 -Exactly
    }
    It 'surum bilgisi calisan motordan gelir' {
        (Get-M365PowerShellVersion).Major | Should -Be $PSVersionTable.PSVersion.Major
    }
}

Describe 'SKU adlari ve CSV formul korumasi' -Tag 'Unit' {
    It '<Sku> = <Name> (Learn lisans basvurusu)' -ForEach @(
        @{ Sku = 'SPE_F1'; Name = 'Microsoft 365 F3' }
        @{ Sku = 'DESKLESSPACK'; Name = 'Office 365 F3' }
        @{ Sku = 'M365_F1'; Name = 'Microsoft 365 F1' }
        @{ Sku = 'O365_BUSINESS_PREMIUM'; Name = 'Microsoft 365 Business Standard' }
        @{ Sku = 'SPB'; Name = 'Microsoft 365 Business Premium' }
        @{ Sku = 'BILINMEYEN_SKU'; Name = 'BILINMEYEN_SKU' }
    ) { Get-M365SkuName $Sku | Should -Be $Name }
    It 'CSV: formul gibi baslayan metne tirnak eklenir; sayi, tarih ve sirali metin degismez; liste okunur yazilir' {
        Mock Get-M365TenantInfo { '' }
        Mock Save-M365ReportSettings { }
        Mock Write-Host { }
        $rows = @([pscustomobject]@{ A = '=HYPERLINK("http://x")'; B = '@SUM(1)'; C = -5; D = 'a-b'; E = @('x', 'y'); F = '+90 212'; G = $true; H = $null })
        $cols = 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H' | ForEach-Object { @{ Name = $_; Label = $_ } }
        $r = Export-M365Report -Data $rows -Columns $cols -Title 'T' -BaseName 'Formul' -OutputDirectory (Join-Path $TestDrive 'csvf') -NoPrompt -NoOpen -Formats Csv
        $c = Import-Csv -LiteralPath $r.Csv
        $c.A | Should -Be "'=HYPERLINK(`"http://x`")"
        $c.B | Should -Be "'@SUM(1)"
        $c.C | Should -Be '-5'
        $c.D | Should -Be 'a-b'
        $c.E | Should -Be 'x; y'
        $c.F | Should -Be "'+90 212"
        $c.G | Should -Be 'True'
        $c.H | Should -BeNullOrEmpty
    }
}

Describe 'Rapor maskeleme (IP-15 / SA-09, Faz 5.1b)' -Tag 'Unit' {
    BeforeAll {
        $script:SavedRedact = $env:M365_REPORT_REDACT
        Mock Get-M365TenantInfo { 'test.onmicrosoft.com' }
        Mock Save-M365ReportSettings { }
        Mock Write-Host { }
        function script:Read-XlsxEntry([string]$Path, [string]$Entry) {
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $zip = [IO.Compression.ZipFile]::OpenRead($Path)
            try {
                $sr = New-Object IO.StreamReader($zip.GetEntry($Entry).Open())
                try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
            } finally { $zip.Dispose() }
        }
    }
    BeforeEach {
        $env:M365_REPORT_REDACT = $null
        Reset-M365Redaction
    }
    AfterAll { $env:M365_REPORT_REDACT = $script:SavedRedact }

    Context 'Test-M365RedactionEnabled' {
        It 'varsayilan olarak kapalidir' {
            Test-M365RedactionEnabled | Should -BeFalse
        }
        It "M365_REPORT_REDACT '1' veya 'true' ile acilir" {
            $env:M365_REPORT_REDACT = '1'; Test-M365RedactionEnabled | Should -BeTrue
            $env:M365_REPORT_REDACT = 'True'; Test-M365RedactionEnabled | Should -BeTrue
        }
        It "baska degerlerde ('0', 'hayir') kapali kalir" {
            $env:M365_REPORT_REDACT = '0'; Test-M365RedactionEnabled | Should -BeFalse
            $env:M365_REPORT_REDACT = 'hayir'; Test-M365RedactionEnabled | Should -BeFalse
        }
    }

    Context 'Protect-M365Text' {
        It 'UPN yerel kismini takma adla degistirir, alan adini korur' {
            Protect-M365Text 'ayse@contoso.com' | Should -Be 'kisi-0001@contoso.com'
        }
        It 'ayni adres (buyuk/kucuk harf farkiyla) ayni takma adi, farkli adres yeni takma adi alir' {
            Protect-M365Text 'ayse@contoso.com' | Should -Be 'kisi-0001@contoso.com'
            Protect-M365Text 'mehmet@contoso.com' | Should -Be 'kisi-0002@contoso.com'
            Protect-M365Text 'Ayse@Contoso.com' | Should -Be 'kisi-0001@Contoso.com'
        }
        It 'metin icindeki birden cok adresi maskeler' {
            Protect-M365Text 'Ayşe Yılmaz (ayse@contoso.com); mehmet@contoso.com' | Should -Be 'Ayşe Yılmaz (kisi-0001@contoso.com); kisi-0002@contoso.com'
        }
        It 'misafir UPN''sini (#EXT#) tumuyle maskeler' {
            Protect-M365Text 'partner_example.com#EXT#@contoso.onmicrosoft.com' | Should -Be 'kisi-0001@contoso.onmicrosoft.com'
        }
        It 'IPv4 adresinin son iki oktetini maskeler (port korunur)' {
            Protect-M365Text '203.0.113.45' | Should -Be '203.0.x.x'
            Protect-M365Text '10.0.0.5:443' | Should -Be '10.0.x.x:443'
        }
        It 'surum numaralarini ve gecersiz IPv4''u degistirmez' {
            Protect-M365Text 'Mozilla/5.0 Chrome/120.0.6099.109' | Should -Be 'Mozilla/5.0 Chrome/120.0.6099.109'
            Protect-M365Text '1.2.3.4.5' | Should -Be '1.2.3.4.5'
            Protect-M365Text '999.1.1.1' | Should -Be '999.1.1.1'
        }
        It 'IPv6 adresinin ilk iki grubundan sonrasini maskeler' {
            Protect-M365Text '2001:db8:85a3::8a2e:370:7334' | Should -Be '2001:db8::x'
            Protect-M365Text 'kaynak fe80::1 uzerinden' | Should -Be 'kaynak fe80:0::x uzerinden'
        }
        It 'saat ve MAC adresini IPv6 saymaz' {
            Protect-M365Text '2026-12-20 12:30:45' | Should -Be '2026-12-20 12:30:45'
            Protect-M365Text '00:1A:2B:3C:4D:5E' | Should -Be '00:1A:2B:3C:4D:5E'
        }
        It 'bos ve $null degerde bos metin dondurur' {
            Protect-M365Text '' | Should -Be ''
            Protect-M365Text $null | Should -Be ''
        }
    }

    Context 'Export-M365Report' {
        BeforeAll {
            $script:RedactRows = @(
                [pscustomobject]@{ Kullanici = 'ayse@contoso.com'; IP = '203.0.113.45'; Sayi = 3; Etkin = $true },
                [pscustomobject]@{ Kullanici = 'mehmet@contoso.com'; IP = '2001:db8:85a3::8a2e:370:7334'; Sayi = 5; Etkin = $false }
            )
        }
        It 'varsayilan olarak hicbir degeri maskelemez' {
            $r = Export-M365Report -Data $script:RedactRows -Title 'T' -BaseName 'Acik' -OutputDirectory (Join-Path $TestDrive 'acik') -NoPrompt -NoOpen -Formats Html
            $html = [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html))
            $html | Should -Match 'ayse@contoso\.com'
            $html | Should -Match '203\.0\.113\.45'
            $html | Should -Not -Match 'Maskeleme'
        }
        It 'M365_REPORT_REDACT=1 ile HTML hucrelerini, ozeti, alt basligi ve notlari maskeler' {
            $env:M365_REPORT_REDACT = '1'
            $r = Export-M365Report -Data $script:RedactRows -Title 'T' -Subtitle 'Kullanici: ayse@contoso.com' -BaseName 'Maske' `
                -Summary @(@{ Label = 'En etkin'; Value = 'mehmet@contoso.com' }) -Notes @('Okunamadi: zeynep@contoso.com') `
                -OutputDirectory (Join-Path $TestDrive 'maske') -NoPrompt -NoOpen
            $html = [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html))
            $html | Should -Not -Match '(ayse|mehmet|zeynep)@contoso\.com'
            $html | Should -Not -Match '203\.0\.113\.45|8a2e'
            $html | Should -Match 'kisi-0001@contoso\.com'
            $html | Should -Match '203\.0\.x\.x'
            $html | Should -Match 'Maskeleme'
            $xlsx = (Read-XlsxEntry $r.Xlsx 'xl/worksheets/sheet1.xml') + (Read-XlsxEntry $r.Xlsx 'xl/worksheets/sheet2.xml')
            $xlsx | Should -Not -Match '(ayse|mehmet|zeynep)@contoso\.com'
            $xlsx | Should -Match 'kisi-0001@contoso\.com'
        }
        It 'maskelemede sayi ve evet/hayir hucrelerinin turunu korur' {
            $env:M365_REPORT_REDACT = '1'
            $r = Export-M365Report -Data $script:RedactRows -Title 'T' -BaseName 'Tur' -OutputDirectory (Join-Path $TestDrive 'tur') -NoPrompt -NoOpen -Formats Html
            $html = [System.Net.WebUtility]::HtmlDecode([IO.File]::ReadAllText($r.Html))
            $html | Should -Match 'Evet'
            $html | Should -Match 'Hayır'
        }
        It 'her rapor takma ad numaralamasina bastan baslar ve islem sonunda maskelemeyi kapatir' {
            $env:M365_REPORT_REDACT = '1'
            $null = Export-M365Report -Data @([pscustomobject]@{ U = 'x@contoso.com' }) -Title 'T' -BaseName 'Bir' -OutputDirectory (Join-Path $TestDrive 'bir') -NoPrompt -NoOpen -Formats Html
            $r = Export-M365Report -Data @([pscustomobject]@{ U = 'y@contoso.com' }) -Title 'T' -BaseName 'Iki' -OutputDirectory (Join-Path $TestDrive 'iki') -NoPrompt -NoOpen -Formats Html
            [IO.File]::ReadAllText($r.Html) | Should -Match 'kisi-0001@contoso\.com'
            (ConvertTo-M365Cell 'z@contoso.com').Text | Should -Be 'z@contoso.com'
        }
        It 'CSV ciktisini da maskeler' {
            $env:M365_REPORT_REDACT = '1'
            $r = Export-M365Report -Data $script:RedactRows -Title 'T' -BaseName 'Csv' -OutputDirectory (Join-Path $TestDrive 'csv') -NoPrompt -NoOpen -Formats Csv
            $csv = [IO.File]::ReadAllText($r.Csv)
            $csv | Should -Not -Match '(ayse|mehmet)@contoso\.com|203\.0\.113\.45'
            $csv | Should -Match 'kisi-0002@contoso\.com'
        }
    }
}

Describe 'Eski rapor temizligi (IP-15, Faz 5.1b)' -Tag 'Unit' {
    BeforeAll {
        $script:SavedRetention = $env:M365_REPORT_RETENTION_DAYS
        Mock Get-M365TenantInfo { 'test.onmicrosoft.com' }
        Mock Save-M365ReportSettings { }
        Mock Write-Host { }
        function script:New-TestReportFile([string]$Dir, [string]$Name, [int]$AgeDays) {
            $p = Join-Path $Dir $Name
            [IO.File]::WriteAllText($p, 'x')
            (Get-Item -LiteralPath $p).LastWriteTime = (Get-Date).AddDays(-$AgeDays)
            return $p
        }
    }
    BeforeEach {
        $env:M365_REPORT_RETENTION_DAYS = $null
        Mock Remove-M365ReportFile { }
        $script:Dir = Join-Path $TestDrive ('ret-' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:Dir
        $script:OldHtml = New-TestReportFile $script:Dir 'Teams_Ilkeleri_2020-01-05_0930.html' 400
        $script:OldXlsx = New-TestReportFile $script:Dir 'Teams_Ilkeleri_2020-01-05_0930.xlsx' 400
        $script:NewHtml = New-TestReportFile $script:Dir ('Teams_Ilkeleri_{0}.html' -f (Get-Date).AddDays(-2).ToString('yyyy-MM-dd_HHmm')) 2
        $script:OtherReport = New-TestReportFile $script:Dir 'Entra_PIM_Atamalari_2020-01-05_0930.html' 400
        $script:Foreign = New-TestReportFile $script:Dir 'Teams_Ilkeleri_notlarim.html' 400
        $script:TouchedRecently = New-TestReportFile $script:Dir 'Teams_Ilkeleri_2020-02-01_1000.html' 1
        $sub = Join-Path $script:Dir 'arsiv'
        $null = New-Item -ItemType Directory -Path $sub
        $script:SubOld = New-TestReportFile $sub 'Teams_Ilkeleri_2020-01-05_0930.html' 400
    }
    AfterAll { $env:M365_REPORT_RETENTION_DAYS = $script:SavedRetention }

    Context 'Get-M365OldReportFile' {
        It 'yalnizca ayni rapor adindaki, adi ve degistirilme tarihi N gunden eski dosyalari bulur' {
            $found = @(Get-M365OldReportFile -Directory $script:Dir -BaseName 'Teams_Ilkeleri' -Days 30 | ForEach-Object { $_.FullName } | Sort-Object)
            $found | Should -Be (@($script:OldHtml, $script:OldXlsx) | Sort-Object)
        }
        It 'alt klasorlere inmez, baska raporlara ve desene uymayan dosyalara dokunmaz' {
            $found = @(Get-M365OldReportFile -Directory $script:Dir -BaseName 'Teams_Ilkeleri' -Days 30 | ForEach-Object { $_.FullName })
            $found | Should -Not -Contain $script:SubOld
            $found | Should -Not -Contain $script:OtherReport
            $found | Should -Not -Contain $script:Foreign
            $found | Should -Not -Contain $script:TouchedRecently
            $found | Should -Not -Contain $script:NewHtml
        }
        It 'rapor adindaki duzenli ifade karakterlerini harfiyen esler' {
            $p = New-TestReportFile $script:Dir 'AxB_2020-01-05_0930.html' 400
            @(Get-M365OldReportFile -Directory $script:Dir -BaseName 'A.B' -Days 30).Count | Should -Be 0
            @(Get-M365OldReportFile -Directory $script:Dir -BaseName 'AxB' -Days 30 | ForEach-Object { $_.FullName }) | Should -Be @($p)
        }
    }

    Context 'Invoke-M365ReportRetention' {
        It 'etkilesimli onayla (E) eski dosyalari Geri Donusum Kutusu''na tasir' {
            Mock Read-Host { 'E' }
            Invoke-M365ReportRetention -Directory $script:Dir -BaseName 'Teams_Ilkeleri' -Days '30' -Interactive
            Should -Invoke Remove-M365ReportFile -Times 2 -Exactly
            Should -Invoke Remove-M365ReportFile -ParameterFilter { $Path -eq $script:OldHtml } -Times 1 -Exactly
        }
        It 'onay verilmezse (Enter = Hayir) hicbir dosyaya dokunmaz' {
            Mock Read-Host { '' }
            Invoke-M365ReportRetention -Directory $script:Dir -BaseName 'Teams_Ilkeleri' -Days '30' -Interactive
            Should -Invoke Remove-M365ReportFile -Times 0 -Exactly
        }
        It 'etkilesimsiz calismada silmez, yalnizca uyarir' {
            Mock Read-Host { 'E' }
            Invoke-M365ReportRetention -Directory $script:Dir -BaseName 'Teams_Ilkeleri' -Days '30'
            Should -Invoke Remove-M365ReportFile -Times 0 -Exactly
            Should -Invoke Read-Host -Times 0 -Exactly
            Should -Invoke Write-Host -ParameterFilter { "$Object" -match '2 eski rapor' }
        }
        It 'gecersiz gun degerinde ("abc", "0", "5000") islem yapmaz ve uyarir' {
            Mock Read-Host { 'E' }
            foreach ($d in @('abc', '0', '5000')) {
                Invoke-M365ReportRetention -Directory $script:Dir -BaseName 'Teams_Ilkeleri' -Days $d -Interactive
            }
            Should -Invoke Remove-M365ReportFile -Times 0 -Exactly
            Should -Invoke Write-Host -ParameterFilter { "$Object" -match 'M365_REPORT_RETENTION_DAYS' } -Times 3 -Exactly
        }
        It 'ag paylasiminda (UNC) Geri Donusum Kutusu olmadigi icin silmez' {
            Mock Read-Host { 'E' }
            Mock Get-ChildItem { throw 'ag yolu okunmamali' }
            Invoke-M365ReportRetention -Directory '\\sunucu\paylasim\raporlar' -BaseName 'Teams_Ilkeleri' -Days '30' -Interactive
            Should -Invoke Remove-M365ReportFile -Times 0 -Exactly
            Should -Invoke Get-ChildItem -Times 0 -Exactly
            Should -Invoke Write-Host -ParameterFilter { "$Object" -match 'ağ' }
        }
    }

    Context 'Export-M365Report' {
        It 'M365_REPORT_RETENTION_DAYS yoksa eski dosyalari aramaz' {
            Mock Get-M365OldReportFile { }
            $null = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'Teams_Ilkeleri' -OutputDirectory $script:Dir -NoPrompt -NoOpen -Formats Html
            Should -Invoke Get-M365OldReportFile -Times 0 -Exactly
        }
        It 'M365_REPORT_RETENTION_DAYS ile -NoPrompt calismada eski raporlari bildirir ama silmez; yeni rapor korunur' {
            $env:M365_REPORT_RETENTION_DAYS = '30'
            $r = Export-M365Report -Data @([pscustomobject]@{ A = 1 }) -Title 'T' -BaseName 'Teams_Ilkeleri' -OutputDirectory $script:Dir -NoPrompt -NoOpen -Formats Html
            Should -Invoke Remove-M365ReportFile -Times 0 -Exactly
            Should -Invoke Write-Host -ParameterFilter { "$Object" -match '2 eski rapor' }
            Test-Path -LiteralPath $r.Html | Should -BeTrue
        }
    }

    Context 'Remove-M365ReportFile' {
        It 'kalici silme yolu yoktur: Geri Donusum Kutusu''nu (SendToRecycleBin) kullanir' {
            # Mock'lu oldugu icin kaynak dosyadan okunur.
            $src = [regex]::Match([IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\src\M365Reports\Core\ReportOutput.ps1')), '(?s)function Remove-M365ReportFile \{.*?\r?\n\}').Value
            $src | Should -Not -BeNullOrEmpty
            $src | Should -Match 'SendToRecycleBin'
            $src | Should -Not -Match 'Remove-Item|\.Delete\(|DeletePermanently'
        }
    }
}

Describe 'Filtre kacisi ve UPN dogrulama (IP-21 / SA-11, Faz 5.3)' -Tag 'Unit' {
    BeforeAll { $script:SavedThrow = $env:M365_THROW_ON_ERROR }
    AfterAll { $env:M365_THROW_ON_ERROR = $script:SavedThrow }
    BeforeEach { Mock Write-Host { }; $env:M365_THROW_ON_ERROR = '1' }

    It 'OData metnini tek tirnakla sarar ve tek tirnagi ikiler (Learn: query-parameters)' {
        ConvertTo-M365ODataLiteral "O'Neil" | Should -BeExactly "'O''Neil'"
        ConvertTo-M365ODataLiteral 'Satış' | Should -BeExactly "'Satış'"
        ConvertTo-M365ODataLiteral "a' or 1 eq 1 or 'b" | Should -BeExactly "'a'' or 1 eq 1 or ''b'"
    }
    It 'OData: bos ve null deger bos metin literali olur' {
        ConvertTo-M365ODataLiteral '' | Should -BeExactly "''"
        ConvertTo-M365ODataLiteral $null | Should -BeExactly "''"
    }
    It 'OPATH metnini tek tirnakla sarar ve tek tirnagi ikiler (Learn: recipient-filters)' {
        ConvertTo-M365OPathLiteral "o'brien@contoso.com" | Should -BeExactly "'o''brien@contoso.com'"
        ConvertTo-M365OPathLiteral 'UserMailbox' | Should -BeExactly "'UserMailbox'"
    }
    It 'gecerli UPN''leri kabul eder ve bosluklari kirpar' {
        Assert-M365UserPrincipalName 'ayse@contoso.com' | Should -BeExactly 'ayse@contoso.com'
        Assert-M365UserPrincipalName "o'brien@contoso.com" | Should -BeExactly "o'brien@contoso.com"
        Assert-M365UserPrincipalName '  Ayse.Yilmaz+test@sub.contoso.com.tr ' | Should -BeExactly 'Ayse.Yilmaz+test@sub.contoso.com.tr'
        Assert-M365UserPrincipalName 'partner_example.com#EXT#@contoso.onmicrosoft.com' | Should -BeExactly 'partner_example.com#EXT#@contoso.onmicrosoft.com'
    }
    It 'gecersiz UPN''de parametre adini iceren acik hatayla durur: <Value>' -ForEach @(
        @{ Value = 'ayse' }
        @{ Value = 'ayse@contoso' }
        @{ Value = 'ayse @contoso.com' }
        @{ Value = 'a@b@contoso.com' }
        @{ Value = "x' or userType eq 'Guest" }
        @{ Value = '' }
    ) {
        { Assert-M365UserPrincipalName $Value } | Should -Throw -ExpectedMessage '*-UserPrincipalName*'
    }
    It 'hata mesajinda farkli parametre adi kullanilabilir' {
        { Assert-M365UserPrincipalName 'yanlis' -ParameterName 'Mailbox' } | Should -Throw -ExpectedMessage '*-Mailbox*'
    }
}

Describe 'ConvertFrom-M365ServiceTime -KeepUnspecified' -Tag 'Unit' {
    It 'dilimi bilinmeyen degere dokunmaz, Kind=Utc degeri cevirir' {
        $plain = [datetime]'2026-01-01T10:00:00'
        ConvertFrom-M365ServiceTime -KeepUnspecified $plain | Should -Be $plain
        $utc = [datetime]::SpecifyKind($plain, 'Utc')
        ConvertFrom-M365ServiceTime -KeepUnspecified $utc | Should -Be $utc.ToLocalTime()
    }
}

Describe 'Get-M365GraphField' -Tag 'Unit' {
    It 'alani nesneden, yoksa AdditionalProperties sozlugunden okur' {
        $o = [pscustomobject]@{ Id = '1'; DisplayName = $null; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.group'; displayName = 'Ekip' } }
        Get-M365GraphField $o 'Id' | Should -Be '1'
        Get-M365GraphField $o 'DisplayName' | Should -Be 'Ekip'
        Get-M365GraphField $o '@odata.type' | Should -Be '#microsoft.graph.group'
        Get-M365GraphField $o 'yok' | Should -BeNullOrEmpty
        Get-M365GraphField $null 'Id' | Should -BeNullOrEmpty
    }
}

Describe 'Raporda tek saat dilimi: yerel saat (D-038)' -Tag 'Unit' {
    BeforeAll {
        $script:utc = [datetime]::SpecifyKind([datetime]'2026-06-15T22:30:00', 'Utc')
        $script:local = $script:utc.ToLocalTime()
    }
    It 'Kind=Utc ve "Z" ile biten metin ayni yerel saate cevrilir' {
        (ConvertTo-M365Cell $script:utc).Text | Should -Be $script:local.ToString('yyyy-MM-dd HH:mm')
        $c = ConvertTo-M365Cell '2026-06-15T22:30:00.123Z'
        $c.Kind | Should -Be 'd'
        $c.Text | Should -Be $script:local.ToString('yyyy-MM-dd HH:mm')
    }
    It 'saat dilimi bilinmeyen tarih ve tarih olmayan metin degismez' {
        (ConvertTo-M365Cell ([datetime]'2026-06-15T22:30:00')).Text | Should -Be '2026-06-15 22:30'
        (ConvertTo-M365Cell '2026-06-15').Text | Should -Be '2026-06-15'
        (ConvertTo-M365Cell '2026-06-15T22:30:00').Kind | Should -Be 's'
    }
    It 'Exchange sonucundaki dilimsiz zaman UTC sayilir; yerel olan iki kez cevrilmez' {
        ConvertFrom-M365ServiceTime ([datetime]'2026-06-15T22:30:00') | Should -Be $script:local
        ConvertFrom-M365ServiceTime $script:local | Should -Be $script:local
        ConvertFrom-M365ServiceTime 'bilinmiyor' | Should -Be 'bilinmiyor'
        ConvertFrom-M365ServiceTime $null | Should -BeNullOrEmpty
    }
    It 'ust bilgide saat dilimi yazar' {
        @(@(Get-M365ReportMeta) | Where-Object { $_[0] -eq 'Saat dilimi' })[0][1] | Should -Match '^Yerel saat \(UTC[+-]\d\d:\d\d\)$'
    }
    It 'denetim gunlugu sorgusu araligi UTC olarak gonderir' {
        function Search-UnifiedAuditLog { param($StartDate, $EndDate, $ResultSize, $SessionId, $SessionCommand, $ErrorAction) $script:sent = @($StartDate, $EndDate); @() }
        $null = Invoke-M365AuditLogSearch -Parameters @{ StartDate = $script:local; EndDate = $script:utc } -Source 'test'
        $script:sent[0].Kind | Should -Be 'Utc'
        $script:sent[0] | Should -Be $script:utc
        $script:sent[1] | Should -Be $script:utc
    }
}

Describe 'Ayar dosyasi kullanici profilinde (IP-22 / SA-06, Faz 5.4)' -Tag 'Unit' {
    BeforeAll {
        $script:SavedSettingsDir  = $script:M365SettingsDir
        $script:SavedSettingsFile = $script:M365SettingsFile
        $script:SavedLegacyFile   = $script:M365LegacySettingsFile
        $script:SavedAllowedHosts = $env:M365_REPORT_ALLOWED_UNC_HOSTS
        $script:SavedReportDir54  = $env:M365_REPORT_DIR
        $script:Desk54 = Join-Path $TestDrive 'masaustu54'
        $null = New-Item -ItemType Directory -Force -Path $script:Desk54
    }
    BeforeEach {
        # Testler gercek %APPDATA% / %ProgramData% dosyalarina asla dokunmaz.
        $script:M365SettingsDir        = Join-Path $TestDrive 'appdata\M365Reports'
        $script:M365SettingsFile       = Join-Path $script:M365SettingsDir 'ayarlar.json'
        $script:M365LegacySettingsFile = Join-Path $TestDrive 'programdata\M365Reports\ayarlar.json'
        Remove-Item -LiteralPath (Join-Path $TestDrive 'appdata'), (Join-Path $TestDrive 'programdata') -Recurse -Force -ErrorAction SilentlyContinue
        $env:M365_REPORT_ALLOWED_UNC_HOSTS = $null
        $env:M365_REPORT_DIR = $null
    }
    AfterAll {
        $script:M365SettingsDir        = $script:SavedSettingsDir
        $script:M365SettingsFile       = $script:SavedSettingsFile
        $script:M365LegacySettingsFile = $script:SavedLegacyFile
        $env:M365_REPORT_ALLOWED_UNC_HOSTS = $script:SavedAllowedHosts
        $env:M365_REPORT_DIR = $script:SavedReportDir54
    }

    It 'varsayilan ayar yolu calistiran hesabin %APPDATA% klasorudur, %ProgramData% degil' {
        $appData = [Environment]::GetFolderPath('ApplicationData')
        $script:SavedSettingsFile | Should -Be (Join-Path $appData 'M365Reports\ayarlar.json')
        $script:SavedSettingsFile | Should -Not -BeLike ([Environment]::GetFolderPath('CommonApplicationData') + '*')
        $script:SavedLegacyFile | Should -Be (Join-Path ([Environment]::GetFolderPath('CommonApplicationData')) 'M365Reports\ayarlar.json')
    }
    It 'kaydedilen ayar yeni yerden geri okunur, eski dosyaya yazilmaz' {
        Save-M365ReportSettings -Settings @{ LastDirectory = 'D:\Raporlar'; NasPath = '\\nas01\raporlar' }
        Test-Path -LiteralPath $script:M365SettingsFile | Should -BeTrue
        Test-Path -LiteralPath $script:M365LegacySettingsFile | Should -BeFalse
        $s = Get-M365ReportSettings
        $s.LastDirectory | Should -Be 'D:\Raporlar'
        $s.NasPath | Should -Be '\\nas01\raporlar'
    }
    It 'eski %ProgramData% dosyasi hic okunmaz (zehirlenmis olabilir)' {
        $null = New-Item -ItemType Directory -Force -Path (Split-Path $script:M365LegacySettingsFile)
        '{"LastDirectory":"\\\\saldirgan\\pay","NasPath":"\\\\saldirgan\\pay"}' | Set-Content -LiteralPath $script:M365LegacySettingsFile -Encoding UTF8
        $s = Get-M365ReportSettings
        $s.LastDirectory | Should -Be ''
        $s.NasPath | Should -Be ''
    }
    It 'bicimi gecersiz ayar degerleri yok sayilir, gecerliler kalir' {
        Mock Write-Host { }
        $null = New-Item -ItemType Directory -Force -Path $script:M365SettingsDir
        '{"LastDirectory":"goreli\\klasor","NasPath":"C:\\yerel"}' | Set-Content -LiteralPath $script:M365SettingsFile -Encoding UTF8
        $s = Get-M365ReportSettings
        $s.LastDirectory | Should -Be ''
        $s.NasPath | Should -Be ''
        '{"LastDirectory":"\\\\nas01\\raporlar\\2026","NasPath":"\\\\nas01\\raporlar"}' | Set-Content -LiteralPath $script:M365SettingsFile -Encoding UTF8
        $s = Get-M365ReportSettings
        $s.LastDirectory | Should -Be '\\nas01\raporlar\2026'
        $s.NasPath | Should -Be '\\nas01\raporlar'
    }
    It 'UNC sunucu adini cozer: <Path>' -ForEach @(
        @{ Path = '\\nas01\raporlar'; Expected = 'nas01' }
        @{ Path = '//nas01/raporlar'; Expected = 'nas01' }
        @{ Path = '\\?\UNC\nas01\raporlar'; Expected = 'nas01' }
        @{ Path = '\\.\UNC\nas01.contoso.com\r'; Expected = 'nas01.contoso.com' }
        @{ Path = '\\?\GLOBALROOT\Device\x'; Expected = 'GLOBALROOT' }
        @{ Path = '\\?\C:\Raporlar'; Expected = $null }
        @{ Path = 'C:\Raporlar'; Expected = $null }
        @{ Path = ''; Expected = $null }
    ) {
        Get-M365UncHost $Path | Should -Be $Expected
    }
    It 'izin listesi yoksa her UNC sunucusuna izin verilir (bugunku davranis)' {
        Test-M365UncHostAllowed '\\herhangi\pay' | Should -BeTrue
    }
    It 'izin listesi varsa yalnizca listedeki sunucular gecer (buyuk/kucuk harf duyarsiz)' {
        $env:M365_REPORT_ALLOWED_UNC_HOSTS = 'nas01; NAS02.contoso.com, \\nas03'
        Test-M365UncHostAllowed '\\NAS01\raporlar' | Should -BeTrue
        Test-M365UncHostAllowed '\\nas02.contoso.com\r' | Should -BeTrue
        Test-M365UncHostAllowed '\\nas03\r' | Should -BeTrue
        Test-M365UncHostAllowed '\\?\UNC\nas01\r' | Should -BeTrue
        Test-M365UncHostAllowed '\\saldirgan\pay' | Should -BeFalse
        Test-M365UncHostAllowed '\\nas01.saldirgan.com\pay' | Should -BeFalse
        Test-M365UncHostAllowed 'C:\Raporlar' | Should -BeTrue
    }

    Context 'Resolve-M365OutputDirectory' {
        BeforeEach {
            Mock Get-M365InteractiveUser { [pscustomobject]@{ Name = 'PC\yonetici'; Sid = 'S-1-5-21-9'; Desktop = $script:Desk54; Documents = $script:Desk54; Downloads = $script:Desk54 } }
            Mock Write-Host { }
            Mock Save-M365ReportSettings { }
            Mock Initialize-M365ReportDirectory { }
            Mock Test-M365WritableDirectory { $true }
        }
        It 'listede olmayan -OutputDirectory UNC hedefine baglanmadan Masaustune doner' {
            $env:M365_REPORT_ALLOWED_UNC_HOSTS = 'nas01'
            (Resolve-M365OutputDirectory -OutputDirectory '\\saldirgan\pay' -NoPrompt).Path | Should -Be $script:Desk54
            Should -Invoke Test-M365WritableDirectory -Times 0 -Exactly -ParameterFilter { $Path -like '\\saldirgan*' }
            Should -Invoke Initialize-M365ReportDirectory -Times 0 -Exactly -ParameterFilter { $Path -like '\\saldirgan*' }
            Should -Invoke Write-Host -ParameterFilter { "$Object" -like '*M365_REPORT_ALLOWED_UNC_HOSTS*' }
        }
        It 'listede olmayan M365_REPORT_DIR UNC hedefi de engellenir' {
            $env:M365_REPORT_ALLOWED_UNC_HOSTS = 'nas01'
            $env:M365_REPORT_DIR = '\\saldirgan\pay'
            (Resolve-M365OutputDirectory -NoPrompt).Path | Should -Be $script:Desk54
            Should -Invoke Test-M365WritableDirectory -Times 0 -Exactly -ParameterFilter { $Path -like '\\saldirgan*' }
        }
        It 'listedeki UNC hedefi kullanilir' {
            $env:M365_REPORT_ALLOWED_UNC_HOSTS = 'nas01'
            (Resolve-M365OutputDirectory -OutputDirectory '\\nas01\raporlar' -NoPrompt).Path | Should -Be '\\nas01\raporlar'
        }
        It 'menude listede olmayan "Son kullanilan" UNC hedefine baglanilmaz' -Skip:(-not [Environment]::UserInteractive) {
            $env:M365_REPORT_ALLOWED_UNC_HOSTS = 'nas01'
            Mock Get-M365ReportSettings { @{ LastDirectory = '\\saldirgan\pay'; NasPath = '' } }
            Mock Read-Host { '7' }
            (Resolve-M365OutputDirectory).Path | Should -Be $script:Desk54
            Should -Invoke Test-M365WritableDirectory -Times 0 -Exactly -ParameterFilter { $Path -like '\\saldirgan*' }
        }
        It 'menude engellenen NAS yolu ayar dosyasina kaydedilmez' -Skip:(-not [Environment]::UserInteractive) {
            $env:M365_REPORT_ALLOWED_UNC_HOSTS = 'nas01'
            Mock Get-M365ReportSettings { @{ LastDirectory = ''; NasPath = '' } }
            Mock Read-Host { '5' } -ParameterFilter { $Prompt -like 'Se*' }
            Mock Read-Host { '\\saldirgan\pay' } -ParameterFilter { $Prompt -like 'NAS*' }
            (Resolve-M365OutputDirectory).Path | Should -Be $script:Desk54
            Should -Invoke Save-M365ReportSettings -Times 0 -Exactly -ParameterFilter { $Settings.NasPath -like '\\saldirgan*' -or $Settings.LastDirectory -like '\\saldirgan*' }
        }
        It 'eski ortak ayar dosyasi varsa ve yenisi yoksa menude bir kez bilgi verir' -Skip:(-not [Environment]::UserInteractive) {
            $null = New-Item -ItemType Directory -Force -Path (Split-Path $script:M365LegacySettingsFile)
            '{}' | Set-Content -LiteralPath $script:M365LegacySettingsFile -Encoding UTF8
            Mock Read-Host { '1' }
            $null = Resolve-M365OutputDirectory
            Should -Invoke Write-Host -Times 1 -Exactly -ParameterFilter { "$Object" -like '*ProgramData*' }
        }
        It 'yeni ayar dosyasi varsa eski dosya icin bilgi vermez' -Skip:(-not [Environment]::UserInteractive) {
            $null = New-Item -ItemType Directory -Force -Path (Split-Path $script:M365LegacySettingsFile), $script:M365SettingsDir
            '{}' | Set-Content -LiteralPath $script:M365LegacySettingsFile -Encoding UTF8
            '{}' | Set-Content -LiteralPath $script:M365SettingsFile -Encoding UTF8
            Mock Read-Host { '1' }
            $null = Resolve-M365OutputDirectory
            Should -Invoke Write-Host -Times 0 -Exactly -ParameterFilter { "$Object" -like '*ProgramData*' }
        }
    }
}

Describe 'Modul denetimi ve sabit surumler (IP-11 / SA-05)' -Tag 'Unit' {
    BeforeAll { $script:SavedAuto = $env:M365_AUTO_INSTALL_MODULES }
    AfterAll { $env:M365_AUTO_INSTALL_MODULES = $script:SavedAuto }
    BeforeEach {
        $env:M365_AUTO_INSTALL_MODULES = $null
        Mock Write-Host { }
        # Gercek kurulum hicbir testte calismaz.
        Mock Install-Module { }
        Mock Get-Module { }
        Mock Get-M365PinnedModule { @{ 'Microsoft.Graph.Authentication' = '2.0.0'; 'Microsoft.Graph.Users' = '2.0.0'; 'MicrosoftTeams' = '5.0.0' } }
    }
    It 'eksik modulde varsayilan olarak kurmaz; modulu ve 00 komutunu soyleyerek durur' {
        { Assert-M365Modules -Modules @('MicrosoftTeams') } | Should -Throw -ExpectedMessage '*MicrosoftTeams*00-Install-M365Modules.ps1*'
        Should -Invoke Install-Module -Times 0 -Exactly
    }
    It 'birden cok eksik modulu tek mesajda bildirir' {
        { Assert-M365Modules -Modules @('MicrosoftTeams', 'Microsoft.Graph.Users') } | Should -Throw -ExpectedMessage '*MicrosoftTeams, Microsoft.Graph.Users*'
    }
    It 'M365_AUTO_INSTALL_MODULES=1 ile sabit surumu -AllowClobber olmadan kurar' {
        $env:M365_AUTO_INSTALL_MODULES = '1'
        Assert-M365Modules -Modules @('MicrosoftTeams')
        Should -Invoke Install-Module -Times 1 -Exactly -ParameterFilter { $Name -eq 'MicrosoftTeams' -and $RequiredVersion -eq '5.0.0' -and $Repository -eq 'PSGallery' -and -not $AllowClobber }
    }
    It 'Graph alt modulunden once ayni surumde Microsoft.Graph.Authentication kurar' {
        $env:M365_AUTO_INSTALL_MODULES = '1'
        $script:Order = @()
        Mock Install-Module { $script:Order += "$Name" }
        Assert-M365Modules -Modules @('Microsoft.Graph.Users')
        $script:Order | Should -Be @('Microsoft.Graph.Authentication', 'Microsoft.Graph.Users')
    }
    It '-NoAutoInstall ortam degiskeninden ustundur' {
        $env:M365_AUTO_INSTALL_MODULES = '1'
        { Assert-M365Modules -Modules @('MicrosoftTeams') -NoAutoInstall } | Should -Throw
        Should -Invoke Install-Module -Times 0 -Exactly
    }
    It 'surumu sabitlenmemis modulu otomatik kurmaz' {
        $env:M365_AUTO_INSTALL_MODULES = '1'
        { Assert-M365Modules -Modules @('Bilinmeyen.Modul') } | Should -Throw -ExpectedMessage '*requirements.psd1*'
        Should -Invoke Install-Module -Times 0 -Exactly
    }
    It 'farkli surum kuruluysa uyarir ama devam eder' {
        Mock Get-Module { [pscustomobject]@{ Name = 'MicrosoftTeams'; Version = [version]'4.1.0' } }
        { Assert-M365Modules -Modules @('MicrosoftTeams') } | Should -Not -Throw
        Should -Invoke Write-Host -Times 1 -Exactly -ParameterFilter { "$Object" -like '*4.1.0*5.0.0*' -and $ForegroundColor -eq 'Yellow' }
    }
    It 'sabit surum kuruluysa uyarmaz' {
        Mock Get-Module { [pscustomobject]@{ Name = 'MicrosoftTeams'; Version = [version]'5.0.0' } }
        Assert-M365Modules -Modules @('MicrosoftTeams')
        Should -Invoke Write-Host -Times 0 -Exactly -ParameterFilter { $ForegroundColor -eq 'Yellow' }
    }
}

Describe 'requirements.psd1 okuma (IP-11)' -Tag 'Unit' {
    It 'Get-M365PinnedModule depodaki dosyayi okur' {
        $pins = Get-M365PinnedModule
        $pins['Microsoft.Graph.Authentication'] | Should -Match '^\d+\.\d+\.\d+'
        $pins['ExchangeOnlineManagement'] | Should -Match '^\d+\.\d+\.\d+'
    }
}
