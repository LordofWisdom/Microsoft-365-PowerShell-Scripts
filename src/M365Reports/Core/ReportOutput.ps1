<#
====================================================================================
Dosya      : src\M365Reports\Core\ReportOutput.ps1  (Faz 6.1 oncesinde _Common\M365-ReportOutput.ps1)
Amac       : Tum M365 rapor scriptleri icin ORTAK cikti katmani.
             Veriyi okunabilir HTML + Excel (.xlsx) olarak, dogru kullanicinin
             Masaüstüne (veya secilen baska bir konuma) yazar.

KULLANIM (rapor scriptinin icinden):
    . (Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1')   # ince yukleyici; bu dosyayi ve Collectors'i yukler
    Export-M365Report -Data $results -Title '...' -BaseName '...' -Columns ... -Summary ...

OZELLIKLER:
  * Varsayilan hedef, scripti CALISTIRAN hesabin Masaüstüdür (OneDrive'a tasinmis Masaüstü desteklenir).
    "Farkli kullanici olarak calistir" durumunda ayni oturumdaki kullanicinin Masaüstü yalnizca
    menude ayri secenek olarak veya env: M365_DELIVER_TO_INTERACTIVE_USER=1 ile secilebilir.
    Baska Windows oturumlarina (RDS, konsol) asla yazilmaz.
  * Kaydetme yeri sorulur (Enter = Masaüstü). Kisayollar: Belgeler, İndirilenler, C:\IT-Raporlar,
    NAS/ag paylaşımi (UNC), ozel yol, son kullanılan yer.
  * Harici modul GEREKTIRMEZ (ImportExcel / Excel kurulumu gerekmez). PowerShell 5.1 ve 7+ uyumlu.
  * Parametreler: -OutputDirectory (sormadan), -NoPrompt (sormadan Masaüstü), env: M365_REPORT_DIR
  * Rapor koruma (IP-15): HTML/XLSX basliginda siniflandirma (env: M365_REPORT_CLASSIFICATION);
    C:\IT-Raporlar yeni olusturulursa yalnizca calistiran hesap + Administrators + SYSTEM erisir;
    rapor OneDrive ile esitlenen veya genis erisimli bir klasore yazilirsa konsolda ve raporda uyari.
  * Ayarlar (son klasor, NAS yolu) calistiran hesabin %APPDATA%\M365Reports\ayarlar.json dosyasinda (IP-22).
    env: M365_REPORT_ALLOWED_UNC_HOSTS ayarlanirsa yalnizca listedeki UNC sunucularina yazilir.
====================================================================================
#>

# Not: Set-StrictMode burada bilerek kullanilmaz (cagiran scriptin kapsamini degistirmesin). Fonksiyonlar strict-uyumlu yazildi.

try { Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem -ErrorAction Stop } catch { Write-Verbose "(dosya yukleme): yoksayilan hata (en iyi caba): $($_.Exception.Message)" }

$script:M365InvariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
# Faz 5.4 (IP-22 / SA-06): ayarlar calistiran hesabin %APPDATA% klasorunde tutulur.
# Eski makine geneli %ProgramData%\M365Reports\ayarlar.json dosyasini standart kullanicilar onceden
# olusturabildigi icin (yol zehirleme, NTLM sizintisi) artik HIC okunmaz; yalnizca varligi bildirilir.
$script:M365SettingsDir  = $null
$script:M365SettingsFile = $null
if ([Environment]::GetFolderPath('ApplicationData')) {
    $script:M365SettingsDir  = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'M365Reports'
    $script:M365SettingsFile = Join-Path $script:M365SettingsDir 'ayarlar.json'
}
$script:M365LegacySettingsFile = $null
if ([Environment]::GetFolderPath('CommonApplicationData')) {
    $script:M365LegacySettingsFile = Join-Path ([Environment]::GetFolderPath('CommonApplicationData')) 'M365Reports\ayarlar.json'
}

# --------------------------------------------------------------------------------
# Ayarlar (son kullanılan klasör, kayitli NAS yolu)
# --------------------------------------------------------------------------------
function Test-M365SettingPathFormat {
    # Ayar dosyasindan okunan yol: NAS icin \\sunucu\paylasim, digerleri icin X:\... ya da UNC.
    param([string]$Path, [switch]$UncOnly)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    if ($Path.IndexOfAny([System.IO.Path]::GetInvalidPathChars()) -ge 0) { return $false }
    $isUnc = $Path -match '^\\\\[^\\/?.][^\\/]*\\[^\\/]+'
    if ($UncOnly) { return $isUnc }
    return ($isUnc -or ($Path -match '^[A-Za-z]:\\'))
}

function Get-M365ReportSettings {
    $s = @{ LastDirectory = ''; NasPath = '' }
    if (-not $script:M365SettingsFile) { return $s }
    try {
        if (Test-Path -LiteralPath $script:M365SettingsFile) {
            $j = Get-Content -LiteralPath $script:M365SettingsFile -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($k in @('LastDirectory', 'NasPath')) {
                $p = $j.PSObject.Properties[$k]
                if (-not ($p -and $p.Value)) { continue }
                $v = [string]$p.Value
                if (Test-M365SettingPathFormat -Path $v -UncOnly:($k -eq 'NasPath')) { $s[$k] = $v }
                else { Write-Host "  Uyarı: ayar dosyasındaki '$k' değeri geçersiz biçimde, yok sayıldı ($($script:M365SettingsFile))." -ForegroundColor Yellow }
            }
        }
    } catch { Write-Verbose "Get-M365ReportSettings: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    return $s
}

# UNC hedefinin sunucu adi (\\sunucu\..., //sunucu/..., \\?\UNC\sunucu\...). Yerel yolda $null.
function Get-M365UncHost {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $null }
    $p = $Path.Trim().Replace('/', '\')
    if ($p -match '^\\\\[?.]\\UNC\\([^\\]+)') { return $Matches[1] }
    if ($p -match '^\\\\[?.]\\[A-Za-z]:') { return $null }
    if ($p -match '^\\\\[?.]\\([^\\]+)') { return $Matches[1] }
    if ($p -match '^\\\\([^\\]+)') { return $Matches[1] }
    return $null
}

# env M365_REPORT_ALLOWED_UNC_HOSTS (virgul / noktali virgul / bosluk ile ayrilmis sunucu adlari)
# ayarlanmissa yalnizca listedeki sunuculara yazilir; ayarlanmamissa davranis degismez.
function Test-M365UncHostAllowed {
    param([string]$Path)
    $h = Get-M365UncHost $Path
    if (-not $h) { return $true }
    $raw = $env:M365_REPORT_ALLOWED_UNC_HOSTS
    if ([string]::IsNullOrWhiteSpace($raw)) { return $true }
    $allowed = @($raw -split '[,;\s]+' | ForEach-Object { $_.Trim().TrimStart('\', '/').ToLowerInvariant() } | Where-Object { $_ })
    return ($allowed -contains $h.ToLowerInvariant())
}

function Save-M365ReportSettings {
    param([hashtable]$Settings)
    if (-not $script:M365SettingsFile) { return }
    try {
        if (-not (Test-Path -LiteralPath $script:M365SettingsDir)) {
            $null = New-Item -ItemType Directory -Path $script:M365SettingsDir -Force
        }
        $Settings | ConvertTo-Json | Set-Content -LiteralPath $script:M365SettingsFile -Encoding UTF8
    } catch { Write-Verbose "Save-M365ReportSettings: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
}

# --------------------------------------------------------------------------------
# Oturumu acik kullanici + Masaüstü / Belgeler / İndirilenler
# Varsayilan hedef calistiran hesaptir; ayni oturumdaki kullanici yalnizca acik tercihle kullanilir.
# --------------------------------------------------------------------------------
function Expand-M365UserPath {
    # Kullanicinin KENDI ortam degiskenleriyle %VAR% genisletir (admin'in ortamiyla degil).
    # OneDrive'a tasinmis Masaustu/Belgeler icin dogru yolu verir.
    param([string]$Sid, [string]$Path, [string]$ProfilePath)
    if (-not $Path) { return $Path }
    $p = [string]$Path
    if ($ProfilePath) {
        $p = [regex]::Replace($p, '%USERPROFILE%', $ProfilePath.Replace('$', '$$'), 'IgnoreCase')
    }
    $vars = @{}
    try {
        $envKey = [Microsoft.Win32.Registry]::Users.OpenSubKey("$Sid\Environment")
        if ($envKey) {
            try {
                foreach ($name in $envKey.GetValueNames()) {
                    $val = $envKey.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                    if ($null -ne $val) { $vars[$name] = [string]$val }
                }
            } finally { $envKey.Close() }
        }
    } catch { Write-Verbose "Expand-M365UserPath: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    foreach ($k in @($vars.Keys)) {
        $p = [regex]::Replace($p, ('%' + [regex]::Escape($k) + '%'), $vars[$k].Replace('$', '$$'), 'IgnoreCase')
    }
    if ($p -match '%') {
        try { $p = [System.Environment]::ExpandEnvironmentVariables($p) } catch { Write-Verbose "Expand-M365UserPath: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    }
    return $p
}

function Get-M365RawShellFolder {
    param([string]$Sid, [string]$ValueName, [string]$ProfilePath)
    try {
        $key = [Microsoft.Win32.Registry]::Users.OpenSubKey("$Sid\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")
        if (-not $key) { return $null }
        try {
            $raw = $key.GetValue($ValueName, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
        } finally { $key.Close() }
        if (-not $raw) { return $null }
        $path = Expand-M365UserPath -Sid $Sid -Path ([string]$raw) -ProfilePath $ProfilePath
        if ($path -and (Test-Path -LiteralPath $path)) { return $path }
    } catch { Write-Verbose "Get-M365RawShellFolder: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    return $null
}

function Get-M365InteractiveUser {
    # Varsayilan: AYNI Windows oturumundaki explorer.exe sahibini dondurur (bulunamazsa
    # scripti calistiran hesap). Guvenlik: Baska oturumlara (RDS'de diger kullanicilar,
    # konsol kullanicisi) ASLA dusulmez; aksi halde tenant verisi yetkisiz bir
    # kullanicinin profiline yazilabilir.
    # -ProcessUserOnly: dogrudan scripti calistiran hesabi dondurur.
    [CmdletBinding()]
    param([switch]$ProcessUserOnly)

    $fallbackDesktop = [Environment]::GetFolderPath('Desktop')
    $fallbackDocs    = [Environment]::GetFolderPath('MyDocuments')
    $selfSid  = ''
    $selfName = [Environment]::UserName
    try {
        $wi = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $selfSid  = $wi.User.Value
        $selfName = $wi.Name
    } catch {
        Write-Verbose "Windows kimligi okunamadi: $($_.Exception.Message)"
    }
    $info = [ordered]@{
        Name        = $selfName
        Sid         = $selfSid
        ProfilePath = [Environment]::GetFolderPath('UserProfile')
        Desktop     = $fallbackDesktop
        Documents   = $fallbackDocs
        Downloads   = (Join-Path ([Environment]::GetFolderPath('UserProfile')) 'Downloads')
        Source      = 'Scripti çalıştıran hesap'
    }
    if ($env:OS -ne 'Windows_NT' -or $ProcessUserOnly) { return [pscustomobject]$info }

    $sid = $null
    try {
        $mySession  = (Get-Process -Id $PID).SessionId
        $explorers  = @(Get-CimInstance -ClassName Win32_Process -Filter "Name='explorer.exe'" -ErrorAction Stop)
        $sameSess   = @($explorers | Where-Object { $_.SessionId -eq $mySession })
        foreach ($p in $sameSess) {
            $r = Invoke-CimMethod -InputObject $p -MethodName GetOwnerSid -ErrorAction Stop
            if ($r -and $r.Sid) { $sid = [string]$r.Sid; $info.Source = 'Aynı oturumdaki explorer.exe sahibi'; break }
        }
    } catch { Write-Verbose "Get-M365InteractiveUser: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }

    if (-not $sid -or $sid -eq $selfSid) { return [pscustomobject]$info }

    $info.Sid = $sid
    try {
        $info.Name = ([System.Security.Principal.SecurityIdentifier]$sid).Translate([System.Security.Principal.NTAccount]).Value
    } catch { Write-Verbose "Get-M365InteractiveUser: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }

    $profilePath = $null
    try {
        $pl = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid" -ErrorAction Stop
        $pp = $pl.PSObject.Properties['ProfileImagePath']
        if ($pp -and $pp.Value) { $profilePath = [Environment]::ExpandEnvironmentVariables([string]$pp.Value) }
    } catch { Write-Verbose "Get-M365InteractiveUser: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    if (-not $profilePath -or -not (Test-Path -LiteralPath $profilePath)) { return [pscustomobject]$info }

    $info.ProfilePath = $profilePath
    $desk = Get-M365RawShellFolder -Sid $sid -ValueName 'Desktop' -ProfilePath $profilePath
    $docs = Get-M365RawShellFolder -Sid $sid -ValueName 'Personal' -ProfilePath $profilePath
    $down = Get-M365RawShellFolder -Sid $sid -ValueName '{374DE290-123F-4565-9164-39C4925E467B}' -ProfilePath $profilePath
    $info.Desktop   = if ($desk) { $desk } else { Join-Path $profilePath 'Desktop' }
    $info.Documents = if ($docs) { $docs } else { Join-Path $profilePath 'Documents' }
    $info.Downloads = if ($down) { $down } else { Join-Path $profilePath 'Downloads' }
    return [pscustomobject]$info
}

# --------------------------------------------------------------------------------
# Klasör dogrulama (olustur + yazma testi)
# --------------------------------------------------------------------------------
function Test-M365WritableDirectory {
    param([string]$Path)
    try {
        if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
        if (-not (Test-Path -LiteralPath $Path)) { $null = New-Item -ItemType Directory -Path $Path -Force -ErrorAction Stop }
        $probe = Join-Path $Path ('.yazma-testi-' + [guid]::NewGuid().ToString('N') + '.tmp')
        [System.IO.File]::WriteAllText($probe, 'x')
        Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
        return $true
    } catch { return $false }
}

# --------------------------------------------------------------------------------
# Rapor koruma (Faz 5, IP-15 / SA-03)
#   Raporlar kisisel ve guvenlik acisindan hassas veri icerir (MFA eksikleri, yonetici
#   listeleri, harici yonlendirmeler). Bu bolum: siniflandirma etiketi, korumali klasor
#   olusturma, OneDrive esitlemesi ve genis erisimli klasor uyarisi.
# --------------------------------------------------------------------------------
$script:M365SharedReportDir       = 'C:\IT-Raporlar'
$script:M365DefaultClassification = 'Gizli – İç Kullanım'

function Get-M365ReportClassification {
    # Rapor basliginda gorunen siniflandirma. Kurum etiketi icin: env M365_REPORT_CLASSIFICATION.
    $c = $env:M365_REPORT_CLASSIFICATION
    if ([string]::IsNullOrWhiteSpace($c)) { return $script:M365DefaultClassification }
    return $c.Trim()
}

function Set-M365DirectoryAcl {
    # Klasore yalnizca DACL yazar. Set-Acl, devralmasi kapali bir klasore yeniden yazarken
    # SACL'e dokunup SeSecurityPrivilege istiyor (yukseltilmemis oturumda hata); .NET API'si istemiyor.
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][System.Security.AccessControl.DirectorySecurity]$Acl)
    if ($PSVersionTable.PSEdition -eq 'Core') {
        [System.IO.FileSystemAclExtensions]::SetAccessControl((New-Object System.IO.DirectoryInfo $Path), $Acl)
    }
    else {
        [System.IO.Directory]::SetAccessControl($Path, $Acl)
    }
}

function New-M365ProtectedDirectory {
    # Klasoru devralma KAPALI olarak olusturur: yalnizca calistiran hesap, Administrators ve
    # SYSTEM tam erisim. Var olan klasorun izinlerine DOKUNMAZ ($false doner).
    # C:\ altinda varsayilan izinle olusturulan klasor "Authenticated Users: Modify" ve
    # "Users: Read" devralir; rapor makinedeki her hesaba acik olur.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    if (Test-Path -LiteralPath $Path) { return $false }
    $null = New-Item -ItemType Directory -Path $Path -Force -ErrorAction Stop
    try {
        $sids = @(
            [System.Security.Principal.WindowsIdentity]::GetCurrent().User,
            (New-Object System.Security.Principal.SecurityIdentifier 'S-1-5-32-544'),
            (New-Object System.Security.Principal.SecurityIdentifier 'S-1-5-18')
        )
        $acl = New-Object System.Security.AccessControl.DirectorySecurity
        $acl.SetAccessRuleProtection($true, $false)
        foreach ($sid in $sids) {
            $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($sid, 'FullControl', 'ContainerInherit, ObjectInherit', 'None', 'Allow')
            $acl.AddAccessRule($rule)
        }
        Set-M365DirectoryAcl -Path $Path -Acl $acl
    }
    catch {
        # Genis izinli bos klasor birakma: az once olusturulan bos klasoru geri al.
        if (-not (Get-ChildItem -LiteralPath $Path -Force -ErrorAction Stop)) { Remove-Item -LiteralPath $Path -Force -ErrorAction Stop }
        throw
    }
    return $true
}

function Get-M365BroadAccessPrincipal {
    # Klasore YAZILACAK dosyalari okuyabilen genis gruplari dondurur (yalnizca ObjectInherit
    # izinler dosyaya gecer). Everyone, Authenticated Users, Users, Domain Users, Anonymous.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    $wellKnown = @{
        'S-1-1-0'      = 'Everyone'
        'S-1-5-7'      = 'Anonymous'
        'S-1-5-11'     = 'Authenticated Users'
        'S-1-5-32-545' = 'Users'
    }
    $acl = Get-Acl -LiteralPath $Path -ErrorAction Stop
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($r in $acl.GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier])) {
        if ($r.AccessControlType -ne [System.Security.AccessControl.AccessControlType]::Allow) { continue }
        if (-not ($r.InheritanceFlags -band [System.Security.AccessControl.InheritanceFlags]::ObjectInherit)) { continue }
        # ReadData (0x1), GENERIC_ALL (0x10000000), GENERIC_READ (0x80000000 = isaret biti, Int32'de negatif)
        $raw = [int]$r.FileSystemRights
        $canRead = (($raw -band 0x1) -ne 0) -or (($raw -band 0x10000000) -ne 0) -or ($raw -lt 0)
        if (-not $canRead) { continue }
        $sid = $r.IdentityReference.Value
        $name = if ($wellKnown.ContainsKey($sid)) { $wellKnown[$sid] } elseif ($sid -match '^S-1-5-21-.+-513$') { 'Domain Users' } else { $null }
        if ($name -and -not $found.Contains($name)) { $found.Add($name) }
    }
    return @($found)
}

function Get-M365SyncRoot {
    # Yol OneDrive ile esitlenen bir klasorun altindaysa esitleme kokunu, degilse $null dondurur.
    # Kaynaklar: OneDrive* ortam degiskenleri ve HKU\<SID>\Software\Microsoft\OneDrive\Accounts\*\UserFolder.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [string]$Sid)
    $names = @('OneDrive', 'OneDriveCommercial', 'OneDriveConsumer')
    $roots = New-Object System.Collections.Generic.List[string]
    $selfSid = ''
    try { $selfSid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value } catch { Write-Verbose "Get-M365SyncRoot: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    if (-not $Sid -or $Sid -eq $selfSid) {
        foreach ($n in $names) { $v = [Environment]::GetEnvironmentVariable($n); if ($v) { $roots.Add($v) } }
    }
    if ($Sid) {
        try {
            $envKey = [Microsoft.Win32.Registry]::Users.OpenSubKey("$Sid\Environment")
            if ($envKey) { try { foreach ($n in $names) { $v = $envKey.GetValue($n); if ($v) { $roots.Add([string]$v) } } } finally { $envKey.Close() } }
            $acc = [Microsoft.Win32.Registry]::Users.OpenSubKey("$Sid\Software\Microsoft\OneDrive\Accounts")
            if ($acc) {
                try {
                    foreach ($sub in $acc.GetSubKeyNames()) {
                        $k = $acc.OpenSubKey($sub)
                        if ($k) { try { $v = $k.GetValue('UserFolder'); if ($v) { $roots.Add([string]$v) } } finally { $k.Close() } }
                    }
                } finally { $acc.Close() }
            }
        } catch { Write-Verbose "Get-M365SyncRoot: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    }
    $full = [System.IO.Path]::GetFullPath($Path).TrimEnd('\') + '\'
    foreach ($root in $roots) {
        $rf = [System.IO.Path]::GetFullPath($root).TrimEnd('\') + '\'
        if ($full.StartsWith($rf, [System.StringComparison]::OrdinalIgnoreCase)) { return $root.TrimEnd('\') }
    }
    return $null
}

function Get-M365DestinationWarning {
    # Rapor klasoru icin kullaniciya ve rapora yazilacak koruma uyarilari.
    param([string]$Path, $User)
    $out = @()
    $sid = if ($User) { [string](Get-M365PropValue $User 'Sid') } else { '' }
    $root = $null
    try { $root = Get-M365SyncRoot -Path $Path -Sid $sid } catch { Write-Verbose "Get-M365DestinationWarning: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    if ($root) {
        $out += "DİKKAT: Rapor OneDrive ile eşitlenen bir klasöre kaydedildi ($root). Dosya buluta ve hesabın diğer cihazlarına kopyalanır. Eşitlenmeyen bir klasör seçin (-OutputDirectory veya menüdeki korumalı yerel klasör)."
    }
    try {
        $broad = @(Get-M365BroadAccessPrincipal -Path $Path)
        if ($broad.Count -gt 0) {
            $out += "DİKKAT: Rapor klasöründeki dosyaları geniş bir grup okuyabilir ($($broad -join ', ')): $Path. Yalnızca yetkili hesapların erişebildiği bir klasör seçin."
        }
    }
    catch {
        $out += "Rapor klasörünün izinleri denetlenemedi ($Path): $($_.Exception.Message)"
    }
    return $out
}

function Initialize-M365ReportDirectory {
    # C:\IT-Raporlar yoksa korumali olusturur; diger yollar Test-M365WritableDirectory ile olusur.
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return }
    $isShared = [string]::Equals($Path.Trim().TrimEnd('\'), $script:M365SharedReportDir, [System.StringComparison]::OrdinalIgnoreCase)
    if (-not $isShared -or (Test-Path -LiteralPath $Path)) { return }
    try {
        if (New-M365ProtectedDirectory -Path $Path) {
            Write-Host "  $Path oluşturuldu: yalnızca bu hesap, Administrators ve SYSTEM erişebilir." -ForegroundColor White
        }
    }
    catch {
        Write-Host "  Uyarı: $Path korumalı olarak oluşturulamadı: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

# --------------------------------------------------------------------------------
# Maskeleme (IP-15 / SA-09): M365_REPORT_REDACT=1 ise UPN/e-posta adresleri ve IP
# adresleri rapora yazilmadan once maskelenir. Varsayilan kapali.
#   - E-posta/UPN: yerel kisim rapor icinde tutarli takma ad olur (kisi-0001@alan.adi).
#   - IPv4: son iki oktet (203.0.x.x); IPv6: ilk iki gruptan sonrasi (2001:db8::x).
#   - Gorunen adlar, dosya/site adlari ve rapor ust bilgisi (calistiran hesap) maskelenmez.
# --------------------------------------------------------------------------------
$script:M365RedactActive = $false
$script:M365RedactMap = @{}
$script:M365EmailRegex = New-Object System.Text.RegularExpressions.Regex "(?<![A-Za-z0-9._%+'#-])[A-Za-z0-9._%+'#-]+@((?:[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?\.)+[A-Za-z]{2,})"
$script:M365Ipv4Regex  = New-Object System.Text.RegularExpressions.Regex '(?<![\w./])(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})(?![\w.])'
$script:M365Ipv6Regex  = New-Object System.Text.RegularExpressions.Regex '(?<![\w:.])(?=[0-9A-Fa-f]*:[0-9A-Fa-f]*:)[0-9A-Fa-f:]+(?:%\w+)?(?![\w:.])'

function Test-M365RedactionEnabled {
    return (([string]$env:M365_REPORT_REDACT).Trim() -in @('1', 'true'))
}

function Reset-M365Redaction {
    # Her rapor takma ad numaralamasina bastan baslar.
    $script:M365RedactMap = @{}
}

function Protect-M365Text {
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    if ($null -eq $script:M365RedactMap) { Reset-M365Redaction }

    $t = $script:M365EmailRegex.Replace($Text, [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        $key = $m.Value.ToLowerInvariant()
        if (-not $script:M365RedactMap.ContainsKey($key)) {
            $script:M365RedactMap[$key] = 'kisi-{0:D4}' -f ($script:M365RedactMap.Count + 1)
        }
        return $script:M365RedactMap[$key] + '@' + $m.Groups[1].Value
    })
    $t = $script:M365Ipv4Regex.Replace($t, [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        foreach ($i in 1..4) { if ([int]$m.Groups[$i].Value -gt 255) { return $m.Value } }
        return '{0}.{1}.x.x' -f $m.Groups[1].Value, $m.Groups[2].Value
    })
    $t = $script:M365Ipv6Regex.Replace($t, [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        $ip = $null
        if (-not [System.Net.IPAddress]::TryParse($m.Value, [ref]$ip) -or
            $ip.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetworkV6) { return $m.Value }
        $b = $ip.GetAddressBytes()
        return '{0:x}:{1:x}::x' -f (([int]$b[0] -shl 8) -bor $b[1]), (([int]$b[2] -shl 8) -bor $b[3])
    })
    return $t
}

# --------------------------------------------------------------------------------
# Eski rapor temizligi (IP-15): M365_REPORT_RETENTION_DAYS=N ise rapor klasorundeki,
# AYNI rapor adini ve zaman damgasi desenini tasiyan, N gunden eski dosyalar listelenir.
# Yalnizca etkilesimli onayla, yerel sabit diskte Geri Donusum Kutusu'na tasinir.
# Etkilesimsiz calismada, ag paylasiminda veya cikarilabilir surucude hicbir dosya silinmez.
# --------------------------------------------------------------------------------
function ConvertTo-M365FileStem {
    param([string]$BaseName)
    return ($BaseName -replace '[\\/:*?"<>|\s]', '_')
}

function Get-M365OldReportFile {
    param([string]$Directory, [string]$BaseName, [int]$Days)
    $rx = '^' + [regex]::Escape((ConvertTo-M365FileStem $BaseName)) + '_(\d{4}-\d{2}-\d{2}_\d{4})\.(html|xlsx|csv)$'
    $cutoff = (Get-Date).AddDays(-$Days)
    foreach ($f in @(Get-ChildItem -LiteralPath $Directory -File -ErrorAction Stop)) {
        $m = [regex]::Match($f.Name, $rx, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if (-not $m.Success) { continue }
        $stamp = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($m.Groups[1].Value, 'yyyy-MM-dd_HHmm', [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None, [ref]$stamp)) { continue }
        # Hem addaki zaman damgasi hem de degistirilme tarihi eski olmali.
        if ($stamp -lt $cutoff -and $f.LastWriteTime -lt $cutoff) { $f }
    }
}

function Remove-M365ReportFile {
    # Kalici silme yok: dosya Geri Donusum Kutusu'na tasinir.
    param([Parameter(Mandatory = $true)][string]$Path)
    Add-Type -AssemblyName Microsoft.VisualBasic
    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($Path,
        [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
        [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
}

function Invoke-M365ReportRetention {
    param([string]$Directory, [string]$BaseName, [string]$Days, [switch]$Interactive)
    $n = 0
    if (-not [int]::TryParse(([string]$Days).Trim(), [ref]$n) -or $n -lt 1 -or $n -gt 3650) {
        Write-Host "  Uyarı: M365_REPORT_RETENTION_DAYS geçersiz ('$Days'); 1-3650 arası gün sayısı olmalı. Eski rapor temizliği yapılmadı." -ForegroundColor Yellow
        return
    }

    $full = [System.IO.Path]::GetFullPath($Directory)
    $root = [System.IO.Path]::GetPathRoot($full)
    $local = $false
    if ($root -and -not $root.StartsWith('\\')) {
        try { $local = ((New-Object System.IO.DriveInfo $root).DriveType -eq [System.IO.DriveType]::Fixed) }
        catch { Write-Verbose "Invoke-M365ReportRetention: surucu turu okunamadi: $($_.Exception.Message)" }
    }
    if (-not $local) {
        Write-Host "  Eski rapor temizliği atlandı: $Directory yerel sabit diskte değil (ağ paylaşımı veya çıkarılabilir sürücü). Orada Geri Dönüşüm Kutusu olmadığından dosyalar kalıcı silinirdi." -ForegroundColor Yellow
        return
    }

    $old = @()
    try { $old = @(Get-M365OldReportFile -Directory $full -BaseName $BaseName -Days $n) }
    catch {
        Write-Host "  Uyarı: eski raporlar listelenemedi ($full): $($_.Exception.Message)" -ForegroundColor Yellow
        return
    }
    if ($old.Count -eq 0) { return }

    Write-Host ''
    Write-Host ("  {0} eski rapor dosyası bulundu ({1} günden eski, '{2}' raporu, {3}):" -f $old.Count, $n, (ConvertTo-M365FileStem $BaseName), $full) -ForegroundColor Yellow
    foreach ($f in @($old | Select-Object -First 10)) { Write-Host "    $($f.Name)" -ForegroundColor White }
    if ($old.Count -gt 10) { Write-Host "    ... ve $($old.Count - 10) dosya daha" -ForegroundColor White }

    if (-not $Interactive) {
        Write-Host '  Etkileşimsiz çalışma: dosyalar silinmedi. Temizlemek için scripti etkileşimli çalıştırın.' -ForegroundColor Yellow
        return
    }
    $a = Read-Host "  Bu dosyalar Geri Dönüşüm Kutusu'na taşınsın mı? (E/H, Enter = Hayır)"
    if ([string]::IsNullOrWhiteSpace($a) -or $a -notmatch '^[EeYy]') {
        Write-Host '  Dosyalara dokunulmadı.' -ForegroundColor White
        return
    }
    $moved = 0
    foreach ($f in $old) {
        try { Remove-M365ReportFile -Path $f.FullName; $moved++ }
        catch { Write-Host "  Taşınamadı: $($f.Name): $($_.Exception.Message)" -ForegroundColor Yellow }
    }
    Write-Host "  $moved dosya Geri Dönüşüm Kutusu'na taşındı." -ForegroundColor Green
}

# --------------------------------------------------------------------------------
# Kaydetme konumu: parametre > env > (NoPrompt) > menu
# --------------------------------------------------------------------------------
function Resolve-M365OutputDirectory {
    [CmdletBinding()]
    param(
        [string]$OutputDirectory,
        [switch]$NoPrompt
    )

    # Varsayilan hedef: scripti CALISTIRAN hesabin profili.
    # "Farkli kullanici olarak calistir" senaryosunda raporu ayni oturumdaki kullanicinin
    # Masaustune yazmak ancak acik tercihle olur:
    #   - etkilesimli menude ayri secenek, veya
    #   - $env:M365_DELIVER_TO_INTERACTIVE_USER = '1' (etkilesimsiz kullanim icin)
    $self        = Get-M365InteractiveUser -ProcessUserOnly
    $sessionUser = Get-M365InteractiveUser
    $otherUser   = ($sessionUser.Sid -and $self.Sid -and ($sessionUser.Sid -ne $self.Sid))
    $user        = $self
    if ($otherUser -and $env:M365_DELIVER_TO_INTERACTIVE_USER -eq '1') {
        $user = $sessionUser
        Write-Host "  Not: M365_DELIVER_TO_INTERACTIVE_USER=1 -> rapor oturumdaki kullanıcının profiline yazılacak ($($sessionUser.Name))." -ForegroundColor Yellow
    }
    $settings = Get-M365ReportSettings
    $desktop  = $user.Desktop

    $explicit = if ($OutputDirectory) { $OutputDirectory } elseif ($env:M365_REPORT_DIR) { $env:M365_REPORT_DIR } else { '' }
    if ($explicit) {
        $explicit = [Environment]::ExpandEnvironmentVariables($explicit)
        if (-not (Test-M365UncHostAllowed $explicit)) {
            Write-Host "  Uyarı: '$explicit' sunucusu M365_REPORT_ALLOWED_UNC_HOSTS listesinde değil; bağlantı açılmadı. Masaüstü kullanılacak." -ForegroundColor Yellow
            return [pscustomobject]@{ Path = $desktop; User = $user }
        }
        Initialize-M365ReportDirectory -Path $explicit
        if (Test-M365WritableDirectory $explicit) { return [pscustomobject]@{ Path = $explicit; User = $user } }
        Write-Host "  Uyarı: '$explicit' konumuna yazılamadı. Masaüstü kullanılacak." -ForegroundColor Yellow
        return [pscustomobject]@{ Path = $desktop; User = $user }
    }

    $interactive = [Environment]::UserInteractive -and -not $NoPrompt
    if (-not $interactive) { return [pscustomobject]@{ Path = $desktop; User = $user } }

    # Faz 5.4 (SA-06): eski ortak ayar dosyasi artik okunmuyor; yeni dosya olusana kadar bir kez bildir.
    if ($script:M365LegacySettingsFile -and (Test-Path -LiteralPath $script:M365LegacySettingsFile) -and
        -not ($script:M365SettingsFile -and (Test-Path -LiteralPath $script:M365SettingsFile))) {
        Write-Host "  Not: Eski ortak ayar dosyası ($($script:M365LegacySettingsFile)) güvenlik nedeniyle artık okunmuyor; son kullanılan klasör ve NAS yolu bir kez yeniden seçilmeli. Eski dosyayı elle silebilirsiniz." -ForegroundColor Yellow
    }

    $items = New-Object System.Collections.ArrayList
    $null = $items.Add(@{ Key = '1'; Label = "Masaüstü  ($($user.Name))  [varsayılan]"; Path = $desktop })
    $null = $items.Add(@{ Key = '2'; Label = 'Belgeler'; Path = $user.Documents })
    $null = $items.Add(@{ Key = '3'; Label = 'İndirilenler'; Path = $user.Downloads })
    $null = $items.Add(@{ Key = '4'; Label = "$($script:M365SharedReportDir)  (yerel klasör; yeni oluşturulursa yalnızca bu hesap ve Administrators erişir)"; Path = $script:M365SharedReportDir })
    $nasLabel = if ($settings.NasPath) { "NAS / ag paylaşımi  [$($settings.NasPath)]" } else { 'NAS / ag paylaşımi  (UNC yolu girilir: \\sunucu\paylaşım)' }
    $null = $items.Add(@{ Key = '5'; Label = $nasLabel; Path = 'NAS' })
    $null = $items.Add(@{ Key = '6'; Label = 'Özel klasör yolu gir'; Path = 'CUSTOM' })
    if ($settings.LastDirectory -and ($settings.LastDirectory -ne $desktop)) {
        $null = $items.Add(@{ Key = '7'; Label = "Son kullanılan  [$($settings.LastDirectory)]"; Path = $settings.LastDirectory })
    }
    if ($otherUser -and $user.Sid -ne $sessionUser.Sid -and $sessionUser.Desktop) {
        $null = $items.Add(@{ Key = '8'; Label = "Oturumdaki kullanıcının Masaüstü  ($($sessionUser.Name))  [dikkat: rapor bu kullanıcıya açık olur]"; Path = $sessionUser.Desktop; User = $sessionUser })
    }
    # IP-15: profil altindaki AppData\Local yalnizca hesabin kendisine (ve yoneticilere) aciktir, OneDrive ile esitlenmez.
    $null = $items.Add(@{ Key = '9'; Label = 'Korumalı yerel klasör  (%LOCALAPPDATA%\M365Reports; yalnızca bu hesap, eşitlenmez)'; Path = (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'M365Reports'); User = $self })

    Write-Host ''
    Write-Host 'Rapor nereye kaydedilsin?' -ForegroundColor Cyan
    foreach ($i in $items) { Write-Host ("  [{0}] {1}" -f $i.Key, $i.Label) }
    Write-Host ''
    $answer = Read-Host 'Seçiminiz (Enter = Masaüstü)'
    if ([string]::IsNullOrWhiteSpace($answer)) { $answer = '1' }
    $pick = $items | Where-Object { $_.Key -eq $answer.Trim() } | Select-Object -First 1
    if (-not $pick) { Write-Host '  Geçersiz seçim, Masaüstü kullanılacak.' -ForegroundColor Yellow; $pick = $items[0] }

    $target = $pick.Path
    $savedNasPath = $settings.NasPath
    if ($pick.ContainsKey('User') -and $pick.User) { $user = $pick.User }
    if ($target -eq 'NAS') {
        if ($settings.NasPath) {
            $t = Read-Host "NAS yolu (Enter = $($settings.NasPath))"
            $target = if ([string]::IsNullOrWhiteSpace($t)) { $settings.NasPath } else { $t.Trim().Trim('"') }
        } else {
            $target = (Read-Host 'NAS / ag yolu (örnek: \\nas01\raporlar)').Trim().Trim('"')
        }
        if ($target) { $settings.NasPath = $target }
    }
    elseif ($target -eq 'CUSTOM') {
        $target = (Read-Host 'Klasör yolu').Trim().Trim('"')
    }

    if ($target) { $target = [Environment]::ExpandEnvironmentVariables($target) }
    if (-not (Test-M365UncHostAllowed $target)) {
        Write-Host "  Uyarı: '$target' sunucusu M365_REPORT_ALLOWED_UNC_HOSTS listesinde değil; bağlantı açılmadı. Masaüstü kullanılacak." -ForegroundColor Yellow
        $settings.NasPath = $savedNasPath
        $target = $desktop
    }
    Initialize-M365ReportDirectory -Path $target
    if (-not (Test-M365WritableDirectory $target)) {
        Write-Host "  Uyarı: '$target' konumuna yazılamadı (yol/izin kontrol edin). Masaüstü kullanılacak." -ForegroundColor Yellow
        $target = $desktop
        if (-not (Test-M365WritableDirectory $target)) { $target = [Environment]::GetFolderPath('Desktop') }
    }

    $settings.LastDirectory = $target
    Save-M365ReportSettings -Settings $settings
    return [pscustomobject]@{ Path = $target; User = $user }
}

# --------------------------------------------------------------------------------
# Hucre degeri donusumu
#   Kind: s = metin, n = sayi, d = tarih
# --------------------------------------------------------------------------------
# CSV'yi acan Excel, = + - @ ile (veya sekme / satir basi ile) baslayan metni formul sayar. Kiracidaki bir gorunen
# ad bunu tasiyabilir (SA-12, OWASP "CSV Injection"); basina tek tirnak eklenir. HTML ve XLSX etkilenmez (inlineStr).
function Protect-M365CsvText {
    param([string]$Text)
    if ($Text -match '^[=+\-@\t\r]') { return "'" + $Text }
    return $Text
}

# Exchange cmdlet'lerinin sonuc zamani (denetim gunlugu, ileti izleme) Learn'e gore UTC'dir, ama nesnede cogu kez
# saat dilimi bilgisi olmadan gelir (Kind=Unspecified). Yerel saate cevirir; cozemedigi degeri aynen dondurur.
# Graph zamanini Get-Date ile karsilastirmadan veya ToString ile yazmadan once de kullanin: DateTime cikarmasi ve
# -lt/-gt Kind bilgisini dikkate almaz, sonuc saat farki kadar kayar. Dilimi belgelenmemis kaynakta (SharePoint)
# -KeepUnspecified verin: yalnizca Kind=Utc olan deger cevrilir.
function ConvertFrom-M365ServiceTime {
    param($Value, [switch]$KeepUnspecified)
    if ($null -eq $Value) { return $null }
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq [System.DateTimeKind]::Unspecified) { if ($KeepUnspecified) { return $Value }; $Value = [datetime]::SpecifyKind($Value, [System.DateTimeKind]::Utc) }
        return $Value.ToLocalTime()
    }
    $dto = [DateTimeOffset]::MinValue
    if ([DateTimeOffset]::TryParse([string]$Value, $script:M365InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$dto)) { return $dto.LocalDateTime }
    return $Value
}

function ConvertTo-M365Cell {
    param($Value)
    $cell = @{ Kind = 's'; Text = ''; Num = 0.0; Sort = ''; Raw = '' }
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return $cell }
    # Raporda tek saat dilimi kullanilir: yerel (ust bilgide yazar). Graph zamanlari UTC gelir; Kind=Utc olan
    # degerler ve "...Z" ile biten ISO 8601 metinleri cevrilir. Kind=Unspecified degerin dilimi bilinmez, dokunulmaz.
    if ($Value -is [System.DateTimeOffset]) { $Value = $Value.LocalDateTime }
    elseif ($Value -is [datetime]) { if ($Value.Kind -eq [System.DateTimeKind]::Utc) { $Value = $Value.ToLocalTime() } }
    elseif ($Value -is [string] -and $Value.Length -ge 20 -and $Value[10] -eq 'T' -and $Value -match '^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?Z$') { $Value = ConvertFrom-M365ServiceTime $Value }
    $cell.Raw = [string]$Value

    if ($Value -is [bool]) {
        $cell.Text = if ($Value) { 'Evet' } else { 'Hayır' }
        $cell.Sort = $cell.Text
    }
    elseif ($Value -is [datetime]) {
        $cell.Kind = 'd'
        $cell.Num  = $Value.ToOADate()
        $cell.Text = $Value.ToString('yyyy-MM-dd HH:mm')
        $cell.Sort = $Value.ToString('yyyyMMddHHmmss')
    }
    elseif ($Value -is [int] -or $Value -is [long] -or $Value -is [int16] -or $Value -is [byte] -or
            $Value -is [uint32] -or $Value -is [uint64] -or $Value -is [double] -or $Value -is [single] -or $Value -is [decimal]) {
        $cell.Kind = 'n'
        $d = [double]$Value
        $cell.Num  = $d
        $cell.Text = if ($d -eq [math]::Floor($d) -and [math]::Abs($d) -lt 1e15) { $d.ToString('N0') } else { $d.ToString('0.##') }
        $cell.Sort = $d.ToString('R', $script:M365InvariantCulture)
    }
    elseif ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        $cell.Text = (@($Value | ForEach-Object { [string]$_ }) -join '; ')
        $cell.Sort = $cell.Text
    }
    else {
        $cell.Text = [string]$Value
        $cell.Sort = $cell.Text
    }
    # Maskeleme yalnizca Export-M365Report suresince ve metin hucrelerinde (IP-15 / SA-09).
    if ($script:M365RedactActive -and $cell.Kind -eq 's') {
        $cell.Text = Protect-M365Text $cell.Text
        $cell.Sort = $cell.Text
        $cell.Raw  = Protect-M365Text $cell.Raw
    }
    return $cell
}

function Get-M365Tone {
    param($BadgeRules, [string]$ColumnName, $Cell)
    if (-not $BadgeRules -or -not $BadgeRules.ContainsKey($ColumnName)) { return '' }
    $rules = $BadgeRules[$ColumnName]
    foreach ($k in @($Cell.Raw, $Cell.Text)) {
        if ($k -and $rules.ContainsKey($k)) { return [string]$rules[$k] }
    }
    # Okunamayan durum, renk kurali olan sutunlarda her zaman uyari rengindedir.
    if ("$($Cell.Text)" -eq 'Okunamadı') { return 'warn' }
    return ''
}

function ConvertTo-M365ColumnList {
    param($Columns, $Data)
    $list = New-Object System.Collections.ArrayList
    if ($Columns) {
        foreach ($c in @($Columns)) {
            if ($c -is [string]) { $null = $list.Add(@{ Name = $c; Label = $c }) }
            else {
                $n = [string]$c['Name']
                $l = if ($c.ContainsKey('Label') -and $c['Label']) { [string]$c['Label'] } else { $n }
                $null = $list.Add(@{ Name = $n; Label = $l })
            }
        }
    }
    elseif (@($Data).Count -gt 0) {
        foreach ($p in @($Data)[0].PSObject.Properties) { $null = $list.Add(@{ Name = $p.Name; Label = $p.Name }) }
    }
    if ($list.Count -eq 0) { $null = $list.Add(@{ Name = 'Bilgi'; Label = 'Bilgi' }) }
    return ,$list
}

function Get-M365PropValue {
    param($Row, [string]$Name)
    if ($null -eq $Row) { return $null }
    $p = $Row.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

# Graph SDK nesnesinde turu tanimsiz alanlar (@odata.type, turetilmis turlerin alanlari) AdditionalProperties
# sozlugundedir. Once nesnenin kendisine, sonra sozluge bakar; sozluk anahtarinda buyuk/kucuk harf ayrilmaz.
function Get-M365GraphField {
    param($Object, [string]$Name)
    $value = Get-M365PropValue $Object $Name
    if ($null -ne $value) { return $value }
    $extra = Get-M365PropValue $Object 'AdditionalProperties'
    if ($extra -is [System.Collections.IDictionary]) {
        foreach ($key in @($extra.Keys)) { if ([string]$key -eq $Name) { return $extra[$key] } }
    }
    return $null
}

# Grup turu (Learn: groups-overview). Yalnizca mailEnabled/securityEnabled'a bakmak yetmez:
# dagitim listesi de mailEnabled=true, securityEnabled=false'tur; Microsoft 365 grubunu
# groupTypes icindeki 'Unified' ayirir (D-034).
function Get-M365GroupKind {
    param($Group)
    $mail = (Get-M365PropValue $Group 'MailEnabled') -eq $true
    $security = (Get-M365PropValue $Group 'SecurityEnabled') -eq $true
    if (@(Get-M365PropValue $Group 'GroupTypes') -contains 'Unified') { return 'Microsoft 365' }
    if ($mail -and $security) { return 'Mail-Enabled Security' }
    if ($security) { return 'Security' }
    if ($mail) { return 'Distribution' }
    return 'Unknown'
}

# Power Platform DLP ilkesinin kapsami. Get-AdminDlpPolicy nesnesinde kapsam FilterType
# (include / exclude; filtre yoksa bos) ve Environments (id, name, type) alanlarindadir (D-035).
function Get-M365DlpPolicyScope {
    param($Policy)
    $filter = [string](Get-M365PropValue $Policy 'FilterType')
    $environments = @(Get-M365PropValue $Policy 'Environments' | Where-Object { $null -ne $_ })
    $names = @($environments | ForEach-Object { [string](Get-M365PropValue $_ 'name') } | Where-Object { $_ })
    $kind = switch ($filter) {
        'include' { 'Include' }
        'exclude' { 'Exclude' }
        ''        { if ($environments.Count -eq 0) { 'All' } else { 'Unknown' } }
        default   { 'Unknown' }
    }
    $label = switch ($kind) {
        'All'     { 'Tüm ortamlar' }
        'Include' { 'Yalnızca seçili ortamlar' }
        'Exclude' { 'Seçili ortamlar hariç tümü' }
        default   { 'Bilinmiyor' }
    }
    return [pscustomobject]@{ Kind = $kind; Label = $label; Environments = $names }
}

# Ilke bu ortami kapsiyor mu? Kapsam anlasilamazsa $null doner.
function Test-M365DlpPolicyApplies {
    param($Policy, [string]$EnvironmentName)
    $scope = Get-M365DlpPolicyScope $Policy
    switch ($scope.Kind) {
        'All'     { return $true }
        'Include' { return ($scope.Environments -contains $EnvironmentName) }
        'Exclude' { return ($scope.Environments -notcontains $EnvironmentName) }
    }
    return $null
}

# Noktali yoldan guvenli ozellik okuma: 'Internal.properties.creator.displayName'
# Eksik ara nesne / dizi indeksi StrictMode'da hata vermez, $null doner.
function Get-M365PropPath {
    param($Row, [string]$Path)
    $cur = $Row
    foreach ($seg in ($Path -split '\.')) {
        if ($null -eq $cur) { return $null }
        if ($seg -match '^\d+$') {
            $arr = @($cur)
            $i = [int]$seg
            if ($i -ge $arr.Count) { return $null }
            $cur = $arr[$i]
            continue
        }
        if ($cur -is [System.Collections.IList]) {
            $arr = @($cur)
            if ($arr.Count -eq 0) { return $null }
            $cur = $arr[0]
        }
        $p = $null
        try { $p = $cur.PSObject.Properties[$seg] } catch { Write-Verbose "Get-M365PropPath: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
        if (-not $p) { return $null }
        $cur = $p.Value
    }
    return $cur
}

# Graph REST uzerinden tum sayfalari (nextLink) dolasarak okur.
# Cmdlet'i olmayan uclarda (or. deviceAppManagement) kullanilir.
# -Headers her sayfa istegine eklenir. Ornek: evolvable enum uyelerinin
# 'unknownFutureValue' yerine gercek adlariyla donmesi icin
# @{ Prefer = 'include-unknown-enum-members' } (Learn: Graph best practices).
function Get-M365GraphAll {
    param(
        [Parameter(Mandatory = $true)][string]$Uri,
        [hashtable]$Headers
    )
    $items = New-Object System.Collections.ArrayList
    $next = $Uri
    $extra = @{}
    if ($Headers -and $Headers.Count -gt 0) { $extra['Headers'] = $Headers }
    while ($next) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject -ErrorAction Stop @extra
        $vals = Get-M365PropValue $resp 'value'
        foreach ($v in @($vals)) { if ($null -ne $v) { $null = $items.Add($v) } }
        $next = Get-M365PropValue $resp '@odata.nextLink'
    }
    return @($items)
}

function Get-M365ReportMeta {
    param($User, [string]$TenantInfo)
    $meta = New-Object System.Collections.ArrayList
    $null = $meta.Add(@('Sınıflandırma', (Get-M365ReportClassification)))
    $null = $meta.Add(@('Rapor tarihi', (Get-Date).ToString('dd.MM.yyyy HH:mm')))
    $offset = [System.TimeZoneInfo]::Local.GetUtcOffset([datetime]::Now)
    $null = $meta.Add(@('Saat dilimi', ('Yerel saat (UTC{0}{1:00}:{2:00})' -f $(if ($offset -lt [timespan]::Zero) { '-' } else { '+' }), [math]::Abs($offset.Hours), [math]::Abs($offset.Minutes))))
    $null = $meta.Add(@('Raporu çalıştıran', "$([Environment]::UserDomainName)\$([Environment]::UserName)"))
    if ($User -and $User.Name -and ($User.Name -ne "$([Environment]::UserDomainName)\$([Environment]::UserName)")) {
        $null = $meta.Add(@('Rapor sahibi (oturum açık kullanıcı)', $User.Name))
    }
    $null = $meta.Add(@('Bilgisayar', [Environment]::MachineName))
    if ($TenantInfo) { $null = $meta.Add(@('Kiracı / hesap', $TenantInfo)) }
    return $meta
}

function Get-M365TenantInfo {
    try {
        if (Get-Command -Name Get-MgContext -ErrorAction SilentlyContinue) {
            $ctx = Get-MgContext -ErrorAction SilentlyContinue
            if ($ctx) {
                $acc = Get-M365PropValue $ctx 'Account'
                if (-not $acc -and [string](Get-M365PropValue $ctx 'AuthType') -eq 'AppOnly') { $acc = "Uygulama: $(Get-M365PropValue $ctx 'ClientId')" }
                $ten = Get-M365PropValue $ctx 'TenantId'
                return (@($acc, $ten) | Where-Object { $_ }) -join '  |  '
            }
        }
    } catch { Write-Verbose "Get-M365TenantInfo: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    return ''
}

# --------------------------------------------------------------------------------
# HTML
# --------------------------------------------------------------------------------
function Write-M365HtmlReport {
    param(
        [string]$Path, [string]$Title, [string]$Subtitle, $Columns, $Data,
        $Summary, $BadgeRules, $Meta, $Notes
    )
    $enc = { param($t) [System.Net.WebUtility]::HtmlEncode([string]$t) }
    $sb = New-Object System.Text.StringBuilder 65536

    $css = @'
:root{--bg:#f4f6fa;--card:#fff;--ink:#1b2430;--muted:#5d6b7e;--line:#dfe5ee;--brand:#1f3a5f;--brand2:#2f6fb3;
--ok-bg:#e3f6ea;--ok-fg:#0b6b2e;--warn-bg:#fff2d1;--warn-fg:#8a5a00;--bad-bg:#fde4e4;--bad-fg:#a11b1b;--info-bg:#e5effb;--info-fg:#1d4f8f;--row:#f8fafd}
@media (prefers-color-scheme:dark){:root{--bg:#10151c;--card:#171e28;--ink:#e6ebf2;--muted:#97a4b8;--line:#2a3442;--brand:#8fb6ea;--brand2:#6aa0e6;
--ok-bg:#12351f;--ok-fg:#7fe0a2;--warn-bg:#3b2f0e;--warn-fg:#f2c75c;--bad-bg:#3d1717;--bad-fg:#ff9a9a;--info-bg:#162a44;--info-fg:#9cc4f5;--row:#1b2430}}
*{box-sizing:border-box}html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 "Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif}
.wrap{max-width:1400px;margin:0 auto;padding:28px 24px 48px}
header.top{border-left:6px solid var(--brand2);padding:4px 0 4px 16px;margin-bottom:22px}
.classif{display:inline-block;margin:0 0 14px;padding:3px 10px;border:1px solid var(--bad-fg);border-radius:6px;background:var(--bad-bg);color:var(--bad-fg);font-size:12.5px;font-weight:600;letter-spacing:.04em;text-transform:uppercase}
h1{margin:0;font-size:26px;color:var(--brand);letter-spacing:.2px}
header.top p{margin:4px 0 0;color:var(--muted)}
h2{font-size:15px;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin:30px 0 10px}
dl.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin:0}
dl.cards div{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px 16px;border-top:4px solid var(--brand2)}
dl.cards div.ok{border-top-color:var(--ok-fg)}dl.cards div.warn{border-top-color:var(--warn-fg)}dl.cards div.bad{border-top-color:var(--bad-fg)}
dl.cards dt{font-size:12.5px;color:var(--muted);margin:0 0 4px}
dl.cards dd{margin:0;font-size:26px;font-weight:700;font-variant-numeric:tabular-nums}
dl.cards .ok dd{color:var(--ok-fg)}dl.cards .warn dd{color:var(--warn-fg)}dl.cards .bad dd{color:var(--bad-fg)}
dl.meta{display:grid;grid-template-columns:max-content 1fr;gap:4px 18px;margin:0;font-size:13.5px}
dl.meta dt{color:var(--muted)}dl.meta dd{margin:0}
.panel{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px 16px}
.notes{margin:0;padding-left:18px;color:var(--muted);font-size:13.5px}
.tools{display:flex;gap:12px;align-items:center;flex-wrap:wrap;margin:0 0 10px}
.tools input{flex:1;min-width:220px;max-width:420px;padding:9px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink);font:inherit}
.tools output{color:var(--muted);font-size:13.5px}
.tablewrap{overflow:auto;max-height:78vh;background:var(--card);border:1px solid var(--line);border-radius:12px}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:13.5px}
thead th{position:sticky;top:0;background:var(--brand);color:#fff;text-align:left;padding:0;white-space:nowrap;z-index:1}
@media (prefers-color-scheme:dark){thead th{color:#0d1520}}
thead th button{all:unset;display:block;box-sizing:border-box;width:100%;padding:10px 12px;cursor:pointer;font-weight:600}
thead th button:hover,thead th button:focus-visible{background:rgba(255,255,255,.15)}
thead th[aria-sort="ascending"] button::after{content:" ▲";font-size:10px}
thead th[aria-sort="descending"] button::after{content:" ▼";font-size:10px}
tbody td{padding:8px 12px;border-top:1px solid var(--line);vertical-align:top;max-width:420px;overflow-wrap:anywhere}
tbody tr:nth-child(even){background:var(--row)}tbody tr:hover{background:var(--info-bg)}
td.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12.5px;font-weight:600;white-space:nowrap}
.badge.ok{background:var(--ok-bg);color:var(--ok-fg)}.badge.warn{background:var(--warn-bg);color:var(--warn-fg)}
.badge.bad{background:var(--bad-bg);color:var(--bad-fg)}.badge.info{background:var(--info-bg);color:var(--info-fg)}
.empty{padding:28px;text-align:center;color:var(--muted)}
footer{margin-top:26px;color:var(--muted);font-size:12.5px}
.sr-only{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap}
@media print{body{background:#fff;color:#000}.tools{display:none}.tablewrap{max-height:none;overflow:visible;border:0}
thead th{position:static;background:#1f3a5f!important;color:#fff!important;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.wrap{padding:0}tbody tr{break-inside:avoid}}
'@

    $js = @'
(function(){var t=document.getElementById('veri');if(!t)return;
var tb=t.tBodies[0],rows=Array.prototype.slice.call(tb.rows),q=document.getElementById('ara'),c=document.getElementById('sayac');
function f(){var s=q.value.toLocaleLowerCase('tr'),n=0;rows.forEach(function(r){var ok=!s||r.textContent.toLocaleLowerCase('tr').indexOf(s)>-1;r.hidden=!ok;if(ok)n++});c.textContent=n+' / '+rows.length+' kayıt'}
q.addEventListener('input',f);f();
Array.prototype.forEach.call(t.tHead.rows[0].cells,function(th,i){var b=th.querySelector('button');if(!b)return;
b.addEventListener('click',function(){var asc=th.getAttribute('aria-sort')!=='ascending',num=th.dataset.type==='n';
Array.prototype.forEach.call(t.tHead.rows[0].cells,function(x){x.removeAttribute('aria-sort')});th.setAttribute('aria-sort',asc?'ascending':'descending');
rows.sort(function(a,b2){var x=a.cells[i].getAttribute('data-v')||'',y=b2.cells[i].getAttribute('data-v')||'',r;
if(num){x=parseFloat(x);y=parseFloat(y);x=isNaN(x)?-Infinity:x;y=isNaN(y)?-Infinity:y;r=x-y}else{r=x.localeCompare(y,'tr',{numeric:true})}
return asc?r:-r});rows.forEach(function(r){tb.appendChild(r)})})});})();
'@

    $null = $sb.AppendLine('<!DOCTYPE html>')
    $null = $sb.AppendLine('<html lang="tr"><head><meta charset="utf-8">')
    $null = $sb.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    $null = $sb.AppendLine('<meta name="color-scheme" content="light dark">')
    $null = $sb.AppendLine("<title>$(& $enc $Title)</title>")
    $null = $sb.AppendLine("<style>$css</style></head>")
    $null = $sb.AppendLine('<body><div class="wrap">')
    $null = $sb.AppendLine("<p class=""classif"" role=""note"">$(& $enc (Get-M365ReportClassification))</p>")
    $null = $sb.AppendLine('<header class="top">')
    $null = $sb.AppendLine("<h1>$(& $enc $Title)</h1>")
    if ($Subtitle) { $null = $sb.AppendLine("<p>$(& $enc $Subtitle)</p>") }
    $null = $sb.AppendLine('</header><main>')

    if ($Summary -and @($Summary).Count -gt 0) {
        $null = $sb.AppendLine('<section aria-labelledby="h-ozet"><h2 id="h-ozet">Özet</h2><dl class="cards">')
        foreach ($s in @($Summary)) {
            $tone = if ($s.ContainsKey('Tone') -and $s['Tone']) { [string]$s['Tone'] } else { '' }
            $v = (ConvertTo-M365Cell $s['Value']).Text
            $null = $sb.AppendLine("<div class=""$tone""><dt>$(& $enc $s['Label'])</dt><dd>$(& $enc $v)</dd></div>")
        }
        $null = $sb.AppendLine('</dl></section>')
    }

    $null = $sb.AppendLine('<section aria-labelledby="h-veri"><h2 id="h-veri">Ayrıntılar</h2>')
    $rowsArr = @($Data)
    if ($rowsArr.Count -eq 0) {
        $null = $sb.AppendLine('<p class="panel empty">Kriterlere uyan kayıt bulunamadı.</p>')
    }
    else {
        $null = $sb.AppendLine('<div class="tools"><label class="sr-only" for="ara">Raporda ara</label>')
        $null = $sb.AppendLine('<input id="ara" type="search" placeholder="Raporda ara (ad, e-posta, durum...)" autocomplete="off"><output id="sayac" aria-live="polite"></output></div>')
        $null = $sb.AppendLine('<div class="tablewrap"><table id="veri"><caption class="sr-only">' + (& $enc $Title) + '</caption><thead><tr>')
        $types = @{}
        $firstRow = $rowsArr[0]
        foreach ($c in $Columns) {
            $probe = ConvertTo-M365Cell (Get-M365PropValue $firstRow $c['Name'])
            $types[$c['Name']] = $probe.Kind
        }
        foreach ($c in $Columns) {
            $dt = if ($types[$c['Name']] -eq 'n') { 'n' } else { 's' }
            $null = $sb.Append("<th scope=""col"" data-type=""$dt""><button type=""button"">$(& $enc $c['Label'])</button></th>")
        }
        $null = $sb.AppendLine('</tr></thead><tbody>')
        # Sicak dongu: hucre basina fonksiyon cagrisi en aza indirilir (binlerce satirda belirgin).
        $colNames = @(foreach ($c in $Columns) { [string]$c['Name'] })
        $hasRule = @(foreach ($cn in $colNames) { [bool]($BadgeRules -and $BadgeRules.ContainsKey($cn)) })
        foreach ($row in $rowsArr) {
            $null = $sb.Append('<tr>')
            for ($i = 0; $i -lt $colNames.Count; $i++) {
                $p = if ($null -ne $row) { $row.PSObject.Properties[$colNames[$i]] }
                $cell = ConvertTo-M365Cell $(if ($p) { , $p.Value })
                $inner = [System.Net.WebUtility]::HtmlEncode([string]$cell.Text)
                $sort = if ($cell.Sort -ceq $cell.Text) { $inner } else { [System.Net.WebUtility]::HtmlEncode([string]$cell.Sort) }
                if ($hasRule[$i]) {
                    $tone = Get-M365Tone -BadgeRules $BadgeRules -ColumnName $colNames[$i] -Cell $cell
                    if ($tone) { $inner = "<span class=""badge $tone"">$inner</span>" }
                }
                $cls = if ($cell.Kind -eq 'n') { ' class="n"' } else { '' }
                $null = $sb.Append("<td$cls data-v=""$sort"">$inner</td>")
            }
            $null = $sb.AppendLine('</tr>')
        }
        $null = $sb.AppendLine('</tbody></table></div>')
    }
    $null = $sb.AppendLine('</section>')

    if ($Notes -and @($Notes).Count -gt 0) {
        $null = $sb.AppendLine('<section aria-labelledby="h-not"><h2 id="h-not">Notlar ve öneriler</h2><div class="panel"><ul class="notes">')
        foreach ($n in @($Notes)) { $null = $sb.AppendLine("<li>$(& $enc $n)</li>") }
        $null = $sb.AppendLine('</ul></div></section>')
    }

    $null = $sb.AppendLine('<section aria-labelledby="h-bilgi"><h2 id="h-bilgi">Rapor bilgisi</h2><div class="panel"><dl class="meta">')
    foreach ($m in @($Meta)) { $null = $sb.AppendLine("<dt>$(& $enc $m[0])</dt><dd>$(& $enc $m[1])</dd>") }
    $null = $sb.AppendLine('</dl></div></section></main>')
    $null = $sb.AppendLine('<footer>Bu rapor otomatik oluşturulmuştur. Tablo başlıklarına tıklayarak sıralayabilir, arama kutusuyla filtreleyebilirsiniz.</footer>')
    $null = $sb.AppendLine("</div><script>$js</script></body></html>")

    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
}

# --------------------------------------------------------------------------------
# XLSX (harici modul / Excel gerektirmez; dogrudan OpenXML)
# --------------------------------------------------------------------------------
function ConvertTo-M365ColLetter {
    param([int]$Index)
    $s = ''
    while ($Index -gt 0) {
        $m = ($Index - 1) % 26
        $s = "$([char](65 + $m))$s"
        $Index = [int][math]::Floor(($Index - 1) / 26)
    }
    return $s
}

function ConvertTo-M365XmlText {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    if ($Text.Length -gt 32000) { $Text = $Text.Substring(0, 32000) + '…' }
    $Text = [regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', '')
    return [System.Security.SecurityElement]::Escape($Text)
}

function Get-M365XlsxStyleIndex {
    param([string]$Tone, [string]$Kind)
    switch ($Tone) { 'ok' { return 5 } 'warn' { return 6 } 'bad' { return 7 } 'info' { return 11 } }
    if ($Kind -eq 'd') { return 4 }
    if ($Kind -eq 'n') { return 3 }
    return 2
}

function New-M365XlsxCellXml {
    param([string]$Ref, $Cell, [int]$Style)
    if ($Cell.Kind -eq 'n' -or $Cell.Kind -eq 'd') {
        $v = ([double]$Cell.Num).ToString('R', $script:M365InvariantCulture)
        return "<c r=""$Ref"" s=""$Style""><v>$v</v></c>"
    }
    if ([string]::IsNullOrEmpty($Cell.Text)) { return "<c r=""$Ref"" s=""$Style""/>" }
    return "<c r=""$Ref"" s=""$Style"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-M365XmlText $Cell.Text)</t></is></c>"
}

function Write-M365XlsxReport {
    param(
        [string]$Path, [string]$Title, [string]$Subtitle, $Columns, $Data,
        $Summary, $BadgeRules, $Meta, $Notes, [string]$SheetName = 'Rapor'
    )
    $rowsArr = @($Data)
    $colCount = @($Columns).Count
    $inv = $script:M365InvariantCulture

    # ---- Rapor sayfasi (veri) ----
    $widths = New-Object 'int[]' $colCount
    for ($i = 0; $i -lt $colCount; $i++) { $widths[$i] = ([string]$Columns[$i]['Label']).Length + 3 }

    $data = New-Object System.Text.StringBuilder 65536
    $null = $data.Append('<row r="1" ht="24" customHeight="1">')
    for ($i = 0; $i -lt $colCount; $i++) {
        $ref = (ConvertTo-M365ColLetter ($i + 1)) + '1'
        $null = $data.Append("<c r=""$ref"" s=""1"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-M365XmlText ([string]$Columns[$i]['Label']))</t></is></c>")
    }
    $null = $data.Append('</row>')

    $r = 1
    $colNames = @(foreach ($c in $Columns) { [string]$c['Name'] })
    $colLetters = @(for ($i = 1; $i -le $colCount; $i++) { ConvertTo-M365ColLetter $i })
    $hasRule = @(foreach ($cn in $colNames) { [bool]($BadgeRules -and $BadgeRules.ContainsKey($cn)) })
    foreach ($row in $rowsArr) {
        $r++
        $null = $data.Append("<row r=""$r"">")
        for ($i = 0; $i -lt $colCount; $i++) {
            $p = if ($null -ne $row) { $row.PSObject.Properties[$colNames[$i]] }
            $cell = ConvertTo-M365Cell $(if ($p) { , $p.Value })
            $tone = if ($hasRule[$i]) { Get-M365Tone -BadgeRules $BadgeRules -ColumnName $colNames[$i] -Cell $cell } else { '' }
            $style = if ($tone) { Get-M365XlsxStyleIndex -Tone $tone -Kind $cell.Kind } elseif ($cell.Kind -eq 'n') { 3 } elseif ($cell.Kind -eq 'd') { 4 } else { 2 }
            $ref = $colLetters[$i] + $r
            $null = $data.Append((New-M365XlsxCellXml -Ref $ref -Cell $cell -Style $style))
            if ($r -le 500) {
                $longest = 0
                foreach ($ln in ($cell.Text -split "`n")) { if ($ln.Length -gt $longest) { $longest = $ln.Length } }
                if (($longest + 2) -gt $widths[$i]) { $widths[$i] = $longest + 2 }
            }
        }
        $null = $data.Append('</row>')
    }
    $lastRow = [math]::Max($r, 1)
    $lastCol = ConvertTo-M365ColLetter ([math]::Max($colCount, 1))

    $cols = New-Object System.Text.StringBuilder
    $null = $cols.Append('<cols>')
    for ($i = 0; $i -lt $colCount; $i++) {
        $w = [math]::Min([math]::Max($widths[$i], 10), 60)
        $null = $cols.Append("<col min=""$($i + 1)"" max=""$($i + 1)"" width=""$($w.ToString($inv))"" customWidth=""1""/>")
    }
    $null = $cols.Append('</cols>')

    # Yazdirilan her sayfanin ustunde siniflandirma (IP-15). Ust bilgi kodlarinda "&" kacis karakteridir.
    $hf = '<headerFooter><oddHeader>' + (ConvertTo-M365XmlText ('&C' + (Get-M365ReportClassification).Replace('&', '&&'))) + '</oddHeader></headerFooter>'

    $sheetData = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:$lastCol$lastRow"/><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>$($cols.ToString())<sheetData>$($data.ToString())</sheetData><autoFilter ref="A1:$lastCol$lastRow"/><pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>$hf</worksheet>
"@

    # ---- Ozet sayfasi ----
    $o = New-Object System.Text.StringBuilder
    $addRow = {
        param([string]$A, [string]$B, [int]$StyleA, [int]$StyleB, [int]$Height = 0)
        $script:__rr++
        $n = $script:__rr
        $h = if ($Height -gt 0) { " ht=""$Height"" customHeight=""1""" } else { '' }
        $x = "<row r=""$n""$h>"
        if ($A -ne '' -or $StyleA -ne 0) { $x += "<c r=""A$n"" s=""$StyleA"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-M365XmlText $A)</t></is></c>" }
        if ($B -ne '' -or $StyleB -ne 0) { $x += "<c r=""B$n"" s=""$StyleB"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-M365XmlText $B)</t></is></c>" }
        $x + '</row>'
    }
    $script:__rr = 0
    $null = $o.Append((& $addRow (Get-M365ReportClassification) '' 7 0))
    $null = $o.Append((& $addRow $Title '' 8 0 28))
    if ($Subtitle) { $null = $o.Append((& $addRow $Subtitle '' 10 0)) }
    $null = $o.Append((& $addRow '' '' 0 0))
    foreach ($m in @($Meta)) { $null = $o.Append((& $addRow ([string]$m[0]) ([string]$m[1]) 9 2)) }
    if ($Summary -and @($Summary).Count -gt 0) {
        $null = $o.Append((& $addRow '' '' 0 0))
        $null = $o.Append((& $addRow 'ÖZET' '' 1 1 22))
        foreach ($s in @($Summary)) {
            $tone = if ($s.ContainsKey('Tone') -and $s['Tone']) { [string]$s['Tone'] } else { '' }
            $st = switch ($tone) { 'ok' { 5 } 'warn' { 6 } 'bad' { 7 } default { 2 } }
            $null = $o.Append((& $addRow ([string]$s['Label']) ((ConvertTo-M365Cell $s['Value']).Text) 9 $st))
        }
    }
    if ($Notes -and @($Notes).Count -gt 0) {
        $null = $o.Append((& $addRow '' '' 0 0))
        $null = $o.Append((& $addRow 'NOTLAR VE ÖNERİLER' '' 1 1 22))
        foreach ($n in @($Notes)) { $null = $o.Append((& $addRow '•' ([string]$n) 2 2)) }
    }
    $sumLast = $script:__rr
    $summaryXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B$sumLast"/><sheetViews><sheetView workbookViewId="0" showGridLines="0" tabSelected="1"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="38" customWidth="1"/><col min="2" max="2" width="80" customWidth="1"/></cols><sheetData>$($o.ToString())</sheetData><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>$hf</worksheet>
"@

    $safeSheet = ($SheetName -replace '[\[\]\:\*\?\/\\]', '_')
    if ($safeSheet.Length -gt 31) { $safeSheet = $safeSheet.Substring(0, 31) }

    $styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\-mm\-dd\ hh:mm"/></numFmts>
<fonts count="9">
<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FF0B6B2E"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FF8A5A00"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FFA11B1B"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="18"/><color rgb="FF1F3A5F"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>
<font><i/><sz val="11"/><color rgb="FF5D6B7E"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FF1D4F8F"/><name val="Calibri"/><family val="2"/></font>
</fonts>
<fills count="8">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE3F6EA"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2D1"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFDE4E4"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFF1F4F9"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE5EFFB"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFDFE5EE"/></left><right style="thin"><color rgb="FFDFE5EE"/></right><top style="thin"><color rgb="FFDFE5EE"/></top><bottom style="thin"><color rgb="FFDFE5EE"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="12">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="top"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf>
<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="6" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="7" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="8" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
'@

    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'
    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    $wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
    $sheetXml = ConvertTo-M365XmlText $safeSheet
    $filterRef = "'$sheetXml'!`$A`$1:`$$lastCol`$$lastRow"
    $workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Özet" sheetId="1" r:id="rId1"/><sheet name="' + $sheetXml + '" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">' + $filterRef + '</definedName></definedNames></workbook>'

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::ReadWrite)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            $utf8 = New-Object System.Text.UTF8Encoding($false)
            $parts = [ordered]@{
                '[Content_Types].xml'        = $contentTypes
                '_rels/.rels'                = $rootRels
                'xl/workbook.xml'            = $workbook
                'xl/_rels/workbook.xml.rels' = $wbRels
                'xl/styles.xml'              = $styles
                'xl/worksheets/sheet1.xml'   = $summaryXml
                'xl/worksheets/sheet2.xml'   = $sheetData
            }
            foreach ($name in $parts.Keys) {
                $entry  = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
                $stream = $entry.Open()
                try { $bytes = $utf8.GetBytes([string]$parts[$name]); $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}

# --------------------------------------------------------------------------------
# Modul dogrulama (IP-11 / SA-05)
#   Eksik modul kendiliginden KURULMAZ: script baglanmadan durur ve 00'a yonlendirir.
#   Istege bagli: env M365_AUTO_INSTALL_MODULES=1 -> requirements.psd1'deki sabit surum kurulur.
#   Admin farkli bir hesapla calistirirsa moduller o hesapta kurulu olmayabilir (CurrentUser kapsami).
# --------------------------------------------------------------------------------
function Get-M365PinnedModule {
    # requirements.psd1 -> @{ ModulAdi = 'surum' }. Dosya yoksa bos tablo (surum denetimi yapilamaz).
    $path = Join-Path (Split-Path -Parent $PSScriptRoot) 'requirements.psd1'   # src\M365Reports\requirements.psd1
    if (-not (Test-Path -LiteralPath $path)) { return @{} }
    # Import-PowerShellDataFile kullanmayin: PS 7'den baslatilan 5.1 surecinde bulunamiyor.
    return (Import-LocalizedData -BaseDirectory (Split-Path -Parent $path) -FileName (Split-Path -Leaf $path)).Modules
}

function Get-M365PowerShellVersion {
    # Ayri fonksiyon: birim testleri farkli surumleri ayni motorda sinar. Ana.alt surum yeter; 7'de deger SemanticVersion'dir.
    return [version]"$($PSVersionTable.PSVersion.Major).$($PSVersionTable.PSVersion.Minor)"
}

# Modulun PowerShell 7'deki sarti (docs/compatibility.md, kaynaklar Microsoft Learn). Bos doner: sinir yok.
#   'Desktop' : yalnizca Windows PowerShell 5.1
#   '7.x'     : PowerShell 7'de en dusuk surum
function Get-M365PowerShellLimit {
    param([Parameter(Mandatory = $true)][string]$Module)
    switch ($Module) {
        # Modul PowerShell 7'de -UseWindowsPowerShell ile yuklenmelidir; scriptler boyle yuklemez, bu yol denenmedi.
        'Microsoft.Online.SharePoint.PowerShell' { return 'Desktop' }
        # Modul .NET Framework kullanir; PowerShell 6 ve ustuyle uyumsuzdur.
        'Microsoft.PowerApps.Administration.PowerShell' { return 'Desktop' }
        'MicrosoftTeams' { return '7.2' }
        'ExchangeOnlineManagement' {
            # Sart modul surumune bagli: 3.10.0 ve ustu 7.6 ister. Oturumda yuklu olan surum gecerlidir;
            # yoksa kurulu en yeni, o da yoksa kurulacak sabit surum.
            $found = @(Get-Module -Name $Module) + @(Get-Module -ListAvailable -Name $Module | Sort-Object Version -Descending) | Select-Object -First 1
            $version = if ($found) { $found.Version } else { (Get-M365PinnedModule)[$Module] }
            if ($version -and [version]$version -ge [version]'3.10.0') { return '7.6' }
        }
    }
}

# Uygun olmayan surumde belirsiz bir modul hatasi yerine, veri okumadan ne yapilacagi soylenir.
function Assert-M365PowerShellVersion {
    param([Parameter(Mandatory = $true)][string[]]$Modules)
    $current = Get-M365PowerShellVersion
    if ($current.Major -lt 6) { return }
    foreach ($m in $Modules) {
        $limit = Get-M365PowerShellLimit -Module $m
        if (-not $limit) { continue }
        if ($limit -ne 'Desktop' -and $current -ge [version]$limit) { continue }
        $need = if ($limit -eq 'Desktop') { 'Windows PowerShell 5.1 ile kullanılmalıdır' } else { "PowerShell 7'de en az $limit sürümünü ister" }
        throw ("Bu oturum PowerShell $current; $m modülü $need. " +
            "Başlat menüsünden 'Windows PowerShell' (Windows PowerShell 5.1) açın ve scripti orada yeniden çalıştırın. " +
            "Modüller 5.1'de kurulu değilse önce aynı pencerede .\00-Install-M365Modules.ps1 çalıştırın.")
    }
}

function Assert-M365Modules {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string[]]$Modules,
        [ValidateSet('CurrentUser', 'AllUsers')][string]$Scope = 'CurrentUser',
        [switch]$NoAutoInstall
    )
    Assert-M365PowerShellVersion -Modules $Modules
    $pins = Get-M365PinnedModule
    $missing = New-Object System.Collections.ArrayList
    foreach ($m in @($Modules)) {
        $installed = $null
        try { $installed = Get-Module -ListAvailable -Name $m | Sort-Object Version -Descending | Select-Object -First 1 } catch { Write-Verbose "Assert-M365Modules: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
        if ($installed) {
            Write-Host "  ok  $m (v$($installed.Version))" -ForegroundColor Green
            if ($pins.ContainsKey($m) -and ([version]$pins[$m] -ne $installed.Version)) {
                Write-Host "  Uyarı: $m sürümü $($installed.Version); beklenen $($pins[$m]) (requirements.psd1). Script devam ediyor." -ForegroundColor Yellow
            }
        }
        else {
            Write-Host "  eksik  $m" -ForegroundColor Yellow
            $null = $missing.Add($m)
        }
    }
    if ($missing.Count -eq 0) { return }
    if ($NoAutoInstall -or $env:M365_AUTO_INSTALL_MODULES -ne '1') {
        throw ("Gerekli modüller kurulu değil: " + ($missing -join ', ') + ". Önce .\00-Install-M365Modules.ps1 çalıştırın (otomatik kurulum için: `$env:M365_AUTO_INSTALL_MODULES = '1').")
    }
    $unpinned = @($missing | Where-Object { -not $pins.ContainsKey($_) })
    if ($unpinned.Count -gt 0) {
        throw ("Otomatik kurulum yapılmadı; requirements.psd1 içinde sabit sürümü yok: " + ($unpinned -join ', '))
    }
    # Graph alt modulleri Authentication'in birebir ayni surumunu ister; once o kurulur.
    $graph = 'Microsoft.Graph.Authentication'
    $toInstall = @($missing)
    if (@($missing | Where-Object { $_ -like 'Microsoft.Graph.*' }).Count -gt 0 -and $pins.ContainsKey($graph)) {
        $hasAuth = @(Get-Module -ListAvailable -Name $graph | Where-Object { $_.Version -eq [version]$pins[$graph] }).Count -gt 0
        $toInstall = @(if (-not $hasAuth) { $graph }) + @($missing | Where-Object { $_ -ne $graph })
    }
    foreach ($m in $toInstall) {
        Write-Host "  kuruluyor: $m $($pins[$m])  (-Scope $Scope)..." -ForegroundColor Cyan
        try {
            Install-Module -Name $m -RequiredVersion $pins[$m] -Scope $Scope -Repository PSGallery -Force -ErrorAction Stop
            Write-Host "  ok  $m kuruldu" -ForegroundColor Green
        }
        catch {
            $msg = $_.Exception.Message
            Write-Host "  HATA: $m kurulamadi: $msg" -ForegroundColor Red
            Write-Host "  Ipucu: NuGet saglayicisi ve PSGallery guveni gerekebilir. Elle: Install-Module $m -RequiredVersion $($pins[$m]) -Scope $Scope" -ForegroundColor Yellow
            throw ("Gerekli modul kurulamadi: $m. Detay: $msg")
        }
    }
}

# --------------------------------------------------------------------------------
# Baglanti: Microsoft Graph / Exchange Online
#   Mevcut oturum varsa YENIDEN kullanilir (tekrar giris istenmez).
#   Kurum kendi uygulama kaydini kullanacaksa (IP-12 / SA-04):
#     $env:M365_GRAPH_CLIENT_ID = '<uygulama (istemci) kimligi, GUID>'
#     $env:M365_GRAPH_TENANT_ID = '<kiraci GUID veya contoso.onmicrosoft.com>'
#   Ayarlanmazsa Connect-MgGraph varsayilani (Microsoft Graph Command Line Tools) kullanilir.
# --------------------------------------------------------------------------------
# SKU kodu -> urun adi. Kaynak: Microsoft Learn, "Product names and service plan identifiers for licensing"
# (2026-12-22). Kod urun adini anlatmaz: SPE_F1 = Microsoft 365 F3, O365_BUSINESS_PREMIUM = Business Standard.
# Listede olmayan kod oldugu gibi gosterilir. "(eski)" eki Learn'de ayni adi tasiyan SMB_* kodlarini ayirir.
$script:M365SkuNames = @{
    'O365_BUSINESS_ESSENTIALS'       = 'Microsoft 365 Business Basic'
    'O365_BUSINESS_PREMIUM'          = 'Microsoft 365 Business Standard'
    'SPB'                            = 'Microsoft 365 Business Premium'
    'O365_BUSINESS'                  = 'Microsoft 365 Apps for Business'
    'OFFICESUBSCRIPTION'             = 'Microsoft 365 Apps for enterprise'
    'SMB_BUSINESS'                   = 'Microsoft 365 Apps for Business (eski)'
    'SMB_BUSINESS_ESSENTIALS'        = 'Microsoft 365 Business Basic (eski)'
    'SMB_BUSINESS_PREMIUM'           = 'Microsoft 365 Business Standard (eski)'
    'SPE_E3'                         = 'Microsoft 365 E3'
    'SPE_E5'                         = 'Microsoft 365 E5'
    'MICROSOFT_365_E7'               = 'Microsoft 365 E7'
    'M365_F1'                        = 'Microsoft 365 F1'
    'M365_F1_COMM'                   = 'Microsoft 365 F1'
    'SPE_F1'                         = 'Microsoft 365 F3'
    'DESKLESSPACK'                   = 'Office 365 F3'
    'STANDARDPACK'                   = 'Office 365 E1'
    'ENTERPRISEPACK'                 = 'Office 365 E3'
    'ENTERPRISEPREMIUM'              = 'Office 365 E5'
    'ENTERPRISEPREMIUM_NOPSTNCONF'   = 'Office 365 E5 without Audio Conferencing'
    'M365_Copilot'                   = 'Microsoft Copilot for Microsoft 365'
    'AAD_PREMIUM'                    = 'Microsoft Entra ID P1'
    'AAD_PREMIUM_P2'                 = 'Microsoft Entra ID P2'
    'Microsoft_Entra_ID_Governance'  = 'Microsoft Entra ID Governance'
    'EMS'                            = 'Enterprise Mobility + Security E3'
    'EMSPREMIUM'                     = 'Enterprise Mobility + Security E5'
    'INTUNE_A'                       = 'Microsoft Intune Plan 1'
    'Microsoft_Intune_Suite'         = 'Microsoft Intune Suite'
    'IDENTITY_THREAT_PROTECTION'     = 'Microsoft Defender Suite'
    'ATP_ENTERPRISE'                 = 'Microsoft Defender for Office 365 (Plan 1)'
    'THREAT_INTELLIGENCE'            = 'Microsoft Defender for Office 365 (Plan 2)'
    'MDE_SMB'                        = 'Microsoft Defender for Business'
    'WIN_DEF_ATP'                    = 'Microsoft Defender for Endpoint'
    'DEFENDER_ENDPOINT_P1'           = 'Microsoft Defender for Endpoint P1'
    'EXCHANGESTANDARD'               = 'Exchange Online (Plan 1)'
    'EXCHANGEENTERPRISE'             = 'Exchange Online (Plan 2)'
    'EXCHANGEDESKLESS'               = 'Exchange Online Kiosk'
    'SHAREPOINTSTANDARD'             = 'SharePoint Online (Plan 1)'
    'SHAREPOINTENTERPRISE'           = 'SharePoint Online (Plan 2)'
    'TEAMS_EXPLORATORY'              = 'Microsoft Teams Exploratory'
    'Teams_Ess'                      = 'Microsoft Teams Essentials'
    'Microsoft_Teams_Enterprise_New' = 'Microsoft Teams Enterprise'
    'Microsoft_Teams_Premium'        = 'Microsoft Teams Premium Introductory Pricing'
    'Microsoft_Teams_Rooms_Basic'    = 'Microsoft Teams Rooms Basic'
    'Microsoft_Teams_Rooms_Pro'      = 'Microsoft Teams Rooms Pro'
    'MCOEV'                          = 'Microsoft Teams Phone Standard'
    'PHONESYSTEM_VIRTUALUSER'        = 'Microsoft Teams Phone Resource Account'
    'MCOMEETADV'                     = 'Microsoft 365 Audio Conferencing'
    'POWER_BI_STANDARD'              = 'Microsoft Fabric (Free)'
    'POWER_BI_PRO'                   = 'Power BI Pro'
    'PBI_PREMIUM_PER_USER'           = 'Power BI Premium Per User'
    'PROJECT_P1'                     = 'Planner Plan 1'
    'PROJECTPROFESSIONAL'            = 'Planner and Project Plan 3'
    'PROJECTPREMIUM'                 = 'Project Online Premium'
    'PROJECTESSENTIALS'              = 'Project Online Essentials'
    'VISIOONLINE_PLAN1'              = 'Visio Plan 1'
    'VISIOCLIENT'                    = 'Visio Plan 2'
    'STREAM'                         = 'Microsoft Stream'
    'FLOW_FREE'                      = 'Microsoft Power Automate Free'
    'FLOW_PER_USER'                  = 'Power Automate per user plan'
    'POWERAPPS_VIRAL'                = 'Microsoft Power Apps Plan 2 Trial'
    'POWERAPPS_DEV'                  = 'Microsoft PowerApps for Developer'
    'POWERAPPS_PER_USER'             = 'Power Apps Premium'
}
function Get-M365SkuName {
    param([string]$PartNumber)
    if ($PartNumber -and $script:M365SkuNames.ContainsKey($PartNumber)) { return $script:M365SkuNames[$PartNumber] }
    return $PartNumber
}

function Get-M365GraphConnectionOption {
    [CmdletBinding()]
    param()
    $opts = [ordered]@{}
    $cid = [string]$env:M365_GRAPH_CLIENT_ID
    if ($cid.Trim()) {
        $g = [guid]::Empty
        if (-not [guid]::TryParse($cid.Trim(), [ref]$g)) {
            throw "M365_GRAPH_CLIENT_ID gecerli bir GUID degil: '$cid'. Uygulama kaydinin 'Application (client) ID' degerini yazin."
        }
        $opts['ClientId'] = $g.ToString()
    }
    $tid = [string]$env:M365_GRAPH_TENANT_ID
    if ($tid.Trim()) {
        $t = $tid.Trim()
        $g = [guid]::Empty
        if ([guid]::TryParse($t, [ref]$g)) { $t = $g.ToString() }
        elseif ($t -notmatch '^[A-Za-z0-9]([A-Za-z0-9-]*[A-Za-z0-9])?(\.[A-Za-z0-9]([A-Za-z0-9-]*[A-Za-z0-9])?)+$') {
            throw "M365_GRAPH_TENANT_ID gecerli bir kiraci GUID'i veya alan adi degil: '$tid'."
        }
        $opts['TenantId'] = $t
    }
    # Uygulama kimligiyle (app-only) oturum (IP-17). Learn: Connect-MgGraph -ClientId -TenantId -CertificateThumbprint
    # ya da -Identity (kullanici atamali yonetilen kimlikte -ClientId). Parola/secret bilerek desteklenmez.
    $thumb = ([string]$env:M365_GRAPH_CERT_THUMBPRINT) -replace '[\s\u200E\u200F]', ''   # certmgr kopyasi gizli isaret tasiyabilir
    $mi = ([string]$env:M365_GRAPH_MANAGED_IDENTITY).Trim()
    if ($mi -and $mi -notin @('0', '1')) { throw "M365_GRAPH_MANAGED_IDENTITY yalnizca 1 veya 0 olabilir: '$mi'." }
    if ($thumb -and $mi -eq '1') { throw 'M365_GRAPH_CERT_THUMBPRINT ve M365_GRAPH_MANAGED_IDENTITY birlikte kullanilamaz.' }
    if ($thumb) {
        if ($thumb -notmatch '^[0-9A-Fa-f]{40}$') { throw 'M365_GRAPH_CERT_THUMBPRINT gecerli bir sertifika parmak izi degil (40 onaltilik karakter).' }
        foreach ($need in @('ClientId', 'TenantId')) {
            if (-not $opts.Contains($need)) { throw 'M365_GRAPH_CERT_THUMBPRINT icin M365_GRAPH_CLIENT_ID ve M365_GRAPH_TENANT_ID de gereklidir.' }
        }
        $opts['CertificateThumbprint'] = $thumb.ToUpperInvariant()
    }
    elseif ($mi -eq '1') { $opts['Identity'] = $true }
    return $opts
}

# App-only oturumda eksik izin etkilesimli oturumla tamamlanamaz. Daha genis bir izin (or. Directory.Read.All)
# ayni isi gorebilir; bu yuzden durulmaz, uyarilir. Okunamayan kaynak raporda ayrica gorunur.
function Write-M365AppRoleWarning {
    param($Context, [string[]]$Scopes)
    $have = @(Get-M365PropValue $Context 'Scopes' | Where-Object { $_ })
    $missing = @($Scopes | Where-Object { $have -notcontains $_ })
    if ($missing.Count -gt 0) {
        Write-Host "  UYARI: Uygulamada su application izinleri gorunmuyor: $($missing -join ', '). Daha genis bir izin yoksa ilgili veriler okunamaz." -ForegroundColor Yellow
    }
}

function Connect-M365GraphService {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string[]]$Scopes
    )
    $connOpts = Get-M365GraphConnectionOption
    $appOnly = $connOpts.Contains('CertificateThumbprint') -or $connOpts.Contains('Identity')
    $ctx = $null
    try { $ctx = Get-MgContext -ErrorAction SilentlyContinue } catch { Write-Verbose "Connect-M365GraphService: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }

    if ($ctx) {
        # Istenen uygulama / kiraci mevcut oturumdan farkliysa oturum yeniden kullanilmaz.
        $mismatch = @()
        foreach ($k in @('ClientId', 'TenantId')) {
            if (-not $connOpts.Contains($k)) { continue }
            $want = [string]$connOpts[$k]
            $g = [guid]::Empty
            if (-not [guid]::TryParse($want, [ref]$g)) { continue }   # alan adi: oturumdaki GUID ile karsilastirilamaz
            $cur = [string](Get-M365PropValue $ctx $k)
            if ($cur -ne $want) { $mismatch += $k }
        }
        if ($appOnly -and [string](Get-M365PropValue $ctx 'AuthType') -ne 'AppOnly') { $mismatch += 'AuthType' }
        elseif ($connOpts.Contains('CertificateThumbprint') -and [string](Get-M365PropValue $ctx 'CertificateThumbprint') -ne $connOpts['CertificateThumbprint']) { $mismatch += 'CertificateThumbprint' }
        if ($mismatch.Count -gt 0) {
            Write-Host "  Mevcut Microsoft Graph oturumu farkli $($mismatch -join '/') ile acilmis - yeniden yetkilendiriliyor." -ForegroundColor Yellow
            $ctx = $null
        }
    }

    if ($ctx -and [string](Get-M365PropValue $ctx 'AuthType') -eq 'AppOnly') {
        Write-Host "  Mevcut uygulama (app-only) oturumu kullaniliyor (AppId: $(Get-M365PropValue $ctx 'ClientId'))." -ForegroundColor Green
        Write-M365AppRoleWarning -Context $ctx -Scopes $Scopes
        return $ctx
    }
    if ($ctx) {
        $have = @()
        try {
            $p = $ctx.PSObject.Properties['Scopes']
            if ($p -and $p.Value) { $have = @($p.Value) }
        } catch { Write-Verbose "Connect-M365GraphService: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
        $missing = @()
        if ($have.Count -gt 0) {
            foreach ($s in @($Scopes)) {
                if (-not (@($have) -icontains $s)) { $missing += $s }
            }
        }
        if ($missing.Count -eq 0) {
            Write-Host "  Mevcut Microsoft Graph oturumu kullaniliyor ($($ctx.Account))." -ForegroundColor Green
            return $ctx
        }
        Write-Host "  Mevcut oturumda eksik izin(ler): $($missing -join ', ') - yeniden yetkilendiriliyor." -ForegroundColor Yellow
    }
    else {
        Write-Host "  Microsoft Graph oturumu aciliyor..." -ForegroundColor Cyan
    }
    if ($connOpts.Contains('ClientId')) { Write-Host "  Uygulama kaydi: $($connOpts['ClientId']) (M365_GRAPH_CLIENT_ID)" -ForegroundColor Cyan }
    if ($appOnly) {
        # -Identity ile -TenantId ve app-only ile -Scopes ayni parametre kumesinde degildir. Process: oturum profile yazilmaz.
        if ($connOpts.Contains('Identity')) { $connOpts.Remove('TenantId') }
        Write-Host "  Oturum turu: uygulama (app-only), $(if ($connOpts.Contains('Identity')) { 'yonetilen kimlik' } else { 'sertifika' })." -ForegroundColor Cyan
        Connect-MgGraph @connOpts -ContextScope Process -NoWelcome -ErrorAction Stop
        $ctx = Get-MgContext
        Write-M365AppRoleWarning -Context $ctx -Scopes $Scopes
        return $ctx
    }
    Connect-MgGraph -Scopes $Scopes @connOpts -NoWelcome -ErrorAction Stop
    return (Get-MgContext)
}

# Get-ConnectionInformation, Exchange Online ve Purview (Security & Compliance) oturumlarini birlikte dondurur.
# Ayirt eden alan IsEopSession'dir; alan yoksa baglanti adresine bakilir.
function Test-M365ComplianceSession {
    param([object]$Connection)
    $eop = Get-M365PropValue $Connection 'IsEopSession'
    if ($null -ne $eop) { return [bool]$eop }
    return "$(Get-M365PropValue $Connection 'ConnectionUri')" -like '*compliance*'
}

function Connect-M365ExchangeOnline {
    [CmdletBinding()]
    param()
    Assert-M365PowerShellVersion -Modules 'ExchangeOnlineManagement'
    $existing = @()
    try {
        if (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue) {
            $existing = @(Get-ConnectionInformation -ErrorAction SilentlyContinue |
                Where-Object { $_.State -eq 'Connected' -and -not (Test-M365ComplianceSession $_) })
        }
    } catch { Write-Verbose "Connect-M365ExchangeOnline: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    if ($existing.Count -gt 0) {
        Write-Host "  Mevcut Exchange Online oturumu kullaniliyor." -ForegroundColor Green
        return
    }
    Write-Host "  Exchange Online oturumu aciliyor..." -ForegroundColor Cyan
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
}

function Connect-M365PowerPlatform {
    [CmdletBinding()]
    param()
    Assert-M365PowerShellVersion -Modules 'Microsoft.PowerApps.Administration.PowerShell'
    $connected = $false
    try {
        $null = Get-AdminPowerAppEnvironment -ErrorAction Stop
        $connected = $true
    } catch { Write-Verbose "Connect-M365PowerPlatform: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    if ($connected) {
        Write-Host "  Mevcut Power Platform oturumu kullaniliyor." -ForegroundColor Green
        return
    }
    Write-Host "  Power Platform oturumu aciliyor (tarayici/cihaz kodu ile giris)..." -ForegroundColor Cyan
    Add-PowerAppsAccount -ErrorAction Stop | Out-Null
}

function Connect-M365PowerBI {
    [CmdletBinding()]
    param()
    $connected = $false
    try {
        $null = Get-PowerBIWorkspace -Scope Organization -ErrorAction Stop
        $connected = $true
    } catch { Write-Verbose "Connect-M365PowerBI: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    if ($connected) {
        Write-Host "  Mevcut Power BI oturumu kullaniliyor." -ForegroundColor Green
        return
    }
    Write-Host "  Power BI oturumu aciliyor (tarayici ile giris)..." -ForegroundColor Cyan
    Connect-PowerBIServiceAccount -ErrorAction Stop | Out-Null
}

function Connect-M365Compliance {
    [CmdletBinding()]
    param()
    Assert-M365PowerShellVersion -Modules 'ExchangeOnlineManagement'
    $existing = @()
    try {
        if (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue) {
            $existing = @(Get-ConnectionInformation -ErrorAction SilentlyContinue |
                Where-Object { $_.State -eq 'Connected' -and (Test-M365ComplianceSession $_) })
        }
    } catch { Write-Verbose "Connect-M365Compliance: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    if ($existing.Count -gt 0) {
        Write-Host "  Mevcut Security & Compliance oturumu kullaniliyor." -ForegroundColor Green
        return
    }
    Write-Host "  Security & Compliance oturumu aciliyor..." -ForegroundColor Cyan
    Connect-IPPSSession -ShowBanner:$false -ErrorAction Stop
}

function Connect-M365SharePoint {
    [CmdletBinding()]
    param([string]$AdminUrl)
    Assert-M365PowerShellVersion -Modules 'Microsoft.Online.SharePoint.PowerShell'   # modulden dogrudan kullanim icin; scriptlerde Assert-M365Modules once durur
    if (-not $AdminUrl) {
        # Ayni oturumda zaten bagli mi?
        try {
            $null = Get-SPOSite -Limit 1 -ErrorAction Stop
            Write-Host "  Mevcut SharePoint Online oturumu kullaniliyor." -ForegroundColor Green
            return
        } catch { Write-Verbose "Connect-M365SharePoint: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }

        # Graph'ten kiracinin ilk domaini -> admin URL
        try {
            $null = Connect-M365GraphService -Scopes @('Organization.Read.All')
            $org = @(Get-MgOrganization -ErrorAction SilentlyContinue) | Select-Object -First 1
            $initial = Get-M365PropValue $org 'InitialDomain'
            if ($initial) { $AdminUrl = "https://$($initial.Split('.')[0])-admin.sharepoint.com" }
        } catch { Write-Verbose "Connect-M365SharePoint: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    }
    if (-not $AdminUrl) {
        Write-Host "  SharePoint yonetici URL'si gerekli (or. https://contoso-admin.sharepoint.com)" -ForegroundColor Yellow
        $AdminUrl = Read-Host "  Admin URL"
    }
    $AdminUrl = $AdminUrl.TrimEnd('/')
    if ($AdminUrl -notmatch '^https://[^/]+-admin\.sharepoint\.com$') {
        throw "Gecersiz SharePoint yonetici URL'si: $AdminUrl"
    }
    Write-Host "  SharePoint Online oturumu aciliyor ($AdminUrl)..." -ForegroundColor Cyan
    Connect-SPOService -Url $AdminUrl -ErrorAction Stop
}

# --------------------------------------------------------------------------------
# Oturum kapatma: varsayilan olarak BAGLI BIRAKIR; sadece -Disconnect ile kapatir.
# --------------------------------------------------------------------------------
function Close-M365Session {
    [CmdletBinding()]
    param(
        [switch]$Disconnect,
        # Rapor scriptlerinin son cagrisi: okuma hatasi yuzunden rapor cikmadiysa script 1 ile biter (zamanlanmis
        # gorev 0 gorup "sorun yok" sanmasin). Hata dallarindaki cagrilar bunu vermez; onlar zaten 1 ile durur.
        [switch]$FailIfUnread
    )
    # Okuma hatasi var ama rapor yazilmadiysa "kayit yok" sonucuna guvenilmemeli.
    $unreadWithoutReport = @(Get-M365ReadError).Count -gt 0 -and -not $script:M365ReportWritten
    if ($unreadWithoutReport) {
        Write-Host "  DİKKAT: Bazı kaynaklar okunamadı ve rapor oluşturulmadı. Bu sonuç 'kayıt yok' anlamına gelmez:" -ForegroundColor Red
        foreach ($e in @(Get-M365ReadError)) { Write-Host ("    - {0}: {1}" -f $e.Source, $e.Message) -ForegroundColor Red }
    }
    if (-not $Disconnect) {
        Write-Host "  Baglantilar acik birakildi (sonraki raporlar icin yeniden giris gerekmez)." -ForegroundColor DarkGray
        if ($FailIfUnread -and $unreadWithoutReport) { Stop-M365Script -Message 'Veri okunamadığı için rapor oluşturulmadı.' }
        return
    }
    Write-Host "  Baglantilar kapatiliyor..." -ForegroundColor Cyan
    try { if (Get-Command Disconnect-MgGraph -ErrorAction SilentlyContinue) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } } catch { Write-Verbose "Close-M365Session: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    try { if (Get-Command Disconnect-ExchangeOnline -ErrorAction SilentlyContinue) { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } } catch { Write-Verbose "Close-M365Session: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    try { if (Get-Command Remove-PowerAppsAccount -ErrorAction SilentlyContinue) { Remove-PowerAppsAccount -ErrorAction SilentlyContinue | Out-Null } } catch { Write-Verbose "Close-M365Session: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    try { if (Get-Command Disconnect-PowerBIServiceAccount -ErrorAction SilentlyContinue) { Disconnect-PowerBIServiceAccount -ErrorAction SilentlyContinue | Out-Null } } catch { Write-Verbose "Close-M365Session: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    try { if (Get-Command Disconnect-SPOService -ErrorAction SilentlyContinue) { Disconnect-SPOService -ErrorAction SilentlyContinue | Out-Null } } catch { Write-Verbose "Close-M365Session: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    try { if (Get-Command Disconnect-IPPSSession -ErrorAction SilentlyContinue) { Disconnect-IPPSSession -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } } catch { Write-Verbose "Close-M365Session: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    try { if (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue) { Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null } } catch { Write-Verbose "Close-M365Session: yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    Write-Host "  Baglantilar kapatildi." -ForegroundColor Green
    if ($FailIfUnread -and $unreadWithoutReport) { Stop-M365Script -Message 'Veri okunamadığı için rapor oluşturulmadı.' }
}

# --------------------------------------------------------------------------------
# Okunamayan veri gorunurlugu (Faz 3.5, IP-02)
#   Bir kaynak (ilke listesi, denetim gunlugu, kullanici bazli sorgu) okunamazsa bu
#   kaydedilir; Export-M365Report kayitlari rapora "Okunamayan kaynak" ozet karti ve
#   notlar olarak ekler. Boylece eksik veri "sorun yok" gibi gorunmez.
# --------------------------------------------------------------------------------
$script:M365ReadErrors = New-Object System.Collections.ArrayList
$script:M365ReportWritten = $false

function Add-M365ReadError {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Source,
        [string]$Message = ''
    )
    # Ayni kaynak (or. dongudeki oge basina okuma) tek kayitta toplanir: Count artar, ilk mesaj korunur.
    foreach ($e in $script:M365ReadErrors) {
        if ($e.Source -eq $Source) {
            $e.Count++
            Write-Verbose ("Okunamadı ({0}. kez): {1} - {2}" -f $e.Count, $Source, $Message)
            return
        }
    }
    $null = $script:M365ReadErrors.Add([pscustomobject]@{ Source = $Source; Message = $Message; Count = 1 })
    Write-Warning ("Okunamadı: {0}{1}" -f $Source, $(if ($Message) { " - $Message" } else { '' }))
}

function Get-M365ReadError {
    return @($script:M365ReadErrors)
}

function Clear-M365ReadError {
    # Collector'lar baslarken cagirir: ayni oturumda onceki raporun hatalari yenisine tasinmaz.
    $script:M365ReadErrors.Clear()
}

function New-M365ReportResult {
    <#
    .SYNOPSIS
        Collector donus nesnesi (Faz 6, D-031).
    .OUTPUTS
        Rows       : rapor satirlari (her zaman dizi)
        Summary    : ham sayilar (sirali sozluk); filtre oncesi toplamlar burada kalir
        Notes      : rapora yazilacak notlar
        ReadErrors : okunamayan kaynaklar; bos degilse Rows eksiktir
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Summary,
        [AllowNull()][AllowEmptyCollection()][string[]]$Notes = @()
    )
    return [pscustomobject]@{
        PSTypeName = 'M365Reports.ReportResult'
        Rows       = [object[]]@($Rows)
        Summary    = $Summary
        Notes      = [string[]]@($Notes)
        ReadErrors = [object[]]@(Get-M365ReadError)
    }
}

# Etkisiz (desteklenmeyen) parametreler (Faz 4.5, IP-09). Parametre kaldirilmaz (otomasyonlari
# kirmamak icin); verildiyse konsolda uyari yazilir ve Export-M365Report rapora not ekler.
$script:M365IgnoredParameters = New-Object System.Collections.ArrayList

function Register-M365IgnoredParameter {
    <#
    .SYNOPSIS
        Verilen ama etkisi olmayan parametreleri uyari + rapor notu ile gorunur kilar.
    .PARAMETER BoundParameters
        Cagiran scriptin $PSBoundParameters degeri.
    .PARAMETER Parameters
        Parametre adi -> neden (Turkce). Yalnizca kullanicinin acikca verdigi adlar islenir.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$BoundParameters,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Parameters
    )
    foreach ($name in $Parameters.Keys) {
        if (-not $BoundParameters.ContainsKey($name)) { continue }
        $reason = [string]$Parameters[$name]
        Write-Warning ("-{0} parametresi etkisizdir ve yok sayılır: {1}" -f $name, $reason)
        $null = $script:M365IgnoredParameters.Add([pscustomobject]@{ Name = $name; Reason = $reason })
    }
}

function Get-M365IgnoredParameter {
    return @($script:M365IgnoredParameters)
}

function Get-M365NonUserMemberName {
    <#
    .SYNOPSIS
        Uye/sahip kaydi kullanici degilse (grup, cihaz, hizmet sorumlusu) gorunen adini dondurur; kullaniciysa $null.
    #>
    param($Member)
    $extra = Get-M365PropValue $Member 'AdditionalProperties'
    if ($extra -isnot [System.Collections.IDictionary]) { return $null }
    $type = [string]$extra['@odata.type']
    if (-not $type -or $type -eq '#microsoft.graph.user') { return $null }
    $name = [string]$extra['displayName']
    if (-not $name) { $name = [string](Get-M365PropValue $Member 'Id') }
    return ('{0} [{1}]' -f $name, ($type -replace '^#microsoft\.graph\.', ''))
}

function Invoke-M365Read {
    <#
    .SYNOPSIS
        Okuma komutunu calistirir; hata olursa kaydeder ve -Default dondurur.
    .DESCRIPTION
        -Default verilmediyse hata durumunda hicbir sey dondurulmez: @(Invoke-M365Read ...) bos dizidir.
        Bos dizi "kayit yok" ile "okunamadi"yi ayirmaz. Sonuctan bir sayi veya durum uretiliyorsa -Failed
        ile ayirin ve sayi yerine $null, durum yerine 'Okunamadı' yazin.
    .EXAMPLE
        $policies = @(Invoke-M365Read -Source 'Safe Links ilkeleri' -ScriptBlock { Get-SafeLinksPolicy })
    .EXAMPLE
        $readFailed = $false
        $owners = @(Invoke-M365Read -Source 'Sahipler' -Failed ([ref]$readFailed) -ScriptBlock { Get-MgApplicationOwner -ApplicationId $id })
        $ownerCount = if ($readFailed) { $null } else { $owners.Count }
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Source,
        [Parameter(Mandatory = $true)][scriptblock]$ScriptBlock,
        $Default = $null,
        [ref]$Failed
    )
    if ($Failed) { $Failed.Value = $false }
    # Sonlandirmayan hatalar da yakalansin (komutlar -ErrorAction vermeden cagrilabilir).
    $ErrorActionPreference = 'Stop'
    try {
        return (& $ScriptBlock)
    }
    catch {
        Add-M365ReadError -Source $Source -Message $_.Exception.Message
        if ($Failed) { $Failed.Value = $true }
        # $null dondurmek @(...) icinde tek ogeli bir dizi uretir ("1 kayit" gibi sayilir).
        if ($PSBoundParameters.ContainsKey('Default')) { return $Default }
        return
    }
}

# --------------------------------------------------------------------------------
# Exchange tehdit ilkesi -> kural eslemesi
#   Learn: oncelik ve alici kapsami ilkede degil, ona bagli kuraldadir (New-SafeLinksRule -SafeLinksPolicy,
#   -Priority, -SentTo ...). Varsayilan ilkenin kurali yoktur; hazir (preset) ilkelerin kurallari ayri cmdlet'lerdedir.
# --------------------------------------------------------------------------------
function Get-M365PolicyScope {
    param($Policy, [object[]]$Rules = @(), [Parameter(Mandatory = $true)][string]$PolicyProperty, [bool]$RulesFailed = $false)
    if ($RulesFailed) { return [pscustomobject]@{ Priority = $null; RuleState = 'Okunamadı'; AppliedTo = 'Okunamadı' } }
    $keys = @('Name', 'Identity' | ForEach-Object { [string](Get-M365PropValue $Policy $_) } | Where-Object { $_ })
    $rule = @($Rules | Where-Object { $null -ne $_ -and $keys -contains [string](Get-M365PropValue $_ $PolicyProperty) }) | Select-Object -First 1
    if (-not $rule) {
        $isDefault = (Get-M365PropValue $Policy 'IsDefault') -eq $true
        $text = if ($isDefault) { 'Varsayılan (başka ilkenin kapsamadığı alıcılar)' } else { 'Kural bulunamadı (hazır güvenlik ilkesi olabilir)' }
        return [pscustomobject]@{ Priority = $null; RuleState = $null; AppliedTo = $text }
    }
    $parts = foreach ($c in @(
            @{ Name = 'SentTo'; Text = 'Alıcı' }, @{ Name = 'SentToMemberOf'; Text = 'Grup' }, @{ Name = 'RecipientDomainIs'; Text = 'Etki alanı' }
            @{ Name = 'From'; Text = 'Gönderen' }, @{ Name = 'FromMemberOf'; Text = 'Gönderen grubu' }, @{ Name = 'SenderDomainIs'; Text = 'Gönderen etki alanı' }
            @{ Name = 'ExceptIfSentTo'; Text = 'Hariç alıcı' }, @{ Name = 'ExceptIfSentToMemberOf'; Text = 'Hariç grup' }, @{ Name = 'ExceptIfRecipientDomainIs'; Text = 'Hariç etki alanı' }
            @{ Name = 'ExceptIfFrom'; Text = 'Hariç gönderen' }, @{ Name = 'ExceptIfFromMemberOf'; Text = 'Hariç gönderen grubu' }, @{ Name = 'ExceptIfSenderDomainIs'; Text = 'Hariç gönderen etki alanı' })) {
        $v = @(Get-M365PropValue $rule $c.Name | Where-Object { $_ })
        if ($v.Count -gt 0) { "$($c.Text): $($v -join ', ')" }
    }
    [pscustomobject]@{
        Priority = Get-M365PropValue $rule 'Priority'
        RuleState = Get-M365PropValue $rule 'State'
        AppliedTo = (@($parts) -join '; ')
    }
}

# Saklama suresi lisansa ve ilkeye baglidir; raporlar tarihi kirpmaz, eski aralikta uyarir.
# Learn (audit-log-retention-policies): Audit (Standard) 180 gun (17 Ekim 2023 oncesi kayitlar 90 gun);
# Audit (Premium) E5 kullanicilari icin Exchange/SharePoint/OneDrive/Entra kayitlarini 1 yil;
# ozel ilke + 10 yil eklentisiyle 10 yila kadar. Daha eski kayitlar servisten donmez.
# Baslangic 180 gunden eskiyse konsola uyari yazar ve rapor notunu dondurur; degilse $null.
function New-M365AuditRetentionNote {
    param([Parameter(Mandatory)][datetime]$StartDate)
    $standardRetentionDays = 180
    if ($StartDate -ge (Get-Date).AddDays(-$standardRetentionDays)) { return $null }
    Write-Host "WARNING: StartDate is more than $standardRetentionDays days ago." -ForegroundColor Yellow
    Write-Host "  Audit (Standard) keeps records for $standardRetentionDays days; older records are returned only" -ForegroundColor Yellow
    Write-Host "  with Audit (Premium) / retention policies (1 year, up to 10 years with the add-on).`n" -ForegroundColor Yellow
    return "Başlangıç tarihi $standardRetentionDays günden eski. Audit (Standard) kayıtları $standardRetentionDays gün saklar; daha eski kayıtlar yalnızca Audit (Premium) / saklama ilkesi kapsamındaysa döner (1 yıl; eklentiyle 10 yıla kadar). Bu aralıkta kayıt görünmemesi etkinlik olmadığı anlamına gelmeyebilir."
}

# --------------------------------------------------------------------------------
# Birlesik denetim gunlugu: tam sayfalama (Faz 4.3, IP-07)
#   Learn (Search-UnifiedAuditLog): ayni SessionId ile SessionCommand ReturnLargeSet
#   tekrar calistirilir, sifir sonuc donene kadar; en fazla 50.000 kayit, siralama yok.
#   ResultSize sayfa basina en fazla 5.000. Ayni SessionId icin SessionCommand degistirilmez.
#   Sinira ulasilirsa veya ResultCount toplanandan buyukse sonuc EKSIK sayilir ve
#   raporda "Okunamayan kaynak" olarak gorunur (sessiz kesinti yok).
# --------------------------------------------------------------------------------
function Invoke-M365AuditLogSearch {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][hashtable]$Parameters,
        [Parameter(Mandatory = $true)][string]$Source,
        [ValidateRange(1, 5000)][int]$PageSize = 5000,
        [ValidateRange(1, 50000)][int]$MaxRecords = 50000
    )
    $p = @{}
    foreach ($k in $Parameters.Keys) {
        if ($k -notin @('ResultSize', 'SessionId', 'SessionCommand')) { $p[$k] = $Parameters[$k] }
    }
    # Learn: saat dilimi verilmeyen StartDate/EndDate UTC sayilir. Yerel saat UTC'ye cevrilir; yoksa aralik kayar.
    foreach ($k in 'StartDate', 'EndDate') {
        if ($p[$k] -is [datetime]) { $p[$k] = $p[$k].ToUniversalTime() }
    }
    $p['ResultSize'] = $PageSize
    $p['SessionId'] = [guid]::NewGuid().ToString()
    $p['SessionCommand'] = 'ReturnLargeSet'

    $all = New-Object System.Collections.Generic.List[object]
    $reportedTotal = 0
    $maxCalls = [int][Math]::Ceiling(50000 / $PageSize) + 2
    $calls = 0
    $stoppedByLimit = $false
    while ($true) {
        $calls++
        $batch = @(Search-UnifiedAuditLog @p -ErrorAction Stop)
        if ($batch.Count -eq 0) { break }
        foreach ($r in $batch) { $all.Add($r) }
        $rc = Get-M365PropValue $batch[$batch.Count - 1] 'ResultCount'
        if ($null -ne $rc -and [int]$rc -gt $reportedTotal) { $reportedTotal = [int]$rc }
        if ($reportedTotal -gt 0 -and $all.Count -ge $reportedTotal) { break }
        if ($all.Count -ge $MaxRecords -or $calls -ge $maxCalls) { $stoppedByLimit = $true; break }
        Write-Progress -Activity $Source -Status "$($all.Count) kayıt" -PercentComplete -1
    }
    Write-Progress -Activity $Source -Completed

    $incomplete = $stoppedByLimit -or ($reportedTotal -gt $all.Count)
    if ($incomplete) {
        $total = if ($reportedTotal -gt $all.Count) { " (hizmetin bildirdiği toplam: $reportedTotal)" } else { '' }
        Add-M365ReadError -Source "$Source (eksik sonuç)" -Message ("Denetim günlüğü arama sınırına ulaşıldı: {0} kayıt alındı{1}. Tarih aralığını daraltın veya filtre ekleyin." -f $all.Count, $total)
    }
    return [pscustomobject]@{ Records = $all.ToArray(); Incomplete = $incomplete; ReportedTotal = $reportedTotal }
}

# --------------------------------------------------------------------------------
# Scripti hatayla durdurma (IP-20, secenek C)
#   Varsayilan: mesaji kirmizi yazar ve 'exit <kod>' ile cikar. Cikis kodu sozlesmesi
#   degismez: '-File' ile calistiran zamanlayicilar ve '& .\script.ps1; $LASTEXITCODE'
#   kullanan cagiranlar eskisi gibi calisir.
#   $env:M365_THROW_ON_ERROR = '1' ise exit yerine terminating error firlatir; cagiran
#   try/catch ile yakalayabilir. Ozgun hata -ErrorRecord ile ic istisna olarak korunur.
# --------------------------------------------------------------------------------
function Stop-M365Script {
    [CmdletBinding()]
    param(
        [Parameter(Position = 0)][AllowEmptyString()][string]$Message = '',
        [ValidateRange(1, 255)][int]$ExitCode = 1,
        # catch blogundaki $_ (ErrorRecord); throw modunda ic istisna olarak eklenir.
        $ErrorRecord,
        # Mesaj daha once ekrana yazildiysa (ipucu satirlarindan once) tekrar yazma.
        [switch]$Quiet
    )
    if ($Message -and -not $Quiet) { Write-Host $Message -ForegroundColor Red }
    if ($env:M365_THROW_ON_ERROR -eq '1') {
        $text = $Message.Trim()
        if (-not $text) { $text = "Script durduruldu (cikis kodu $ExitCode)." }
        $inner = $null
        if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $inner = $ErrorRecord.Exception }
        elseif ($ErrorRecord -is [System.Exception]) { $inner = $ErrorRecord }
        $ex = if ($inner) { New-Object System.Exception($text, $inner) } else { New-Object System.Exception($text) }
        $ex.Data['M365ExitCode'] = $ExitCode
        throw $ex
    }
    exit $ExitCode
}

# --------------------------------------------------------------------------------
# GIRDI DOGRULAMA VE FILTRE KACISI (IP-21 / SA-11, Faz 5.3)
# Graph OData $filter ve Exchange OPATH -Filter metin degerleri tek tirnakla sarilir;
# degerdeki tek tirnak '' olarak yazilir (Learn: graph/query-parameters "Escaping single
# quotes"; powershell/exchange/recipient-filters "Additional OPATH syntax information").
# Kullanici girdisi filtre metnine yalnizca bu yardimcilarla eklenir (statik test).
# SharePoint Get-SPOSite -Filter icin kacis belgelenmedigi icin yardimci yok; 06 sahibi
# istemcide suzer.
# --------------------------------------------------------------------------------
function ConvertTo-M365ODataLiteral {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Position = 0)][AllowNull()][AllowEmptyString()][string]$Value)
    return "'" + ([string]$Value).Replace("'", "''") + "'"
}

function ConvertTo-M365OPathLiteral {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Position = 0)][AllowNull()][AllowEmptyString()][string]$Value)
    return "'" + ([string]$Value).Replace("'", "''") + "'"
}

<#
    UPN / e-posta parametresini dogrular; gecerliyse kirpilmis degeri dondurur.
    Yerel kisim bosluk ve @ icermez (kesme isareti, #EXT# gibi gecerli karakterler serbest);
    alan adi en az iki etiketli ASCII ad olmalidir. Gecersizse Stop-M365Script ile durur.
#>
function Test-M365UserPrincipalName {
    # Yalnizca bicim denetimi. Scriptler Assert- (durdurur), collector'lar bunu kullanip throw eder.
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Position = 0)][AllowNull()][AllowEmptyString()][string]$Value)
    return $Value -match '^[^\s@]+@(?:[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?\.)+[A-Za-z0-9-]{2,}$'
}

function Assert-M365UserPrincipalName {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Position = 0)][AllowNull()][AllowEmptyString()][string]$Value,
        [string]$ParameterName = 'UserPrincipalName'
    )
    $v = ([string]$Value).Trim()
    if (-not (Test-M365UserPrincipalName $v)) {
        Stop-M365Script -Message ("HATA: -{0} gecersiz: '{1}'. Beklenen bicim: kullanici@alan.adi (ornek: ayse@contoso.com)." -f $ParameterName, $Value)
    }
    return $v
}

# --------------------------------------------------------------------------------
# ANA FONKSIYON
# --------------------------------------------------------------------------------
function Export-M365Report {
    <#
    .SYNOPSIS
        Rapor verisini okunabilir HTML + Excel dosyasi olarak kaydeder.
    .PARAMETER Columns
        @(@{Name='DisplayName';Label='Ad Soyad'}, ...)  - verilmezse tum ozellikler kullanilir.
    .PARAMETER Summary
        @(@{Label='Toplam';Value=12;Tone='ok|warn|bad'}, ...)
    .PARAMETER ReadErrors
        Collector sonucundaki ReadErrors. Verilmezse son okumalarin kayitlari kullanilir.
    .PARAMETER BadgeRules
        @{ MFAStatus = @{ 'Registered'='ok'; 'Not Registered'='bad' } }  - renkli etiket kurallari.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][AllowNull()][object[]]$Data,
        [Parameter(Mandatory = $true)][string]$Title,
        [string]$Subtitle = '',
        [Parameter(Mandatory = $true)][string]$BaseName,
        $Columns,
        $Summary,
        [hashtable]$BadgeRules,
        [string[]]$Notes,
        [AllowNull()][AllowEmptyCollection()][object[]]$ReadErrors,
        [string]$OutputDirectory,
        [switch]$NoPrompt,
        [switch]$NoOpen,
        [ValidateSet('Html', 'Xlsx', 'Csv')][string[]]$Formats = @('Html', 'Xlsx')
    )

    $dest = Resolve-M365OutputDirectory -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
    $dir  = $dest.Path
    if (-not (Test-M365WritableDirectory $dir)) {
        throw "Rapor klasörüne yazılamadı: $dir"
    }

    # Rapor koruma (IP-15 / SA-03): esitlenen veya genis erisimli klasor konsolda ve raporda gorunur.
    $destWarnings = @(Get-M365DestinationWarning -Path $dir -User $dest.User)
    foreach ($w in $destWarnings) { Write-Host "  $w" -ForegroundColor Yellow }

    # Okunamayan kaynaklar raporda gorunur olmali (Invoke-M365Read / Add-M365ReadError).
    $unread = @(if ($PSBoundParameters.ContainsKey('ReadErrors')) { $ReadErrors | Where-Object { $_ } } else { Get-M365ReadError })
    if ($unread.Count -gt 0) {
        $Summary = @(@($Summary) | Where-Object { $null -ne $_ }) + @(@{ Label = 'Okunamayan kaynak'; Value = $unread.Count; Tone = 'bad' })
        $errNotes = @('DİKKAT: Aşağıdaki kaynaklar okunamadı; rapor bu kaynaklar için eksiktir ve "bulgu yok" olarak yorumlanmamalıdır.')
        foreach ($e in $unread) {
            $times = if ($e.Count -gt 1) { " ($($e.Count) kez; ilk hata)" } else { '' }
            $errNotes += ("Okunamadı: {0}{1}{2}" -f $e.Source, $times, $(if ($e.Message) { " - $($e.Message)" } else { '' }))
        }
        $errNotes += 'Okunamayan sayılar boş hücre, okunamayan durumlar "Okunamadı" olarak görünür; özet kartlarındaki toplamlar bunları içermez.'
        $Notes = @($errNotes) + @(@($Notes) | Where-Object { $_ })
    }

    # Verilen ama etkisiz parametreler raporda da gorunur (Register-M365IgnoredParameter).
    foreach ($ip in @(Get-M365IgnoredParameter)) {
        $Notes = @(@($Notes) | Where-Object { $_ }) + @("Etkisiz parametre: -$($ip.Name) verildi ancak yok sayıldı. $($ip.Reason)")
    }
    if ($destWarnings.Count -gt 0) {
        $Notes = @(@($Notes) | Where-Object { $_ }) + $destWarnings
    }

    $cols = ConvertTo-M365ColumnList -Columns $Columns -Data $Data
    $meta = Get-M365ReportMeta -User $dest.User -TenantInfo (Get-M365TenantInfo)
    $stamp = Get-Date -Format 'yyyy-MM-dd_HHmm'
    $stem  = ConvertTo-M365FileStem $BaseName
    $result = [ordered]@{ Directory = $dir; Html = $null; Xlsx = $null; Csv = $null }

    # Maskeleme (IP-15 / SA-09): yalnizca dosyalar yazilirken acik.
    $redact = Test-M365RedactionEnabled
    try {
        if ($redact) {
            Reset-M365Redaction
            $script:M365RedactActive = $true
            $Title    = Protect-M365Text $Title
            $Subtitle = Protect-M365Text $Subtitle
            $Notes    = @(@($Notes) | Where-Object { $_ } | ForEach-Object { Protect-M365Text $_ }) +
                @('Maskeleme açık (M365_REPORT_REDACT): UPN/e-posta adresleri bu rapor içinde tutarlı takma adlarla (kisi-0001@alan.adi), IP adresleri kısmen (203.0.x.x) gösterilir. Görünen adlar, dosya/site adları ve rapor üst bilgisindeki çalıştıran hesap maskelenmez; rapor yine gizli veridir.')
            $meta = @($meta) + , @('Maskeleme', 'Açık (UPN/e-posta ve IP)')
            Write-Host '  Maskeleme açık: UPN/e-posta ve IP adresleri raporda maskelenecek.' -ForegroundColor White
        }

        if ($Formats -contains 'Html') {
            $p = Join-Path $dir "$stem`_$stamp.html"
            Write-M365HtmlReport -Path $p -Title $Title -Subtitle $Subtitle -Columns $cols -Data $Data -Summary $Summary -BadgeRules $BadgeRules -Meta $meta -Notes $Notes
            $result.Html = $p
        }
        if ($Formats -contains 'Xlsx') {
            $p = Join-Path $dir "$stem`_$stamp.xlsx"
            Write-M365XlsxReport -Path $p -Title $Title -Subtitle $Subtitle -Columns $cols -Data $Data -Summary $Summary -BadgeRules $BadgeRules -Meta $meta -Notes $Notes
            $result.Xlsx = $p
        }
        if ($Formats -contains 'Csv') {
            $p = Join-Path $dir "$stem`_$stamp.csv"
            $names = @($cols | ForEach-Object { $_['Name'] })
            $csvRows = foreach ($row in @($Data)) {
                $o = [ordered]@{}
                foreach ($nm in $names) {
                    $v = Get-M365PropValue $row $nm
                    # Liste hucresi HTML/XLSX'teki gibi "; " ile yazilir (Export-Csv tur adini yazardi).
                    $isText = $v -is [string] -or ($v -is [System.Collections.IEnumerable])
                    if ($redact -or $isText) {
                        $c = ConvertTo-M365Cell $v
                        if ($c.Kind -eq 's') { $v = Protect-M365CsvText $c.Text }
                    }
                    $o[$nm] = $v
                }
                [pscustomobject]$o
            }
            @($csvRows) | Export-Csv -LiteralPath $p -NoTypeInformation -Encoding UTF8
            $result.Csv = $p
        }
    }
    finally {
        $script:M365RedactActive = $false
    }

    Write-Host ''
    Write-Host '  Rapor dosyaları oluşturuldu:' -ForegroundColor Green
    Write-Host "    Klasör : $dir" -ForegroundColor White
    foreach ($k in @('Html', 'Xlsx', 'Csv')) { if ($result[$k]) { Write-Host ("    {0,-6} : {1}" -f $k.ToUpper(), (Split-Path $result[$k] -Leaf)) -ForegroundColor White } }

    # Eski rapor temizligi (IP-15): yalnizca M365_REPORT_RETENTION_DAYS verildiyse.
    if (-not [string]::IsNullOrWhiteSpace($env:M365_REPORT_RETENTION_DAYS)) {
        Invoke-M365ReportRetention -Directory $dir -BaseName $BaseName -Days $env:M365_REPORT_RETENTION_DAYS `
            -Interactive:(-not $NoPrompt -and [Environment]::UserInteractive)
    }

    if (-not $NoOpen -and -not $NoPrompt -and [Environment]::UserInteractive -and $result.Html) {
        $a = Read-Host '  HTML raporu şimdi açılsın mı? (E/H, Enter = Evet)'
        if ([string]::IsNullOrWhiteSpace($a) -or $a -match '^[EeYy]') {
            try { Start-Process -FilePath $result.Html } catch { Write-Host "  Dosya açılamadı: $($_.Exception.Message)" -ForegroundColor Yellow }
        }
    }
    $script:M365ReportWritten = $true
    return [pscustomobject]$result
}
