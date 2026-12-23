# Microsoft 365 PowerShell Rapor Scriptleri

Bu depo, Microsoft 365 kiracılarında yönetim, denetim ve raporlama amacıyla kullanılan PowerShell scriptlerini bir araya getirir. Numaralandırma `00`–`75` arasındadır ve toplam 76 dosya bulunur. Kapsam; Entra ID (Azure AD), Exchange Online, SharePoint/OneDrive, Microsoft Teams, Intune, Microsoft Defender, Microsoft Purview/Uyumluluk ve Power Platform hizmetlerine yayılır.

Proje, Ryan Adams'ın [Microsoft-365-PowerShell-Scripts](https://github.com/Ryan-Adams57/Microsoft-365-PowerShell-Scripts) deposundan türetilmiştir. Özgün projede scriptler raporları CSV olarak dışa aktarırken, bu projede 75 rapor scriptinin tamamı HTML ve Excel (.xlsx) üreten ortak bir katmana bağlanmıştır. Scriptler canlı Microsoft 365 verisini okuyacak şekilde yazılmıştır; ancak bugüne kadar yalnızca sahte (mock) veriyle çalıştırılıp doğrulanmıştır. Gerçek bir kiracıda izin, lisans ve beta API davranışları henüz sınanmamıştır.

> **Uyarı — ön sürüm:** Scriptler üretim ortamında test edilmemiştir. Gerçek kiracıda izin kapsamları, lisans gereksinimleri, istek sınırlaması (throttling) ve beta uç noktaları nedeniyle beklenmeyen hatalar oluşabilir. Üretimde kullanmadan önce her scripti ayrı ayrı inceleyin ve üretim dışı bir ortamda deneyin.

> Scriptler "olduğu gibi" sunulur; kullanım sorumluluğu çalıştırana aittir.

> **Köken:** Bu depo [Mustafa Gültekin (@LordofWisdom)](https://github.com/LordofWisdom) tarafından sürdürülmektedir. Özgün projenin yazarı Ryan Adams'tır ([Ryan-Adams57](https://github.com/Ryan-Adams57)). Bu projede eklenen ortak çıktı katmanı, raporları varsayılan olarak scripti çalıştıran hesabın Masaüstüne yazar ve tüm rapor scriptlerini canlı veri kaynaklarına bağlar. Uygulama ayrıntıları ve script bazlı durum tablosu için [HANDOVER.md](HANDOVER.md) dosyasına bakın.

## İçindekiler

- [Genel Bakış](#genel-bakış)
- [Ön Koşullar](#ön-koşullar)
- [Kimlik Doğrulama ve İzinler](#kimlik-doğrulama-ve-i̇zinler)
- [Kurulum](#kurulum)
- [Kullanım](#kullanım)
- [Rapor Çıktısı](#rapor-çıktısı)
- [Script Dizini](#script-dizini)
- [Depo Yapısı](#depo-yapısı)
- [Bilinen Sınırlamalar](#bilinen-sınırlamalar)
- [Bilinen Sorunlar](#bilinen-sorunlar)
- [Katkıda Bulunma](#katkıda-bulunma)
- [Teşekkür](#teşekkür)
- [Geliştirme Notları](#geliştirme-notları)
- [Lisans](#lisans)

## Genel Bakış

Depo iki katmandan oluşur. Üst katmanda, her biri tek bir raporu üreten bağımsız scriptler yer alır; alt katmanda ise ortak kod (`src/M365Reports`) bulunur; scriptler onu `_Common/M365-ReportOutput.ps1` üzerinden yükler. **Bir scripti başka yere kopyalarken `_Common` ile birlikte `src` klasörünü de kopyalayın.** Rapor scriptleri veriyi Microsoft Graph, Exchange Online, SharePoint, Teams, Power BI veya Power Platform üzerinden toplar; biçimlendirme, dosya üretimi ve kayıt konumu işlerini ortak katmana bırakır.

Bu yaklaşımın pratik sonucu şudur: her script aynı görünümde, aynı özet kartlarıyla ve aynı arama/sıralama davranışıyla rapor üretir. Yeni bir script eklerken yalnızca veri toplama ve sütun tanımları yazılır; HTML/Excel üretimi tekrar tekrar kodlanmaz.

Ortak katman harici bir modül gerektirmez. Excel dosyaları ImportExcel veya benzeri bir bağımlılık kullanılmadan, doğrudan OpenXML biçiminde yazılır; bu nedenle PowerShell 5.1 ve 7+ üzerinde ek kurulum yapmadan çalışır.

## Ön Koşullar

- **Windows PowerShell 5.1**: bütün raporlar için uygundur. **PowerShell 7** bazı raporlar için uygun değildir: SharePoint ve Power Platform 5.1 gerektirir, Exchange ve Purview en az 7.6, Teams en az 7.2 ister. Uygun olmayan sürümde script durur ve 5.1'e yönlendirir. Tablo: [docs/compatibility.md](docs/compatibility.md).
- Çalıştırılacak scriptlere göre ilgili Microsoft modülleri:
  - **Microsoft Graph PowerShell SDK** (`Microsoft.Graph.*`): scriptlerin büyük bölümü.
  - **Exchange Online Management** (`ExchangeOnlineManagement`): Exchange ve bazı uyumluluk scriptleri; `Connect-IPPSSession` bu modülle gelir.
  - **Microsoft Teams** (`MicrosoftTeams`), **SharePoint Online** (`Microsoft.Online.SharePoint.PowerShell`), **Power BI** (`MicrosoftPowerBIMgmt`), **Power Platform** (`Microsoft.PowerApps.Administration.PowerShell`) ve Intune modülleri: ilgili hizmetleri hedefleyen scriptler.
- Uygun Microsoft 365 yönetici rolleri. Identity Protection, Privileged Identity Management ve benzeri veri kümeleri için ek Entra ID lisansı gerekebilir.

Modülleri baştan `00-Install-M365Modules.ps1` ile kurun. Bu script, [requirements.psd1](src/M365Reports/requirements.psd1) dosyasındaki **sabit sürümleri** `CurrentUser` kapsamına kurar. Farklı bir sürüm zaten kuruluysa dokunmaz; `-UpdateExisting` verilirse sabit sürümü yanına kurar, hiçbir sürümü kaldırmaz.

Rapor scriptleri eksik modülü kendiliğinden **kurmaz**: bağlanmadan 1 ile durur ve eksik modülleri yazar. Kurulu sürüm sabit sürümden farklıysa yalnızca uyarır. Eski davranış gerekiyorsa (ör. zamanlanmış görev) `M365_AUTO_INSTALL_MODULES=1` ortam değişkenini ayarlayın; bu durumda da yalnızca sabit sürüm kurulur.

## Kimlik Doğrulama ve İzinler

Her script, hedeflediği hizmete uygun bağlantı yöntemini kullanır: `Connect-MgGraph`, `Connect-ExchangeOnline`, `Connect-IPPSSession`, `Connect-MicrosoftTeams`, `Connect-SPOService`, `Connect-PowerBIServiceAccount` veya `Add-PowerAppsAccount`. Hangi scriptin hangi yöntemi kullandığı, aşağıdaki Script Dizini tablosunun **Bağlantı** sütununda belirtilmiştir.

Ortak katmandaki bağlantı yardımcıları (`Connect-M365GraphService`, `Connect-M365ExchangeOnline` vb.) açık bir oturumu yeniden kullanır; aynı oturumda birden fazla script çalıştırıldığında tekrar kimlik doğrulaması istenmez. Scriptler iş bitiminde oturumu kapatmaz. Kapatmak için `-Disconnect` parametresi verilmelidir.

Microsoft Graph scriptlerinin istediği izinler ve gerekçeleri [docs/permissions.md](docs/permissions.md) belgesindedir. Tüm izinler salt okunurdur; `Directory.Read.All` yalnızca daha dar bir iznin yetmediği scriptlerde istenir. Statik test, scriptlerin bu belgedeki izinleri birebir istediğini denetler.

- **Kuruluş adına onay:** Onay ekranında "Kuruluşunuz adına onay ver" kutusu işaretlenirse izin, aynı uygulamayı ("Microsoft Graph Command Line Tools") kullanan tüm kullanıcılara açılır. Gerekmedikçe işaretlemeyin.
- **Kurumun kendi uygulama kaydı:** `M365_GRAPH_CLIENT_ID` (uygulama kimliği, GUID) ve isteğe bağlı `M365_GRAPH_TENANT_ID` (kiracı GUID'i veya alan adı) ortam değişkenleri ayarlanırsa tüm Graph scriptleri bu uygulamayla bağlanır. Script parametreleri değişmez.
- **Uygulama kimliğiyle oturum (gözetimsiz çalıştırma, denenmedi):** `M365_GRAPH_CERT_THUMBPRINT` (istemci ve kiracı kimliğiyle birlikte) sertifikayla, `M365_GRAPH_MANAGED_IDENTITY=1` yönetilen kimlikle bağlanır. Yalnızca Graph scriptleri içindir; ayrıntılar [docs/permissions.md](docs/permissions.md) belgesinde. Bu yol gerçek bir kiracıda sınanmamıştır.

Diğer hizmetlerin (Exchange Online, Purview, Teams, SharePoint, Power Platform) izinleri scriptlerde yazmaz; o hizmetteki veriyi okuyabilen bir yönetici rolü gerekir. Her scriptin ne yaptığını, parametrelerini, modüllerini ve Graph izinlerini yardım metninde görebilirsiniz:

```powershell
Get-Help .\11-Get-M365MFAStatusReport.ps1 -Full
```

## Kurulum

```powershell
git clone https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts.git
cd Microsoft-365-PowerShell-Scripts
.\00-Install-M365Modules.ps1
```

Git kullanmıyorsanız depoyu ZIP olarak indirip açabilirsiniz; scriptler klasör yapısını koruduğu sürece çalışır.

ZIP olarak indirilen dosyalar Windows tarafından "internetten geldi" diye işaretlenir ve çalıştırma ilkesi bunları engelleyebilir. İçeriği gözden geçirdikten sonra yalnızca bu klasördeki dosyaların işaretini kaldırın:

```powershell
Get-ChildItem -Recurse -File | Unblock-File
```

İlke yerel scriptleri de engelliyorsa (`Restricted`), yalnızca geçerli PowerShell oturumu için şu komut yeterlidir:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
```

Bu ayar kalıcı değildir; oturum kapandığında geçerliliğini yitirir. `Bypass` kullanmayın: imza ve kaynak denetimini tamamen kapatır. İlke kurum tarafından Grup İlkesi ile belirlenmişse BT yöneticinize başvurun.

## Kullanım

Bir scriptin yardımını görüntülemek için:

```powershell
Get-Help .\01-Get-M365UserLicenseReport.ps1 -Full
```

Bir raporu çalıştırmak için:

```powershell
.\01-Get-M365UserLicenseReport.ps1
```

Script oturum açmanızı ve istenen izinlere onay vermenizi ister. Raporun kaydedileceği konum, çalışma sırasında ekranda sorulur.

Tüm rapor scriptleri aşağıdaki ortak parametreleri destekler:

| Parametre | Açıklama |
| --- | --- |
| `-OutputDirectory` | Raporun kaydedileceği klasör. Belirtilmezse konum etkileşimli olarak sorulur. |
| `-NoPrompt` | Soru sormadan doğrudan Masaüstüne kaydeder. |
| `-Disconnect` | Script sonunda açık oturumu kapatır. |

Konum sorulmadığında varsayılan hedef Masaüstüdür. Farklı bir varsayılan için `M365_REPORT_DIR` ortam değişkeni kullanılabilir. Etkileşimli menü şu seçenekleri sunar: Masaüstü, Belgeler, İndirilenler, `C:\IT-Raporlar`, NAS/UNC yolu, özel yol ve son kullanılan klasör.

Scripte özgü parametreler (filtreler, tarih aralıkları vb.) değişkenlik gösterir. Kesin liste için scriptin `param` bloğuna veya varsa `-Full` yardım çıktısına bakın.

## Rapor Çıktısı

Başarılı bir çalıştırma iki dosya üretir:

- **HTML raporu:** Tarayıcıda açılır. Özet kartları, aranabilir ve sütun başlıklarından sıralanabilir tablo, renkli durum etiketleri ve varsa notlar içerir. Açık/koyu tema desteği ve yazdırma düzeni vardır.
- **Excel (.xlsx):** Başlık satırı sabitlenmiş, otomatik filtreli ve yatay yazdırmaya ayarlanmış bir çalışma sayfası olarak kaydedilir. Sayfa adı `Rapor`'dur.

Dosya adları Türkçe karakter içermeyecek biçimde üretilir (örneğin `M365_Lisans_Raporu_2026-12-08_0444.xlsx`); böylece farklı dosya sistemlerinde ve paylaşımlarda sorun çıkmaz. Rapor içeriği UTF-8 olarak yazılır ve Türkçe karakterleri korur.

Kayıt konumu şu sırayla belirlenir: `-OutputDirectory` parametresi, `M365_REPORT_DIR` ortam değişkeni, `-NoPrompt` verilmişse Masaüstü, aksi halde etkileşimli menü. Masaüstü yolu **scripti çalıştıran hesabın** profilinden çözümlenir; OneDrive'a taşınmış Masaüstü klasörleri de desteklenir. Script "farklı kullanıcı olarak çalıştır" ile başka bir kimlikle başlatıldıysa, aynı Windows oturumundaki kullanıcının Masaüstü etkileşimli menüde ayrı bir seçenek olarak sunulur. Etkileşimsiz kullanımda bu davranış yalnızca `M365_REPORT_DIR` ya da `M365_DELIVER_TO_INTERACTIVE_USER=1` ortam değişkeniyle açıkça seçilebilir. Raporlar hassas kiracı verisi içerdiği için başka Windows oturumlarındaki kullanıcıların (RDS, konsol) profillerine hiçbir durumda yazılmaz.

Yazılamayan bir konum seçilirse uyarı verilir ve Masaüstüne dönülür. Son kullanılan klasör ve NAS yolu, scripti çalıştıran hesabın `%APPDATA%\M365Reports\ayarlar.json` dosyasında saklanır (başka kullanıcılar okuyamaz, değiştiremez). Eski sürümlerin kullandığı ortak `%ProgramData%\M365Reports\ayarlar.json` dosyası güvenlik nedeniyle artık okunmaz; menü bunu bir kez bildirir, dosyayı elle silebilirsiniz. Kurum yalnızca belirli dosya sunucularına yazılmasını istiyorsa `M365_REPORT_ALLOWED_UNC_HOSTS` ortam değişkenine sunucu adlarını virgülle ayırarak yazın (ör. `nas01,nas02.contoso.com`): listede olmayan bir `\\sunucu\paylaşım` hedefine bağlantı açılmaz, rapor Masaüstüne yazılır. Değişken ayarlanmamışsa her UNC yolu kullanılabilir. Eşlenmiş ağ sürücüleri (`Z:`) bu denetimin dışındadır.

### Raporlar hassastır

Raporlar kişisel veri ve saldırganın işine yarayacak bilgiler içerir: kullanıcı adları ve e-postaları, MFA kaydı olmayan hesaplar (11, 75), yönetici rolü sahipleri (14, 49), dış adreslere yönlendirmeler (03), uygulama sırlarının bitiş tarihleri (52), denetim kayıtları (08). Dosyalar **şifrelenmeden** yazılır. Bu nedenle:

- **Sınıflandırma:** Her HTML ve XLSX raporunun başında ve rapor bilgisinde "Gizli – İç Kullanım" etiketi bulunur; XLSX'te yazdırılan her sayfanın üst bilgisinde de görünür. Kurumunuzun etiketini `M365_REPORT_CLASSIFICATION` ortam değişkeniyle verebilirsiniz (ör. `Kurum İçi – Gizli`). Bu yalnızca görünür bir etikettir; Microsoft Purview hassasiyet etiketi uygulanmaz.
- **OneDrive uyarısı:** Masaüstü veya seçilen klasör OneDrive ile eşitleniyorsa (Bilinen Klasör Taşıma) rapor buluta ve hesabın diğer cihazlarına kopyalanır. Bu durumda konsolda ve raporun notlarında uyarı çıkar; rapor yine üretilir.
- **Geniş erişim uyarısı:** Seçilen klasördeki dosyaları Everyone, Authenticated Users, Users veya Domain Users okuyabiliyorsa konsolda ve raporun notlarında uyarı çıkar.
- **`C:\IT-Raporlar`:** Menüdeki bu seçenek klasörü ilk kez oluştururken devralmayı kapatır; yalnızca scripti çalıştıran hesap, Administrators ve SYSTEM erişebilir. (`C:\` altında varsayılan izinlerle oluşturulan bir klasördeki dosyaları makinedeki her hesap okuyabilir.) Klasör zaten varsa izinlerine dokunulmaz; geniş erişim varsa yukarıdaki uyarı çıkar.
- **Korumalı yerel klasör:** Menüdeki `[9]` seçeneği raporu `%LOCALAPPDATA%\M365Reports` altına yazar. Bu klasör yalnızca hesabın kendisine (ve yöneticilere) açıktır ve OneDrive ile eşitlenmez. Zamanlanmış görevlerde aynı yeri `-OutputDirectory "$env:LOCALAPPDATA\M365Reports"` ile verebilirsiniz.
- **Maskeleme (isteğe bağlı):** `M365_REPORT_REDACT=1` ortam değişkeni ayarlanırsa tüm raporlarda UPN/e-posta adresleri rapor içinde tutarlı takma adlarla (`kisi-0001@contoso.com`; aynı kişi aynı takma adı alır, alan adı korunur), IP adresleri kısmen (`203.0.x.x`, `2001:db8::x`) yazılır. Görünen adlar, dosya ve site adları ve rapor üst bilgisindeki çalıştıran hesap **maskelenmez**; maskeli rapor da gizli veridir. Rapor notu ve üst bilgisi maskelemenin açık olduğunu belirtir. Varsayılan: kapalı.
- **Eski rapor temizliği (isteğe bağlı):** `M365_REPORT_RETENTION_DAYS=N` (1–3650) ayarlanırsa rapor yazıldıktan sonra aynı klasörde **aynı rapor adını** ve zaman damgasını taşıyan (ör. `M365_Denetim_Gunlugu_2026-01-05_0930.html`), adı ve değiştirilme tarihi N günden eski dosyalar listelenir. Yalnızca etkileşimli çalışmada ve onayınızla (Enter = Hayır) Geri Dönüşüm Kutusu'na taşınır; kalıcı silme yoktur. `-NoPrompt` / zamanlanmış görevde, ağ paylaşımında veya çıkarılabilir sürücüde yalnızca uyarı yazılır, hiçbir dosya silinmez. Alt klasörlere ve başka raporların dosyalarına dokunulmaz.
- **Ham denetim verisi:** 08, 21 ve 25 denetim kaydının ham JSON'unu (`AuditData`) rapora yazmaz; yalnızca tabloda görünen alanlar (IP ve istemci bilgisi dahil) yazılır.

Varsayılan kayıt yeri bilerek değiştirilmedi (Masaüstü): mevcut otomasyonlar ve alışkanlıklar kırılmasın diye. Raporları paylaşmadan önce gerçekten gerekli olup olmadığını değerlendirin ve işiniz bitince silin.

## Script Dizini

Depoda `00`–`75` arası numaralandırılmış 76 script bulunur. Tablodaki durum bilgileri bu projenin mevcut halini yansıtır; özgün projedeki eski sınıflandırma (Functional/Partial/Placeholder) kullanılmamıştır.

**Durum değerleri:**

- **Yardımcı:** Modül kurulumu gibi destek işlevi gören script.
- **Hazır (mock):** Ortak HTML/Excel katmanına bağlıdır ve sahte veriyle uçtan uca çalıştırılmıştır. Canlı kiracı doğrulaması beklemektedir.
- **App-only gerekir:** Yalnızca uygulama (sertifika) izniyle çalışan Graph API'sini kullanır; önce app-only `Connect-MgGraph` oturumu açılmalıdır.
- **Devre dışı:** Kullandığı API doğrulanamadığı için varsayılan olarak çalışmaz. Bkz. [Bilinen Sorunlar](#bilinen-sorunlar).

Beta uç noktaları, ek lisans veya özel izin gerektiren scriptlerin gerçek kiracıda ayrıca denenmesi gerekir. Bu kapsamda özellikle `10` (CallRecords), `47` ve `71` (alerts_v2), `49` (PIM), `58` (yerel ağ testi), `59` (Backup) ile `67` (attackSimulation) öne çıkar. Faz 4.4'ten sonra yalnızca `55` (devre dışı) beta uç noktası kullanır; diğerleri Graph v1.0'dadır.

### Kanıt düzeyi

Hiçbir script gerçek kiracıda çalıştırılmadı. Aşağıdaki tablo, raporların okuduğu alan adlarının neyle karşılaştırıldığını gösterir; izinleri, veri hacmini ve alanların içeriğini kanıtlamaz.

| Kanıt | Scriptler |
| --- | --- |
| **Gerçek örnek çıktı** | `16`, `27` (ilke ve kurallar; `-IncludeIncidents` hariç) |
| **Kısmen gerçek örnek çıktı** (kalanı belge veya modül türü) | `03` (kabul edilen alan adları), `19` (dış erişim ayarı), `26` (Safe Links, Safe Attachments ve Anti-Phish ilkeleri), `61` (giden spam ve kuruluş ayarı hariç), `74` (toplantı ilkeleri) |
| **Yüklü modülün türleri ve Microsoft Learn** | `01`, `02`, `05`, `10`, `11`, `12`, `13`, `14`, `15`, `18`, `22`, `28`, `29`, `30`, `32`, `33`, `34`, `40`, `41`, `42`, `43`, `44`, `45`, `47`, `49`, `50`, `51`, `52`, `53`, `54`, `56`, `57`, `59`, `60`, `62`, `63`, `64`, `67`, `68`, `69`, `70`, `71`, `72`, `75` |
| **Yalnızca Microsoft Learn** | `04`, `06`, `07`, `08`, `09`, `17`, `20`, `21`, `23`, `24`, `25`, `31`, `35`, `36`, `37`, `38`, `39`, `46`, `48`, `65`, `66`, `73` |
| **Doğrulanamadı** | `55` (varsayılan olarak devre dışı) |

`00` ve `58` Microsoft 365 verisi okumadığı için tabloda yoktur. Gerçek örnek çıktı, CISA'nın [ScubaGear](https://github.com/cisagov/ScubaGear) projesinin (CC0-1.0) yayımladığı örnek dışa aktarımdır; depoda yalnızca alan adları tutulur (`tests/Static/field-reference.psd1`) ve testler raporlarla sahte veriyi bunlarla karşılaştırır.

### Script tablosu

| Script | Açıklama | Bağlantı | Durum |
| --- | --- | --- | --- |
| 00-Install-M365Modules | Gerekli PowerShell modüllerini kurar | - (modül kurucu) | Yardımcı |
| 01-Get-M365UserLicenseReport | Kullanıcı lisans atama ve kullanım raporu | Microsoft Graph | Hazır (mock) |
| 02-Get-M365InactiveUsersReport | Pasif kullanıcılar raporu | Microsoft Graph | Hazır (mock) |
| 03-Get-M365ExternalForwardingReport | Harici posta yönlendirme raporu | Exchange Online | Hazır (mock) |
| 04-Get-M365MailboxSizeReport | Posta kutusu boyut raporu | Exchange Online | Hazır (mock) |
| 05-Get-M365GroupMembershipsReport | Grup üyelikleri raporu | Microsoft Graph | Hazır (mock) |
| 06-Get-M365OneDriveUsageReport | OneDrive kullanım ve depolama raporu | SharePoint Online + Microsoft Graph | Hazır (mock) |
| 07-Get-M365SharePointExternalSharingReport | SharePoint harici paylaşım raporu | SharePoint Online | Hazır (mock) |
| 08-Search-M365UnifiedAuditLog | Birleşik denetim günlüğü araması | Exchange Online | Hazır (mock) |
| 09-Get-M365RoomMailboxUsageReport | Toplantı odası posta kutusu kullanım raporu | Exchange Online | Hazır (mock) |
| 10-Get-M365TeamsMeetingAttendanceReport | Teams toplantı katılım raporu | Microsoft Graph (CallRecords, v1.0) | App-only gerekir |
| 11-Get-M365MFAStatusReport | MFA durum raporu | Microsoft Graph | Hazır (mock) |
| 12-Get-M365RiskySignInsReport | Riskli oturum açmalar raporu (Entra ID oturum açma günlüğü; risk ayrıntıları için P2) | Microsoft Graph (v1.0) | Hazır (mock) |
| 13-Get-M365GuestUsersAuditReport | Konuk kullanıcı denetim raporu | Microsoft Graph | Hazır (mock) |
| 14-Get-M365PrivilegedRoleAssignmentsReport | Ayrıcalıklı rol atamaları raporu | Microsoft Graph | Hazır (mock) |
| 15-Get-M365ConditionalAccessPoliciesReport | Koşullu erişim ilkeleri raporu | Microsoft Graph | Hazır (mock) |
| 16-Get-M365MailFlowRulesReport | Posta akışı (taşıma) kuralları raporu | Exchange Online | Hazır (mock) |
| 17-Get-M365SpamMalwareReport | Spam ve kötü amaçlı yazılım tespit raporu | Exchange Online | Hazır (mock) |
| 18-Get-M365TeamsLifecycleReport | Teams yaşam döngüsü raporu | Microsoft Teams | Hazır (mock) |
| 19-Get-M365TeamsExternalAccessReport | Teams harici erişim raporu | Microsoft Teams | Hazır (mock) |
| 20-Get-M365SharePointInactiveSitesReport | Hareketsiz SharePoint siteleri raporu | SharePoint Online | Hazır (mock) |
| 21-Audit-M365LicenseAssignmentChanges | Lisans atama değişiklikleri denetimi | Exchange Online | Hazır (mock) |
| 22-Get-M365UnusedLicensesReport | Kullanılmayan lisanslar raporu | Microsoft Graph | Hazır (mock) |
| 23-Get-M365MailboxPermissionsReport | Posta kutusu izinleri raporu | Exchange Online | Hazır (mock) |
| 24-Audit-M365FileDeletionReport | Dosya silme denetim raporu | Exchange Online | Hazır (mock) |
| 25-Audit-M365AdminActivityReport | Yönetici etkinlikleri denetim raporu | Exchange Online | Hazır (mock) |
| 26-Get-M365DefenderThreatProtectionReport | Defender tehdit koruması raporu | Exchange Online | Hazır (mock) |
| 27-Get-M365DLPPolicyReport | Veri kaybı önleme (DLP) ilkesi raporu | Güvenlik ve Uyumluluk (IPPS) | Hazır (mock) |
| 28-Get-PowerPlatformEnvironmentReport | Power Platform ortam raporu | Power Platform | Hazır (mock) |
| 29-Get-PowerAutomateFlowsInventory | Power Automate akış envanteri | Power Platform | Hazır (mock) |
| 30-Get-PowerAppsUsageReport | Power Apps kullanım raporu | Power Platform | Hazır (mock) |
| 31-Get-PowerBIWorkspaceReport | Power BI çalışma alanı raporu | Power BI | Hazır (mock) |
| 32-Get-IntuneDeviceComplianceReport | Intune cihaz uyumluluk raporu | Microsoft Graph (DeviceManagement) | Hazır (mock) |
| 33-Get-IntuneAppProtectionPoliciesReport | Intune uygulama koruma ilkeleri raporu | Microsoft Graph REST (DeviceAppManagement) | Hazır (mock) |
| 34-Get-AzureADConditionalAccessSignInLogs | Entra ID Koşullu Erişim giriş günlükleri | Microsoft Graph | Hazır (mock) |
| 35-Get-M365RetentionPoliciesReport | Saklama ilkeleri raporu | Güvenlik ve Uyumluluk (IPPS) | Hazır (mock) |
| 36-Get-M365eDiscoveryCasesReport | eDiscovery davaları raporu | Güvenlik ve Uyumluluk (IPPS) | Hazır (mock) |
| 37-Get-M365SensitivityLabelsReport | Hassasiyet etiketleri raporu | Güvenlik ve Uyumluluk (IPPS) | Hazır (mock) |
| 38-Get-ExchangeAdvancedMessageTrace | Gelişmiş ileti izleme raporu | Exchange Online | Hazır (mock) |
| 39-Get-ExchangeJournalingArchivingReport | Günlükleme ve arşivleme raporu | Exchange Online | Hazır (mock) |
| 40-Get-AzureADB2BCollaborationReport | Entra ID B2B işbirliği raporu | Microsoft Graph | Hazır (mock) |
| 41-Get-AzureADIdentityProtectionReport | Entra ID Identity Protection raporu | Microsoft Graph | Hazır (mock) |
| 42-Get-TeamsChannelAnalyticsReport | Teams kanal analizi raporu | Microsoft Teams | Hazır (mock) |
| 43-Get-TeamsVoiceCallingReport | Teams sesli arama raporu | Microsoft Teams (Get-CsOnlineUser) | Hazır (mock) |
| 44-Get-IntuneConfigurationProfilesReport | Intune yapılandırma profilleri raporu | Microsoft Graph (DeviceManagement) | Hazır (mock) |
| 45-Get-MobileDeviceManagementReport | Mobil cihaz yönetimi (MDM) raporu | Microsoft Graph (DeviceManagement) | Hazır (mock) |
| 46-Get-CommunicationComplianceReport | İletişim uyumluluğu raporu | Güvenlik ve Uyumluluk (IPPS) | Hazır (mock) |
| 47-Get-InsiderRiskManagementReport | Insider Risk Management uyarı raporu | Microsoft Graph (Security, alerts_v2) | Hazır (mock) |
| 48-Get-InformationBarriersReport | Bilgi engelleri raporu | Güvenlik ve Uyumluluk (IPPS) | Hazır (mock) |
| 49-Get-AzureADPIMReport | Entra ID PIM rol atamaları raporu | Microsoft Graph (roleManagement) | Hazır (mock) |
| 50-Get-MicrosoftSecureScoreReport | Microsoft Secure Score raporu | Microsoft Graph | Hazır (mock) |
| 51-Get-DefenderEndpointDeviceReport | Defender for Endpoint cihaz raporu | Microsoft Graph | Hazır (mock) |
| 52-Get-AzureADAppRegistrationsReport | Entra ID uygulama kayıtları raporu | Microsoft Graph | Hazır (mock) |
| 53-Get-ServiceHealthIncidentsReport | Hizmet durumu olayları raporu | Microsoft Graph | Hazır (mock) |
| 54-Get-HybridIdentityADConnectReport | Hibrit kimlik / Entra ID Connect raporu | Microsoft Graph | Hazır (mock) |
| 55-Get-ComplianceManagerAssessmentsReport | Compliance Manager değerlendirmeleri raporu | Microsoft Graph (beta, doğrulanamadı) | Devre dışı |
| 56-Get-VivaInsightsAdoptionReport | Viva Insights benimseme raporu (kullanım raporlarından; kişi bazlı iyilik tahmini yok) | Microsoft Graph | Hazır (mock) |
| 57-Get-M365UsageAnalyticsReport | M365 kullanım analitiği raporu | Microsoft Graph | Hazır (mock) |
| 58-Get-NetworkConnectivityReport | Ağ bağlantısı raporu | Yerel ağ (DNS + TCP) | Hazır (mock) |
| 59-Get-BackupPoliciesReport | Yedekleme ilkeleri raporu | Microsoft Graph | Hazır (mock) |
| 60-Get-ServicePrincipalPermissionsReport | Servis sorumlusu izinleri raporu | Microsoft Graph | Hazır (mock) |
| 61-Get-EOPAdvancedConfigReport | Exchange Online Protection gelişmiş yapılandırma raporu | Exchange Online | Hazır (mock) |
| 62-Get-PowerPlatformDLPPoliciesReport | Power Platform DLP ilkeleri raporu | Power Platform | Hazır (mock) |
| 63-Get-AzureADAccessReviewsReport | Entra ID erişim gözden geçirmeleri raporu | Microsoft Graph | Hazır (mock) |
| 64-Get-TeamsAppPermissionsReport | Teams uygulama izinleri raporu | Microsoft Teams (Get-TeamsApp) | Hazır (mock) |
| 65-Get-SharePointSiteCollectionsReport | SharePoint site koleksiyonları raporu | SharePoint Online | Hazır (mock) |
| 66-Get-ExchangeMailboxDatabasesReport | Exchange posta kutusu dağılımı raporu | Exchange Online | Hazır (mock) |
| 67-Get-DefenderAttackSimulationReport | Defender saldırı simülasyonu raporu | Microsoft Graph | Hazır (mock) |
| 68-Get-AzureADEntitlementManagementReport | Entra ID erişim paketleri raporu | Microsoft Graph | Hazır (mock) |
| 69-Get-M365GroupsExpirationReport | M365 grup süre sonu raporu | Microsoft Graph | Hazır (mock) |
| 70-Get-IntuneAppInventoryReport | Intune uygulama envanteri | Microsoft Graph REST (DeviceAppManagement) | Hazır (mock) |
| 71-Get-CloudAppSecurityReport | Defender for Cloud Apps uyarı raporu | Microsoft Graph (Security, alerts_v2) | Hazır (mock) |
| 72-Get-M365LicenseUsageTrendsReport | Lisans kullanım trendleri raporu | Microsoft Graph | Hazır (mock) |
| 73-Get-SharePointHubSitesReport | SharePoint hub siteleri raporu | SharePoint Online | Hazır (mock) |
| 74-Get-TeamsPoliciesInventoryReport | Teams ilkeleri envanteri | Microsoft Teams | Hazır (mock) |
| 75-Get-AzureADAuthenticationMethodsReport | Entra ID kimlik doğrulama yöntemleri raporu | Microsoft Graph (Reports) | Hazır (mock) |

Script bazlı daha ayrıntılı durum ve bağlantı bilgisi [HANDOVER.md](HANDOVER.md) içinde tutulur.

## Depo Yapısı

Scriptler doğru sıralanmaları için kökte `00`–`75` arası numaralandırılmıştır; tek haneli numaralar `01`–`09` biçiminde sıfırla doldurulmuştur. Numaralandırma ilgili alanları kabaca gruplar: kimlik ve lisanslama, Exchange, Teams, Intune, Defender, Purview/Uyumluluk ve Power Platform.

```text
.
├── 00-Install-M365Modules.ps1
├── 01-...ps1  ...  75-...ps1
├── _Common/
│   ├── M365-ReportOutput.ps1   # İnce yükleyici (kod src/ altında)
│   └── dev/
│       ├── mocks.ps1
│       ├── parse-check.ps1
│       ├── smoke-test.ps1
│       └── patch_helper.py
├── src/M365Reports/            # PowerShell modülü (ön sürüm)
│   ├── M365Reports.psd1  .psm1
│   ├── requirements.psd1       # Gerekli modüller ve sabit sürümleri
│   ├── README.md               # Modül belgesi (pakete girer)
│   ├── reports.json            # Rapor kataloğu: script, fonksiyon, modül, izin
│   ├── Core/                   # Bağlantı, okuma, HTML/XLSX üretimi
│   └── Collectors/             # Nesne döndüren veri toplama fonksiyonları
├── tests/                      # Pester 5.5+ testleri (gerçek kiracıya bağlanmaz)
│   ├── Invoke-Tests.ps1
│   ├── TestHelpers.psm1
│   ├── Unit/  Contract/  Static/
├── .github/                    # CI (Windows, PS 5.1 + 7), issue ve PR şablonları
├── PSScriptAnalyzerSettings.psd1
├── docs/
│   ├── permissions.md          # Graph izin matrisi
│   └── compatibility.md        # PowerShell 5.1 / 7 uyumluluğu
├── CHANGELOG.md
├── CONTRIBUTING.md             # Katkı rehberi
├── HANDOVER.md
├── README.md
├── SECURITY.md                 # Güvenlik açığı bildirme politikası
└── LICENSE
```

**Modül olarak kullanım (ön sürüm).** 55 dışındaki bütün raporların veri toplama kısmı `src/M365Reports` modülündedir. 55'in uç noktası doğrulanamadığı için modüle alınmadı. Numaralı scriptler aynı parametrelerle çalışmaya devam eder. Fonksiyonlar dosya yazmak yerine nesne döndürür: `Rows` (satırlar), `Summary` (sayılar), `Notes` ve `ReadErrors` (okunamayan kaynaklar; boş değilse `Rows` eksiktir).

```powershell
Import-Module .\src\M365Reports\M365Reports.psd1
Connect-M365GraphService -Scopes 'User.Read.All','AuditLog.Read.All','Directory.Read.All'
$konuklar = Get-M365GuestUser -InactiveDays 180 -InactiveOnly
$konuklar.Rows | Select-Object UserPrincipalName, DaysSinceSignIn
```

Hangi raporun hangi fonksiyonu, bağlantı komutunu, modülü ve Graph iznini kullandığı [reports.json](src/M365Reports/reports.json) dosyasındadır. Modül ve izin listeleri, yalnızca isteğe bağlı anahtarların gerektirdiklerini de içerir.

`_Common/dev` altındaki araçlar geliştirme içindir: `mocks.ps1` sahte Graph/Exchange cmdlet'lerini tanımlar, `parse-check.ps1` tüm scriptlerin sözdizimini denetler, `smoke-test.ps1` ortak katmanı sınar. Üretim kullanımı için gerekli değildirler.

### Testler

Testler [Pester](https://pester.dev) 5.5 veya üstünü gerektirir ve **gerçek bir kiracıya bağlanmaz**. Contract testleri her scripti ayrı bir süreçte, `_Common/dev/mocks.ps1` içindeki sahte cmdlet'lerle çalıştırır.

```powershell
Install-Module Pester -MinimumVersion 5.5.0 -Scope CurrentUser -Force -SkipPublisherCheck
.\tests\Invoke-Tests.ps1                 # tümü
.\tests\Invoke-Tests.ps1 -Tag Unit       # yalnızca ortak katman (hızlı)
.\tests\Invoke-Tests.ps1 -ExcludeTag Sweep
```

| Etiket | Kapsam |
|---|---|
| `Unit` | Ortak çıktı katmanı: özellik okuma, hücre dönüşümü, çıktı hedefi, HTML kaçışı, XLSX |
| `Contract` | Faz 1 davranışları (12, 10, 55, 56, 11, 03) ve tüm scriptlerin mock taraması (`Sweep`) |
| `Static` | Sözdizimi, UTF-8 BOM, `CmdletBinding` + `StrictMode`, PSScriptAnalyzer `Error` düzeyi |

### Çıkış kodları ve hata yönetimi

| Kod | Anlamı |
|---|---|
| `0` | Rapor üretildi |
| `1` | Hata (bağlantı, izin, modül, geçersiz parametre) veya bilerek durma (ör. 10 delegated oturumda, 55 `-Experimental` olmadan) |

Scriptler hata durumunda varsayılan olarak `exit 1` ile çıkar. Görev Zamanlayıcı veya `powershell -File` ile çalıştıran otomasyonlar çıkış kodunu kontrol edebilir; başka bir scriptten `& .\NN-....ps1` ile çağıranlar `$LASTEXITCODE` değerine bakabilir.

Veri okunamadığı için rapor hiç oluşmadıysa çıkış kodu yine `1`'dir. Rapor oluştu ama bazı kaynaklar okunamadıysa kod `0`'dır; eksikler raporda "Okunamayan kaynak" kartında ve notlarda yazar. Raporlardaki saatler, scripti çalıştıran bilgisayarın yerel saatidir (üst bilgideki "Saat dilimi" satırı).

Hatayı `try/catch` ile yakalamak isteyen çağıranlar `M365_THROW_ON_ERROR` ortam değişkenini kullanabilir. Bu durumda script `exit` yerine istisna fırlatır; özgün hata `InnerException` içinde, çıkış kodu `Exception.Data['M365ExitCode']` içinde bulunur:

```powershell
$env:M365_THROW_ON_ERROR = '1'
try { & .\12-Get-M365RiskySignInsReport.ps1 -NoPrompt }
catch { Write-Warning "Rapor alınamadı: $($_.Exception.Message)" }
```

## Bilinen Sınırlamalar

- **Canlı kiracı doğrulaması:** Scriptler yalnızca sahte veriyle test edilmiştir. Gerçek kiracıda izin, lisans ve beta API davranışları doğrulanmalıdır.
- **Masaüstü senaryoları:** Normal kullanıcı senaryosu Windows PowerShell 5.1 üzerinde doğrulanmıştır. "Yönetici olarak çalıştır", "farklı kullanıcı olarak çalıştır", OneDrive'a taşınmış Masaüstü ve Entra ID'ye katılmış cihaz senaryoları elle denenmelidir.
- **NAS/UNC:** Kimlik doğrulaması gerektiren paylaşımlar için kimlik bilgisi desteği (`net use`) henüz yoktur.
- **Modül kurulumu:** `00` ve `M365_AUTO_INSTALL_MODULES=1` yolu gerçek PowerShell Galerisi'ne karşı denenmemiştir; internet erişimi ve uygun yürütme ilkeleri gerekir. Komut adı başka bir modülle çakışırsa kurulum bilerek hatayla durur (`-AllowClobber` kullanılmaz).
- **PowerShell 7:** Hangi raporun hangi sürümde çalıştığı Microsoft belgelerine göre yazılmıştır, denenmemiştir ([docs/compatibility.md](docs/compatibility.md)).
- **Kod imzalama:** Scriptler henüz dijital olarak imzalı değildir; `AllSigned` yürütme ilkesinde çalışmaz. İmzalama için sertifika gerekir (planlanıyor).
- **Üretim kullanımı:** Her scripti üretim dışı bir kiracıda test etmeden üretimde kullanmayın.

## Bilinen Sorunlar

Proje **ön sürüm (v0.x)** aşamasındadır. Script başlıklarındaki eski "Version 2.0 - Production Ready" ifadesi kaldırılmıştır: scriptler yalnızca sahte veriyle çalışan otomatik testlerle ([Testler](#testler)) denetlenmektedir; hiçbiri henüz canlı bir kiracıda doğrulanmamıştır.

**Düzeltilenler (Faz 1):**

| Script | Sorun | Durum |
|---|---|---|
| 12 | Graph SDK'da bulunmayan `Get-MgRiskySignIn` cmdlet'ini çağırıyordu. | `Get-MgAuditLogSignIn` (v1.0, yalnızca `AuditLog.Read.All`) ile yeniden yazıldı. Entra ID P2 yoksa risk alanları `hidden` döner; script artık "riskli giriş yok" demek yerine açık hata verir. |
| 10 | `callRecords` API'si yalnızca **uygulama (app-only)** izniyle çalışır; delegated oturumla her zaman başarısız olur. | Kullanıcı oturumunda açık bir hata ve bağlanma talimatı verir. App-only oturumda v1.0 uç noktasını kullanır; kayıtların 30 gün tutulduğunu dikkate alır. |
| 55 | Kullandığı beta uç noktası ve `ComplianceManager.Read.All` izni Graph belgelerinde ve SDK'da doğrulanamadı. | **Varsayılan olarak devre dışı.** Desteklenmeyen deneme için `-Experimental`. |
| 03 | Harici alan adı denetimi `-notlike "*alanadi"` ile yapılıyordu: `x@kotucontoso.com` iç sayılıyordu. Kural okuma hataları sessizce yutuluyordu. | Alan adı tam eşleşmeyle ve kabul edilen alan adlarına (`Get-AcceptedDomain`) göre karşılaştırılıyor. Posta kişisi / `[EX:]` hedefleri gerçek adrese çözülüyor. Kuralları okunamayan kutular raporda `Unknown` olarak görünüyor. |
| 56 | Her çalışan için bilimsel dayanağı olmayan tahmini "iyilik puanı / tükenmişlik riski" üretiyordu. | Kişi bazlı tahminler kaldırıldı (KVKK/GDPR). `-IncludeWellbeingMetrics` yalnızca uyarı verir. |
| Ortak katman | Rapor, başka bir Windows oturumundaki kullanıcının Masaüstüne yazılabiliyordu. | Varsayılan hedef artık scripti çalıştıran hesap. Ayrıntı: [Rapor Çıktısı](#rapor-çıktısı). |
| 11 | `Set-StrictMode` eksikti. | Eklendi. |

**Düzeltilenler (Faz 3):**

| Script | Sorun | Durum |
|---|---|---|
| 04, 05, 08, 11, 14, 15, 17, 21, 24, 25, 26 | Hata yolları (geçersiz tarih aralığı, okunamayan kayıtlar) çıplak `exit` ile bitiyordu: zamanlayıcıya **başarılı (0)** dönüyordu. | Artık `1` döner. |
| 11 | MFA yöntemleri okunamayan kullanıcı "MFA kayıtsız" sayılıyordu. | Durumu `Unknown`; özet kartında "MFA durumu okunamadı". |
| 07 | Harici kullanıcı listesi okunamayan site raporda hiç görünmüyordu ("harici paylaşım yok" izlenimi). | Site `Okunamadı` / `Unknown` satırı olarak görünür. |
| 26 | Defender ilkeleri veya denetim günlüğü okunamazsa "ilke/algılama yok" izlenimi veriyordu. | Okunamayan kaynaklar raporda listelenir; hiçbir veri okunamazsa script hata ile durur. |
| Ortak katman | Okunamayan kaynaklar rapora yansımıyordu. | `Invoke-M365Read` / `Add-M365ReadError`: rapora "Okunamayan kaynak" kartı ve notları eklenir; aynı kaynaktaki tekrarlar tek satırda sayılır. |
| 05, 06, 09, 13, 18, 19, 27–31, 35–37, 39–42, 44, 51, 52, 54, 57, 61, 69, 74 | 56 veri okuması `-ErrorAction SilentlyContinue` ile hatayı yutuyordu. | `Invoke-M365Read` ile okunuyor; hata raporda görünür. |

**Düzeltilenler (Faz 4):**

| Script | Sorun | Durum |
|---|---|---|
| 01 | `-LicenseSkuId` ile SKU GUID'i verilince rapor boş çıkıyordu. | GUID veya `SkuPartNumber` kabul edilir. |
| 01, 02, 04, 11, 14, 22 | Tek SKU, tek posta kutusu, tek kullanıcı veya tek rol döndüğünde script `StrictMode` hatasıyla duruyordu (14'te `-RoleName` / `-GlobalAdminsOnly`). | Düzeltildi. |
| 11 | `-UnregisteredOnly` ile özet kartları ve MFA oranı yalnızca filtrelenmiş satırlardan hesaplanıyordu. | Özet tüm incelenen kullanıcıları kapsar; tablodaki satır sayısı notta yazar. |
| 14 | `-IncludePIMEligible` yok sayılıyordu; PIM ile uygun (eligible) yöneticiler görünmüyordu. | Uygun atamalar `Eligible (PIM)` satırı olarak eklenir (kapsam ve bitiş tarihiyle). Ek izin gerekmez. |
| 34 | Tarih filtresi yerel saati UTC diye gönderiyordu (Türkiye'de 3 saat kayma). | UTC'ye çevrilerek gönderilir. |
| 51 | Risk düzeyi Defender'dan değil uyumluluk durumundan uyduruluyordu ("uyumlu" cihaz = düşük risk). | Intune `partnerReportedThreatState` okunur; veri yoksa `None` (veri yok) yazar. |
| 60 | Microsoft dışındaki her uygulama "Kurum" uygulaması sayılıyordu. | Microsoft / Kurum / Üçüncü taraf / Bilinmiyor olarak sınıflandırılır. |
| 69 | Süre sonu ilkesi yanlış kaynaktan okunuyor, süre sonu tarihi oluşturma tarihinden hesaplanıyordu. | `groupLifecyclePolicies` ve grubun kendi `expirationDateTime` değeri kullanılır. |

**Düzeltilenler (Faz 4, sayfalama):**

| Script | Sorun | Durum |
|---|---|---|
| 07 | Site başına en fazla 50 harici kullanıcı listeleniyordu. | 50'lik sayfalarla tamamı alınır. |
| 17 | Karantinada ilk 1.000 ileti listeleniyordu. | Sayfa sayfa tamamı alınır (en fazla 1.000 × 1.000; aşılırsa rapor "eksik sonuç" der). |
| 38 | Kullanımdan kalkan `Get-MessageTrace` ile ilk 5.000 ileti; 10 günden uzun aralıkta rapor yerine kiracıda **geçmiş arama işi başlatılıyordu**. | `Get-MessageTraceV2`: 90 güne kadar 10 günlük pencerelerle tüm kayıtlar; `-MaxResults` (varsayılan 50.000) aşılırsa rapor "eksik sonuç" der. Zaman damgaları UTC. Kiracıda iş oluşturulmaz. |
| 08, 21, 24, 25, 26 | Denetim günlüğü ilk sayfayla sınırlıydı (21, 24, 25, 26) veya 50.000 sınırı sessizdi (08). | Ortak sayfalama; sınıra ulaşılırsa rapor "eksik sonuç" der. |

**Düzeltilenler (Faz 4, denetim işlem adları):**

| Script | Sorun | Durum |
|---|---|---|
| 21 | Denetim günlüğünde Msol cmdlet adları aranıyordu; gerçek işlem adlarıyla eşleşmediği için rapor büyük olasılıkla hep boştu. | `Change user license.`, `Set license properties.`, `Add member to role.`, `Remove member from role.` aranır. |
| 24 | İşlem adları virgüllü tek dize olarak gönderiliyordu; `-SiteUrl` site GUID'i bekleyen bir alana veriliyordu. Geri dönüşüm kutusu aşamaları aranmıyordu. | Dört dosya silme işlemi aranır; `-SiteUrl` site adresiyle (`<site>/*`) filtreler. |
| 26 | Denetim günlüğünde var olmayan `AdvancedThreatProtection` işlemi aranıyordu; algılamalar büyük olasılıkla hiç görünmüyordu. `-RecipientAddress` alıcıya değil işlemi yapan kullanıcıya uygulanıyordu. | Defender kayıt türleri (`ThreatIntelligence`, `ThreatIntelligenceUrl`, `ThreatIntelligenceAtpContent`) okunur; alıcı, gönderen, URL, karar ve eylem şemadaki alanlardan gelir. `-RecipientAddress` alıcılara uygulanır. |

**Düzeltilenler (Faz 4, API geçişleri):**

| Script | Sorun | Durum |
|---|---|---|
| 10 | Düzenleyici ve katılımcılar kullanımdan kalkan `organizer` / `participants` alanlarından okunuyordu; bu alanlar 30 Haziran 2026'dan beri veri döndürmüyor (katılımcı sayısı 0, düzenleyici boş). | `organizer_v2` ve kayıt başına `participants_v2` okunur. Katılımcıları okunamayan kayıt 0 değil boş görünür, okuma hatası raporda listelenir. Microsoft'un `participants_v2` için bildirdiği "eksik katılımcı" sorunu nedeniyle sayılar alt sınırdır. |
| 47 | Insider risk uyarıları beta uçtan, ad tahminiyle ("Insider" / "Purview") ayıklanıyordu; v1.0 bu tespit kaynağını özel başlık olmadan `unknownFutureValue` döndürür. | v1.0 `alerts_v2`, `detectionSource = microsoftInsiderRiskManagement` ve `Prefer: include-unknown-enum-members`. İzin yalnızca `SecurityAlert.Read.All`. |
| 71 | Beta uç; uyarılar ad tahminiyle ayıklanıyordu. | v1.0, sunucu tarafında `serviceSource eq 'microsoftDefenderForCloudApps'`. İzin yalnızca `SecurityAlert.Read.All`. |
| 47, 71 | `-AlertStatus dismissed` Graph'ta olmayan bir durum. | Parametre kabul edilir, boş sonuç uyarısı verilir (değerler: new, inProgress, resolved). |
| 49 | Asıl (principal) adı, UPN ve türü `$expand` olmadan okunuyordu (v1.0 bu ilişkiyi `$expand` olmadan döndürmez); `status` alanı bu kaynakta yok. | v1.0 + `$expand=principal`. "Durum" yerine "Aktif atama türü" (`Assigned` / `Activated`). |
| 59 | Beta, iş yükü başına ayrı uçlar; saklama süresi v1.0 şemasında olmayan `retentionPeriod` alanından okunuyordu. İstenen izin (`BackupRestore.Read.All`) v1.0 belgesinde geçmiyor. | v1.0 `protectionPolicies` (iş yükü `@odata.type`'tan), saklama `retentionSettings`'ten. İzin `BackupRestore-Configuration.Read.All`. `activeWithErrors` durumu ayrıca sayılır; `-EnabledOnly` bu ilkeleri de tutar. |
| 63 | Beta; açıklama v1.0'da olmayan `description` alanından, örnek sayısı liste yanıtında olmayan `instances`'tan okunuyordu (hep 0). | v1.0; açıklama `descriptionForAdmins`. "Örnek sayısı" sütunu kaldırıldı. |
| 67 | Beta; oluşturan `createdBy.user.displayName` yolundan okunuyordu (v1.0'da `emailIdentity`, hep boş). `-Status cancelled` v1.0'daki `canceled` ile eşleşmiyordu. | v1.0; oluşturan `createdBy.displayName` / `email`. `-Status cancelled` ve `canceled` ikisi de çalışır. |
| 68 | Beta; v1.0'da olmayan `catalogId` okunuyordu. | v1.0 + `$expand=catalog`; katalog adı ve kimliği. |
| 08 | Başlangıç tarihi sessizce 90 güne kırpılıyordu; Audit (Standard) 180 gün, Audit (Premium) 1 yıl ve üzeri saklar. | Tarih kırpılmaz; 180 günden eski aralıkta uyarı ve rapor notu. |

**Düzeltilenler (Faz 4, kullanılmayan parametreler):**

Hiçbir parametre kaldırılmadı; mevcut otomasyonlar çalışmaya devam eder. Etkisiz bir parametre verilirse konsolda uyarı çıkar ve raporun notlarında "Etkisiz parametre" satırı görünür.

| Script | Parametre | Durum |
|---|---|---|
| 09 | `-Location`, `-MinimumCapacity` | Uygulandı: oda konumu (şehir veya bina; `*` joker) ve en az kapasite `Get-Place` verisine göre filtrelenir. Konum bilgisi okunamayan oda filtrede elenir; okuma hatası raporda görünür. |
| 09 | `-ReportDays` | Etkisiz: rapor rezervasyon geçmişi okumaz. |
| 11 | `-PrivilegedUsersOnly` | Uygulandı: yalnızca etkin Entra dizin rolü ataması olan kullanıcılar (doğrudan veya rol atanmış grup üzerinden). PIM uygun (eligible) atamalar dahil değildir. Ek izin gerekmez (`Directory.Read.All`). Rol atamaları okunamazsa script filtresiz rapor üretmek yerine 1 ile durur. |
| 18 | `-InactiveDays` | Etkisiz: rapor ekip etkinlik verisi okumaz (önceden de hiçbir etkisi yoktu). |
| 55 | `-Status`, `-DetailedOutput` | Etkisiz: rapor değerlendirme listesi değil, tek bir uyumluluk puanı okur. |
| 56 | `-DetailedAnalytics`, `-TopUsers` | Etkisiz: kişi sıralaması gizlilik nedeniyle üretilmez. |
| 57 | `-DetailedBreakdown` | Etkisiz: ek kırılım üretilmez. |

**Faz 4, kimlik doğrulama kayıt raporu:**

| Script | Değişiklik | Durum |
|---|---|---|
| 11 | Yeni `-UseRegistrationReport` anahtarı (isteğe bağlı) | Kullanıcı başına yöntem okumak yerine tek toplu `userRegistrationDetails` raporu okunur. İzin `UserAuthenticationMethod.Read.All` yerine `AuditLog.Read.All` (Reports Reader rolü yeter). Sınırlar: rapor 36 saate kadar gecikmeli; devre dışı ve geçici silinmiş hesaplar raporda yoktur (bu kullanıcılar `Unknown` görünür); yöntem başına sayılar boştur. Rapor okunamazsa script 1 ile durur, kullanıcı başına okumaya sessizce dönmez. Varsayılan davranış değişmedi. |
| 75 | Sonuçlar döngüde `+=` ile biriktiriliyordu (büyük kiracıda yavaş). | Tek geçişte toplanır. Rapor notları 36 saatlik gecikmeyi ve devre dışı / geçici silinmiş hesapların listelenmediğini belirtir. |

**Faz 5, rapor koruma (IP-15, SA-03):**

| Konu | Sorun | Durum |
|---|---|---|
| Ortak katman | Raporlarda veri sınıflandırması yoktu. | HTML ve XLSX başlığında "Gizli – İç Kullanım" (`M365_REPORT_CLASSIFICATION` ile değiştirilebilir). Ayrıntı: [Raporlar hassastır](#raporlar-hassastır). |
| Ortak katman | Menüdeki `C:\IT-Raporlar`, `C:\` izinlerini devralıyordu: makinedeki her hesap raporları okuyup değiştirebiliyordu. | Yeni oluşturulursa yalnızca çalıştıran hesap, Administrators ve SYSTEM erişir. Var olan klasöre dokunulmaz. |
| Ortak katman | OneDrive ile eşitlenen veya geniş erişimli klasöre yazılan rapor için uyarı yoktu. | Konsolda ve raporun notlarında uyarı. Menüye korumalı yerel klasör (`[9]`, `%LOCALAPPDATA%\M365Reports`) eklendi. |
| Ortak katman | Paylaşılacak raporda UPN ve IP adreslerini gizlemenin yolu yoktu; eski raporlar klasörde birikiyordu. | İsteğe bağlı `M365_REPORT_REDACT=1` (takma ad + kısmi IP) ve `M365_REPORT_RETENTION_DAYS=N` (onaylı, Geri Dönüşüm Kutusu'na). Ayrıntı: [Raporlar hassastır](#raporlar-hassastır). |

**Faz 5, Graph izinleri (IP-12, SA-04):**

| Script | Sorun | Durum |
|---|---|---|
| 33, 70 | Var olmayan `DeviceAppManagement.Read.All` izni isteniyordu; oturum açma başarısız olurdu. | `DeviceManagementApps.Read.All`. |
| 34 | Koşullu erişim sonucu SDK'da olmayan `ConditionalAccessPolicies` alanından okunuyordu (gerçek SDK nesnesinde StrictMode hatası beklenir; canlıda doğrulanmadı). Alanın dolması için gereken `Policy.Read.All` da istenmiyordu. | `AppliedConditionalAccessPolicies` okunur; `Directory.Read.All` yerine `Policy.Read.All`. |
| 01, 02, 15, 22, 32, 40, 52, 63, 72 | Learn'e göre gerekmeyen `Directory.Read.All` (22 ve 72'de ayrıca `Organization.Read.All`) isteniyordu. | Kaldırıldı; lisans SKU'ları için `LicenseAssignment.Read.All`. Matris: [docs/permissions.md](docs/permissions.md). |
| Ortak katman | Kurum kendi uygulama kaydını kullanamıyordu. | `M365_GRAPH_CLIENT_ID` / `M365_GRAPH_TENANT_ID` ortam değişkenleri. |
| 08 | `-RecordType Exchange`, `Skype`, `SecurityComplianceCenter` ve `Yammer` geçerli kayıt türü adı değildi; arama hata verirdi. | Learn'deki türlere eşleniyor (`Exchange` → `ExchangeAdmin` + `ExchangeItem` + `ExchangeItemGroup`, ayrı aranıp birleştirilir). `Yammer`: tür adı doğrulanamadı; açık hatayla durur, `-RecordType` vermeden arayın. `-Workload Teams` / `Yammer` filtresinin kayıtlardaki `Workload` değeriyle eşleştiği Learn'de doğrulanamadı. |
| 25 | Yönetici etkinliği filtresi gerçek kayıtlarla eşleşmiyordu: `Set-MsolUser` bir denetim işlem adı değil, `-Workload Exchange` / `Teams` geçersiz kayıt türü olarak gönderiliyordu (arama hata verirdi), `UserType` sayı olduğu halde `"Admin"` metniyle karşılaştırılıyordu. | Learn'deki Entra işlem adları ("Update user." vb.); `ExchangeAdmin` / `MicrosoftTeams`; `UserType = 2`. Teams yönetim merkezi kayıtları (`MicrosoftTeamsAdmin`) `-Workload Teams` seçimine dahil değil. |
| 40 | SDK'da olmayan `Get-MgPolicyExternalIdentitiesPolicy` çağrılıyordu; "dış kimlikler" satırı canlıda okuma hatası verirdi. | Ayar (dış kullanıcıların kiracıdan ayrılması) yalnızca Graph beta'da; okunmuyor, raporda "Okunamadı" olarak görünüyor. Entra yönetim merkezinden denetleyin. |

**Faz 5, girdi doğrulama (IP-21, SA-11):**

| Script | Sorun | Durum |
|---|---|---|
| 02, 04, 05, 14, 23, 34 | `-Department`, `-GroupDisplayName`, `-RoleName`, `-UserPrincipalName` değeri filtre metnine kaçışsız ekleniyordu: kesme işareti içeren bir değer (ör. `O'Neil`) sorguyu bozardı. | Değerler kaçışlı yazılır (`'` → `''`; Graph OData ve Exchange OPATH için Learn'deki kural). 03 ve 12 zaten kaçış yapıyordu; ortak yardımcıya taşındı. |
| 03, 04, 06, 12, 23, 34 | `-UserPrincipalName` biçimi denetlenmiyordu. | `kullanici@alan.adi` biçiminde değilse script bağlanmadan 1 ile durur. Kesme işareti ve `#EXT#` gibi geçerli karakterler kabul edilir. |
| 06 | `-UserPrincipalName` ile SharePoint'e `Owner` ve `Template` birlikte gönderiliyordu; Learn'e göre `Template` yalnızca tek başına kullanılabilir. | Sunucuya yalnızca `Template` gider, sahip PowerShell'de eşleştirilir. Tek kullanıcı için de tüm OneDrive listesi okunur (büyük kiracıda daha yavaş). |
| 06, 13, 20, 32, 51, 52, 53, 54, 56, 69 | Gün parametrelerinde (`-InactiveDays`, `-DaysBack`, `-ExpiringInDays`) 0 veya negatif değer sessizce boş ya da yanlış rapor üretiyordu. | Geçerli aralık 1–3650 (`-ExpiringInDays` için 0–3650; 0 yalnızca süresi dolmuşları gösterir). Aralık dışı değer çalıştırma başında reddedilir. |

**Faz 5, ayar dosyası (IP-22, SA-06):**

| Konum | Sorun | Durum |
|---|---|---|
| Ortak katman | Son kullanılan klasör ve NAS yolu makine genelindeki `%ProgramData%\M365Reports\ayarlar.json` dosyasındaydı. Windows varsayılanında standart kullanıcılar bu klasörü yöneticiden önce oluşturup değerleri kendi sunucularına (`\\saldirgan\pay`) yönlendirebilir; menüde Enter'a basan yöneticinin NTLM kimlik bilgisi bu sunucuya gidebilir, rapor oraya yazılabilirdi. | Ayarlar çalıştıran hesabın `%APPDATA%\M365Reports` klasöründe. Eski dosya okunmaz. Okunan değerler biçim denetiminden geçer (NAS yolu `\\sunucu\paylaşım` olmalı). İsteğe bağlı `M365_REPORT_ALLOWED_UNC_HOSTS` listesi. Bir kerelik etki: son kullanılan klasör ve NAS yolu yeniden seçilmeli. |

**Modül bağımlılıkları (IP-11, SA-05):**

| Konum | Sorun | Durum |
|---|---|---|
| Ortak katman | Eksik modül, rapor çalışırken sormadan ve sürüm sabitlenmeden PSGallery'den kuruluyordu; ele geçirilmiş bir sürüm yönetici oturumunda çalışabilirdi. | Script durur ve `00`'a yönlendirir. `M365_AUTO_INSTALL_MODULES=1` ile isteğe bağlı, yalnızca sabit sürüm. |
| 00 | Her zaman son sürümü kuruyordu; hiçbir raporun kullanmadığı beş modülü kuruyor, 52'nin istediği `Microsoft.Graph.Applications`'ı kurmuyordu. | `requirements.psd1`'deki sürümler. `PnP.PowerShell`, `Microsoft.PowerApps.PowerShell`, `Microsoft.Graph.Compliance`, `Microsoft.Graph.Security` ve `Microsoft.Graph.DeviceManagement.Enrolment` listeden çıktı (kurulu olanlar kaldırılmaz). |
| 14 | `Microsoft.Graph.Groups` komutu kullanıyor ama modülü denetlemiyordu. | Modül denetleniyor. |

**Modüle taşırken bulunanlar:**

| Script | Sorun | Durum |
|---|---|---|
| 21, 24, 25, 26 | 90 günden uzun aralıkta başlangıç tarihi 90 güne kırpılıyor, uyarı yalnızca konsola yazılıyordu. Bitiş tarihi de eskiyse aralık tersine dönebiliyordu. | Tarih kırpılmaz. 180 günden eski aralıkta konsolda uyarı, raporda not vardır (08 ile aynı). |
| 04 | `-QuotaWarningOnly` sınırsız kotalı kutuları da listeliyordu. Okunamayan kota "Unlimited" görünüyordu. | Yalnızca `Warning` ve `Critical` kutular listelenir. Okunamayan kota boş kalır ve "Okunamayan kaynak" olarak yazılır. |
| 38 | Rapor notu saatlerin UTC olduğunu söylüyordu; tablo yerel saati gösteriyordu. | Not düzeltildi. |
| 73 | İzin listesi `null` dönen hub site için izin sayısı 1 görünüyordu. | Sayı 0, izin "None" yazar. |
| 17 | Alınma ve sona erme saatlerinin saat dilimi belirtilmiyordu. Microsoft belgelerinde de yazmıyor. | Değer olduğu gibi gösterilir; rapor notu UTC olabileceğini söyler. Gerçek kiracıda doğrulanmadı. |
| Exchange raporları | Aynı PowerShell oturumunda önce bir Purview raporu (27, 35, 36, 37, 46, 48) çalıştırıldıysa açık Purview oturumu Exchange Online oturumu sayılıyor, Exchange'e bağlanılmıyordu. | İki oturum ayrı ayrı tanınır. Gerçek kiracıda denenmedi. |
| 06, 07, 20, 65, 73 | SharePoint modülü PowerShell 7'de özel bir parametreyle (`-UseWindowsPowerShell`) yüklenmelidir; scriptler bunu yapmıyor, kullanıcıyı da uyarmıyordu. | PowerShell 7'de script veri okumadan durur ve Windows PowerShell 5.1'e yönlendirir. |
| Power Platform, Exchange, Purview ve Teams raporları | Modüllerin PowerShell 7 şartları denetlenmiyordu; uygun olmayan sürümde anlaşılması zor modül hataları çıkabiliyordu. | Script veri okumadan durur ve gereken sürümü yazar: Power Platform 5.1, Exchange ve Purview 7.6 (modül 3.10.0 ve sonrası), Teams 7.2. |

**Henüz düzeltilmeyenler (öncelikli):**

- Throttling (HTTP 429): Microsoft Graph çağrıları SDK'nın yerleşik yeniden deneme mekanizmasını kullanır (varsayılan 3 deneme; `Set-MgRequestContext -MaxRetry` ile artırılabilir). Exchange Online, SharePoint Online ve Power Platform cmdlet'lerinin davranışı doğrulanmadı.
- Okunamayan veri: veri okuyan tüm `-ErrorAction SilentlyContinue` çağrıları `Invoke-M365Read`'e taşındı; okunamayan kaynak raporda "Okunamayan kaynak" kartı ve notu olarak görünür. Satır düzeyinde işaretleme yalnızca 07 ve 11'de var; diğer scriptlerde eksik satır yalnızca rapor notundan anlaşılır.

## Katkıda Bulunma

Hata bildirimi ve öneriler için **issue** açabilirsiniz. Gerçek kiracı verisi paylaşmayın.

**Güvenlik açıklarını issue olarak açmayın.** Gizli bildirim yolu ve kapsam [SECURITY.md](SECURITY.md) belgesindedir.

Kod göndermeden önce [CONTRIBUTING.md](CONTRIBUTING.md) belgesini okuyun; kurallar ve test komutları oradadır.

## Teşekkür

- **[Ryan Adams](https://github.com/Ryan-Adams57)**: Özgün projenin yazarı.
- **[Snickasaurus](https://github.com/Snickasaurus)**: Depoya doğrudan katkı sağlayan öneriler için. Modül kurulumunun `00-Install-M365Modules.ps1` altında toplanması, script numaralarının sıfırla doldurulması, `12` numaralı scriptin şablon olduğunun belirtilmesi ve 42–50 arası dosyalardaki biçimlendirme sorunlarının bildirilmesi bu öneriler arasındadır.

## Geliştirme Notları

Bu proje yapay zekâ desteğiyle geliştirilmektedir. Kod, testler ve belgeler hazırlanırken aşağıdaki araçlardan yararlanılmıştır. Projenin sorumluluğu bakımcıya aittir.

- **Yapay zekâ aracı:** Claude Code (Anthropic)
- **Kullanılan modeller:** `deepseek-v4.1-flash` (`v0.1.0-alpha`), Claude Opus 5.6 (`v0.2.0-alpha`, `v0.3.0-alpha`, `v0.4.0-alpha`)
- **Çalışma ortamı:** Windows PowerShell 5.1 ve PowerShell 7+
- **Kullanılan Microsoft modülleri:** `Microsoft.Graph.*` (Authentication, DeviceManagement), `MicrosoftTeams`, `ExchangeOnlineManagement`, Power Platform yönetim modülleri
- **Sürüm kontrolü:** Git / GitHub

Test komutları ve ayrıntılı devir notları için [HANDOVER.md](HANDOVER.md) dosyasına bakın.

## Lisans

Bu proje MIT lisansı altında sunulmaktadır. Ayrıntılar için [LICENSE](LICENSE) dosyasına bakın.

- Özgün proje: © 2026 Ryan Adams, [Microsoft-365-PowerShell-Scripts](https://github.com/Ryan-Adams57/Microsoft-365-PowerShell-Scripts)
- Değişiklik ve eklemeler: © 2026 Mustafa Gültekin

Kodu kopyalar veya dağıtırsanız iki telif satırını ve lisans metnini koruyun. `src/M365Reports` modülü tek başına dağıtılabildiği için lisansın bir kopyasını kendi klasöründe taşır.
