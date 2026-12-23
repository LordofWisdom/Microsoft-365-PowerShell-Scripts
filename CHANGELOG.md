# Değişiklik Günlüğü

Biçim [Keep a Changelog](https://keepachangelog.com/tr-TR/1.1.0/) esas alınır; sürümleme [SemVer](https://semver.org/lang/tr/) kurallarına uyar. Proje **ön sürüm (0.x)** aşamasındadır: küçük sürümler arasında kırıcı değişiklik olabilir.

## [Yayımlanmadı]

## [0.4.0-alpha] — 2026-12-24

Hiçbir script gerçek bir Microsoft 365 kiracısında denenmedi.

### Yükseltmeden önce
- Scriptleri, `_Common` ve `src` klasörlerini birlikte yenileyin.
- Raporları PowerShell 7 ile çalıştırıyorsanız önce `docs/compatibility.md` tablosuna bakın: bazı raporlar artık uygun olmayan sürümde 1 koduyla durur. Zamanlanmış görevlerde `powershell.exe` (5.1) kullanın.
- Script adları ve parametreler değişmedi.

### Belgeler
- Bütün scriptlere Türkçe yardım metni eklendi: `Get-Help .\NN-....ps1 -Full`. Eski başlıklar scriptlerde olmayan özellikleri anlatıyordu (CSV çıktısı, `-UseRPSSession`, maliyet tahmini). Yeni metinler koddan yazıldı; statik test parametreleri, örnekleri, modülleri ve izinleri kodla karşılaştırır.
- 47, 71: `-Days` açıklaması "bu günden eski uyarıları getir" diyordu; script son N günün uyarılarını okur. Açıklama düzeltildi, davranış aynıdır.
- `docs/compatibility.md`: hangi raporun Windows PowerShell 5.1 ve PowerShell 7 ile çalıştığı. README artık PowerShell 7'yi bütün raporlar için önermez.
- `CONTRIBUTING.md`, issue ve pull request şablonları, `.editorconfig` eklendi.

### Düzeltmeler
- Exchange raporları: aynı PowerShell oturumunda önce bir Purview raporu çalıştırıldıysa script açık Purview oturumunu Exchange Online oturumu sayıyor ve Exchange'e bağlanmıyordu. İki oturum artık ayrı ayrı tanınır.
- 06, 07, 20, 65, 73: PowerShell 7'de script artık veri okumadan durur, Windows PowerShell 5.1 ile çalıştırılması gerektiğini yazar ve 1 koduyla biter. SharePoint modülü PowerShell 7'de `-UseWindowsPowerShell` ile yüklenmelidir; scriptler modülü böyle yüklemez.
- Power Platform (28, 29, 30, 62), Exchange, Purview ve Teams raporları: PowerShell 7 sürümü modülün şartına uymuyorsa script aynı şekilde durur. Power Platform 5.1, Exchange ve Purview en az 7.6 (modül 3.10.0 ve sonrası), Teams en az 7.2 ister. Uygun sürümlerde davranış değişmedi.

### Modül
- `src/M365Reports` klasörüne modülün kendi belgesi (`README.md`), etiketler ve sürüm notu bağlantısı eklendi. Modül PowerShell Gallery'de henüz yayımlanmadı.

### Testler ve CI
- CI, Windows PowerShell 5.1 testlerini dört paralel işte çalıştırır ve GitHub makinesinde zaten kurulu olan test araçlarını yeniden kurmaz. Çalışan testler aynıdır; statik test hiçbir test dosyasının dışarıda kalmadığını denetler.
- `tests/Invoke-Tests.ps1 -Part 2/3` test dosyalarının yalnızca bir bölümünü çalıştırır.

## [0.3.0-alpha] — 2026-12-22

Hiçbir script gerçek bir Microsoft 365 kiracısında denenmedi.

### Yükseltmeden önce
- Scriptleri, `_Common` ve `src` klasörlerini birlikte yenileyin. Numaralı scriptler artık veri toplama kodunu `src/M365Reports` içinden okur; eski ve yeni dosyalar birlikte çalışmaz.
- Script adları ve parametreler değişmedi. Değişen sonuçlar "Düzeltmeler" bölümündedir.

### Modül
- Exchange raporlarının (03, 04, 08, 09, 16, 17, 21, 23, 24, 25, 26, 38, 39, 61, 66) veri toplama kısmı `src/M365Reports` modülüne taşındı. Script adları, parametreler ve rapor içeriği aynıdır.
- SharePoint (06, 07, 20, 65, 73) ve Teams (10, 18, 19, 42, 43, 64, 74) raporları da aynı şekilde taşındı.
- Intune (32, 33, 44, 45, 70), güvenlik (47, 50, 51, 67, 71) ve genel (53, 56, 57, 58, 59) raporları da taşındı.
- Purview (27, 35, 36, 37, 46, 48) ve Power Platform (28, 29, 30, 31, 62) raporları da taşındı. 55 dışındaki bütün raporlar artık modüldeki fonksiyonları kullanır; 55 doğrulanamadığı için taşınmadı.
- Yeni `src/M365Reports/reports.json`: her raporun numarası, scripti, başlığı, modül fonksiyonu, hizmeti, bağlantı komutu, modülleri ve Graph izinleri. Statik test dosyayı scriptler, `docs/permissions.md` ve `requirements.psd1` ile karşılaştırır.
- Modülden kullanım için `Connect-M365ExchangeOnline`, `Connect-M365SharePoint`, `Connect-M365Compliance`, `Connect-M365PowerPlatform` ve `Connect-M365PowerBI` dışa açıldı.

### Düzeltmeler
- 21, 24, 25, 26: başlangıç tarihi artık 90 güne kırpılmaz. Audit (Standard) kayıtları 180 gün saklar; daha eski aralıkta konsolda uyarı, raporda not vardır.
- 04: `-QuotaWarningOnly` yalnızca `Warning` ve `Critical` kutuları listeler, sınırsız kotalı kutuları listelemez. Okunamayan kota "Unlimited" yerine boş görünür ve okunamayan kaynak olarak yazılır.
- 38: rapor notu saatlerin UTC olduğunu söylüyordu; tablo yerel saati gösterir. Not düzeltildi.
- 73: izin listesi `null` dönen hub site için izin sayısı 1 yerine 0 yazar.
- 17: rapor notu, Microsoft belgelerinin karantina saatlerinin saat dilimini belirtmediğini söyler. Değerler değişmedi.

## [0.2.0-alpha] — 2026-12-22

`v0.1.0-alpha` sonrasındaki bütün değişiklikler. Hiçbir script gerçek bir Microsoft 365 kiracısında denenmedi.

### Yükseltmeden önce
- Scriptleri kopyalayarak kullananlar `_Common` ile birlikte `src` klasörünü de almalı.
- Eksik modül otomatik kurulmaz; önce `00-Install-M365Modules.ps1` çalıştırılmalı.
- Veri okunamadığı için rapor oluşmazsa script 1 ile çıkar.
- Saatler yerel saattir. Okunamayan sayı 0 yerine boş hücredir. Bazı raporlarda sütunlar değişti veya kaldırıldı (ör. 18, 28, 29, 30, 43, 49, 62, 63, 64).
- Raporlar scripti çalıştıran hesabın Masaüstüne yazılır; başka oturumdaki kullanıcıya yazmak açık tercih ister.
- Kayıtlı klasör ve NAS yolu bir kez yeniden seçilmeli.
- 10 yalnızca app-only oturumla, 55 yalnızca `-Experimental` ile çalışır.
- Bazı scriptlerin Graph izinleri değişti; yönetici onayı yeniden istenebilir (`docs/permissions.md`).

### Bağımsız proje
- README projeyi fork yerine Ryan Adams'ın projesinden türetilmiş bağımsız bir proje olarak tanımlar. MIT lisansı ve özgün telif bildirimi değişmedi.

### Gerçek örnek çıktıyla karşılaştırma
- 27: "Değiştiren" sütunu canlıda hep boş kalırdı; rapor gerçekte olmayan `ModifiedBy` alanını okuyordu. Artık `LastModifiedBy` okunur.
- Yeni statik test: 03, 16, 19, 26, 27, 61 ve 74'ün okuduğu alanlar ve ilgili sahte veriler, ScubaGear'ın (CC0-1.0) yayımladığı gerçek kiracı çıktısındaki alan adlarıyla karşılaştırılır. Depoda yalnızca alan adları tutulur, değer tutulmaz.
- README'ye "Kanıt düzeyi" bölümü eklendi: her raporun okuduğu alanların neyle karşılaştırıldığı yazar.
- `src/M365Reports` modülü `LICENSE` dosyasını ve iki telif sahibini (Ryan Adams, Mustafa Gültekin) taşır; tek başına dağıtıldığında özgün telif bildirimi kaybolmaz.

### Power Platform ve DLP raporları (D-035)
Bu raporlar modülün döndürmediği alanları okuyordu; nesneler `Microsoft.PowerApps.Administration.PowerShell` 2.0.220 koduna ve Learn'e göre düzeltildi. Canlı kiracıda denenmedi.
- 28: DLP ilkeleri var olmayan `-EnvironmentName` parametresiyle istendiği için hep "Okunamadı" çıkıyordu; ilkeler bir kez okunup ortam filtresiyle eşleştirilir. Bölge, bağlı ortam adresi ve durum sütunları artık dolu (sütun adları "Hazırlama durumu" ve "Dataverse durumu" oldu).
- 29: "Durum" boştu ve `-FlowState` tüm akışları eliyordu; durum `properties.state`'ten okunur. Oluşturan yalnızca nesne kimliğidir. Kaynağı olmayan "Sahip" ve her zaman "Unmanaged" yazan "Tür" sütunları kaldırıldı. `-IncludeConnections` artık akış başına bir ek çağrı yapar; tetikleyici, oluşturan ve bağlantılar listede olmadığından yalnızca bu anahtarla dolar.
- 30: kiracı geneli paylaşım listeden düşüyordu; "Tüm kiracı (herkes)" ve gruplar "(grup)" olarak yazılır, "Herkesle paylaşılan" kartı eklendi. Yayın durumu yanıtta yoksa "Hayır" yerine boş. "Paylaşılan kişi sayısı" sütunu "Paylaşım sayısı" oldu.
- 62: her ilke "kiracı düzeyi" ve "0 kural" görünüyordu. Kapsam ortam filtresinden okunur; "Kural sayısı", "Ortam türü" ve "Açıklama" yerine kapsam, ortamlar, iş / iş dışı / engellenen bağlayıcı sayıları ve değiştiren.
- 27: `Get-DlpDetailReport` Microsoft tarafından kullanımdan kaldırıldı; cmdlet yoksa rapor bunu ve yerine `Export-ActivityExplorerData` önerisini yazar. Varsa olay alanları Learn'deki adlarla okunur.

### Saatler (D-038)
- **Davranış değişikliği:** raporlardaki tüm saatler artık raporu çalıştıran bilgisayarın yerel saatidir ve üst bilgide "Saat dilimi" satırı vardır. Önceden Graph zamanları UTC, bazı Exchange zamanları yerel olarak, belirtilmeden yazılıyordu. Saat dilimi bilinmeyen değerlere dokunulmaz.
- 08, 21, 24, 25, 26: denetim günlüğü aralığı UTC olarak gönderilir. Learn'e göre dilimi belirtilmeyen zaman UTC sayılır; Türkiye'de aralık 3 saat kayabilirdi. 38 de ileti izleme aralığını ve devam sorgusunu UTC ile gönderir.
- 02, 04, 13, 32, 45, 51, 53, 54, 69: gün sayıları ve "süresi doldu / pasif" karşılaştırmaları UTC zamanı yerel saatle karşılaştırdığı için saat farkı kadar kayıyordu. 69 ayrıca son 24 saatte süresi dolan grubu "doldu" saymıyordu.

### Çıkış kodu
- **Davranış değişikliği:** veri okunamadığı için rapor hiç oluşmadıysa script artık 0 yerine **1** ile çıkar. Önceden zamanlanmış görev bunu başarılı sayardı. Kısmi veriyle rapor oluşan çalıştırmalar 0 dönmeye devam eder.

### Exchange ve Purview raporları (D-037)
Microsoft Learn'deki parametre ve alan adlarıyla karşılaştırılarak düzeltildi. Canlı kiracıda denenmedi.
- 16: var olmayan `ModifySubject` alanı StrictMode altında raporu durduruyordu; kaldırıldı. CC, alıcı ekleme, bağlayıcı üzerinden yönlendirme, moderasyon ve şifreleme eylemleri eklendi. Kuralın tam metni yeni "Kural metni" sütununda; ayrıştırılamayan koşul artık "None" görünmez.
- 17: toplu posta, engellenen dosya türü, posta akışı kuralı, DLP ve SharePoint/OneDrive kötü amaçlı yazılım nedenleri "Unknown" görünüyordu. `-ThreatType Phish` artık yüksek güvenli kimlik avını da içerir; özet sayıları filtreye uyar. "Serbest bırakıldı" ve "Bırakan kullanıcı" yerine `ReleaseStatus` gösterilir.
- 35: konumlar `-DistributionDetail` ile okunur (verilmediğinde Learn'e göre yanlış gelir). Microsoft 365 Grupları, ortak klasör, Skype ve Teams sohbeti konumları eklendi; "Uyarlanabilir" bilgisi `AdaptiveScopeLocation`'dan gelir. Etkin/devre dışı sayıları `-Workload` filtresine uyar.
- 36: eDiscovery Premium davaları da listelenir (önceden yalnızca Standard). Premium davalarda arama sayısı boş kalır.
- 37: şifreleme, içerik işaretleme ve site/grup koruması `LabelActions` içinden okunur; önceden bu sütunlar canlıda boş, "Şifreleme" sayısı 0 olurdu. Etiketin yayımlandığı tüm ilkeler yazılır.
- 26, 61: öncelik ve kapsam ilkeye bağlı kuraldan okunur; "Kural durumu" sütunu eklendi. Safe Links etkinliği `EnableSafeLinksForEmail` alanından gelir. 26'daki sabit "Policy Active" metni kaldırıldı. 61'de `RejectDirectSend` kuruluş yapılandırmasından okunur, kullanımdan kalkmış iki ayar çıkarıldı.
- 27: hassas bilgi türleri kuralın gerçek biçiminden (hashtable, gruplu koşullar) okunur; canlıda bu sütun boş kalırdı. Endpoint, bulut uygulaması, şirket içi ve Power BI konumları eklendi; etkin/devre dışı sayıları `-Workload` filtresine uyar.
- 48: var olmayan `Segment1`, `Segment2`, `AssignedSegments` yerine `AssignedSegment`, `SegmentsBlocked`, `SegmentsAllowed`.
- 13: konuğun grup adları canlıda hep "None" görünürdü ve dizin rolleri de grup sayılırdı; adlar artık doğru yerden okunur, yalnızca gruplar sayılır.
- 44 (Intune): profil türü canlıda hep "unknown", tüm cihazlara yapılan atama "None" görünürdü; ikisi de doğru yerden okunur. Hariç tutulan gruplar "Hariç:" ile yazılır.
- 39: belgede olmayan üç alan nesnede yoksa rapor artık durmaz.

### Lisans, izin ve güvenlik düzeltmeleri
- 01, 22 ve 72 artık tek bir SKU adı tablosu kullanır; adlar Learn lisans başvurusuna göre düzeltildi. Yanlış olanlar: `SPE_F1` "Microsoft 365 F1" değil **Microsoft 365 F3**, `DESKLESSPACK` "Microsoft 365 F3" değil **Office 365 F3**, `SMB_BUSINESS_PREMIUM` "Business Premium" değil **Business Standard**, `PROJECTESSENTIALS` "Plan 1" değil **Project Online Essentials**. Bazı ürünler Learn'deki güncel adıyla görünür (ör. "Microsoft Fabric (Free)").
- 01: kiracı SKU listesinde bulunmayan lisans ataması rapordan sessizce düşüyordu; "Bilinmeyen lisans" satırı olarak yazılır.
- 22: `-ShowCostEstimates` notu, tutarların sabit ve doğrulanmamış tahmin olduğunu belirtir.
- 41: `-ShowPolicies` risk ilkelerini iki sabit İngilizce ada göre arıyordu ve adı farklı olanları atlıyordu; artık kullanıcı/oturum riski koşulu olan tüm Koşullu Erişim ilkeleri listelenir.
- 56 kullanmadığı `Analytics.Read` ve `User.Read.All` izinlerini istemez.
- CSV çıktısında `=`, `+`, `-`, `@` ile başlayan metinlere tek tırnak eklenir (SA-12, formül enjeksiyonu); liste değerleri tür adı yerine "; " ile yazılır. Sayılar etkilenmez.
- README `Bypass` yerine `Unblock-File` ve `RemoteSigned` önerir (SA-08).
- Graph scriptleri uygulama kimliğiyle çalışabilir (IP-17): `M365_GRAPH_CERT_THUMBPRINT` veya `M365_GRAPH_MANAGED_IDENTITY`. Gerçek kiracıda denenmedi. Açık app-only oturumda izin eksikse artık etkileşimli oturum denenmez, uyarı verilir.

### Teams raporları (D-035)
MicrosoftTeams 8.1.0 türlerine ve Learn'e göre düzeltildi. Canlı kiracıda denenmedi.
- 43: modülden kaldırılan `HostedVoiceMail`, `ObjectId`, `DialPlan` ve hiç var olmayan `TelephoneNumber` yerine `TelephoneNumbers` ("Atanan numaralar") ve `Identity` okunur; "Sesli mesaj" ve "Arama planı" sütunları kaldırıldı. İlke adları nesnenin `Name` alanından yazılır. Yalnızca atanmış numarası olan kullanıcılar da listelenir.
- 64: her zaman boş olan "Sürüm", "Ekleyen", "Açıklama" ve "Harici kimlik" sütunları kaldırıldı; `global` dağıtım yöntemi mağaza sayılır.
- 18: `Get-Team` oluşturulma tarihi döndürmediği için "Oluşturulma" ve "Ekip yaşı" sütunları ile "0 gün" yazan ortalama kaldırıldı.

### Eklenenler
- `src/M365Reports` modülü (Faz 6.1–6.2, IP-16, ön sürüm): 21 Entra raporunun (01, 02, 05, 11–15, 22, 34, 40, 41, 49, 52, 54, 60, 63, 68, 69, 72, 75) veri toplama kısmı artık dosya yazmadan nesne döndüren fonksiyonlardır (`Get-M365GuestUser`, `Get-M365MfaStatus`, `Get-M365UserLicense` …; `Rows`, `Summary`, `Notes`, `ReadErrors`). Numaralı scriptlerin adı, parametreleri ve çıktısı aynıdır. `Export-M365Report` yeni `-ReadErrors` parametresini alır.
- 05, 11, 14 ve 15 hata durumunda Graph oturumunu artık diğer raporlar gibi yalnızca `-Disconnect` verilirse kapatır.
- `requirements.psd1` (IP-11, SA-05): gerekli 14 modülün sabit sürümleri. Statik testler listenin scriptlerin bildirdiği modüllerle ve `00` ile aynı olduğunu, tüm Graph modüllerinin aynı sürümde olduğunu denetler.
- `SECURITY.md` (Faz 5.5, IP-26): güvenlik açıkları GitHub gizli bildirim ("Report a vulnerability") ile bildirilir; destek yalnızca `main`'in son hali; 7 gün içinde alındı yanıtı, düzeltme için en iyi çaba; Microsoft hizmet ve modül açıkları MSRC'ye. README katkı bölümü bu belgeye yönlendirir; "Bilinen Sınırlamalar"a kod imzalamanın henüz olmadığı eklendi. Statik test belgenin bölümlerini, bağlantılarını ve e-posta adresi içermediğini denetler.
- Ayar dosyası kullanıcı profilinde (Faz 5.4, IP-22, SA-06): son kullanılan klasör ve NAS yolu artık `%APPDATA%\M365Reports\ayarlar.json` dosyasında. Standart kullanıcıların önceden oluşturabildiği eski `%ProgramData%\M365Reports\ayarlar.json` okunmaz (menü bir kez bildirir; değerler bir kez yeniden seçilmeli). Okunan yollar biçim denetiminden geçer. İsteğe bağlı `M365_REPORT_ALLOWED_UNC_HOSTS`: ayarlanırsa listede olmayan UNC sunucusuna bağlantı açılmaz, rapor Masaüstüne yazılır.
- Girdi doğrulama ve filtre kaçışı (Faz 5.3, IP-21, SA-11): ortak katmana `ConvertTo-M365ODataLiteral`, `ConvertTo-M365OPathLiteral` ve `Assert-M365UserPrincipalName`. 02, 03, 04, 05, 09, 12, 14, 23 ve 34 filtre değerlerini kaçışlı yazar; 03, 04, 06, 12, 23 ve 34 `-UserPrincipalName` biçimini denetler. 06 OneDrive sahibini istemcide eşleştirir (Learn: `Template` filtresi başka özellikle birleştirilemez). 10 scriptteki gün parametrelerine `ValidateRange` eklendi (0 ve negatif değerler artık reddedilir). Statik test filtre metninde kaçışsız değişkeni yasaklar.
- Rapor maskeleme ve eski rapor temizliği (Faz 5.1b, IP-15, SA-09): `M365_REPORT_REDACT=1` ile tüm raporlarda UPN/e-posta adresleri tutarlı takma adla (`kisi-0001@alan.adi`), IP adresleri kısmen (`203.0.x.x`) yazılır; rapor notu ve üst bilgisi bunu belirtir. `M365_REPORT_RETENTION_DAYS=N` ile aynı rapor adındaki N günden eski dosyalar listelenir ve yalnızca etkileşimli onayla, yerel sabit diskte Geri Dönüşüm Kutusu'na taşınır. İkisi de varsayılan olarak kapalı. 08, 21 ve 25'te rapora hiç yazılmayan ham `AuditData` alanı kaldırıldı.
- Graph izin matrisi (Faz 5.2, IP-12): `docs/permissions.md` her Graph scriptinin izinlerini, Learn kaynağını ve daha geniş izin gerekçesini listeler. Ortak katman `M365_GRAPH_CLIENT_ID` / `M365_GRAPH_TENANT_ID` ortam değişkenleriyle kurumun kendi uygulama kaydına bağlanır (geçersiz değerde bağlanmadan durur; farklı uygulama veya kiracıyla açık oturumu yeniden kullanmaz). Statik testler: izin adları Learn'de var olmalı, belge ile scriptler birebir eşleşmeli, `Directory.Read.All` yalnızca gerekçeli scriptlerde.
- Rapor koruma (Faz 5, IP-15, SA-03): HTML ve XLSX başlığında veri sınıflandırması ("Gizli – İç Kullanım"; `M365_REPORT_CLASSIFICATION` ile değiştirilebilir, XLSX yazdırma üst bilgisinde de). Rapor OneDrive ile eşitlenen veya geniş erişimli (Everyone, Authenticated Users, Users, Domain Users) bir klasöre yazılırsa konsolda ve rapor notlarında uyarı. Kayıt menüsüne korumalı yerel klasör (`[9]`, `%LOCALAPPDATA%\M365Reports`). README'ye "Raporlar hassastır" bölümü.
- 11: `-UseRegistrationReport` (isteğe bağlı, Faz 4.6, IP-11): MFA durumu tek toplu v1.0 `userRegistrationDetails` raporundan okunur (`AuditLog.Read.All`). Rapor 36 saate kadar gecikmeli; devre dışı / geçici silinmiş hesaplar `Unknown` görünür; yöntem başına sayılar boştur. Rapor okunamazsa 1 ile durur. Varsayılan davranış ve izinler değişmedi.
- 09: `-Location` (şehir veya bina) ve `-MinimumCapacity` filtreleri uygulandı (Faz 4.5, IP-09).
- 11: `-PrivilegedUsersOnly` uygulandı (v1.0 `roleManagement/directory/roleAssignments` + rol atanmış grupların geçişli üyeleri; ek izin gerekmez).
- Ortak katmana `Register-M365IgnoredParameter`: etkisiz bir parametre verilirse uyarı yazar ve rapora "Etkisiz parametre" notu ekler.
- Ortak katmana `Invoke-M365AuditLogSearch` (ReturnLargeSet oturumu, eksik sonuç bildirimi).
- 38: `-MaxResults` parametresi (varsayılan 50.000).
- 14: `-IncludePIMEligible` uygulandı (v1.0 `roleEligibilityScheduleInstances`; ek izin gerekmez).
- Pester 5.5+ test altyapısı (`tests/`):
  - `Unit`: ortak çıktı katmanı (özellik okuma, hücre dönüşümü, çıktı hedefi, HTML kaçışı, XLSX).
  - `Contract`: Faz 1 davranışları ve tüm scriptlerin sahte cmdlet'lerle taraması.
  - `Static`: sözdizimi, UTF-8 BOM, `CmdletBinding` + `StrictMode`, PSScriptAnalyzer.
- `tests/Invoke-Tests.ps1`: yerel ve CI için test çalıştırıcı (NUnit XML çıktısı).
- `PSScriptAnalyzerSettings.psd1`: proje analiz ayarları.
- `.github/workflows/ci.yml`: Windows üzerinde PS 5.1 (tüm testler) ve PS 7 (Unit + Static) iş akışı.
- Ortak katmana `Stop-M365Script` (IP-20). `M365_THROW_ON_ERROR=1` ile scriptler `exit` yerine istisna fırlatır; özgün hata ve çıkış kodu korunur.
- README'ye "Çıkış kodları ve hata yönetimi" bölümü.
- Ortak katmana `Invoke-M365Read`, `Add-M365ReadError`, `Get-M365ReadError` (Faz 3.5): okunamayan kaynaklar rapora "Okunamayan kaynak" kartı ve notları olarak eklenir.
- `_Common/dev/mocks.ps1`: `M365_MOCK_READ_ERRORS=1` (okuma hatası kenar durumları: 07, 11, 18, 26, 41, 61).
- Ortak katmandaki 27 boş `catch` bloğu `Write-Verbose` ile neyin yoksayıldığını yazar (davranış aynı).

### Değişenler
- **Kurulum etkisi (Faz 6.1):** ortak kod `src/M365Reports/Core` altına taşındı; `_Common/M365-ReportOutput.ps1` onu yükler. Tek bir scripti kopyalayanlar `_Common` ile birlikte `src` klasörünü de kopyalamalı. `requirements.psd1` de `src/M365Reports` altında.
- **Davranış değişikliği (D-032):** okunamayan ya da istenmeyen sayı artık `0` değil **boş hücre**, okunamayan durum "Okunamadı" yazar (02, 05, 13, 14, 18, 19, 27, 28, 30, 31, 33, 35, 36, 37, 39, 40, 41, 42, 44, 51, 52, 57, 60, 69, 74). Tarihi olmayan nesnede uydurma `999` gün yerine boş hücre var (06, 13, 20, 32, 45, 51, 65). Bu sütunları okuyan otomasyonlar boş değeri beklemeli.
- **Davranış değişikliği (D-032):** `-OrphanedOnly`, `-TeamsWithGuestsOnly`, `-PublishedOnly`, `-MinimumMembers`, `-ShowGuestMembersOnly`, `-ActiveThreatsOnly` durumu okunamayan satırları gizlemez.
- Hiç rapor yazılamadan biten ve okuma hatası olan çalıştırma kırmızı uyarı yazar ve 1 ile çıkar (bkz. "Çıkış kodu").
- 12 ve 13 ince sarmalayıcı oldu; parametreler, çıkış kodları, konsol metni ve rapor içeriği aynı.
- **Davranış değişikliği (IP-11, SA-05):** rapor scriptleri eksik modülü artık kendiliğinden kurmaz, 1 ile durur. Eski davranış için `M365_AUTO_INSTALL_MODULES=1` (yalnızca sabit sürüm). Farklı sürüm kuruluysa uyarı yazılır.
- 00: sabit sürümleri kurar (`-UpdateExisting` artık son sürümü değil sabit sürümü kurar ve başarısız olursa 1 döner); `-AllowClobber` kaldırıldı; kullanılmayan beş modül çıktı, `Microsoft.Graph.Applications` eklendi.
- Graph izinleri daraltıldı (Faz 5.2, IP-12, Learn'e göre): 01, 02, 22, 72 `Directory.Read.All` / `Organization.Read.All` yerine `LicenseAssignment.Read.All`; 15, 32, 40, 52, 63'ten `Directory.Read.All` kaldırıldı. 11, 13, 14, 49, 54, 60, 69 gerekçesiyle `Directory.Read.All` istemeye devam ediyor (bkz. `docs/permissions.md`). Yeni izinler için yönetici onayı yeniden istenebilir.
- 75: sonuçlar döngüde `+=` yerine tek geçişte toplanır (büyük kiracıda O(n²) yavaşlık, TA-08). Rapor notları 36 saatlik gecikmeyi ve devre dışı / geçici silinmiş hesapların listelenmediğini belirtir.
- 09 `-ReportDays`, 18 `-InactiveDays`, 55 `-Status` / `-DetailedOutput`, 56 `-DetailedAnalytics` / `-TopUsers`, 57 `-DetailedBreakdown`: hiçbir zaman etkileri yoktu; artık verilirse uyarı ve rapor notu çıkar. Parametreler kaldırılmadı.
- 47, 49, 59, 63, 67, 68, 71: Graph beta → v1.0 (Faz 4.4, IP-10). Yalnızca devre dışı 55 beta kullanır.
- 47, 71: izin yalnızca `SecurityAlert.Read.All` (`SecurityEvents.Read.All` istenmiyor).
- 59: izin `BackupRestore-Configuration.Read.All` (Learn v1.0 belgesindeki izin; önceki `BackupRestore.Read.All` orada geçmiyor); tek `protectionPolicies` koleksiyonu.
- 49: "Durum" sütunu yerine "Aktif atama türü" (`Assigned` / `Activated`). 63: "Örnek sayısı" sütunu kaldırıldı. 68: "Katalog" (ad) sütunu eklendi.
- 08: başlangıç tarihi 90 güne kırpılmıyor; 180 günden eski aralıkta uyarı ve rapor notu.
- Ortak katman: `Get-M365GraphAll -Headers` (ör. `Prefer: include-unknown-enum-members`).

### Düzeltilenler
- **54:** eşitleme hataları hiçbir zaman görünmüyordu. Kullanıcı okuması `$select` göndermediği için Graph eşitleme alanlarını döndürmüyor, hata metni de Graph'ta olmayan `ErrorDetail` alanından okunuyordu. Artık alanlar isteniyor, hata `category`, `propertyCausingError`, `value` ile yazılıyor. Hatalı kullanıcı ve gruplar `-DaysBack` ve `-IncludeSyncDetails`'ten bağımsız listelenir; okunamayan kaynakta "Hatalı" kartı 0 yerine "Okunamadı" der. `-DaysBack` süzmesi artık gerçekten çalıştığı için hatasız, eski eşitlenmiş kullanıcılar varsayılan 7 günde listelenmez.
- **15:** ayarlanmamış oturum denetimleri (oturum sıklığı, kalıcı tarayıcı, Cloud App Security, uygulama kısıtlamaları) her ilkede "var" görünüyordu; artık `IsEnabled` okunuyor ve değer yazılıyor. Kimlik doğrulama gücü, kullanım koşulları, konuk kapsamı, kullanıcı eylemleri ve kimlik doğrulama bağlamı gösteriliyor. Yeni sütunlar: "Hariç platformlar", "Dahil konumlar", "Hariç konumlar".
- **40:** `-DetailedOutput` konuk satırlarında hesap durumu, oluşturma tarihi ve davet durumu boş kalıyor, her konuk için "Last Sign-In: Never" yazıyordu. Alanlar artık isteniyor; son oturum için 13 raporuna yönlendiriliyor (ek izin istenmedi).
- **70:** v1.0'da olmayan `isAssigned` okunduğu için **her uygulama "Atanmamış" görünüyordu**; atamalar artık uygulama başına okunuyor (yeni sütun "Atama sayısı", okunamayan "Okunamadı"). Uygulama başına bir ek çağrı yapılır.
- **33:** Windows uygulama koruma ilkeleri yalnızca Graph beta'da; v1.0 çağrısı hata verip varsayılan çalıştırmada tüm raporu durduruyordu. Artık iOS ve Android raporlanır, Windows "Okunamadı (yalnızca Graph beta)" görünür.
- **53:** çözülme durumu Graph'ın `isResolved` alanından; inceleme raporu yayımlanmış olaylar aktif sayılıyordu.
- **05:** varsayılan süzgeç dağıtım listelerini Microsoft 365 grubu sayıyor, güvenlik özellikli Microsoft 365 gruplarını atlıyordu; artık `groupTypes` içindeki `Unified` esas alınıyor. **69:** dağıtım listeleri "Microsoft 365" görünüyordu.
- **34:** "KA ilkesi uygulanan" kartı koşulu tutmayan, kapalı ve yalnızca rapor modundaki ilkeleri de sayıyordu; artık yalnızca `success` / `failure`.
- 21, 22, 24, 38: konsol özetindeki "Errors" her zaman 0'dı; artık okunamayan kaynak sayısını yazıyor. Satır başındaki düz `\n` metni düzeltildi.
- Okuma hatalarını yutan 24 scriptteki `catch` blokları artık raporda "Okunamayan kaynak" olarak görünüyor.
- 14: ayrıntısı okunamayan yöneticiler ve gruplar rapordan düşüyordu; Global Administrator sayısı grup ve servis sorumlusu atamalarını saymıyordu; servis sorumlularının risk düzeyi kullanıcılardan farklı hesaplanıyordu.
- 32: raporda iPadOS cihaz varsa script çöküyordu ve `-DeviceOS` hiç süzmüyordu.
- 40: konuk rolü adları yanlıştı (varsayılan "sınırlı" rol en kısıtlı gibi, en kısıtlı rol sıradan gibi görünüyordu).
- 04: "Critical" kota durumu hiç oluşmuyordu. 67: `-Status cancelled` hata veriyordu. 05: iç içe gruplar, cihazlar ve servis sorumluları kullanıcı olarak okunuyordu.
- 14: kullandığı `Microsoft.Graph.Groups` modülünü denetlemiyordu.
- 00: beklenmeyen bir hata olduğunda "All modules installed successfully" yazıp 0 dönüyordu; artık 1 döner.
- README içindekiler tablosundaki "Kimlik Doğrulama ve İzinler" bağlantısı GitHub'da çalışmıyordu. GitHub `İ` harfini çapada `i` + birleşen nokta (U+0307) olarak yazar; bağlantı buna göre düzeltildi. Statik test README'deki tüm iç bağlantıları denetler.
- 08 (Faz 5.2d): `-RecordType` değerleri Learn'deki kayıt türü adlarına eşleniyor; `Exchange` (`ExchangeAdmin`, `ExchangeItem`, `ExchangeItemGroup`), `Skype` (`SkypeForBusinessCmdlets`, `…PSTNUsage`, `…UsersBlocked`) ve `SecurityComplianceCenter` (`SecurityComplianceCenterEOPCmdlet`) önceden geçersiz ad olarak gönderiliyor, arama hata veriyordu. Birden çok türe denk gelen değerde her tür ayrı aranıp birleştiriliyor. `Yammer` için cmdlet'in kabul ettiği ad doğrulanamadığından açık bir hatayla duruluyor. Parametre değerleri değişmedi.
- 25 (Faz 5.2c): yönetici işlem listesi Learn'deki Entra adlarını kullanıyor ("Update user.", "Add user.", "Delete user.", "Reset user password.", "Remove member from role." vb.); önceki `Set-MsolUser` hiçbir denetim kaydıyla eşleşmezdi. `-Workload Exchange` / `Teams` artık geçerli kayıt türleriyle (`ExchangeAdmin`, `MicrosoftTeams`) arıyor; önceden geçersiz `RecordType` gönderildiği için arama hata verirdi. Yönetici kaydı `UserType = 2` ile tanınıyor; önceki `"Admin"` metin karşılaştırması hiçbir kayıtta tutmuyordu. Sahte veri gerçek biçime (sayısal `UserType`) çevrildi ve geçersiz `RecordType`'ı reddediyor.
- 40 (Faz 5.2b): Graph SDK'da olmayan `Get-MgPolicyExternalIdentitiesPolicy` çağrısı kaldırıldı. `externalIdentitiesPolicy` (dış kullanıcıların kiracıdan ayrılması) yalnızca Graph beta'da olduğu için okunmuyor; raporda "Okunamadı (yalnızca Graph beta)" satırı ve not olarak görünüyor. Önceden canlıda okuma hatası verirdi; sahte veri ise var olmayan cmdlet'i taklit ediyordu.
- 33, 70 (Faz 5.2): var olmayan `DeviceAppManagement.Read.All` izni yerine `DeviceManagementApps.Read.All`; önceden oturum açma başarısız olurdu.
- 34 (Faz 5.2): koşullu erişim sonucu SDK'daki `AppliedConditionalAccessPolicies` alanından okunuyor (önceden var olmayan `ConditionalAccessPolicies`); alanın dolması için `Policy.Read.All` isteniyor. Sahte veri de gerçek alan adına çevrildi.
- Ortak katman (Faz 5, SA-03): menüdeki `C:\IT-Raporlar` artık yeni oluşturulurken devralmayı kapatıyor (yalnızca çalıştıran hesap, Administrators, SYSTEM). Önceden `C:\` izinlerini devralıyor, raporlar makinedeki her hesaba açık oluyordu. Var olan klasörün izinlerine dokunulmaz.
- 10: düzenleyici `organizer_v2`, katılımcılar `participants_v2` ilişkisinden okunuyor; eski alanlar 30 Haziran 2026'dan beri boş dönüyordu. Katılımcıları okunamayan kayıt boş görünür ve raporda listelenir.
- 47: insider risk uyarıları `detectionSource = microsoftInsiderRiskManagement` ile (Prefer başlığıyla) seçiliyor; v1.0'da başlıksız `unknownFutureValue` döner.
- 49: principal adı / UPN / türü `$expand=principal` ile okunuyor (v1.0 bu ilişkiyi genişletmeden döndürmez).
- 59: saklama süresi `retentionSettings`'ten; iş yükü `@odata.type`'tan. 63: açıklama `descriptionForAdmins`'ten. 67: oluşturan `createdBy.displayName` / `email`'den; `-Status cancelled` v1.0 `canceled` ile eşleşiyor. 68: katalog `$expand=catalog`'dan.
- 21: denetim günlüğünde gerçek işlem adları (`Change user license.`, `Add member to role.` …) aranıyor; önceden Msol cmdlet adları aranıyordu.
- 24: dosya silme işlemleri dizi olarak gönderiliyor, geri dönüşüm kutusu aşamaları dahil; `-SiteUrl` `ObjectIds` ile filtreliyor (önceden GUID bekleyen `SiteIds`).
- 26: Defender algılamaları `RecordType` (`ThreatIntelligence`, `ThreatIntelligenceUrl`, `ThreatIntelligenceAtpContent`) ile okunuyor; `-RecipientAddress` alıcılara uygulanıyor.
- 07, 17, 38, 08, 21, 24, 25, 26: sayfalama; sonuçlar ilk sayfada sessizce kesilmiyor. Sınıra ulaşılırsa rapor "eksik sonuç" olarak işaretlenir.
- 38: `Get-MessageTraceV2`'ye geçildi; 10 günden uzun aralıkta kiracıda geçmiş arama işi (`Start-HistoricalSearch`) başlatılmıyor.
- 01: `-LicenseSkuId` SKU GUID'i ile boş rapor veriyordu; artık GUID veya `SkuPartNumber` kabul edilir.
- 01, 02, 04, 11, 14, 22: tek sonuç dönen sorgularda (`.Count`) StrictMode hatası; 14 `-RoleName` / `-GlobalAdminsOnly` ile her zaman duruyordu.
- 11: `-UnregisteredOnly` ile özet sayıları ve MFA oranı filtrelenmiş satırlardan hesaplanıyordu.
- 34: tarih filtresi yerel saati UTC olarak etiketliyordu.
- 51: risk düzeyi uyumluluktan türetilmiyor; `partnerReportedThreatState` okunuyor, veri yoksa `None`.
- 60: uygulama sahibi Microsoft / Kurum / Üçüncü taraf / Bilinmiyor olarak sınıflandırılıyor (önceden Microsoft dışı her şey "Kurum").
- 69: süre sonu ilkesi `Get-MgGroupLifecyclePolicy` ile okunuyor; süre sonu tarihi oluşturma tarihinden uydurulmuyor.
- 04, 05, 08, 11, 14, 15, 17, 21, 24, 25, 26: hata yollarındaki çıplak `exit` çıkış kodu 0 döndürüyordu; artık 1.
- 11: MFA yöntemleri okunamayan kullanıcı `Unknown` (önceden "Not Registered").
- 07: harici kullanıcıları okunamayan site raporda `Okunamadı` satırı olarak görünür.
- 26: okunamayan Defender ilkeleri ve denetim günlüğü raporda listelenir; hiçbir veri okunamazsa hata ile durur.
- 26 scriptte 56 veri okuması `-ErrorAction SilentlyContinue` yerine `Invoke-M365Read` kullanır; okunamayan kaynaklar raporda listelenir (aynı kaynak tekrarları tek satırda sayılır).
- README: Graph SDK'nın 429 yeniden deneme davranışı doğru anlatıldı (önceki "yeniden deneme yok" ifadesi yanlıştı).

### Değişenler
- 74 scriptte ortak katman yüklendikten sonraki 222 `Write-Host ... ; exit 1` bloğu `Stop-M365Script` çağrısına çevrildi. Çıkış kodları ve ekran çıktısı değişmedi (74 scriptin taraması önceki sürümle aynı).
- 11, 12, 75'e ön sürüm etiketi eklendi; 05, 08, 14, 15, 16, 17 ve 38'deki kalan "Production-ready" ifadeleri kaldırıldı.

### İlk düzeltmeler (Faz 1)

#### Düzeltilenler
- **12:** Graph SDK'da bulunmayan `Get-MgRiskySignIn` yerine `Get-MgAuditLogSignIn` (v1.0, yalnızca `AuditLog.Read.All`). Entra ID P2 yoksa açık hata.
- **10:** callRecords yalnızca app-only oturumda çalışır; delegated oturumda açık hata. v1.0 ve 30 günlük saklama sınırı.
- **03:** Alan adı tam eşleşmeyle ve `Get-AcceptedDomain` ile karşılaştırılıyor. Posta kişisi ve `[EX:]` hedefleri çözülüyor. Okunamayan kurallar `Unknown`.
- **Ortak katman:** Varsayılan çıktı hedefi scripti çalıştıran hesap. Oturumdaki kullanıcıya yazmak yalnızca açık tercihle (`M365_DELIVER_TO_INTERACTIVE_USER=1` veya menü).
- **11:** `[CmdletBinding()]` ve `Set-StrictMode` eklendi.

#### Değişenler
- **55:** Doğrulanamayan uç nokta nedeniyle varsayılan olarak devre dışı; `-Experimental` ile çalışır.
- **56:** Kişi bazlı iyilik / tükenmişlik tahminleri kaldırıldı (KVKK/GDPR). `-IncludeWellbeingMetrics` yalnızca uyarı verir.
- Script başlıklarındaki "Version 2.0 - Production Ready" ifadesi ön sürüm etiketiyle değiştirildi.
- README'ye "Bilinen Sorunlar" bölümü eklendi.

