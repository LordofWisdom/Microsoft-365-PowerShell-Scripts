# Microsoft 365 PowerShell Rapor Scriptleri

Microsoft 365 kiracılarını yönetmek, denetlemek ve raporlamak için hazırlanmış **76 PowerShell scripti** (`00`–`75`). Koleksiyon; Entra ID (Azure AD), Exchange Online, SharePoint/OneDrive, Microsoft Teams, Intune, Microsoft Defender, Microsoft Purview/Uyumluluk ve Power Platform alanlarını kapsar.

Bu fork'ta **75 rapor scriptinin tamamı** ortak bir HTML + Excel çıktı katmanına bağlanmıştır ve canlı Microsoft 365 veri kaynaklarını sorgular. Ancak scriptler şu ana kadar **yalnızca sahte (mock) veriyle** test edilmiştir; gerçek bir kiracıya karşı henüz doğrulanmamıştır.

> ⚠️ **Geliştirme durumu: ön sürüm (pre-release) / üretimde test edilmedi.** Scriptler gerçek bir Microsoft 365 kiracısında doğrulanmamıştır. İzin, lisans, istek sınırlama (throttling) ve beta API sorunlarıyla karşılaşabilirsiniz. Üretimde kullanmadan önce her scripti üretim dışı bir ortamda test edin.

> Scriptler "olduğu gibi" sunulur. Üretimde çalıştırmadan önce her birini inceleyip test edin.

> **Fork notu:** Bu fork, Ryan Adams'ın özgün projesinden ([Ryan-Adams57/Microsoft-365-PowerShell-Scripts](https://github.com/Ryan-Adams57/Microsoft-365-PowerShell-Scripts)) türetilmiştir ve [Mustafa Gültekin (@WisdomLord)](https://github.com/WisdomLord) tarafından sürdürülmektedir. Fork; raporları oturum açmış kullanıcının Masaüstüne yazan ortak bir HTML/Excel çıktı katmanı ekler ve 75 rapor scriptinin tamamını canlı Microsoft 365 veri kaynaklarına bağlar. Ayrıntılar için [HANDOVER.md](HANDOVER.md) dosyasına bakın.

## İçindekiler

- [Genel Bakış](#genel-bakış)
- [Ön Koşullar](#ön-koşullar)
- [Kimlik Doğrulama ve İzinler](#kimlik-doğrulama-ve-izinler)
- [Kurulum](#kurulum)
- [Kullanım](#kullanım)
- [Rapor Çıktısı](#rapor-çıktısı)
- [Script Dizini](#script-dizini)
- [Depo Yapısı](#depo-yapısı)
- [Bilinen Sınırlamalar](#bilinen-sınırlamalar)
- [Katkıda Bulunma](#katkıda-bulunma)
- [Teşekkür](#teşekkür)
- [Geliştirme Notları](#geliştirme-notları)
- [Lisans](#lisans)

## Genel Bakış

Bu depo, Microsoft 365 yöneticileri için `00`–`75` arası numaralandırılmış 76 raporlama ve denetim scripti içerir. Scriptler kiracı yapılandırmasını veya etkinlik verilerini okur ve sonucu **okunabilir bir HTML raporu** ile **Excel (.xlsx) dosyası** olarak kaydeder. Bu sayede raporlar zamanlanmış raporlama, güvenlik incelemeleri ve uyumluluk denetimleri için kullanılabilir.

Scriptler; tekrarlanabilir ve script tabanlı raporlama isteyen Microsoft 365 yöneticileri, güvenlik/uyumluluk ekipleri ve danışmanlar için tasarlanmıştır.

Bu fork'ın öne çıkan özellikleri:

- **Türkçe sunum:** Rapor başlıkları, sütun adları, özet kartları ve notlar Türkçe üretilir.
- **Tek tip çıktı:** Tüm scriptler aynı HTML + Excel katmanını (`_Common/M365-ReportOutput.ps1`) kullanır.
- **Harici modül gerekmez:** Çıktı katmanı ImportExcel veya Excel kurulumu istemez; doğrudan OpenXML yazar.
- **Doğru konum:** Rapor, scripti çalıştıran kişi değil, **oturumu açık kullanıcının Masaüstüne** kaydedilir (OneDrive'a taşınmış Masaüstü dahil).

## Ön Koşullar

- **PowerShell 5.1** veya **PowerShell 7+** (7+ önerilir).
- Çalıştıracağınız scriptlere göre ilgili Microsoft modülleri:
  - **Microsoft Graph PowerShell SDK** (`Microsoft.Graph.*`) — scriptlerin çoğu tarafından kullanılır.
  - **Exchange Online Management** (`ExchangeOnlineManagement`) — Exchange ve bazı uyumluluk scriptleri tarafından kullanılır (`Connect-IPPSSession` dahil).
  - **Microsoft Teams** (`MicrosoftTeams`), **SharePoint Online** (`Microsoft.Online.SharePoint.PowerShell`), **Power BI** (`MicrosoftPowerBIMgmt`), **Power Platform** (`Microsoft.PowerApps.Administration.PowerShell`) ve Intune modülleri — ilgili hizmetleri hedefleyen scriptler için.
- Uygun Microsoft 365 yönetici rolleri ve gerektiğinde ilgili lisanslar (örneğin bazı Identity Protection ve Privileged Identity Management verileri uygun Microsoft Entra ID lisansını gerektirir).

Eksik modüller script çalışırken **otomatik olarak kurulur** (`Assert-M365Modules`, varsayılan olarak `CurrentUser` kapsamı). Toplu kurulum için `00-Install-M365Modules.ps1` scripti de kullanılabilir.

## Kimlik Doğrulama ve İzinler

Scriptler hedefledikleri hizmete uygun bağlantı yöntemini kullanır: `Connect-MgGraph` (Microsoft Graph), `Connect-ExchangeOnline`, `Connect-IPPSSession` (Güvenlik ve Uyumluluk), `Connect-MicrosoftTeams`, `Connect-SPOService`, `Connect-PowerBIServiceAccount` veya `Add-PowerAppsAccount` (Power Platform). Script Dizini tablosundaki **Bağlantı** sütunu her scriptin kullandığı yöntemi gösterir.

Mevcut bir oturum varsa yeniden kullanılır; scriptler varsayılan olarak oturumu **kapatmaz**. Oturumu kapatmak için scripte `-Disconnect` parametresini ekleyin.

Scriptlerin istediği izinler hakkında ayrıntı için script kaynağını inceleyin. Yorum tabanlı yardım (comment-based help) henüz tüm scriptlerde mevcut değildir.

## Kurulum

```powershell
# 1. Depoyu klonlayın
git clone https://github.com/WisdomLord/Microsoft-365-PowerShell-Scripts.git
cd Microsoft-365-PowerShell-Scripts

# 2. Gerekli modülleri kurun
.\00-Install-M365Modules.ps1
```

Git kullanmıyorsanız depoyu ZIP olarak indirip açabilirsiniz.

Script imzalama ilkesi çalıştırmayı engelliyorsa, geçerli oturum için şunu kullanabilirsiniz:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

## Kullanım

Bir scriptin yardımını görüntüleyin (yorum tabanlı yardım mevcut olan scriptlerde):

```powershell
Get-Help .\01-Get-M365UserLicenseReport.ps1 -Full
```

Bir scripti çalıştırın (oturum açmanız ve istenen izinlere onay vermeniz istenir):

```powershell
.\01-Get-M365UserLicenseReport.ps1
```

Tüm rapor scriptleri şu ortak parametreleri destekler:

| Parametre | Açıklama |
| --- | --- |
| `-OutputDirectory <yol>` | Raporun kaydedileceği klasör. Verilmezse konum ekranda sorulur. |
| `-NoPrompt` | Soru sormadan doğrudan Masaüstüne kaydeder. |
| `-Disconnect` | Script sonunda açık oturumu kapatır. |

Konum sorulmadığında varsayılan hedef Masaüstüdür. Farklı bir varsayılan için `M365_REPORT_DIR` ortam değişkenini kullanabilirsiniz. Etkileşimli menü şu seçenekleri sunar: Masaüstü, Belgeler, İndirilenler, `C:\IT-Raporlar`, NAS/UNC yolu, özel yol ve son kullanılan klasör.

Parametre adları scripte göre değişebilir; ilgili scriptin kaynağını veya varsa `-Full` yardımını inceleyin.

## Rapor Çıktısı

Her başarılı çalıştırma iki dosya üretir:

- **HTML raporu** — Tarayıcıda açılır; özet kartları, aranabilir ve sıralanabilir tablo, renkli durum etiketleri ve notlar içerir. Koyu/açık tema desteği vardır; yazdırmaya uygundur.
- **Excel (.xlsx)** — Filtrelenebilir başlıklar, sabit başlık satırı ve yazdırma sayfası ayarlarıyla birlikte kaydedilir.

Raporlar Türkçe başlık ve etiketlerle üretilir. Dosya adları, farklı sistemlerde sorun çıkarmaması için ASCII karakterlerle oluşturulur (örneğin `M365_Lisans_Raporu_2026-12-08_0444.xlsx`).

Çıktı katmanının diğer özellikleri:

- Rapor, admin yetkisiyle veya başka bir kullanıcı kimliğiyle çalıştırılsa bile **oturumu açık kullanıcının** Masaüstüne yazılır.
- Yazılamayan bir konum seçilirse uyarı verilir ve Masaüstüne dönülür.
- Son kullanılan klasör `%ProgramData%\M365Reports\ayarlar.json` dosyasında saklanır.

## Script Dizini

Depo **76 script** içerir (`00`–`75`). Aşağıdaki tablo bu fork'un güncel durumunu yansıtır.

**Durum değerleri:**

- **Yardımcı** — Modül kurulumu gibi destek scripti.
- **Hazır (mock)** — Ortak HTML/Excel çıktı katmanına bağlıdır ve sahte veriyle uçtan uca test edilmiştir; canlı kiracı doğrulaması beklemektedir.

> **Canlı kiracı doğrulaması bekleyenler:** Beta Graph uçları, ek lisans veya özel izin gerektiren scriptlerin gerçek kiracıda ayrıca denenmesi gerekir — özellikle `10` (CallRecords), `47`/`71` (alerts_v2), `49` (PIM), `58` (yerel ağ testi), `59` (Backup beta) ve `67` (attackSimulation).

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
| 10-Get-M365TeamsMeetingAttendanceReport | Teams toplantı katılım raporu | Microsoft Graph (CallRecords) | Hazır (mock) |
| 11-Get-M365MFAStatusReport | MFA durum raporu | Microsoft Graph | Hazır (mock) |
| 12-Get-M365RiskySignInsReport | Riskli oturum açmalar raporu (Entra ID Identity Protection) | Microsoft Graph | Hazır (mock) |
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
| 55-Get-ComplianceManagerAssessmentsReport | Compliance Manager değerlendirmeleri raporu | Microsoft Graph (beta) | Hazır (mock) |
| 56-Get-VivaInsightsAdoptionReport | Viva Insights benimseme raporu | Microsoft Graph | Hazır (mock) |
| 57-Get-M365UsageAnalyticsReport | M365 kullanım analitiği raporu | Microsoft Graph | Hazır (mock) |
| 58-Get-NetworkConnectivityReport | Ağ bağlantısı raporu | Yerel ağ (DNS + TCP) | Hazır (mock) |
| 59-Get-BackupPoliciesReport | Yedekleme ilkeleri raporu | Microsoft Graph (beta) | Hazır (mock) |
| 60-Get-ServicePrincipalPermissionsReport | Servis sorumlusu izinleri raporu | Microsoft Graph | Hazır (mock) |
| 61-Get-EOPAdvancedConfigReport | Exchange Online Protection gelişmiş yapılandırma raporu | Exchange Online | Hazır (mock) |
| 62-Get-PowerPlatformDLPPoliciesReport | Power Platform DLP ilkeleri raporu | Power Platform | Hazır (mock) |
| 63-Get-AzureADAccessReviewsReport | Entra ID erişim gözden geçirmeleri raporu | Microsoft Graph | Hazır (mock) |
| 64-Get-TeamsAppPermissionsReport | Teams uygulama izinleri raporu | Microsoft Teams (Get-TeamsApp) | Hazır (mock) |
| 65-Get-SharePointSiteCollectionsReport | SharePoint site koleksiyonları raporu | SharePoint Online | Hazır (mock) |
| 66-Get-ExchangeMailboxDatabasesReport | Exchange posta kutusu dağılımı raporu | Exchange Online | Hazır (mock) |
| 67-Get-DefenderAttackSimulationReport | Defender saldırı simülasyonu raporu | Microsoft Graph (beta) | Hazır (mock) |
| 68-Get-AzureADEntitlementManagementReport | Entra ID erişim paketleri raporu | Microsoft Graph | Hazır (mock) |
| 69-Get-M365GroupsExpirationReport | M365 grup süre sonu raporu | Microsoft Graph | Hazır (mock) |
| 70-Get-IntuneAppInventoryReport | Intune uygulama envanteri | Microsoft Graph REST (DeviceAppManagement) | Hazır (mock) |
| 71-Get-CloudAppSecurityReport | Defender for Cloud Apps uyarı raporu | Microsoft Graph (Security, alerts_v2) | Hazır (mock) |
| 72-Get-M365LicenseUsageTrendsReport | Lisans kullanım trendleri raporu | Microsoft Graph | Hazır (mock) |
| 73-Get-SharePointHubSitesReport | SharePoint hub siteleri raporu | SharePoint Online | Hazır (mock) |
| 74-Get-TeamsPoliciesInventoryReport | Teams ilkeleri envanteri | Microsoft Teams | Hazır (mock) |
| 75-Get-AzureADAuthenticationMethodsReport | Entra ID kimlik doğrulama yöntemleri raporu | Microsoft Graph (Reports) | Hazır (mock) |

Script durumlarının ayrıntılı ve güncel dökümü [HANDOVER.md](HANDOVER.md) dosyasındadır.

## Depo Yapısı

Scriptler, mantıklı bir sırada sıralanmaları için depo kökünde `00`–`75` arası numaralandırılmıştır. `1`–`9` arası numaralar doğru sıralama için sıfırla doldurulmuştur (`01`–`09`). Numaralandırma ilgili alanları kabaca gruplar: kimlik ve lisanslama, Exchange, Teams, Intune, Defender, Purview/Uyumluluk ve Power Platform.

- `00-Install-M365Modules.ps1` — modül kurulum yardımcısı.
- `01`–`75` — tek tek raporlama/denetim scriptleri (durumları için tabloya bakın).
- `_Common/M365-ReportOutput.ps1` — HTML + Excel çıktı katmanı.
- `_Common/dev/` — geliştirme ve test araçları (`mocks.ps1`, `parse-check.ps1`, `smoke-test.ps1`, `patch_helper.py`).
- `HANDOVER.md` — geliştirme/devir notları, ayrıntılı script durum tablosu ve test komutları.
- `README.md` — bu dosya.
- `LICENSE` — depo lisansı.

## Bilinen Sınırlamalar

- **Canlı kiracı doğrulaması yok:** Scriptler yalnızca sahte veriyle test edilmiştir. Gerçek kiracıda izin, lisans ve beta API davranışları doğrulanmalıdır.
- **Masaüstü senaryoları:** Normal kullanıcı senaryosu Windows PowerShell 5.1'de doğrulanmıştır. "Yönetici olarak çalıştır", "farklı kullanıcı olarak çalıştır", OneDrive'a taşınmış Masaüstü ve Entra ID'ye katılmış cihaz senaryoları hâlâ elle denenmelidir.
- **NAS/UNC:** Kimlik doğrulaması gerektiren paylaşımlar için kimlik bilgisi desteği (`net use`) henüz yoktur.
- **Otomatik modül kurulumu:** Gerçek PowerShell Galerisi'ne karşı denenmemiştir (internet ve uygun ilkeler gerekir).
- **Yardım metinleri:** Yorum tabanlı yardım henüz tüm scriptlerde mevcut değildir. Kullanmadan önce script kaynağını inceleyin.
- **Doğrulama:** Her scripti üretim dışı bir kiracıda test etmeden üretimde kullanmayın.

## Katkıda Bulunma

Katkı ve geri bildirimler memnuniyetle karşılanır:

- Hata bildirmek, yeni bir script istemek veya iyileştirme önermek için **issue** açın. Lütfen script adını ve varsa hata çıktısını ekleyin.
- Düzeltme veya geliştirme için **pull request** gönderin. Değişiklikleri odaklı tutun ve scriptin gerektirdiği yeni izinleri belirtin.

## Teşekkür

Bu depo, topluluktan gelen değerli geri bildirimlerden yararlanmıştır. Özellikle teşekkürler:

- **[Ryan Adams](https://github.com/Ryan-Adams57)** — Özgün projenin yazarı.
- **[Snickasaurus](https://github.com/Snickasaurus)** — Depoyu doğrudan iyileştiren çeşitli öneriler için:
  - Tüm scriptlerde modül kurulumunu tek yerde toplamak amacıyla `00-Install-M365Modules.ps1` oluşturulmasını önermek.
  - 1–9 arası scriptlerin doğru sıralanması için sıfırla doldurulmasını tavsiye etmek.
  - `12-Get-M365RiskySignInsReport.ps1` dosyasının bir şablon olduğunu belirtmek.
  - 42–50 arası scriptlerdeki biçimlendirme sorunlarını (fazladan eğik çizgiler) bildirmek.

## Geliştirme Notları

Bu fork, yapay zekâ desteğiyle geliştirilmiştir. Yapay zekâ tarafından üretilen kod ve belgeler gözden geçirilmiş olup sorumluluğu bakımcıya aittir.

- **Yapay zekâ kod asistanı:** Claude Code (Anthropic); model: `deepseek-v4.1-flash`
- **Çalışma ortamı:** Windows PowerShell 5.1 ve PowerShell 7+
- **Kullanılan/referans verilen Microsoft modülleri:** `Microsoft.Graph.*` (Authentication, DeviceManagement), `MicrosoftTeams`, `ExchangeOnlineManagement`, Power Platform yönetim modülleri
- **Sürüm kontrolü:** Git / GitHub

Test komutları ve ayrıntılı devir notları için [HANDOVER.md](HANDOVER.md) dosyasına bakın.

## Lisans

Bu proje, depoda bulunan [LICENSE](LICENSE) dosyasının koşulları altında lisanslanmıştır (MIT).
