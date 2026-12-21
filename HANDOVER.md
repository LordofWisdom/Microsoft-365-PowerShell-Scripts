# DEVİR NOTU — M365 raporlarını HTML + Excel olarak masaüstüne yazdırma

Hedef: Her rapor scripti, çalıştığı bilgisayarda **oturumu açık kullanıcının Masaüstüne** (admin yetkisiyle veya başka
kullanıcı kimliğiyle çalıştırılsa bile) okunabilir **HTML** ve **Excel (.xlsx)** dosyası bıraksın. Kayıt yeri ekranda sorulsun
(Enter = Masaüstü), ileride NAS / başka klasör seçilebilsin.

## Durum
- Ortak katman hazır: `src/M365Reports/Core/ReportOutput.ps1`, `_Common/M365-ReportOutput.ps1` onu yükler (Faz 6.1; harici modül gerektirmez; PS 5.1 ve 7+).
- Bağlanan scriptler: **01–75** (aşağıdaki tabloda ✅) — hepsi ortak yardımcılara geçirildi; yalnızca `00-Install-M365Modules` yardımcı betiği tablo dışı.
- **Windows PowerShell 5.1 üzerinde uçtan uca test edildi (2026-12-08):** masaüstü tespiti, HTML+XLSX üretimi,
  Türkçe karakterler, rozet/özet. Mock Graph/Exchange verisiyle **9 scriptin tamamı** rapor üretti
  (9 HTML + 9 XLSX; zip bütünlüğü, openpyxl açılışı, Türkçe sayfa/başlıklar ve satır sayıları doğrulandı).
- Yazılanlar/sağlamlaştırılanlar:
  - Eksik modülde script durur ve `00`'a yönlendirir (`Assert-M365Modules`; IP-11 öncesinde otomatik kuruluyordu).
  - Graph/Exchange oturumu **yeniden kullanılır**, script sonunda kapatılmaz (isteğe bağlı `-Disconnect`).
  - OneDrive'a taşınmış Masaüstü için kullanıcının **kendi ortam değişkenleri** ile yol çözümü.
  - Kaynaktan gelen hatalar düzeltildi: 16 dosyada geçersiz `"$Level: $Message"` (→ `${Level}`),
    13'te bozuk blok, ~57 yerde StrictMode'da patlayan `(pipeline).Count` (→ `@(...).Count`),
    tüm `.ps1` dosyaları UTF-8 **BOM**'a çevrildi (73 dosya).
- Kalan scriptlerde aşağıdaki kalıp uygulanacak.

## Ortak katman ne yapar
| Fonksiyon | Görev |
|---|---|
| `Export-M365Report` | Ana giriş. HTML + XLSX (+ isteğe bağlı CSV) üretir, konumu sorar, HTML'i açmayı önerir. |
| `Get-M365InteractiveUser` | explorer.exe sahibini bulur → SID → profil yolu → Masaüstü/Belgeler/İndirilenler (OneDrive taşımaları dahil, `User Shell Folders` ham değerinden). |
| `Expand-M365UserPath` | `%VAR%` ifadelerini **kullanıcının kendi** ortam değişkenleriyle genişletir (OneDrive redirect düzeltmesi). |
| `Assert-M365Modules` | Gerekli modülleri denetler; eksikse durur, `requirements.psd1`'deki sürümden farklıysa uyarır. env `M365_AUTO_INSTALL_MODULES=1`: sabit sürümü kurar (`-Scope CurrentUser/AllUsers`; `-NoAutoInstall` bunu ezer). |
| `Connect-M365GraphService` | Var olan Graph oturumunu yeniden kullanır; eksik izin varsa yeniden yetkilendirir. |
| `Connect-M365ExchangeOnline` | Mevcut Exchange Online oturumunu yeniden kullanır, yoksa bağlanır. |
| `Connect-M365PowerPlatform` | Power Platform oturumunu yeniden kullanır, yoksa `Add-PowerAppsAccount` ile bağlanır. |
| `Connect-M365PowerBI` | Power BI oturumunu yeniden kullanır, yoksa `Connect-PowerBIServiceAccount` ile bağlanır. |
| `Connect-M365SharePoint` | SharePoint oturumunu yeniden kullanır; admin URL'si verilmezse Graph'tan (`InitialDomain`) bulur. |
| `Connect-M365Compliance` | Security & Compliance (IPPS) oturumunu yeniden kullanır, yoksa `Connect-IPPSSession` ile bağlanır. |
| `Get-M365GraphAll` | Graph REST ucunu `@odata.nextLink` ile tüm sayfaları dolaşarak okur. |
| `Get-M365PropPath` | Noktalı yoldan (`Internal.properties.creator`) StrictMode güvenli özellik okur. |
| `Close-M365Session` | Varsayılan olarak bağlı **bırakır**; yalnızca `-Disconnect` ile kapatır (Graph, Exchange, Power Platform, Power BI). |
| `Resolve-M365OutputDirectory` | Öncelik: `-OutputDirectory` → env `M365_REPORT_DIR` → (`-NoPrompt`/etkileşimsiz ise Masaüstü) → menü. |
| Menü kısayolları | 1 Masaüstü (varsayılan) · 2 Belgeler · 3 İndirilenler · 4 `C:\IT-Raporlar` · 5 NAS/UNC (kaydedilir) · 6 Özel yol · 7 Son kullanılan |
| Ayar dosyası | `%APPDATA%\M365Reports\ayarlar.json` (son klasör, NAS yolu; çalıştıran hesaba özel). Eski `%ProgramData%` dosyası okunmaz (IP-22). env `M365_REPORT_ALLOWED_UNC_HOSTS`: izinli UNC sunucuları. |

Yazılamayan konumda uyarı verir ve Masaüstüne düşer.

## Bir scripti bağlama kalıbı (her script için aynı adımlar)
1. `param(...)` içindeki `$ExportPath` parametresini kaldır; yerine ekle:
   `[string]$OutputDirectory`, `[switch]$NoPrompt` ve `[switch]$Disconnect`.
2. `Set-StrictMode` satırından sonra ortak dosyayı yükle (örnek: 01 numaralı script'in başı).
3. Modül denetim/kurulum bloğunu şununla değiştir:
   `Assert-M365Modules -Modules @('Microsoft.Graph.X', ...)` (try/catch içinde).
4. Bağlantı bloğunu şununla değiştir (Graph için):
   `$context = Connect-M365GraphService -Scopes @('User.Read.All', ...)`
   (Exchange için: `Connect-M365ExchangeOnline`).
5. `Export-Csv`, `Report Location`, `Read-Host "open CSV"` / `Invoke-Item $ExportPath` satırlarını sil.
6. Sonuç bloğunun sonuna `Export-M365Report` çağrısını ekle:
   - `-Columns @(@{Name='Özellik';Label='Türkçe başlık'}, ...)` (sıra = Excel/HTML sütun sırası)
   - `-Summary @(@{Label='...';Value=...;Tone='ok|warn|bad'})` (üstteki kartlar)
   - `-BadgeRules @{ Kolon = @{ 'Değer'='ok|warn|bad|info' } }` (renkli etiketler; bool için `'True'/'False'`)
   - `-Notes @('öneri 1', ...)`, `-BaseName 'M365_Ascii_Dosya_Adi'`
   - `-OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt`
7. Sondaki `Disconnect-*` bloğunu `Close-M365Session -Disconnect:$Disconnect` ile değiştir.
8. `grep '$ExportPath'` → sıfır sonuç olmalı (StrictMode'da kalan referans hata verir).
   Ayrıca tek nesne dönebilecek pipeline'larda `.Count` kullanma: `@(...).Count` yaz.

`_Common/dev/patch_helper.py` bu adımları otomatikleştirir (`patch(dosya, strict_var_mi, cagri_metni, acma_blogu_turu)`);
her script için sadece sütun/özet/rozet çağrısını yazmak yeterli. Elle düzenleme gereken yerler (farklı değişken adları,
birden fazla çıktı tablosu, `Write-Host` ile bitmeyen akışlar) için script'e bakıp uyarla.

## Test (Windows PowerShell 5.1 — bu makinede doğrulandı)
```powershell
# Sözdizimi (tüm .ps1)
powershell -NoProfile -ExecutionPolicy Bypass -File _Common\dev\parse-check.ps1

# Ortak katman smoke testi (masaüstü tespiti + HTML/XLSX)
powershell -NoProfile -ExecutionPolicy Bypass -File _Common\dev\smoke-test.ps1

# Bir rapor scriptini sahte veriyle uçtan uca çalıştır
powershell -NoProfile -ExecutionPolicy Bypass -Command "& { . .\_Common\dev\mocks.ps1; & .\02-Get-M365InactiveUsersReport.ps1 -NoPrompt -OutputDirectory $env:TEMP\m365test }"
```
`mocks.ps1` sahte Graph/Exchange cmdlet'leri tanımlar (Get-MgUser, Get-MgSubscribedSku, Get-Mailbox, ...).
Yeni scriptler için gereken sahteleri buraya ekle. Üretilen `.xlsx`'i `openpyxl` ile doğrula, `.html`'i tarayıcıda gör.

## Test durumu / kalan doğrulamalar
- `Get-M365InteractiveUser`: (a) **normal kullanıcı senaryosu Windows 5.1'de doğrulandı** (explorer.exe sahibi → doğru SID/profil/Masaüstü).
  Hâlâ elle denenmeli: (b) "yönetici olarak çalıştır" aynı hesapla, (c) "farklı kullanıcı olarak çalıştır" (admin kimliği),
  (d) OneDrive'a taşınmış Masaüstü, (e) Entra ID'ye katılmış PC. (b-d için kod hazır; UAC/oturum gerektirir.)
- NAS/UNC yazma: kimlik doğrulama gerektiren paylaşımlar için `net use` / kimlik bilgisi isteme henüz YOK (yapılacaklar).
- Excel dosyaları OpenXML'e göre yazılıyor; `openpyxl` ile açılıp doğrulandı (zip bütünlüğü + sayfalar + Türkçe başlıklar).
- Otomatik modül kurulumu gerçek PSGallery'ye karşı denenmedi (internet/tenant gerekir).

## Yapılacaklar (öncelik sırasıyla)
1. Windows'ta kalan masaüstü senaryolarını (b–e) gerçek makinede doğrula.
2. ~~Kalan Functional/Placeholder scriptleri bağla~~ — tamamlandı (2026-12-10): 01–75 ortak çıktı katmanına bağlı ve mock veriyle test edildi.
3. Yeni API tabanlı scriptlerin (10, 47, 49, 58, 59, 67, 71 …) gerçek tenant'ta izin/lisans davranışını doğrula (E5/Teams Premium, beta Graph uçları).
4. NAS için kimlik bilgisi desteği (`-Credential` + `net use`) ve isteğe bağlı `-OutputDirectory` varsayılanını ayar dosyasından okuma.
5. İsteğe bağlı: tüm raporları tek klasöre toplayan `Run-AllReports.ps1`.

## Script durumu (README'den)
| # | Script | Durum | Bağlantı | Rapor çıktısı |
|---|---|---|---|---|
| 00 | Install-M365Modules | Utility | - (module installer) | ⬜ Sırada |
| 01 | Get-M365UserLicenseReport | Functional | Microsoft Graph | ✅ Bitti |
| 02 | Get-M365InactiveUsersReport | Functional | Microsoft Graph | ✅ Bitti |
| 03 | Get-M365ExternalForwardingReport | Functional | Exchange Online | ✅ Bitti |
| 04 | Get-M365MailboxSizeReport | Functional | Exchange Online | ✅ Bitti |
| 05 | Get-M365GroupMembershipsReport | Functional | Microsoft Graph | ✅ Bitti |
| 06 | Get-M365OneDriveUsageReport | Functional | SharePoint Online + Microsoft Graph | ✅ Bitti |
| 07 | Get-M365SharePointExternalSharingReport | Functional | SharePoint Online | ✅ Bitti |
| 08 | Search-M365UnifiedAuditLog | Functional | Exchange Online | ✅ Bitti |
| 09 | Get-M365RoomMailboxUsageReport | Functional | Exchange Online | ✅ Bitti |
| 10 | Get-M365TeamsMeetingAttendanceReport | Functional (Graph callRecords) | Microsoft Graph (CallRecords) | ✅ Bitti |
| 11 | Get-M365MFAStatusReport | Functional | Microsoft Graph | ✅ Bitti |
| 12 | Get-M365RiskySignInsReport | Functional | Microsoft Graph | ✅ Bitti |
| 13 | Get-M365GuestUsersAuditReport | Functional (gerçek konuk denetimi) | Microsoft Graph | ✅ Bitti |
| 14 | Get-M365PrivilegedRoleAssignmentsReport | Functional | Microsoft Graph | ✅ Bitti |
| 15 | Get-M365ConditionalAccessPoliciesReport | Functional | Microsoft Graph | ✅ Bitti |
| 16 | Get-M365MailFlowRulesReport | Functional | Exchange Online | ✅ Bitti |
| 17 | Get-M365SpamMalwareReport | Functional | Exchange Online | ✅ Bitti |
| 18 | Get-M365TeamsLifecycleReport | Functional | Microsoft Teams | ✅ Bitti |
| 19 | Get-M365TeamsExternalAccessReport | Functional | Microsoft Teams | ✅ Bitti |
| 20 | Get-M365SharePointInactiveSitesReport | Functional | SharePoint Online | ✅ Bitti |
| 21 | Audit-M365LicenseAssignmentChanges | Functional | Exchange Online | ✅ Bitti |
| 22 | Get-M365UnusedLicensesReport | Functional | Microsoft Graph | ✅ Bitti |
| 23 | Get-M365MailboxPermissionsReport | Functional | Exchange Online | ✅ Bitti |
| 24 | Audit-M365FileDeletionReport | Functional | Exchange Online | ✅ Bitti |
| 25 | Audit-M365AdminActivityReport | Functional | Exchange Online | ✅ Bitti |
| 26 | Get-M365DefenderThreatProtectionReport | Functional | Exchange Online | ✅ Bitti |
| 27 | Get-M365DLPPolicyReport | Functional | Security & Compliance (IPPS) | ✅ Bitti |
| 28 | Get-PowerPlatformEnvironmentReport | Functional | Power Platform (Add-PowerAppsAccount) | ✅ Bitti |
| 29 | Get-PowerAutomateFlowsInventory | Functional | Power Platform (Add-PowerAppsAccount) | ✅ Bitti |
| 30 | Get-PowerAppsUsageReport | Functional | Power Platform (Add-PowerAppsAccount) | ✅ Bitti |
| 31 | Get-PowerBIWorkspaceReport | Functional | Power BI | ✅ Bitti |
| 32 | Get-IntuneDeviceComplianceReport | Functional | Microsoft Graph (DeviceManagement) | ✅ Bitti |
| 33 | Get-IntuneAppProtectionPoliciesReport | Functional | Microsoft Graph REST (DeviceAppManagement) | ✅ Bitti |
| 34 | Get-AzureADConditionalAccessSignInLogs | Functional | Microsoft Graph | ✅ Bitti |
| 35 | Get-M365RetentionPoliciesReport | Functional | Security & Compliance (IPPS) | ✅ Bitti |
| 36 | Get-M365eDiscoveryCasesReport | Functional | Security & Compliance (IPPS) | ✅ Bitti |
| 37 | Get-M365SensitivityLabelsReport | Functional | Security & Compliance (IPPS) | ✅ Bitti |
| 38 | Get-ExchangeAdvancedMessageTrace | Functional | Exchange Online | ✅ Bitti |
| 39 | Get-ExchangeJournalingArchivingReport | Functional | Exchange Online | ✅ Bitti |
| 40 | Get-AzureADB2BCollaborationReport | Functional | Microsoft Graph | ✅ Bitti |
| 41 | Get-AzureADIdentityProtectionReport | Functional | Microsoft Graph | ✅ Bitti |
| 42 | Get-TeamsChannelAnalyticsReport | Functional | Microsoft Teams | ✅ Bitti |
| 43 | Get-TeamsVoiceCallingReport | Functional (gerçek sesli kullanıcı envanteri) | Microsoft Teams (Get-CsOnlineUser) | ✅ Bitti |
| 44 | Get-IntuneConfigurationProfilesReport | Functional (gerçek profil envanteri) | Microsoft Graph (DeviceManagement) | ✅ Bitti |
| 45 | Get-MobileDeviceManagementReport | Functional (gerçek MDM cihaz envanteri) | Microsoft Graph (DeviceManagement) | ✅ Bitti |
| 46 | Get-CommunicationComplianceReport | Functional (gerçek gözetim ilkeleri) | Security & Compliance (IPPS) | ✅ Bitti |
| 47 | Get-InsiderRiskManagementReport | Functional (Graph alerts_v2) | Microsoft Graph (Security) | ✅ Bitti |
| 48 | Get-InformationBarriersReport | Functional (gerçek bilgi engeli ilkeleri) | Security & Compliance (IPPS) | ✅ Bitti |
| 49 | Get-AzureADPIMReport | Functional (roleManagement PIM) | Microsoft Graph | ✅ Bitti |
| 50 | Get-MicrosoftSecureScoreReport | Functional (gerçek Secure Score) | Microsoft Graph | ✅ Bitti |
| 51 | Get-DefenderEndpointDeviceReport | Functional (Uyumluluktan türetilen risk) | Microsoft Graph | ✅ Bitti |
| 52 | Get-AzureADAppRegistrationsReport | Functional | Microsoft Graph | ✅ Bitti |
| 53 | Get-ServiceHealthIncidentsReport | Functional | Microsoft Graph | ✅ Bitti |
| 54 | Get-HybridIdentityADConnectReport | Functional | Microsoft Graph | ✅ Bitti |
| 55 | Get-ComplianceManagerAssessmentsReport | Functional (uyumluluk puanı; değerlendirme listesi Graph'ta yok) | Microsoft Graph (beta) | ✅ Bitti |
| 56 | Get-VivaInsightsAdoptionReport | Functional (tahmini iyilik metrikleri) | Microsoft Graph | ✅ Bitti |
| 57 | Get-M365UsageAnalyticsReport | Functional | Microsoft Graph | ✅ Bitti |
| 58 | Get-NetworkConnectivityReport | Functional (DNS + TCP testi) | Yerel ağ (Dns/TcpClient) | ✅ Bitti |
| 59 | Get-BackupPoliciesReport | Functional (Graph Backup) | Microsoft Graph (beta) | ✅ Bitti |
| 60 | Get-ServicePrincipalPermissionsReport | Functional (gerçek SP + izin envanteri) | Microsoft Graph | ✅ Bitti |
| 61 | Get-EOPAdvancedConfigReport | Functional (gerçek EOP ilkeleri) | Exchange Online | ✅ Bitti |
| 62 | Get-PowerPlatformDLPPoliciesReport | Functional (gerçek DLP ilkeleri) | Power Platform | ✅ Bitti |
| 63 | Get-AzureADAccessReviewsReport | Functional (gerçek erişim incelemesi tanımları) | Microsoft Graph | ✅ Bitti |
| 64 | Get-TeamsAppPermissionsReport | Functional (gerçek uygulama kataloğu) | Microsoft Teams (Get-TeamsApp) | ✅ Bitti |
| 65 | Get-SharePointSiteCollectionsReport | Functional (gerçek envanter) | SharePoint Online | ✅ Bitti |
| 66 | Get-ExchangeMailboxDatabasesReport | Functional (posta kutusu dağılımı) | Exchange Online | ✅ Bitti |
| 67 | Get-DefenderAttackSimulationReport | Functional (Graph attackSimulation) | Microsoft Graph (beta) | ✅ Bitti |
| 68 | Get-AzureADEntitlementManagementReport | Functional (gerçek erişim paketleri) | Microsoft Graph | ✅ Bitti |
| 69 | Get-M365GroupsExpirationReport | Functional (grup süre sonu ilkesi) | Microsoft Graph | ✅ Bitti |
| 70 | Get-IntuneAppInventoryReport | Functional (Placeholder'dan gerçek envantere çevrildi) | Microsoft Graph REST (DeviceAppManagement) | ✅ Bitti |
| 71 | Get-CloudAppSecurityReport | Functional (Graph alerts_v2) | Microsoft Graph (Security) | ✅ Bitti |
| 72 | Get-M365LicenseUsageTrendsReport | Functional (SKU doluluk anlık görüntüsü) | Microsoft Graph | ✅ Bitti |
| 73 | Get-SharePointHubSitesReport | Functional (gerçek envanter) | SharePoint Online | ✅ Bitti |
| 74 | Get-TeamsPoliciesInventoryReport | Functional (gerçek Teams ilkeleri) | Microsoft Teams | ✅ Bitti |
| 75 | Get-AzureADAuthenticationMethodsReport | Functional | Microsoft Graph (Reports) | ✅ Bitti |

> Uyarı: README'ye göre bazı scriptler *Partial/Placeholder*; bunlar gerçek veri çekmiyor olabilir.
> Kodlama: `.ps1` dosyaları **UTF-8 BOM** ile kaydedilmeli (Windows PowerShell 5.1'de Türkçe karakterler için).
