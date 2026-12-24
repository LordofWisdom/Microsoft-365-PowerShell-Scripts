# PowerShell Uyumluluğu

Her rapor hangi PowerShell sürümünde çalışır? Kısa yanıt: **hepsi için Windows PowerShell 5.1 kullanın.** PowerShell 7 yalnızca aşağıdaki tabloda yazan raporlar için uygundur.

Tablo, [requirements.psd1](../src/M365Reports/requirements.psd1) dosyasındaki modül sürümlerine ve Microsoft belgelerine göre 2026-12-22'de hazırlandı. Modüller gerçek bir kiracıda denenmedi.

| Raporlar | Modül | Sürüm | Windows PowerShell 5.1 | PowerShell 7 |
|---|---|---|---|---|
| 01, 02, 05, 10–15, 22, 32–34, 40, 41, 44, 45, 47, 49–57, 59, 60, 63, 67–72, 75 | `Microsoft.Graph.*` | 2.42.0 | ✅ | ✅ ([Microsoft'un önerdiği sürüm](https://learn.microsoft.com/powershell/microsoftgraph/installation)) |
| 03, 04, 08, 09, 16, 17, 21, 23–27, 35–39, 46, 48, 61, 66 | `ExchangeOnlineManagement` | 3.11.1 | ✅ | ✅ yalnızca [7.6 ve üzeri](https://learn.microsoft.com/powershell/exchange/exchange-online-powershell-v2) |
| 18, 19, 42, 43, 64, 74 | `MicrosoftTeams` | 8.1.0 | ✅ | ✅ [7.2 ve üzeri](https://learn.microsoft.com/microsoftteams/teams-powershell-install) |
| 31 | `MicrosoftPowerBIMgmt` | 1.3.84 | ✅ | ✅ [desteklenir](https://learn.microsoft.com/powershell/power-bi/overview) |
| 06, 07, 20, 65, 73 | `Microsoft.Online.SharePoint.PowerShell` | 16.0.27911.12001 | ✅ | ❌ script durur ve 5.1'e yönlendirir (aşağıya bakın) |
| 28, 29, 30, 62 | `Microsoft.PowerApps.Administration.PowerShell` | 2.0.220 | ✅ | ❌ script durur; modül [desteklemez](https://learn.microsoft.com/power-platform/admin/powershell-installation) |
| 58 | Modül gerekmez | – | ✅ | ✅ |

## Notlar

- **Uygun olmayan sürüm:** Script veri okumadan durur, hangi sürümün gerektiğini yazar ve 1 koduyla biter.
- **Exchange ve Purview:** 7.6 şartı modülün 3.10.0 ve sonraki sürümleri içindir. PowerShell 7.4 veya 7.5'te daha eski bir modül kuruluysa script durmaz, yalnızca sürüm uyarısı verir.
- **SharePoint ve PowerShell 7:** [Microsoft](https://learn.microsoft.com/powershell/sharepoint/sharepoint-online/connect-sharepoint-online), modülün PowerShell 7'de `Import-Module Microsoft.Online.SharePoint.PowerShell -UseWindowsPowerShell` ile yüklenmesini istiyor. Bu scriptler modülü böyle yüklemez ve bu yol denenmedi. Bu yüzden 06, 07, 20, 65 ve 73 PowerShell 7'de durur.
- **06, 07, 20, 65 ve 73** yönetim merkezi adresini bulmak için Microsoft Graph modülünü de kullanır.
- **Modüller her PowerShell için ayrı kurulur.** `00-Install-M365Modules.ps1` scriptini, raporları çalıştıracağınız PowerShell ile çalıştırın.
- **İşletim sistemi:** Scriptler Windows için yazılmıştır. macOS ve Linux'ta denenmedi.

Bir modülün sürümü `requirements.psd1` içinde değişirse bu tabloyu da güncelleyin. Statik test sürümleri karşılaştırır.
