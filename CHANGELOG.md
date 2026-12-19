# Değişiklik Günlüğü

Biçim [Keep a Changelog](https://keepachangelog.com/tr-TR/1.1.0/) esas alınır; sürümleme [SemVer](https://semver.org/lang/tr/) kurallarına uyar. Proje **ön sürüm (0.x)** aşamasındadır: küçük sürümler arasında kırıcı değişiklik olabilir.

## [Yayımlanmadı]

### Eklenenler
- Pester 5.5+ test altyapısı (`tests/`):
  - `Unit`: ortak çıktı katmanı (özellik okuma, hücre dönüşümü, çıktı hedefi, HTML kaçışı, XLSX).
  - `Contract`: Faz 1 davranışları ve tüm scriptlerin sahte cmdlet'lerle taraması.
  - `Static`: sözdizimi, UTF-8 BOM, `CmdletBinding` + `StrictMode`, PSScriptAnalyzer.
- `tests/Invoke-Tests.ps1`: yerel ve CI için test çalıştırıcı (NUnit XML çıktısı).
- `PSScriptAnalyzerSettings.psd1`: proje analiz ayarları.
- `.github/workflows/ci.yml`: Windows üzerinde PS 5.1 (tüm testler) ve PS 7 (Unit + Static) iş akışı.

## [0.2.0] — Faz 1 (yerel dal, etiketlenmedi)

### Düzeltilenler
- **12:** Graph SDK'da bulunmayan `Get-MgRiskySignIn` yerine `Get-MgAuditLogSignIn` (v1.0, yalnızca `AuditLog.Read.All`). Entra ID P2 yoksa açık hata.
- **10:** callRecords yalnızca app-only oturumda çalışır; delegated oturumda açık hata. v1.0 ve 30 günlük saklama sınırı.
- **03:** Alan adı tam eşleşmeyle ve `Get-AcceptedDomain` ile karşılaştırılıyor. Posta kişisi ve `[EX:]` hedefleri çözülüyor. Okunamayan kurallar `Unknown`.
- **Ortak katman:** Varsayılan çıktı hedefi scripti çalıştıran hesap. Oturumdaki kullanıcıya yazmak yalnızca açık tercihle (`M365_DELIVER_TO_INTERACTIVE_USER=1` veya menü).
- **11:** `[CmdletBinding()]` ve `Set-StrictMode` eklendi.

### Değişenler
- **55:** Doğrulanamayan uç nokta nedeniyle varsayılan olarak devre dışı; `-Experimental` ile çalışır.
- **56:** Kişi bazlı iyilik / tükenmişlik tahminleri kaldırıldı (KVKK/GDPR). `-IncludeWellbeingMetrics` yalnızca uyarı verir.
- Script başlıklarındaki "Version 2.0 - Production Ready" ifadesi ön sürüm etiketiyle değiştirildi.
- README'ye "Bilinen Sorunlar" bölümü eklendi.

### Bilinen eksikler
- 11, 12 ve 75 numaralı scriptlerin başlıklarında ön sürüm etiketi yok (farklı başlık biçimi).
