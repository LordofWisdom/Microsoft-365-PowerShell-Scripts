# Güvenlik Politikası

## English summary

Please **do not open a public issue** for security problems. Report them privately through GitHub: open the repository's **Security** tab and click **Report a vulnerability** ([direct link](https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts/security/advisories/new)). Only the latest state of the `main` branch is supported. You will get an acknowledgement within 7 days; fixes are best effort (single maintainer). Vulnerabilities in Microsoft 365 services or Microsoft PowerShell modules belong to Microsoft: report them at <https://msrc.microsoft.com/create-report>. Never include tenant data, tokens or credentials in a report.

## Desteklenen sürümler

Proje ön sürüm (0.x) aşamasındadır; yayımlanan sürümlerin hepsi ön sürümdür. Güvenlik düzeltmeleri yalnızca `main` dalına gelir; eski kopyalara veya fork'lara ayrıca yama yapılmaz.

| Sürüm | Destek |
|---|---|
| `main` dalının son hali | ✅ |
| `v0.4.0-alpha` ön sürümü | Ayrıca yama yapılmaz; düzeltmeler için `main`'e geçin |
| `v0.3.0-alpha` ön sürümü | ❌ (güncel `main`'e geçin) |
| `v0.2.0-alpha` ön sürümü | ❌ (güncel `main`'e geçin) |
| `v0.1.0-alpha` ön sürümü | ❌ (güncel `main`'e geçin) |
| Daha eski commit'ler, indirilmiş ZIP kopyaları | ❌ (güncel `main`'e geçin) |

İlk kararlı sürümden (`1.0.0`) sonra bu tablo sürüm bazında güncellenecektir.

## Güvenlik açığı bildirme

Güvenlik açıklarını **herkese açık issue, tartışma veya pull request olarak bildirmeyin.** GitHub'ın gizli bildirim özelliğini kullanın:

1. Deponun ana sayfasında **Security** sekmesini açın (görünmüyorsa `⋯` menüsünden seçin).
2. **Report a vulnerability** düğmesine tıklayın ([doğrudan bağlantı](https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts/security/advisories/new)).
3. Formu doldurun ve **Submit report** ile gönderin. Bildirim yalnızca bakımcılar ve sizin tarafınızdan görülür.

Bildirime şunları ekleyin:

- Etkilenen script(ler) ve ortak katman fonksiyonu (ör. `05-Get-M365GroupMembershipsReport.ps1`, `Resolve-M365OutputDirectory`).
- Commit numarası veya indirme tarihi.
- PowerShell sürümü (5.1 / 7.x) ve ilgili modül sürümleri.
- Sorunu yeniden üretme adımları ve olası etkisi.

**Gerçek kiracı verisi, rapor dosyası, erişim belirteci (token), parola veya istemci gizli anahtarı göndermeyin.** Gerekirse adları ve adresleri `contoso.com` gibi örnek değerlerle değiştirin. Raporların kendisi hassastır; bkz. [Raporlar hassastır](README.md#raporlar-hassastır).

## Kapsam

Bu depodaki kod kapsamdadır: numaralı scriptler (`00`–`75`), ortak katman ve modül (`src/M365Reports`, `_Common/M365-ReportOutput.ps1`), testler ve CI iş akışı. Örnek konular:

- Rapor veya ayar dosyasının yanlış kişiye açık bir konuma yazılması, kimlik bilgisinin (ör. NTLM) istenmeden bir sunucuya gönderilmesi.
- Kullanıcı girdisinin bir sorgu filtresinin kapsamını değiştirebilmesi.
- Bir güvenlik raporunun, veri okunamadığı halde "sorun yok" göstermesi ya da tespitin atlatılabilmesi.
- Scriptin gerekenden geniş izin istemesi veya kiracıda beklenmeyen bir değişiklik yapması (scriptler salt okunur olmalıdır; izinler: [docs/permissions.md](docs/permissions.md)).
- Rapora gereksiz kişisel veri yazılması.

Kapsam dışı olanlar:

- **Microsoft 365 hizmetleri ve Microsoft'un PowerShell modülleri** (Microsoft Graph PowerShell SDK, Exchange Online, SharePoint Online, Teams, Power Platform modülleri): <https://msrc.microsoft.com/create-report> üzerinden Microsoft'a bildirin.
- Diğer üçüncü taraf bileşenler: kendi bakımcılarına bildirin.
- Saldırganın zaten makinede yönetici olmasını veya scripti çalıştıran hesabın oturumunu ele geçirmiş olmasını gerektiren senaryolar.
- Bilinen ve belgelenmiş sınırlar: [Bilinen Sınırlamalar](README.md#bilinen-sınırlamalar) (ör. scriptlerin henüz kod imzalı olmaması) ve [Bilinen Sorunlar](README.md#bilinen-sorunlar).
- Güvenlikle ilgisi olmayan hatalar: normal bir issue açın.

## Bildirimden sonra

- Bildirim **7 gün içinde** alındı olarak yanıtlanır.
- Proje tek kişi tarafından gönüllü olarak sürdürülür; düzeltme süresi için söz verilmez, en iyi çaba gösterilir. Durum, gizli bildirim kaydı üzerinden paylaşılır.
- Doğrulanan açık `main` dalında düzeltilir ve [CHANGELOG.md](CHANGELOG.md) dosyasına yazılır. Gerekirse bir GitHub güvenlik bildirimi (security advisory) yayımlanır.
- Düzeltme yayımlanmadan önce ayrıntıları herkese açık paylaşmamanızı rica ederiz. İsterseniz bildirimde adınız teşekkürle anılır.

## Güvenli kullanım

Açık bildirmek için değil, scriptleri güvenle çalıştırmak için:

- İzinler ve kuruluş adına onay: [Kimlik Doğrulama ve İzinler](README.md#kimlik-doğrulama-ve-i̇zinler), [docs/permissions.md](docs/permissions.md).
- Rapor konumu, sınıflandırma, maskeleme ve eski rapor temizliği: [Raporlar hassastır](README.md#raporlar-hassastır).
- Düzeltilmiş ve henüz düzeltilmemiş sorunlar: [Bilinen Sorunlar](README.md#bilinen-sorunlar).
