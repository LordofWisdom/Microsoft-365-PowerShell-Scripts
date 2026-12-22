# Katkı Rehberi

Hata bildirimi, öneri ve kod katkısı kabul edilir. Bu belge, bildirimin veya değişikliğin geri dönmeden incelenebilmesi için gerekenleri anlatır.

**Güvenlik açıklarını issue olarak açmayın.** Gizli bildirim yolu [SECURITY.md](SECURITY.md) belgesindedir.

## Hata bildirme

Issue formunu kullanın. Şunlar gerekir: scriptin numarası, PowerShell sürümü, çalıştırdığınız komut ve hata metni.

**Gerçek kiracı verisi paylaşmayın.** Kullanıcı adlarını, alan adlarını, kimlikleri ve IP adreslerini `contoso.com` gibi örneklerle değiştirin. Rapor dosyasını eklemeyin.

Scriptler gerçek bir kiracıda henüz denenmedi. Bu yüzden "çalıştı" bildirimleri de değerlidir: hangi script, hangi lisans ve hangi PowerShell sürümüyle çalıştığını yazmanız yeterlidir.

## Kod değişikliği

1. `main` üzerinden bir dal açın. Tek dalda tek konu olsun.
2. Değişikliği yapın ve davranışı gösteren bir test ekleyin.
3. Testleri çalıştırın: `.\tests\Invoke-Tests.ps1`. Başarısız test kalmamalı.
4. Pull request açın ve formu doldurun.

Testler gerçek bir kiracıya bağlanmaz. **Değişikliğinizi denemek için kurumunuzun kiracısını kullanmayın.**

### Uyulması gereken kurallar

- **Yalnızca okuma.** Raporlar kiracıda değişiklik yapmaz.
- **Adlar sabittir.** Script adları, numaraları ve parametreleri kullanıcıların otomasyonlarında geçer; silinmez ve değiştirilmez.
- **Okunamayan veri görünür kalır.** Okuma hatası gizlenmez; `Invoke-M365Read` kullanılır ve hata raporda yazar. Kaynağı olmayan bir değer hesaplanıp doldurulmaz.
- **Dar izin.** Yeni bir Graph izni gerekiyorsa Microsoft Learn'den doğrulayın, gerekçesiyle [docs/permissions.md](docs/permissions.md) belgesine ekleyin.
- **Graph v1.0.** Beta uç noktaları kullanılmaz (55 dışında).
- **Kodlama.** `.ps1`, `.psm1` ve `.psd1` dosyaları UTF-8 BOM ve CRLF ile kaydedilir. BOM olmazsa Windows PowerShell 5.1 Türkçe karakterleri bozar.
- **Yardım metni.** Yeni bir parametre scriptin başındaki yardım bölümünde de anlatılır. Statik test eksik ve fazla parametreyi yakalar.
- **Sahte komutlar gerçeğe uyar.** `_Common/dev/mocks.ps1` dosyasına gerçekte olmayan bir komut veya alan eklenmez.

### Yeni rapor

Veri toplama kodu `src/M365Reports/Collectors` altında bir fonksiyona, sütunlar ve özet kartları numaralı scripte yazılır. Benzer bir raporu örnek alın; `12-Get-M365RiskySignInsReport.ps1` kısa bir örnektir. Büyük bir rapora başlamadan önce issue açıp konuşmak zaman kazandırır.

## Lisans

Katkınız projenin [MIT lisansı](LICENSE) altında yayımlanır.
