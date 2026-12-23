# M365Reports

Microsoft 365 için salt okunur rapor fonksiyonları: Entra ID, Exchange Online, SharePoint, Teams, Intune, Defender, Purview ve Power Platform.

> **Ön sürüm.** Yalnızca sahte veriyle test edildi. Gerçek bir Microsoft 365 kiracısında denenmedi.

*English:* Read-only Microsoft 365 reporting functions. Pre-release, tested with mock data only, never against a live tenant. Report labels and messages are in Turkish.

## Kullanım

```powershell
Import-Module M365Reports
Connect-M365GraphService -Scopes 'User.Read.All','AuditLog.Read.All','Directory.Read.All'
$sonuc = Get-M365GuestUser -InactiveDays 180 -InactiveOnly
$sonuc.Rows | Select-Object UserPrincipalName, DaysSinceSignIn
Export-M365Report -Data $sonuc.Rows -Title 'Konuk kullanıcılar' -BaseName 'Konuklar' -Notes $sonuc.Notes -ReadErrors $sonuc.ReadErrors
Close-M365Session -Disconnect
```

Fonksiyonlar dosya yazmaz, nesne döndürür:

| Alan | İçerik |
|---|---|
| `Rows` | Rapor satırları |
| `Summary` | Toplamlar |
| `Notes` | Raporun sınırları |
| `ReadErrors` | Okunamayan kaynaklar. Boş değilse `Rows` eksiktir. |

`Export-M365Report` bu sonuçtan HTML ve Excel dosyası üretir.

## Gerekli modüller

Modül, Microsoft modüllerini kendisi kurmaz. Hangi fonksiyonun hangi modülü, bağlantı komutunu ve Graph iznini istediği modül klasöründeki `reports.json` dosyasında, denenen sürümler `requirements.psd1` dosyasındadır.

Windows PowerShell 5.1 bütün fonksiyonlar için uygundur. PowerShell 7'de SharePoint ve Power Platform kullanılamaz; Exchange ve Purview en az 7.6, Teams en az 7.2 ister.

## Bağlantılar

- [Kaynak kod ve 76 hazır rapor scripti](https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts)
- [Değişiklik günlüğü](https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts/blob/main/CHANGELOG.md)
- [Güvenlik açığı bildirme](https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts/blob/main/SECURITY.md)

MIT lisansı. Ryan Adams'ın [özgün projesinden](https://github.com/Ryan-Adams57/Microsoft-365-PowerShell-Scripts) türetilmiştir.
