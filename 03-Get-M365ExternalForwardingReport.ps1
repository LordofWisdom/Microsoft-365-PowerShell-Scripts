<#
.SYNOPSIS
    Posta kutularındaki yönlendirmeleri listeler.

.DESCRIPTION
    Posta kutusunun yönlendirme ayarını ve gelen kutusu kurallarını okur. Hedefin iç mi dış mı
    olduğunu kiracının kabul edilen alan adlarına göre belirler. Okunamayan kurallar raporda ayrıca
    yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER MailboxType
    Yalnızca bu türdeki posta kutularını inceler. -UserPrincipalName verilirse kullanılmaz.
    Varsayılan: All.

.PARAMETER UserPrincipalName
    Yalnızca bu kullanıcıyı raporlar (ör. ad.soyad@contoso.com). Biçimi bağlanmadan önce denetlenir.

.PARAMETER InboxRulesOnly
    Yalnızca gelen kutusu kurallarını inceler.

.PARAMETER AutoForwardOnly
    Yalnızca posta kutusunun yönlendirme ayarını inceler; gelen kutusu kurallarını okumaz.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.PARAMETER Disconnect
    Script bitince açık Microsoft 365 oturumlarını kapatır. Verilmezse oturum sonraki raporlar için
    açık kalır.

.PARAMETER InternalOnly
    Yalnızca iç yönlendirmeleri listeler.

.PARAMETER ExternalOnly
    Yalnızca dış yönlendirmeleri listeler. Kuralları okunamayan posta kutuları da listede kalır.

.EXAMPLE
    .\03-Get-M365ExternalForwardingReport.ps1 -ExternalOnly

    Kurum dışına giden yönlendirmeleri listeler.

.EXAMPLE
    .\03-Get-M365ExternalForwardingReport.ps1 -MailboxType SharedMailbox -AutoForwardOnly

    Paylaşılan posta kutularının yönlendirme ayarını listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.6+
    Modüller: ExchangeOnlineManagement
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Filter by mailbox type")]
    [ValidateSet("UserMailbox","SharedMailbox","RoomMailbox","All")]
    [string]$MailboxType = "All",
    
    [Parameter(Mandatory=$false, HelpMessage="Specific user principal name")]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false, HelpMessage="Check inbox rules only")]
    [switch]$InboxRulesOnly,
    
    [Parameter(Mandatory=$false, HelpMessage="Check automatic forwarding only")]
    [switch]$AutoForwardOnly,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect,

    [Parameter(Mandatory=$false, HelpMessage="Yalnızca iç (aynı alan adı) yönlendirmeleri göster")]
    [switch]$InternalOnly,

    [Parameter(Mandatory=$false, HelpMessage="Yalnızca harici (farklı alan adı) yönlendirmeleri göster")]
    [switch]$ExternalOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

# Initialize script variables

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 External Email Forwarding Report" -ForegroundColor Green
Write-Host "Pre-release (v0.x) - see README: Bilinen sorunlar" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation
Write-Host "Validating required module..." -ForegroundColor Cyan
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host ""

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: Ensure ExchangeOnlineManagement module is up to date" -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}


try {
    $report = Get-M365ExternalForwarding -MailboxType $MailboxType -UserPrincipalName $UserPrincipalName `
        -InboxRulesOnly:$InboxRulesOnly -AutoForwardOnly:$AutoForwardOnly -InternalOnly:$InternalOnly `
        -ExternalOnly:$ExternalOnly
}
catch {
    Write-Host "Error retrieving mailboxes or rules: $($_.Exception.Message)" -ForegroundColor Red
    Write-Progress -Activity "Checking Mailbox Forwarding" -Completed
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { Write-Verbose "yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    Stop-M365Script -Message "Error retrieving mailboxes or rules: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$script:RuleReadErrors = $report.Summary.RuleReadErrors
$script:AcceptedDomains = $report.Summary.AcceptedDomains

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "External Forwarding Detection Summary:" -ForegroundColor Green
    Write-Host "  Mailboxes with External Forwarding: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Automatic SMTP Forwarding: $(@($script:Results | Where-Object { $_.ForwardingSmtpAddress }).Count)" -ForegroundColor Yellow
    Write-Host "  Inbox Rules with External Forwarding: $(@($script:Results | Where-Object { $_.InboxRuleCount -gt 0 }).Count)" -ForegroundColor Yellow
    Write-Host "  High Risk Configurations: $(@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count)" -ForegroundColor Red
    
    $fwdCols = @(
        @{ Name='DisplayName'; Label='Ad Soyad' },
        @{ Name='PrimarySmtpAddress'; Label='Birincil adres' },
        @{ Name='MailboxType'; Label='Posta kutusu türü' },
        @{ Name='ForwardingAddress'; Label='Yönlendirme adresi' },
        @{ Name='ForwardingSmtpAddress'; Label='SMTP yönlendirme' },
        @{ Name='DeliverToMailboxAndForward'; Label='Kopyayı da tut' },
        @{ Name='InboxRuleCount'; Label='Gelen kuralı sayısı' },
        @{ Name='InboxRuleNames'; Label='Kural adları' },
        @{ Name='InboxRuleForwardTo'; Label='Kuralların yönlendirdiği' },
        @{ Name='ActiveRulesOnly'; Label='Etkin kural' },
        @{ Name='ForwardingKind'; Label='Yönlendirme türü' },
        @{ Name='InboxRuleStatus'; Label='Kural okuma durumu' },
        @{ Name='RiskLevel'; Label='Risk' }
    )
    $fwdSummary = @(
        @{ Label='Listelenen kutu'; Value=$script:Results.Count },
        @{ Label='Harici yönlendirme'; Value=@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count; Tone=$(if (@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='İç yönlendirme (bilgi)'; Value=@($script:Results | Where-Object { $_.RiskLevel -eq 'Internal' }).Count; Tone='info' },
        @{ Label='Harici yönlendiren kural'; Value=@($script:Results | Where-Object { $_.InboxRuleCount -gt 0 }).Count; Tone='warn' },
        @{ Label='Kuralı okunamayan kutu'; Value=$script:RuleReadErrors; Tone=$(if ($script:RuleReadErrors -gt 0) { 'warn' } else { 'ok' }) }
    )
    $domainNote = if ($script:AcceptedDomains.Count -gt 0) { "İç alan adları (kabul edilen alan adları): $($script:AcceptedDomains -join ', '). Bunların dışındaki her alan adı harici sayılır; alan adı tam eşleşmeyle karşılaştırılır." } else { 'Kabul edilen alan adları okunamadı; yalnızca posta kutusunun kendi alan adı iç sayıldı.' }
    $fwdNotes = @(
        'Harici yönlendirmeleri veri sızıntısı riski açısından gözden geçirin.',
        $domainNote,
        'Aynı kuruluşa yapılan iç yönlendirmeler (şef/müdür akışı gibi) normal iş akışı olabilir; bilgi amaçlı gösterilir.'
    )
    if ($script:RuleReadErrors -gt 0) {
        $fwdNotes += "$($script:RuleReadErrors) posta kutusunun gelen kutusu kuralları okunamadı (Risk = Unknown). Bu kutular için sonuç eksiktir; 'yönlendirme yok' anlamına gelmez."
    }

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Harici Yönlendirme Raporu' `
        -Subtitle 'Posta kutularında harici e-posta yönlendirmeleri' `
        -BaseName 'M365_Harici_Yonlendirme' `
        -Columns $fwdCols -Summary $fwdSummary -Notes $fwdNotes `
        -BadgeRules @{ RiskLevel = @{ 'High' = 'bad'; 'Internal' = 'info'; 'Unknown' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "`nNo external forwarding configurations detected." -ForegroundColor Green
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "`nScript completed successfully.`n" -ForegroundColor Green
exit 0
