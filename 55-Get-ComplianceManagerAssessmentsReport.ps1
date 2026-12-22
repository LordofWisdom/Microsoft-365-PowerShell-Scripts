<#
.SYNOPSIS
    Purview uyumluluk puanını okumayı dener (deneysel).

.DESCRIPTION
    Kullandığı Graph beta adresi ve izni Microsoft belgelerinde doğrulanamadı. Bu yüzden
    -Experimental verilmezse bağlanmadan hatayla durur. Puanı Purview portalından görebilirsiniz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER Status
    Etkisiz: değerlendirme listesi okunmaz. Eski komutlar bozulmasın diye kabul edilir.

.PARAMETER IncludeImprovementActions
    İyileştirme eylemlerini okumaz; konsola yalnızca bir not yazar.

.PARAMETER DetailedOutput
    Etkisiz: ayrıntılı değerlendirme verisi okunmaz. Eski komutlar bozulmasın diye kabul edilir.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.PARAMETER Disconnect
    Script bitince açık Microsoft 365 oturumlarını kapatır. Verilmezse oturum sonraki raporlar için
    açık kalır.

.PARAMETER Experimental
    Doğrulanmamış adresi yine de dener. Çalışacağı garanti değildir.

.EXAMPLE
    .\55-Get-ComplianceManagerAssessmentsReport.ps1 -Experimental

    Doğrulanmamış adresten puanı okumayı dener.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: ComplianceManager.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: rapor değerlendirme listesi değil, tek bir uyumluluk puanı okur (geriye uyumluluk için kabul edilir)")]
    [ValidateSet("Active","Completed","All")]
    [string]$Status = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeImprovementActions,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: ayrıntılı değerlendirme verisi okunmaz (geriye uyumluluk için kabul edilir)")]
    [switch]$DetailedOutput,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
    [switch]$Disconnect,

    [Parameter(Mandatory=$false, HelpMessage="Dogrulanmamis beta ucunu yine de dene (desteklenmez)")]
    [switch]$Experimental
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

Register-M365IgnoredParameter -BoundParameters $PSBoundParameters -Parameters ([ordered]@{
    Status         = 'Rapor değerlendirme (assessment) listesi okumaz; yalnızca genel uyumluluk puanını okur, filtrelenecek değerlendirme durumu yoktur.'
    DetailedOutput = 'Ayrıntılı değerlendirme / kontrol verisi okunmaz; Microsoft Purview portalını kullanın.'
})

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Purview Compliance Manager Score Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# DENEYSEL / DEVRE DISI: Bu script beta '/security/complianceScore' ucunu ve
# 'ComplianceManager.Read.All' iznini kullanir. Ikisi de Microsoft Graph PowerShell
# SDK metadata'sinda (Find-MgGraphCommand / Find-MgGraphPermission) ve Microsoft Learn
# belgelerinde bulunamadi. Var olmayan bir izin icin onay istememek ve yaniltici sonuc
# uretmemek icin script varsayilan olarak calismaz. Ucun tenant'inizda calistigini
# dogruladiysaniz -Experimental ile yine de calistirabilirsiniz.
if (-not $Experimental) {
    Write-Host "This report is DISABLED: the Compliance Manager score endpoint and its" -ForegroundColor Yellow
    Write-Host "permission could not be verified in Microsoft Graph documentation or SDK metadata." -ForegroundColor Yellow
    Write-Host "Use the Microsoft Purview portal (Compliance Manager) for the compliance score." -ForegroundColor Yellow
    Write-Host "To try anyway (unsupported), run again with -Experimental." -ForegroundColor Gray
    Stop-M365Script -Message "This report is DISABLED (run with -Experimental to try anyway)." -Quiet
}
Write-Host "WARNING: Running in -Experimental mode; endpoint and permission are unverified." -ForegroundColor Yellow

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('ComplianceManager.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$currentScore = $null
$maxScore = $null
$percentage = $null

Write-Host "Retrieving Compliance Manager score..." -ForegroundColor Cyan
Write-Host "Note: This requires Microsoft 365 E5 or Compliance add-on licensing.`n" -ForegroundColor Yellow

try {
    $uri = "https://graph.microsoft.com/beta/security/complianceScore"
    $score = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop

    if ($score) {
        $currentScore = Get-M365PropValue $score 'currentScore'
        $maxScore = Get-M365PropValue $score 'maxScore'

        if ($null -ne $currentScore -and $null -ne $maxScore -and [double]$maxScore -gt 0) {
            $percentage = [math]::Round((([double]$currentScore / [double]$maxScore) * 100), 1)
        }

        Write-Host "Current Compliance Score: $currentScore / $maxScore" -ForegroundColor Green

        $script:Results += [PSCustomObject]@{
            Metric = "Genel uyumluluk puanı"
            CurrentScore = $currentScore
            MaxScore = $maxScore
            Percentage = if ($null -ne $percentage) { "$percentage%" } else { "N/A" }
            ActiveRecommendations = Get-M365PropValue $score 'activeRecommendations'
            AchievedRecommendations = Get-M365PropValue $score 'achievedRecommendations'
            NotAssessedRecommendations = Get-M365PropValue $score 'notAssessedRecommendations'
            IgnoredRecommendations = Get-M365PropValue $score 'ignoredRecommendations'
            LastModified = Get-M365PropValue $score 'lastModifiedDateTime'
        }
    }
}
catch {
    Write-Host "Error retrieving compliance score: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving compliance score: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $recNote = 'Değerlendirme ve iyileştirme eylemlerinin ayrıntılı listesi bu cmdlet setiyle alınamaz; Microsoft Purview uyumluluk portalını kullanın.'

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Compliance Score Summary:" -ForegroundColor Green
    Write-Host "  Current Score: $currentScore" -ForegroundColor White
    Write-Host "  Maximum Score: $maxScore" -ForegroundColor White
    if ($null -ne $percentage) {
        Write-Host "  Percentage: $percentage%" -ForegroundColor $(if ($percentage -ge 70) { "Green" } elseif ($percentage -ge 40) { "Yellow" } else { "Red" })
    }

    if ($IncludeImprovementActions) {
        Write-Host "`n  $recNote`n" -ForegroundColor Yellow
    }

    $cmCols = @(
        @{ Name='Metric'; Label='Ölçüt' },
        @{ Name='CurrentScore'; Label='Güncel puan' },
        @{ Name='MaxScore'; Label='Maksimum puan' },
        @{ Name='Percentage'; Label='Yüzde' },
        @{ Name='ActiveRecommendations'; Label='Aktif öneriler' },
        @{ Name='AchievedRecommendations'; Label='Tamamlanan öneriler' },
        @{ Name='NotAssessedRecommendations'; Label='Değerlendirilmeyen' },
        @{ Name='IgnoredRecommendations'; Label='Yok sayılan' },
        @{ Name='LastModified'; Label='Son güncelleme' }
    )
    $cmSummary = @(
        @{ Label='Güncel puan'; Value=$currentScore; Tone=$(if ($null -ne $percentage -and $percentage -ge 70) { 'ok' } elseif ($null -ne $percentage -and $percentage -ge 40) { 'warn' } else { 'bad' }) },
        @{ Label='Maksimum'; Value=$maxScore; Tone='info' },
        @{ Label='Yüzde'; Value=$(if ($null -ne $percentage) { "$percentage%" } else { 'N/A' }); Tone='info' }
    )
    $cmNotes = @(
        'Uyumluluk puanı, Microsoft Purview Compliance Manager tarafından hesaplanır ve gecikmeli güncellenebilir.',
        $recNote
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Purview Uyumluluk Puanı Raporu' `
        -Subtitle 'Compliance Manager genel uyumluluk puanı' `
        -BaseName 'Purview_Uyumluluk_Puani' `
        -Columns $cmCols -Summary $cmSummary -Notes $cmNotes `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No compliance score data found." -ForegroundColor Yellow
    Write-Host "Note: Compliance Manager requires appropriate licensing and may not be provisioned in this tenant.`n" -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
