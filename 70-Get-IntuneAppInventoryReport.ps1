<#
.SYNOPSIS
    Intune uygulamalarını ve atama sayılarını listeler.

.DESCRIPTION
    Uygulamaları türleriyle ve atanıp atanmadıklarıyla yazar. Her uygulamanın ataması ayrı okunur.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.PARAMETER Disconnect
    Script bitince açık Microsoft 365 oturumlarını kapatır. Verilmezse oturum sonraki raporlar için
    açık kalır.

.EXAMPLE
    .\70-Get-IntuneAppInventoryReport.ps1

    Uygulama envanterini raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: DeviceManagementApps.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
    [switch]$Disconnect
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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Intune App Inventory Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementApps.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365MobileApp
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}
$script:Results = $report.Rows
$assignedCount = $report.Summary.AssignedCount
$unassignedCount = $report.Summary.UnassignedCount
$unreadCount = $report.Summary.UnreadCount

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Intune App Inventory Summary:" -ForegroundColor Green
    Write-Host "  Total Apps: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Assigned: $assignedCount" -ForegroundColor Green
    Write-Host "  Unassigned: $unassignedCount" -ForegroundColor Yellow

    $script:Results | Group-Object AppType | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }

    $invCols = @(
        @{ Name='AppName'; Label='Uygulama adı' },
        @{ Name='AppType'; Label='Tür' },
        @{ Name='Publisher'; Label='Yayıncı' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='IsAssigned'; Label='Atanmış' },
        @{ Name='AssignmentCount'; Label='Atama sayısı' },
        @{ Name='AppId'; Label='Uygulama kimliği' }
    )
    $invSummary = @(
        @{ Label='Toplam uygulama'; Value=$script:Results.Count },
        @{ Label='Atanmış'; Value=$assignedCount; Tone='ok' },
        @{ Label='Atanmamış'; Value=$unassignedCount; Tone=$(if ($unassignedCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    if ($unreadCount -gt 0) { $invSummary += @{ Label='Ataması okunamayan'; Value=$unreadCount; Tone='warn' } }
    $invNotes = @(
        'Atanmamış uygulamaları ve eski uygulama sürümlerini düzenli gözden geçirin.',
        'Atamalar her uygulama için ayrı okunur (Graph v1.0 mobileApps/{id}/assignments); hariç tutma atamaları da sayılır. Uygulamayı silmeden önce Intune yönetim merkezinden doğrulayın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Uygulama Envanteri' `
        -Subtitle 'Yönetilen uygulamalar, türleri ve atama durumu' `
        -BaseName 'Intune_Uygulama_Envanteri' `
        -Columns $invCols -Summary $invSummary -Notes $invNotes `
        -BadgeRules @{ IsAssigned = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No managed apps found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
