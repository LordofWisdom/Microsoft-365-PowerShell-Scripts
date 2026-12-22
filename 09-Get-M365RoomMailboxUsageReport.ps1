<#
====================================================================================
Script Name: 9-Get-M365RoomMailboxUsageReport.ps1
Description: Comprehensive room and resource mailbox usage analysis
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

SCRIPT HIGHLIGHTS:
• Retrieves all room and equipment mailboxes
• Shows booking policies and calendar processing settings
• Displays room capacity and location information
• Identifies misconfigured rooms (booking/processing settings)
• Supports filtering by location (Get-Place City/Building) and minimum capacity
• Does NOT read booking history; -ReportDays is accepted but has no effect
• Exports detailed CSV reports
• MFA-compatible Exchange Online authentication with -UseRPSSession
• Comprehensive error handling with try/catch/finally
• Progress indicators for long operations

REQUIREMENTS:
• ExchangeOnlineManagement module
• Exchange Administrator role
• PowerShell 5.1 or higher

USAGE EXAMPLES:
  .\9-Get-M365RoomMailboxUsageReport.ps1
  .\9-Get-M365RoomMailboxUsageReport.ps1 -Location "Building A"
  .\9-Get-M365RoomMailboxUsageReport.ps1 -MinimumCapacity 10

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("RoomMailbox","EquipmentMailbox","All")]
    [string]$MailboxType = "RoomMailbox",
    
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca şehri veya binası bu değerle eşleşen odalar (Get-Place City/Building; joker * kullanılabilir)")]
    [string]$Location,

    [Parameter(Mandatory=$false, HelpMessage="Yalnızca kapasitesi bu değer veya üzerindeki odalar (Get-Place Capacity)")]
    [int]$MinimumCapacity,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: rezervasyon geçmişi okunmaz (geriye uyumluluk için kabul edilir)")]
    [int]$ReportDays = 30,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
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

Register-M365IgnoredParameter -BoundParameters $PSBoundParameters -Parameters ([ordered]@{
    ReportDays = 'Bu rapor oda yapılandırmasını okur; rezervasyon geçmişi veya kullanım istatistiği okumaz.'
})

# Initialize script variables

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Room and Resource Mailbox Usage Report" -ForegroundColor Green
Write-Host "Pre-release (v0.x) - see README: Bilinen sorunlar" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: Ensure ExchangeOnlineManagement module is up to date: Update-Module ExchangeOnlineManagement" -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}


try {
    $report = Get-M365RoomMailbox -MailboxType $MailboxType -Location $Location `
        -MinimumCapacity $(if ($PSBoundParameters.ContainsKey('MinimumCapacity')) { $MinimumCapacity })
}
catch {
    Stop-M365Script -Message "Error retrieving mailboxes: $_" -ErrorRecord $_
}
$results = $report.Rows
$filteredOut = $report.Summary.FilteredOut

# Export results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Room Mailbox Report Summary:" -ForegroundColor Green
    Write-Host "  Total Room Mailboxes: $($results.Count)" -ForegroundColor White
    Write-Host "  Average Capacity: $(($results | Where-Object { $_.Capacity -gt 0 } | Measure-Object -Property Capacity -Average).Average)" -ForegroundColor White
    
    $roomCols = @(
        @{ Name='DisplayName'; Label='Ad' },
        @{ Name='PrimarySmtpAddress'; Label='Birincil adres' },
        @{ Name='MailboxType'; Label='Posta kutusu türü' },
        @{ Name='Location'; Label='Şehir/konum' },
        @{ Name='Building'; Label='Bina' },
        @{ Name='Capacity'; Label='Kapasite' },
        @{ Name='AutomateProcessing'; Label='Otomatik işleme' },
        @{ Name='AllowConflicts'; Label='Çakışmaya izin' },
        @{ Name='BookingWindowInDays'; Label='Rezervasyon penceresi (gün)' },
        @{ Name='MaximumDurationInMinutes'; Label='Maks. süre (dk)' },
        @{ Name='AllBookInPolicy'; Label='Herkes rezerve edebilir' },
        @{ Name='Delegates'; Label='Temsilciler' },
        @{ Name='BookInPolicy'; Label='Doğrudan rezerve edebilenler' },
        @{ Name='RequestInPolicy'; Label='Onay gerektirenler' }
    )
    $roomSummary = @(
        @{ Label='Oda/satış kaynağı'; Value=$results.Count },
        @{ Label='Ortalama kapasite'; Value=[math]::Round((($results | Where-Object { $_.Capacity -gt 0 } | Measure-Object -Property Capacity -Average).Average), 1) },
        @{ Label='Otomatik kabul'; Value=@($results | Where-Object { $_.AutomateProcessing -eq 'AutoAccept' }).Count; Tone='ok' }
    )
    $roomNotes = @('Otomatik kabul (AutoAccept) olmayan odalar için işlem ayarlarını gözden geçirin.')
    if ($Location -or $PSBoundParameters.ContainsKey('MinimumCapacity')) {
        $flt = @()
        if ($Location) { $flt += "konum (şehir veya bina) '$Location'" }
        if ($PSBoundParameters.ContainsKey('MinimumCapacity')) { $flt += "en az $MinimumCapacity kişilik kapasite" }
        $roomNotes += "Filtre: $($flt -join ', '). Filtreye uymayan veya konum bilgisi okunamayan $filteredOut posta kutusu listelenmedi."
    }

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Toplantı Odası Kullanım Raporu' `
        -Subtitle 'Oda ve ekipman posta kutuları — yapılandırma ve kapasite' `
        -BaseName 'M365_Toplanti_Odalari' `
        -Columns $roomCols -Summary $roomSummary -Notes $roomNotes `
        -BadgeRules @{ AutomateProcessing = @{ 'AutoAccept' = 'ok'; 'AutoUpdate' = 'info'; 'None' = 'warn' }; AllowConflicts = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    if ($filteredOut -gt 0) {
        Write-Host "No room mailboxes match the filter (-Location / -MinimumCapacity); $filteredOut excluded." -ForegroundColor Yellow
    }
    else {
        Write-Host "No room mailboxes found." -ForegroundColor Yellow
    }
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green

