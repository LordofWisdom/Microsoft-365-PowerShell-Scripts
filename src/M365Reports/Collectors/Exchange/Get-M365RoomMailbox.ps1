function Get-M365RoomMailbox {
    <#
    .SYNOPSIS
        Oda ve ekipman posta kutularinin rezervasyon ayarlarini toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: FilteredOut.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("RoomMailbox","EquipmentMailbox","All")][string]$MailboxType = "RoomMailbox",
        [string]$Location,
        [Nullable[int]]$MinimumCapacity
    )
    Clear-M365ReadError
    # Retrieve room mailboxes
    Write-Host "Retrieving room mailboxes..." -ForegroundColor Cyan
    $rows = @()
    $filteredOut = 0

    $filter = if ($MailboxType -eq "All") {
        "(RecipientTypeDetails -eq 'RoomMailbox') -or (RecipientTypeDetails -eq 'EquipmentMailbox')"
    } else {
        "RecipientTypeDetails -eq $(ConvertTo-M365OPathLiteral $MailboxType)"
    }

    $mailboxes = Get-Mailbox -Filter $filter -ResultSize Unlimited

    Write-Host "Found $(@($mailboxes).Count) mailbox(es). Retrieving usage statistics...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($mailbox in $mailboxes) {
        $progressCounter++
        Write-Progress -Activity "Retrieving Room Statistics" -Status "Mailbox $progressCounter of $(@($mailboxes).Count): $($mailbox.DisplayName)" -PercentComplete (($progressCounter / @($mailboxes).Count) * 100)

        try {
            $place = Invoke-M365Read -Source 'Oda konum bilgisi (Get-Place)' -ScriptBlock { Get-Place -Identity $mailbox.PrimarySmtpAddress }

            # Konum / kapasite filtreleri Get-Place verisine uygulanir. Konum bilgisi okunamayan
            # oda filtrede degerlendirilemez ve elenir; okuma hatasi raporda ayrica gorunur.
            if ($Location) {
                if (-not $place) { $filteredOut++; continue }
                $city = [string](Get-M365PropValue $place 'City')
                $building = [string](Get-M365PropValue $place 'Building')
                if (-not (($city -like $Location) -or ($building -like $Location))) { $filteredOut++; continue }
            }
            if ($null -ne $MinimumCapacity) {
                if (-not $place) { $filteredOut++; continue }
                $cap = Get-M365PropValue $place 'Capacity'
                if ($null -eq $cap -or [int]$cap -lt $MinimumCapacity) { $filteredOut++; continue }
            }

            $calendarProcessing = Get-CalendarProcessing -Identity $mailbox.PrimarySmtpAddress -ErrorAction Stop

            $obj = [PSCustomObject]@{
                DisplayName = $mailbox.DisplayName
                PrimarySmtpAddress = $mailbox.PrimarySmtpAddress
                MailboxType = $mailbox.RecipientTypeDetails
                Location = if ($place) { $place.City } else { "Not Set" }
                Building = if ($place) { $place.Building } else { "Not Set" }
                Capacity = if ($place) { $place.Capacity } else { 0 }
                AutomateProcessing = $calendarProcessing.AutomateProcessing
                AllowConflicts = $calendarProcessing.AllowConflicts
                BookingWindowInDays = $calendarProcessing.BookingWindowInDays
                MaximumDurationInMinutes = $calendarProcessing.MaximumDurationInMinutes
                Delegates = ($calendarProcessing.ResourceDelegates -join "; ")
                AllBookInPolicy = $calendarProcessing.AllBookInPolicy
                BookInPolicy = ($calendarProcessing.BookInPolicy -join "; ")
                RequestInPolicy = ($calendarProcessing.RequestInPolicy -join "; ")
            }

            $rows += $obj
        }
        catch {
            Add-M365ReadError -Source 'Takvim işleme ayarları (rapora eklenemeyen oda)' -Message "$($mailbox.DisplayName): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Retrieving Room Statistics" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ FilteredOut = $filteredOut })
}
