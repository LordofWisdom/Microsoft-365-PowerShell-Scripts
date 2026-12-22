function Get-M365SecureScore {
    <#
    .SYNOPSIS
        Microsoft Secure Score puanini ve kontrol puanlarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'SecurityEvents.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: CurrentScore, MaxScore, Percentage.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    $rows = @()
    $currentScore = $null
    $maxScore = $null
    $percentage = $null

    Write-Host "Retrieving Microsoft Secure Score..." -ForegroundColor Cyan

    $scores = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/security/secureScores')
    if ($scores.Count -eq 0) {
        throw "Secure Score verisi bulunamadı."
    }

    # Latest score entry
    $latest = $scores[0]
    $currentScore = Get-M365PropValue $latest 'currentScore'
    $maxScore = Get-M365PropValue $latest 'maxScore'

    if ($null -ne $currentScore -and $null -ne $maxScore -and [double]$maxScore -gt 0) {
        $percentage = [math]::Round((([double]$currentScore / [double]$maxScore) * 100), 1)
    }

    Write-Host "Current Secure Score: $currentScore / $maxScore" -ForegroundColor Green

    $controlScores = @(Get-M365PropValue $latest 'controlScores' | Where-Object { $null -ne $_ })

    if ($controlScores.Count -gt 0) {
        Write-Host "Found $($controlScores.Count) control score(s). Processing...`n" -ForegroundColor Green

        foreach ($control in $controlScores) {
            $controlScore = Get-M365PropValue $control 'score'
            $controlMax = Get-M365PropValue $control 'maxScore'
            $controlPercent = if ($null -ne $controlScore -and $null -ne $controlMax -and [double]$controlMax -gt 0) {
                [math]::Round((([double]$controlScore / [double]$controlMax) * 100), 1)
            } else { $null }

            $rows += [PSCustomObject]@{
                ControlName = Get-M365PropValue $control 'controlName'
                ControlCategory = Get-M365PropValue $control 'controlCategory'
                Score = $controlScore
                MaxScore = $controlMax
                Percentage = if ($null -ne $controlPercent) { "$controlPercent%" } else { "N/A" }
                Description = Get-M365PropValue $control 'description'
                ScoreDate = Get-M365PropValue $latest 'createdDateTime'
                ActiveUserCount = Get-M365PropValue $latest 'activeUserCount'
                LicensedUserCount = Get-M365PropValue $latest 'licensedUserCount'
            }
        }
    }
    else {
        $rows += [PSCustomObject]@{
            ControlName = "Genel Secure Score"
            ControlCategory = "Overall"
            Score = $currentScore
            MaxScore = $maxScore
            Percentage = if ($null -ne $percentage) { "$percentage%" } else { "N/A" }
            Description = "Kontrol bazında puan verisi dönmedi."
            ScoreDate = Get-M365PropValue $latest 'createdDateTime'
            ActiveUserCount = Get-M365PropValue $latest 'activeUserCount'
            LicensedUserCount = Get-M365PropValue $latest 'licensedUserCount'
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ CurrentScore = $currentScore; MaxScore = $maxScore; Percentage = $percentage })
}
