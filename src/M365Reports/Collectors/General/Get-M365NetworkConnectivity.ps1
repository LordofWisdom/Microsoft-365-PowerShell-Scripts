function Get-M365NetworkConnectivity {
    <#
    .SYNOPSIS
        Microsoft 365 uc noktalarina DNS ve TCP erisimini sinar.
    .DESCRIPTION
        Oturum gerektirmez; ag uzerinden DNS ve TCP baglantisi dener.
        Cozulemeyen veya baglanilamayan uc nokta satirda gorunur; hata firlatmaz.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Endpoints = @(
            'login.microsoftonline.com:443',
            'graph.microsoft.com:443',
            'outlook.office365.com:443',
            'outlook.office.com:443',
            'teams.microsoft.com:443',
            'manage.microsoft.com:443',
            'api.securitycenter.microsoft.com:443'
        ),
        [ValidateRange(500, 30000)][int]$TimeoutMs = 3000
    )
    Clear-M365ReadError
    $rows = @()
    $progressCounter = 0

    Write-Host "Testing $($Endpoints.Count) endpoint(s)...`n" -ForegroundColor Cyan

    foreach ($endpoint in $Endpoints) {
        $progressCounter++
        if ($Endpoints.Count -gt 0) {
            Write-Progress -Activity "Testing Endpoints" -Status "Endpoint $progressCounter of $($Endpoints.Count): $endpoint" -PercentComplete (($progressCounter / $Endpoints.Count) * 100)
        }

        $hostName = $endpoint
        $port = 443
        if ($endpoint -match '^(.+):(\d+)$') {
            $hostName = $Matches[1]
            $port = [int]$Matches[2]
        }

        $dnsOk = $false
        $ipAddress = ''
        $tcpOk = $false
        $latencyMs = $null
        $errorText = ''

        try {
            $resolved = [System.Net.Dns]::GetHostAddresses($hostName)
            $ipv4 = @($resolved | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork })
            if ($ipv4.Count -eq 0) { $ipv4 = @($resolved) }
            if ($ipv4.Count -gt 0) { $dnsOk = $true; $ipAddress = $ipv4[0].ToString() }
        }
        catch {
            $errorText = "DNS: $($_.Exception.Message)"
        }

        if ($dnsOk) {
            $client = New-Object System.Net.Sockets.TcpClient
            try {
                $watch = [System.Diagnostics.Stopwatch]::StartNew()
                $connectTask = $client.ConnectAsync($hostName, $port)
                if ($connectTask.Wait($TimeoutMs)) {
                    $watch.Stop()
                    $tcpOk = $client.Connected
                    $latencyMs = [math]::Round($watch.Elapsed.TotalMilliseconds, 0)
                }
                else {
                    $watch.Stop()
                    $tcpOk = $false
                    $errorText = "TCP: zaman aşımı (${TimeoutMs} ms)"
                }
            }
            catch {
                $errorText = "TCP: $($_.Exception.Message)"
            }
            finally {
                $client.Close()
            }
        }

        $result = if ($tcpOk) { 'Başarılı' } elseif ($dnsOk) { 'Bağlantı başarısız' } else { 'DNS hatası' }

        $rows += [PSCustomObject]@{
            Endpoint = $endpoint
            Host = $hostName
            Port = $port
            IpAddress = $ipAddress
            DnsResolved = $dnsOk
            TcpConnected = $tcpOk
            LatencyMs = $latencyMs
            Result = $result
            Error = $errorText
        }
    }

    Write-Progress -Activity "Testing Endpoints" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
