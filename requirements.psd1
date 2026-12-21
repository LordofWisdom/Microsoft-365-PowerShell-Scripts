# Rapor scriptlerinin ihtiyac duydugu moduller ve sabit surumleri (IP-11 / SA-05).
#   - 00-Install-M365Modules.ps1 tam olarak bu surumleri kurar.
#   - Rapor scriptleri farkli bir surum bulursa uyarir, durmaz.
# Guncelleme: PowerShell Gallery'deki surumu denetleyin, buraya yazin, testleri calistirin.
#   Microsoft.Graph.* alt modulleri Microsoft.Graph.Authentication'in BIREBIR ayni surumunu ister;
#   hepsini birlikte degistirin (statik test denetler).
# Surumler 2026-12-22'de galerideki son surumlerdir; gercek bir kiracida denenmedi.
@{
    Modules = @{
        'ExchangeOnlineManagement'                      = '3.11.1'
        'Microsoft.Graph.Applications'                  = '2.42.0'
        'Microsoft.Graph.Authentication'                = '2.42.0'
        'Microsoft.Graph.DeviceManagement'              = '2.42.0'
        'Microsoft.Graph.Groups'                        = '2.42.0'
        'Microsoft.Graph.Identity.DirectoryManagement'  = '2.42.0'
        'Microsoft.Graph.Identity.Governance'           = '2.42.0'
        'Microsoft.Graph.Identity.SignIns'              = '2.42.0'
        'Microsoft.Graph.Reports'                       = '2.42.0'
        'Microsoft.Graph.Users'                         = '2.42.0'
        'Microsoft.Online.SharePoint.PowerShell'        = '16.0.27911.12001'
        'Microsoft.PowerApps.Administration.PowerShell' = '2.0.220'
        'MicrosoftPowerBIMgmt'                          = '1.3.84'
        'MicrosoftTeams'                                = '8.1.0'
    }
}
