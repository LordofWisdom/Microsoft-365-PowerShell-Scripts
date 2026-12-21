@{
    RootModule           = 'M365Reports.psm1'
    ModuleVersion        = '0.7.0'
    GUID                 = '988d6df8-a91e-4df8-801c-04195d29dd5d'
    Author               = 'LordofWisdom'
    Copyright            = 'MIT License'
    Description          = 'Microsoft 365 için salt okunur rapor fonksiyonları (ön sürüm; canlı kiracıda doğrulanmadı).'
    PowerShellVersion    = '5.1'
    CompatiblePSEditions = @('Desktop', 'Core')

    # RequiredModules bilerek yok (D-031): tek bir Entra raporu icin 14 modulun hepsi gerekirdi.
    # Surumler requirements.psd1 dosyasinda.

    # Genel API. Degisiklik statik testte de guncellenmelidir.
    FunctionsToExport    = @(
        'Connect-M365GraphService'
        'Close-M365Session'
        'Export-M365Report'
        'Get-M365GuestUser'
        'Get-M365RiskySignIn'
    )
    CmdletsToExport      = @()
    VariablesToExport    = @()
    AliasesToExport      = @()

    PrivateData          = @{
        PSData = @{
            Prerelease = 'preview'
            Tags       = @('Microsoft365', 'EntraID', 'Reporting')
            LicenseUri = 'https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts/blob/main/LICENSE'
            ProjectUri = 'https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts'
        }
    }
}
