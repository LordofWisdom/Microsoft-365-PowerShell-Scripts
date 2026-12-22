@{
    RootModule           = 'M365Reports.psm1'
    ModuleVersion        = '0.2.0'
    GUID                 = '988d6df8-a91e-4df8-801c-04195d29dd5d'
    Author               = 'LordofWisdom'
    Copyright            = '(c) 2026 Ryan Adams; (c) 2026 Mustafa Gültekin (değişiklik ve eklemeler). MIT License.'
    Description          = 'Microsoft 365 için salt okunur rapor fonksiyonları (ön sürüm; canlı kiracıda doğrulanmadı).'
    PowerShellVersion    = '5.1'
    CompatiblePSEditions = @('Desktop', 'Core')

    # RequiredModules bilerek yok (D-031): tek bir Entra raporu icin 14 modulun hepsi gerekirdi.
    # Surumler requirements.psd1 dosyasinda.

    # Genel API. Degisiklik statik testte de guncellenmelidir.
    FunctionsToExport    = @(
        'Close-M365Session'
        'Connect-M365ExchangeOnline'
        'Connect-M365GraphService'
        'Connect-M365SharePoint'
        'Export-M365Report'
        'Get-M365AccessPackage'
        'Get-M365AccessReview'
        'Get-M365AdminActivity'
        'Get-M365AppProtectionPolicy'
        'Get-M365AppRegistration'
        'Get-M365AttackSimulation'
        'Get-M365AuditLogRecord'
        'Get-M365AuthenticationRegistration'
        'Get-M365BackupPolicy'
        'Get-M365CloudAppAlert'
        'Get-M365ConditionalAccessPolicy'
        'Get-M365ConditionalAccessSignIn'
        'Get-M365DefenderDevice'
        'Get-M365DeviceCompliance'
        'Get-M365DeviceConfigurationProfile'
        'Get-M365EopPolicy'
        'Get-M365ExternalCollaboration'
        'Get-M365ExternalForwarding'
        'Get-M365FileDeletion'
        'Get-M365GroupExpiration'
        'Get-M365GroupMembership'
        'Get-M365GuestUser'
        'Get-M365HybridIdentity'
        'Get-M365IdentityRisk'
        'Get-M365InactiveUser'
        'Get-M365InsiderRiskAlert'
        'Get-M365JournalArchive'
        'Get-M365LicenseChange'
        'Get-M365LicenseUsage'
        'Get-M365MailboxDatabase'
        'Get-M365MailboxPermission'
        'Get-M365MailboxSize'
        'Get-M365MailFlowRule'
        'Get-M365ManagedDevice'
        'Get-M365MessageTrace'
        'Get-M365MfaStatus'
        'Get-M365MobileApp'
        'Get-M365NetworkConnectivity'
        'Get-M365OneDriveUsage'
        'Get-M365PimAssignment'
        'Get-M365PrivilegedRoleAssignment'
        'Get-M365QuarantineMessage'
        'Get-M365RiskySignIn'
        'Get-M365RoomMailbox'
        'Get-M365SecureScore'
        'Get-M365ServiceHealthIssue'
        'Get-M365ServicePrincipalPermission'
        'Get-M365SharePointExternalSharing'
        'Get-M365SharePointHubSite'
        'Get-M365SharePointInactiveSite'
        'Get-M365SharePointSite'
        'Get-M365TeamChannel'
        'Get-M365TeamExternalAccess'
        'Get-M365TeamLifecycle'
        'Get-M365TeamsAppCatalog'
        'Get-M365TeamsCallRecord'
        'Get-M365TeamsPolicy'
        'Get-M365TeamsVoiceUser'
        'Get-M365ThreatProtection'
        'Get-M365UnusedLicense'
        'Get-M365UsageAnalytics'
        'Get-M365UserLicense'
        'Get-M365VivaAdoption'
    )
    CmdletsToExport      = @()
    VariablesToExport    = @()
    AliasesToExport      = @()

    PrivateData          = @{
        PSData = @{
            Prerelease = 'alpha'
            Tags       = @('Microsoft365', 'EntraID', 'Reporting')
            LicenseUri = 'https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts/blob/main/LICENSE'
            ProjectUri = 'https://github.com/LordofWisdom/Microsoft-365-PowerShell-Scripts'
        }
    }
}
