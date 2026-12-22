# Gercek kiraci ciktisindaki ALAN ADLARI; deger icermez. Elle duzenlemeyin.
# Kaynak: cisagov/ScubaGear (CC0-1.0), PowerShell/ScubaGear/Sample-Reports/ProviderSettingsExport.json
# Uretici: calisma alanindaki tools/testing/update_field_reference.py
# ScubaGear veriyi modulle degil REST ile okur; alan adlari aynidir, deger bicimi farkli olabilir.
@{
    Commit     = 'cce2bcf2d9081c2cf7f51571a3f986076c4d32b9'
    ExportDate = '10/15/2026'
    Fields     = @{
        'Get-AcceptedDomain' = @(
            'AddressBookEnabled', 'AdminDisplayName', 'AuthenticationType', 'AzureProvisioningRegion', 'CanHaveCloudCache', 'CatchAllRecipientID',
            'Default', 'DirectoryObjectVersion', 'DistinguishedName', 'DomainName', 'DomainType', 'EmailOnly', 'EnableNego2Authentication',
            'ExchangeObjectId', 'ExchangeVersion', 'ExternallyManaged', 'FederatedOrganizationLink', 'Guid', 'Id', 'Identity', 'InitialDomain',
            'IsCoexistenceDomain', 'IsDefaultFederatedDomain', 'IsValid', 'LiveIdInstanceType', 'MailFlowPartner', 'MailFlowRegion', 'MatchSubDomains',
            'MoeraDnsProvisioningMode', 'Name', 'ObjectCategory', 'ObjectClass', 'OrganizationId', 'OrganizationalUnitRoot', 'OriginatingServer',
            'OutboundOnly', 'PendingCompletion', 'PendingFederatedAccountNamespace', 'PendingFederatedDomain', 'PendingRemoval',
            'PerimeterDuplicateDetected', 'RawAuthenticationType', 'SendingFromDomainDisabled', 'SendingToDomainDisabled', 'SmtpDaneStatus',
            'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC'
        )
        'Get-TransportConfig' = @(
            'AddressBookPolicyRoutingEnabled', 'AdminDisplayName', 'AgentGeneratedMessageLoopDetectionInSmtpEnabled',
            'AgentGeneratedMessageLoopDetectionInSubmissionEnabled', 'AllowLegacyTLSClients', 'AnonymousSenderToRecipientRatePerHour',
            'AttributionRejectBeforeMServRequest', 'AttributionRejectConsumerMessages', 'ClearCategories', 'ConvertDisclaimerWrapperToEml',
            'ConvertReportToMessage', 'DSNConversionMode', 'DiagnosticsAggregationServicePort', 'DirectoryObjectVersion', 'DistinguishedName',
            'EnableExternalHTTPMailDelivery', 'ExchangeObjectId', 'ExchangeVersion', 'ExternalDelayDsnEnabled', 'ExternalDsnDefaultLanguage',
            'ExternalDsnLanguageDetectionEnabled', 'ExternalDsnMaxMessageAttachSize', 'ExternalDsnReportingAuthority', 'ExternalDsnSendHtml',
            'ExternalPostmasterAddress', 'GenerateCopyOfDSNFor', 'Guid', 'HeaderPromotionModeSetting', 'HygieneSuite', 'Id', 'Identity',
            'InternalDelayDsnEnabled', 'InternalDsnDefaultLanguage', 'InternalDsnLanguageDetectionEnabled', 'InternalDsnMaxMessageAttachSize',
            'InternalDsnReportingAuthority', 'InternalDsnSendHtml', 'InternalSMTPServers', 'IsValid', 'JournalArchivingEnabled',
            'JournalMessageExpirationDays', 'JournalReportDLMemberSubstitutionEnabled', 'JournalingReportNdrTo', 'LegacyArchiveJournalingEnabled',
            'LegacyArchiveLiveJournalingEnabled', 'LegacyJournalingMigrationEnabled', 'MaxAllowedAgentGeneratedMessageDepth',
            'MaxAllowedAgentGeneratedMessageDepthPerAgent', 'MaxDumpsterSizePerDatabase', 'MaxDumpsterTime', 'MaxReceiveSize',
            'MaxRecipientEnvelopeLimit', 'MaxSendSize', 'MessageExpiration', 'MigrationEnabled', 'Name', 'ObjectCategory', 'ObjectClass',
            'OpenDomainRoutingEnabled', 'OrganizationFederatedMailbox', 'OrganizationId', 'OrganizationalUnitRoot', 'OriginatingServer',
            'OtherWellKnownObjects', 'PreserveReportBodypart', 'PreventDuplicateJournalingEnabled', 'QueueDiagnosticsAggregationInterval',
            'RedirectDLMessagesForLegacyArchiveJournaling', 'RedirectUnprovisionedUserMessagesForLegacyArchiveJournaling',
            'ReplyAllStormBlockDurationHours', 'ReplyAllStormDetectionMinimumRecipients', 'ReplyAllStormDetectionMinimumReplies',
            'ReplyAllStormProtectionEnabled', 'Rfc2231EncodingEnabled', 'SafetyNetHoldTime', 'SmtpClientAuthenticationDisabled', 'SupervisionTags',
            'TLSReceiveDomainSecureList', 'TLSSendDomainSecureList', 'TransportRuleAttachmentTextScanLimit',
            'TransportRuleCollectionAddedRecipientsLimit', 'TransportRuleCollectionRegexCharsLimit', 'TransportRuleConfig', 'TransportRuleLimit',
            'TransportRuleMinProductVersion', 'TransportRuleRegexValidationTimeout', 'TransportRuleSizeLimit', 'VerifySecureSubmitEnabled',
            'VoicemailJournalingEnabled', 'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC', 'Xexch50Enabled'
        )
        'Get-TransportRule' = @(
            'ADComparisonAttribute', 'ADComparisonOperator', 'Actions', 'ActivationDate', 'AddManagerAsRecipientType', 'AddToRecipients',
            'AnyOfCcHeader', 'AnyOfCcHeaderMemberOf', 'AnyOfRecipientAddressContainsWords', 'AnyOfRecipientAddressMatchesPatterns', 'AnyOfToCcHeader',
            'AnyOfToCcHeaderMemberOf', 'AnyOfToHeader', 'AnyOfToHeaderMemberOf', 'ApplyClassification', 'ApplyHtmlDisclaimerFallbackAction',
            'ApplyHtmlDisclaimerLocation', 'ApplyHtmlDisclaimerText', 'ApplyOME', 'ApplyRightsProtectionCustomizationTemplate',
            'ApplyRightsProtectionTemplate', 'AttachmentContainsWords', 'AttachmentExtensionMatchesWords', 'AttachmentHasExecutableContent',
            'AttachmentIsPasswordProtected', 'AttachmentIsUnsupported', 'AttachmentMatchesPatterns', 'AttachmentNameMatchesPatterns',
            'AttachmentProcessingLimitExceeded', 'AttachmentPropertyContainsWords', 'AttachmentSizeOver', 'BetweenMemberOf1', 'BetweenMemberOf2',
            'BlindCopyTo', 'Comments', 'Conditions', 'ContentCharacterSetContainsWords', 'ContentMatchesPrompt', 'ContentMatchesPromptFallbackResult',
            'ContentMatchesPromptScanScope', 'ContentMatchesPromptVerdict', 'CopyTo', 'CreatedBy', 'DeleteMessage', 'Description', 'Disconnect',
            'DistinguishedName', 'DlpPolicy', 'DlpPolicyId', 'ExceptIfADComparisonAttribute', 'ExceptIfADComparisonOperator', 'ExceptIfAnyOfCcHeader',
            'ExceptIfAnyOfCcHeaderMemberOf', 'ExceptIfAnyOfRecipientAddressContainsWords', 'ExceptIfAnyOfRecipientAddressMatchesPatterns',
            'ExceptIfAnyOfToCcHeader', 'ExceptIfAnyOfToCcHeaderMemberOf', 'ExceptIfAnyOfToHeader', 'ExceptIfAnyOfToHeaderMemberOf',
            'ExceptIfAttachmentContainsWords', 'ExceptIfAttachmentExtensionMatchesWords', 'ExceptIfAttachmentHasExecutableContent',
            'ExceptIfAttachmentIsPasswordProtected', 'ExceptIfAttachmentIsUnsupported', 'ExceptIfAttachmentMatchesPatterns',
            'ExceptIfAttachmentNameMatchesPatterns', 'ExceptIfAttachmentProcessingLimitExceeded', 'ExceptIfAttachmentPropertyContainsWords',
            'ExceptIfAttachmentSizeOver', 'ExceptIfBetweenMemberOf1', 'ExceptIfBetweenMemberOf2', 'ExceptIfContentCharacterSetContainsWords',
            'ExceptIfContentMatchesPrompt', 'ExceptIfContentMatchesPromptFallbackResult', 'ExceptIfContentMatchesPromptScanScope',
            'ExceptIfContentMatchesPromptVerdict', 'ExceptIfFrom', 'ExceptIfFromAddressContainsWords', 'ExceptIfFromAddressMatchesPatterns',
            'ExceptIfFromMemberOf', 'ExceptIfFromScope', 'ExceptIfHasClassification', 'ExceptIfHasNoClassification', 'ExceptIfHasSenderOverride',
            'ExceptIfHeaderContainsMessageHeader', 'ExceptIfHeaderContainsWords', 'ExceptIfHeaderMatchesMessageHeader',
            'ExceptIfHeaderMatchesPatterns', 'ExceptIfManagerAddresses', 'ExceptIfManagerForEvaluatedUser',
            'ExceptIfMessageContainsAllDataClassifications', 'ExceptIfMessageContainsDataClassifications', 'ExceptIfMessageSizeOver',
            'ExceptIfMessageTypeMatches', 'ExceptIfRecipientADAttributeContainsWords', 'ExceptIfRecipientADAttributeMatchesPatterns',
            'ExceptIfRecipientAddressContainsWords', 'ExceptIfRecipientAddressMatchesPatterns', 'ExceptIfRecipientDomainIs',
            'ExceptIfRecipientInSenderList', 'ExceptIfSCLOver', 'ExceptIfSenderADAttributeContainsWords', 'ExceptIfSenderADAttributeMatchesPatterns',
            'ExceptIfSenderDomainIs', 'ExceptIfSenderInRecipientList', 'ExceptIfSenderIpRanges', 'ExceptIfSenderManagementRelationship',
            'ExceptIfSentTo', 'ExceptIfSentToMemberOf', 'ExceptIfSentToScope', 'ExceptIfSubjectContainsWords', 'ExceptIfSubjectMatchesPatterns',
            'ExceptIfSubjectOrBodyContainsWords', 'ExceptIfSubjectOrBodyMatchesPatterns', 'ExceptIfWithImportance', 'Exceptions', 'ExpiryDate', 'From',
            'FromAddressContainsWords', 'FromAddressMatchesPatterns', 'FromMemberOf', 'FromScope', 'GenerateIncidentReport', 'GenerateNotification',
            'Guid', 'HasClassification', 'HasNoClassification', 'HasSenderOverride', 'HeaderContainsMessageHeader', 'HeaderContainsWords',
            'HeaderMatchesMessageHeader', 'HeaderMatchesPatterns', 'Identity', 'ImmutableId', 'IncidentReportContent', 'IsRuleConfigurationSupported',
            'IsValid', 'LastModifiedBy', 'LogEventText', 'ManagerAddresses', 'ManagerForEvaluatedUser', 'ManuallyModified',
            'MessageContainsAllDataClassifications', 'MessageContainsDataClassifications', 'MessageSizeOver', 'MessageTypeMatches', 'Mode',
            'ModerateMessageByManager', 'ModerateMessageByUser', 'Name', 'OrganizationId', 'PrependSubject', 'Priority', 'Quarantine',
            'RecipientADAttributeContainsWords', 'RecipientADAttributeMatchesPatterns', 'RecipientAddressContainsWords',
            'RecipientAddressMatchesPatterns', 'RecipientAddressType', 'RecipientDomainIs', 'RecipientInSenderList', 'RedirectMessageTo', 'RegexSize',
            'RejectMessageEnhancedStatusCode', 'RejectMessageReasonText', 'RemoveHeader', 'RemoveOME', 'RemoveOMEv2', 'RemoveRMSAttachmentEncryption',
            'RouteMessageOutboundConnector', 'RouteMessageOutboundRequireTls', 'RuleConfigurationUnsupportedReason', 'RuleErrorAction', 'RuleSubType',
            'RuleVersion', 'SCLOver', 'SenderADAttributeContainsWords', 'SenderADAttributeMatchesPatterns', 'SenderAddressLocation', 'SenderDomainIs',
            'SenderInRecipientList', 'SenderIpRanges', 'SenderManagementRelationship', 'SenderNotificationType', 'SentTo', 'SentToMemberOf',
            'SentToScope', 'SetAuditSeverity', 'SetHeaderName', 'SetHeaderValue', 'SetSCL', 'Size', 'SmtpRejectMessageRejectStatusCode',
            'SmtpRejectMessageRejectText', 'State', 'StopRuleProcessing', 'SubjectContainsWords', 'SubjectMatchesPatterns',
            'SubjectOrBodyContainsWords', 'SubjectOrBodyMatchesPatterns', 'UseLegacyRegex', 'WhenChanged', 'WithImportance'
        )
        'Get-AntiPhishPolicy' = @(
            'AdminDisplayName', 'AuthenticationFailAction', 'DirectoryObjectVersion', 'DistinguishedName', 'DmarcQuarantineAction',
            'DmarcRejectAction', 'EnableFirstContactSafetyTips', 'EnableMailboxIntelligence', 'EnableMailboxIntelligenceProtection',
            'EnableOrganizationDomainsProtection', 'EnableSimilarDomainsSafetyTips', 'EnableSimilarUsersSafetyTips', 'EnableSpoofIntelligence',
            'EnableSuspiciousSafetyTip', 'EnableTargetedDomainsProtection', 'EnableTargetedUserProtection', 'EnableUnauthenticatedSender',
            'EnableUnusualCharactersSafetyTips', 'EnableViaTag', 'Enabled', 'ExchangeObjectId', 'ExchangeVersion', 'ExcludedDomains',
            'ExcludedSenders', 'ExcludedSubDomains', 'Guid', 'HonorDmarcPolicy', 'Id', 'Identity', 'ImpersonationProtectionState', 'IsDefault',
            'IsValid', 'MailboxIntelligenceProtectionAction', 'MailboxIntelligenceProtectionActionRecipients', 'MailboxIntelligenceQuarantineTag',
            'Name', 'ObjectCategory', 'ObjectClass', 'OrganizationId', 'OrganizationalUnitRoot', 'OriginatingServer', 'PhishThresholdLevel',
            'PolicyTag', 'RecommendedPolicyType', 'SpoofQuarantineTag', 'TargetedDomainActionRecipients', 'TargetedDomainProtectionAction',
            'TargetedDomainQuarantineTag', 'TargetedDomainsToProtect', 'TargetedUserActionRecipients', 'TargetedUserProtectionAction',
            'TargetedUserQuarantineTag', 'TargetedUsersToProtect', 'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC'
        )
        'Get-AntiPhishRule' = @(
            'AntiPhishPolicy', 'Comments', 'Conditions', 'Description', 'DistinguishedName', 'ExceptIfRecipientDomainIs', 'ExceptIfSentTo',
            'ExceptIfSentToMemberOf', 'Exceptions', 'Guid', 'Identity', 'ImmutableId', 'IsValid', 'Name', 'OrganizationId', 'Priority',
            'RecipientDomainIs', 'RuleVersion', 'SentTo', 'SentToMemberOf', 'State', 'WhenChanged'
        )
        'Get-SafeAttachmentPolicy' = @(
            'Action', 'AdminDisplayName', 'DirectoryObjectVersion', 'DistinguishedName', 'Enable', 'EnableBlockingEncryptedAttachments',
            'EnableOrganizationBranding', 'ExchangeObjectId', 'ExchangeVersion', 'ExcludedTypesFromBlockingEncryptedAttachments', 'Guid', 'Id',
            'Identity', 'IsBuiltInProtection', 'IsDefault', 'IsValid', 'Name', 'ObjectCategory', 'ObjectClass', 'OrganizationId',
            'OrganizationalUnitRoot', 'OriginatingServer', 'QuarantineTag', 'QuarantineTagForBlockingEncryptedAttachments', 'RecommendedPolicyType',
            'Redirect', 'RedirectAddress', 'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC'
        )
        'Get-SafeAttachmentRule' = @(
            'Comments', 'Conditions', 'Description', 'DistinguishedName', 'ExceptIfRecipientDomainIs', 'ExceptIfSentTo', 'ExceptIfSentToMemberOf',
            'Exceptions', 'Guid', 'Identity', 'ImmutableId', 'IsValid', 'Name', 'OrganizationId', 'Priority', 'RecipientDomainIs', 'RuleVersion',
            'SafeAttachmentPolicy', 'SentTo', 'SentToMemberOf', 'State', 'WhenChanged'
        )
        'Get-SafeLinksPolicy' = @(
            'AdminDisplayName', 'AllowClickThrough', 'CustomNotificationText', 'CustomUrlList', 'DeliverMessageAfterScan', 'DirectoryObjectVersion',
            'DisableUrlRewrite', 'DistinguishedName', 'DoNotRewriteUrls', 'EnableForInternalSenders', 'EnableOrganizationBranding',
            'EnableSafeLinksForEmail', 'EnableSafeLinksForOffice', 'EnableSafeLinksForTeams', 'ExchangeObjectId', 'ExchangeVersion', 'Guid', 'Id',
            'Identity', 'IsBuiltInProtection', 'IsValid', 'LocalizedNotificationTextList', 'LocalizedUrlTextList', 'Name', 'ObjectCategory',
            'ObjectClass', 'OrganizationId', 'OrganizationalUnitRoot', 'OriginatingServer', 'RecommendedPolicyType', 'ScanUrls', 'TrackClicks',
            'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC'
        )
        'Get-SafeLinksRule' = @(
            'Comments', 'Conditions', 'Description', 'DistinguishedName', 'ExceptIfRecipientDomainIs', 'ExceptIfSentTo', 'ExceptIfSentToMemberOf',
            'Exceptions', 'Guid', 'Identity', 'ImmutableId', 'IsValid', 'Name', 'OrganizationId', 'Priority', 'RecipientDomainIs', 'RuleVersion',
            'SafeLinksPolicy', 'SentTo', 'SentToMemberOf', 'State', 'WhenChanged'
        )
        'Get-HostedContentFilterPolicy' = @(
            'AddXHeaderValue', 'AdminDisplayName', 'AllowedSenderDomains', 'AllowedSenders', 'BlockedSenderDomains', 'BlockedSenders',
            'BulkMovesEnabled', 'BulkQuarantineTag', 'BulkSpamAction', 'BulkThreshold', 'DirectoryObjectVersion', 'DistinguishedName', 'DownloadLink',
            'EnableLanguageBlockList', 'EnableRegionBlockList', 'ExchangeObjectId', 'ExchangeVersion', 'FalsePositiveAdditionalRecipients', 'Guid',
            'HighConfidencePhishAction', 'HighConfidencePhishQuarantineTag', 'HighConfidenceSpamAction', 'HighConfidenceSpamQuarantineTag', 'Id',
            'Identity', 'IncreaseScoreWithBizOrInfoUrls', 'IncreaseScoreWithImageLinks', 'IncreaseScoreWithNumericIps',
            'IncreaseScoreWithRedirectToOtherPort', 'InlineSafetyTipsEnabled', 'IntraOrgFilterState', 'IsDefault', 'IsValid', 'LanguageBlockList',
            'MarkAsSpamBulkMail', 'MarkAsSpamEmbedTagsInHtml', 'MarkAsSpamEmptyMessages', 'MarkAsSpamFormTagsInHtml', 'MarkAsSpamFramesInHtml',
            'MarkAsSpamFromAddressAuthFail', 'MarkAsSpamJavaScriptInHtml', 'MarkAsSpamNdrBackscatter', 'MarkAsSpamObjectTagsInHtml',
            'MarkAsSpamSensitiveWordList', 'MarkAsSpamSpfRecordHardFail', 'MarkAsSpamWebBugsInHtml', 'ModifySubjectValue', 'Name', 'ObjectCategory',
            'ObjectClass', 'OrganizationId', 'OrganizationalUnitRoot', 'OriginatingServer', 'PhishQuarantineTag', 'PhishSpamAction', 'PhishZapEnabled',
            'QuarantineRetentionPeriod', 'RecommendedPolicyType', 'RedirectToRecipients', 'RegionBlockList', 'SpamAction', 'SpamQuarantineTag',
            'SpamZapEnabled', 'TestModeAction', 'TestModeBccToRecipients', 'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC',
            'ZapEnabled'
        )
        'Get-HostedContentFilterRule' = @(
            'Comments', 'Conditions', 'Description', 'DistinguishedName', 'ExceptIfRecipientDomainIs', 'ExceptIfSentTo', 'ExceptIfSentToMemberOf',
            'Exceptions', 'Guid', 'HostedContentFilterPolicy', 'Identity', 'ImmutableId', 'IsValid', 'Name', 'OrganizationId', 'Priority',
            'RecipientDomainIs', 'RuleVersion', 'SentTo', 'SentToMemberOf', 'State', 'WhenChanged'
        )
        'Get-MalwareFilterPolicy' = @(
            'AdminDisplayName', 'CustomExternalBody', 'CustomExternalSubject', 'CustomFromAddress', 'CustomFromName', 'CustomInternalBody',
            'CustomInternalSubject', 'CustomNotifications', 'DirectoryObjectVersion', 'DistinguishedName', 'EnableExternalSenderAdminNotifications',
            'EnableFileFilter', 'EnableInternalSenderAdminNotifications', 'ExchangeObjectId', 'ExchangeVersion', 'ExternalSenderAdminAddress',
            'FileTypeAction', 'FileTypes', 'Guid', 'Id', 'Identity', 'InternalSenderAdminAddress', 'IsDefault', 'IsPolicyOverrideApplied', 'IsValid',
            'Name', 'ObjectCategory', 'ObjectClass', 'OrganizationId', 'OrganizationalUnitRoot', 'OriginatingServer', 'QuarantineTag',
            'RecommendedPolicyType', 'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC', 'ZapEnabled'
        )
        'Get-MalwareFilterRule' = @(
            'Comments', 'Conditions', 'Description', 'DistinguishedName', 'ExceptIfRecipientDomainIs', 'ExceptIfSentTo', 'ExceptIfSentToMemberOf',
            'Exceptions', 'Guid', 'Identity', 'ImmutableId', 'IsValid', 'MalwareFilterPolicy', 'Name', 'OrganizationId', 'Priority',
            'RecipientDomainIs', 'RuleVersion', 'SentTo', 'SentToMemberOf', 'State', 'WhenChanged'
        )
        'Get-DlpCompliancePolicy' = @(
            'AutoEnableAfter', 'Comment', 'CompletedLocations', 'CreatedBy', 'CreationTimeUtc', 'DirectoryObjectVersion', 'DisplayName',
            'DistinguishedName', 'DistributionResults', 'DistributionStatus', 'DistributionSyncStatus', 'Enabled', 'EndpointDlpAdaptiveScopes',
            'EndpointDlpAdaptiveScopesException', 'EndpointDlpExtendedLocations', 'EndpointDlpLocation', 'EndpointDlpLocationException',
            'EnforcementPlanes', 'ErrorMetadata', 'ExceptIfOneDriveSharedBy', 'ExceptIfOneDriveSharedByMemberOf', 'ExchangeAdaptiveScopes',
            'ExchangeAdaptiveScopesException', 'ExchangeLocation', 'ExchangeObjectId', 'ExchangeOnPremisesLocation', 'ExchangeSender',
            'ExchangeSenderException', 'ExchangeSenderMemberOf', 'ExchangeSenderMemberOfException', 'ExchangeVersion', 'ExpectedLocations',
            'ExtendedProperties', 'ExternalIdentity', 'FailedLocations', 'ForceValidate', 'GlobalListType', 'Guid', 'Id', 'Identity',
            'IsColdDataSimulationPolicy', 'IsFromSmartInsights', 'IsSimulationPolicy', 'IsValid', 'ItemStatistics', 'LastModifiedBy',
            'LastStatusUpdateTime', 'LocationExclusions', 'LocationInclusions', 'Locations', 'LogicalWorkload', 'MatchedItemsCount', 'Mode',
            'Mode(Mode)', 'ModificationTimeUtc', 'Name', 'ObjectCategory', 'ObjectClass', 'ObjectVersion', 'OnPremisesScannerDlpLocation',
            'OnPremisesScannerDlpLocationException', 'OneDriveAdaptiveScopes', 'OneDriveAdaptiveScopesException', 'OneDriveLocation',
            'OneDriveLocationException', 'OneDriveSharedBy', 'OneDriveSharedByMemberOf', 'OrganizationId', 'OrganizationalUnitRoot',
            'OriginatingServer', 'PolicyCategory', 'PolicyConstraints', 'PolicyRBACScopes', 'PolicyRulesMetaData', 'PolicyTemplateInfo',
            'PowerBIDlpLocation', 'PowerBIDlpLocationException', 'Priority', 'ReadOnly', 'RuleMatchBlob', 'SharePointAdaptiveScopes',
            'SharePointAdaptiveScopesException', 'SharePointLocation', 'SharePointLocationException', 'SharePointOnPremisesLocation',
            'SharePointOnPremisesLocationException', 'SimulationStatus', 'Summary', 'TeamsAdaptiveScopes', 'TeamsAdaptiveScopesException',
            'TeamsLocation', 'TeamsLocationException', 'ThirdPartyAppDlpLocation', 'ThirdPartyAppDlpLocationException', 'TopNLocationStatistics',
            'TotalItemsCount', 'Type', 'UserAdministrativeUnitMembershipMap', 'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC',
            'Workload', 'WorkloadStatistics'
        )
        'Get-DlpComplianceRule' = @(
            'AccessScope', 'AccessTimeControl', 'AccessedBy', 'AccessedByMemberOf', 'ActivationDate', 'AddRecipients', 'AdvancedRule',
            'AdvancedRuleBuilderContext', 'AlertProperties', 'AnyOfRecipientAddressContainsWords', 'AnyOfRecipientAddressMatchesPatterns',
            'ApplyBrandingTemplate', 'ApplyHtmlDisclaimer', 'AttachmentCountOver', 'AttachmentIsNotLabeled', 'BlockAccess', 'BlockAccessScope',
            'BlockDomains', 'BlockDomainsExcept', 'BlockDomainsOrUsers', 'BlockUsers', 'BlockUsersExcept', 'Comment',
            'ContentCharacterSetContainsWords', 'ContentContainsSensitiveInformation', 'ContentExtensionMatchesWords', 'ContentFileTypeMatches',
            'ContentIsNotLabeled', 'ContentIsShared', 'ContentMissingSensitivityLabel', 'ContentPropertyContainsWords',
            'ContextPropertiesContainWords', 'CreatedBy', 'DeviceManagementType', 'DirectoryObjectVersion', 'Disabled', 'DisplayName',
            'DistinguishedName', 'DocumentContainsWords', 'DocumentCreatedBy', 'DocumentCreatedByMemberOf', 'DocumentIsPasswordProtected',
            'DocumentIsUnsupported', 'DocumentMatchesPatterns', 'DocumentNameMatchesPatterns', 'DocumentNameMatchesWords', 'DocumentSizeOver',
            'EffectiveParentFolder', 'EncryptRMSTemplate', 'EndpointDlpBrowserRestrictions', 'EndpointDlpRestrictions', 'EnforcePortalAccess',
            'ErrorMetadata', 'EvaluateRulePerComponent', 'ExceptIfAccessScope', 'ExceptIfAccessedBy', 'ExceptIfAccessedByMemberOf',
            'ExceptIfAnyOfRecipientAddressContainsWords', 'ExceptIfAnyOfRecipientAddressMatchesPatterns', 'ExceptIfContentCharacterSetContainsWords',
            'ExceptIfContentContainsSensitiveInformation', 'ExceptIfContentExtensionMatchesWords', 'ExceptIfContentFileTypeMatches',
            'ExceptIfContentIsShared', 'ExceptIfContentPropertyContainsWords', 'ExceptIfContextPropertiesContainWords', 'ExceptIfDeviceManagementType',
            'ExceptIfDocumentContainsWords', 'ExceptIfDocumentCreatedBy', 'ExceptIfDocumentCreatedByMemberOf', 'ExceptIfDocumentIsPasswordProtected',
            'ExceptIfDocumentIsUnsupported', 'ExceptIfDocumentMatchesPatterns', 'ExceptIfDocumentNameMatchesPatterns',
            'ExceptIfDocumentNameMatchesWords', 'ExceptIfDocumentSizeOver', 'ExceptIfEffectiveParentFolder', 'ExceptIfFrom',
            'ExceptIfFromAddressContainsWords', 'ExceptIfFromAddressMatchesPatterns', 'ExceptIfFromMemberOf', 'ExceptIfFromScope',
            'ExceptIfHasSenderOverride', 'ExceptIfHeaderContainsTokens', 'ExceptIfHeaderContainsWords', 'ExceptIfHeaderMatchesPatterns',
            'ExceptIfMessageLabelChangeDetected', 'ExceptIfMessageSizeOver', 'ExceptIfMessageTypeMatches', 'ExceptIfParentFolder',
            'ExceptIfProcessingLimitExceeded', 'ExceptIfRecipientADAttributeContainsWords', 'ExceptIfRecipientADAttributeMatchesPatterns',
            'ExceptIfRecipientDomainIs', 'ExceptIfSenderADAttributeContainsWords', 'ExceptIfSenderADAttributeMatchesPatterns',
            'ExceptIfSenderDomainIs', 'ExceptIfSenderIPRanges', 'ExceptIfSentTo', 'ExceptIfSentToMemberOf', 'ExceptIfSharedWithDomain',
            'ExceptIfSubjectContainsWords', 'ExceptIfSubjectMatchesPatterns', 'ExceptIfSubjectOrBodyContainsWords',
            'ExceptIfSubjectOrBodyMatchesPatterns', 'ExceptIfTeamsSharedWithParticipantCategory', 'ExceptIfUnscannableDocumentExtensionIs',
            'ExceptIfUrlContainsText', 'ExceptIfWithImportance', 'ExchangeObjectId', 'ExchangeVersion', 'ExecutionRuleGuids', 'ExpiryDate',
            'ExternalIdentity', 'ExternalScenarioDependancies', 'From', 'FromAddressContainsWords', 'FromAddressMatchesPatterns', 'FromMemberOf',
            'FromScope', 'GenerateAlert', 'GenerateIncidentReport', 'Guid', 'HasActivity', 'HasLabelDowngradedFrom', 'HasSenderOverride',
            'HeaderContainsTokens', 'HeaderContainsWords', 'HeaderMatchesPatterns', 'Id', 'Identity', 'ImmutableId', 'IncidentReportContent',
            'IsAdvancedRule', 'IsValid', 'LastModifiedBy', 'MapRecipients', 'MaximumBlobRuleLength', 'MessageIsNotLabeled',
            'MessageLabelChangeDetected', 'MessageSizeOver', 'MessageTypeMatches', 'MipRestrictAccess', 'MlModelManager', 'Mode', 'Moderate',
            'ModifySubject', 'MoveToQuarantineLocation', 'Name', 'NonBifurcatingAccessScope', 'NotifyAllowOverride',
            'NotifyEmailCustomSenderDisplayName', 'NotifyEmailCustomSubject', 'NotifyEmailCustomText', 'NotifyEmailExchangeIncludeAttachment',
            'NotifyEmailOnedriveRemediationActions', 'NotifyEndpointUser', 'NotifyJustificationCustomText',
            'NotifyJustificationCustomTextTranslations', 'NotifyOverrideRequirements', 'NotifyPolicyTipCustomDialog', 'NotifyPolicyTipCustomText',
            'NotifyPolicyTipCustomTextTranslations', 'NotifyPolicyTipDisplayOption', 'NotifyPolicyTipUrl', 'NotifyUser', 'NotifyUserType',
            'ObjectCategory', 'ObjectClass', 'ObjectVersion', 'OnPremisesScannerDlpRestrictions', 'OrganizationId', 'OrganizationalUnitRoot',
            'OriginatingServer', 'ParentFolder', 'ParentPolicyName', 'Policy', 'PowerBIDlpRestrictions', 'PrependSubject', 'Priority',
            'ProcessingLimitExceeded', 'Quarantine', 'ReadOnly', 'RecipientADAttributeContainsWords', 'RecipientADAttributeMatchesPatterns',
            'RecipientDomainIs', 'RedactSensitiveInfo', 'RedirectMessageTo', 'RemoveHeader', 'RemoveRMSTemplate', 'ReportSeverityLevel',
            'RestrictAccess', 'RestrictBrowserAccess', 'RestrictWebGrounding', 'RuleErrorAction', 'RuleXml', 'SPMoveToQuarantineLocation',
            'SenderADAttributeContainsWords', 'SenderADAttributeMatchesPatterns', 'SenderAddressLocation', 'SenderDomainIs', 'SenderIPRanges',
            'SenderType', 'SentTo', 'SentToMemberOf', 'SetHeader', 'SharedByIRMAgentRisk', 'SharedByIRMUserRisk', 'SharedWithDomain', 'SourceType',
            'StopPolicyProcessing', 'StorageBindings', 'SubjectContainsWords', 'SubjectMatchesPatterns', 'SubjectOrBodyContainsWords',
            'SubjectOrBodyMatchesPatterns', 'TeamsSharedWithParticipantCategory', 'ThirdPartyAppDlpRestrictions', 'TriggerPowerAutomateFlow',
            'UnscannableDocumentExtensionIs', 'UrlContainsText', 'WhenChanged', 'WhenChangedUTC', 'WhenCreated', 'WhenCreatedUTC', 'WithImportance',
            'Workload'
        )
        'Get-CsTeamsMeetingPolicy' = @(
            'AIInterpreter', 'AllowAnnotations', 'AllowAnonymousUsersToDialOut', 'AllowAnonymousUsersToJoinMeeting',
            'AllowAnonymousUsersToStartMeeting', 'AllowAvatarsInGallery', 'AllowBreakoutRooms', 'AllowCarbonSummary', 'AllowCartCaptionsScheduling',
            'AllowChannelMeetingScheduling', 'AllowCloudRecording', 'AllowDocumentCollaboration', 'AllowEngagementReport',
            'AllowExternalNonTrustedMeetingChat', 'AllowExternalParticipantGiveRequestControl', 'AllowIPAudio', 'AllowIPVideo', 'AllowImmersiveView',
            'AllowIntelligentRecap', 'AllowLocalRecording', 'AllowMeetNow', 'AllowMeetingCoach', 'AllowMeetingKnowledgeGeneration',
            'AllowMeetingReactions', 'AllowMeetingRegistration', 'AllowMultipleScreenshare', 'AllowNDIStreaming',
            'AllowNetworkConfigurationSettingsLookup', 'AllowOrganizersToOverrideLobbySettings', 'AllowOutlookAddIn', 'AllowPSTNUsersToBypassLobby',
            'AllowParticipantGiveRequestControl', 'AllowPowerPointSharing', 'AllowPrivateMeetNow', 'AllowPrivateMeetingScheduling',
            'AllowRecordingStorageOutsideRegion', 'AllowScreenContentDigitization', 'AllowSharedNotes', 'AllowTasksFromTranscript',
            'AllowTrackingInReport', 'AllowTranscription', 'AllowWatermarkCustomizationForCameraVideo', 'AllowWatermarkCustomizationForScreenSharing',
            'AllowWatermarkForCameraVideo', 'AllowWatermarkForScreenSharing', 'AllowWhiteboard', 'AllowedStreamingMediaInput',
            'AllowedUsersForMeetingDetails', 'AnonymousUserAuthenticationMethod', 'AttendeeIdentityMasking', 'AudibleRecordingNotification',
            'AutoAdmittedUsers', 'AutoRecording', 'AutomaticallyStartCopilot', 'BackroomChat', 'BlockedAnonymousJoinClientTypes',
            'CaptchaVerificationForMeetingJoin', 'ChannelRecordingDownload', 'ConditionalAccessAttendeeVerification', 'ConfigId', 'ConfigMetadata',
            'ConnectToMeetingControls', 'ContentSharingInExternalMeetings', 'Copilot', 'CopyRestriction', 'Description', 'DesignatedPresenterRoleMode',
            'DetectSensitiveContentDuringScreenSharing', 'DisableAudioAnnouncementsForResourceAccounts', 'EnableExternalRecordingDetection',
            'EnablePreMeetingConsent', 'EnableRecordingAndTranscriptionCustomMessage', 'EnrollUserOverride', 'ExplicitRecordingConsent',
            'ExternalBotAccessMode', 'ExternalMeetingJoin', 'FilterProfanityInTranscript', 'ForceStreamingAttendeeMode', 'IPAudioMode', 'IPVideoMode',
            'Identity', 'InfoShownInReportMode', 'IntelligentRecapDocxFileExpirationDays', 'Key', 'LiveCaptionsEnabledType',
            'LiveInterpretationEnabledType', 'LiveStreamingMode', 'LobbyChat', 'MediaBitRateKb', 'MeetingChatEnabledType', 'MeetingInviteLanguages',
            'MeetingKnowledgeExpirationDays', 'NewMeetingRecordingExpirationDays', 'NoiseSuppressionForDialInParticipants', 'ParticipantNameChange',
            'ParticipantSlideControl', 'PasscodeComplexity', 'PreMeetingConsentContentIdentifier', 'PreferredMeetingProviderForIslandsMode',
            'PreventComplianceRecording', 'QnAEngagementMode', 'RealTimeText', 'RecordingAndTranscriptionAudioNotification',
            'RecordingAndTranscriptionCustomMessageIdentifier', 'RecordingStorageMode', 'RoomAttributeUserOverride', 'RoomPeopleNameUserOverride',
            'ScreenSharingMode', 'SetRecordingAndTranscriptOwnership', 'SmsNotifications', 'SpeakerAttributionMode', 'StreamingAttendeeMode',
            'SyntheticMediaDetection', 'SyntheticMediaDetectionAppId', 'TeamsCameraFarEndPTZMode', 'UsersCanAdmitFromLobby', 'VideoFiltersMode',
            'VoiceIsolation', 'VoiceSimulationInInterpreter', 'WatermarkForAnonymousUsers', 'WatermarkForCameraVideoOpacity',
            'WatermarkForCameraVideoPattern', 'WatermarkForScreenSharingOpacity', 'WatermarkForScreenSharingPattern', 'WhoCanRegister'
        )
        'Get-CsTenantFederationConfiguration' = @(
            'AllowFederatedUsers', 'AllowTeamsConsumer', 'AllowTeamsConsumerInbound', 'AllowTeamsSms', 'AllowedDomains', 'AllowedTrialTenantDomains',
            'BlockAllSubdomains', 'BlockedDomains', 'ConfigId', 'ConfigMetadata', 'EnableExternalAccessRestrictionsForChatParticipants',
            'EnableMutualFederationForChatParticipants', 'ExternalAccessWithTrialTenants', 'Identity', 'Key',
            'RestrictTeamsConsumerToExternalUserProfiles', 'SecurityTeamAllowBlockListDelegation', 'SharedSipAddressSpace',
            'TreatDiscoveredPartnersAsUnverified'
        )
    }
}
