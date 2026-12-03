/**
 * Conjuntos de datos Demo realistas en formato OCSF + enriquecimiento CIS
 * para previsualizar el Dashboard de Monkey365 Studio sin escanear un tenant en vivo.
 */

function makeOcsfEntry({
  eventCode,
  title,
  description,
  remediation,
  references,
  severity,
  severityId,
  statusCode,
  service,
  provider,
  pluginId,
  cloudProvider,
  tenantName,
  tenantId,
  region = 'eastus',
  resource = null,
  compliance = [],
  rationale = ''
}) {
  return {
    metadata: {
      eventCode,
      product: { name: 'Monkey365', vendorName: 'Monkey365', version: '0.98' },
      version: '1.1.0'
    },
    severityId,
    severity,
    status: 'New',
    statusCode,
    statusDetail: null,
    statusId: statusCode === 'pass' ? 1 : statusCode === 'manual' ? 2 : 0,
    unmapped: {
      provider,
      pluginId,
      apiType: provider === 'Azure' ? 'resourceManagement' : 'msgraph',
      resource: service,
      compliance,
      rationale
    },
    findingInfo: {
      createdTime: '2026-12-02T19:30:00Z',
      description,
      productId: 'Monkey365',
      title,
      id: `Monkey365-${eventCode}-${tenantId.replace(/-/g, '')}`
    },
    resources: {
      cloudPartition: 'AzureADAccount',
      region,
      group: { name: service },
      labels: resource?.tags || null,
      name: resource?.name || null,
      type: resource?.type || null,
      id: resource?.id || null,
      data: resource ? [{ details: '', metadata: resource }] : [{ details: '', metadata: {} }]
    },
    categoryName: 'Findings',
    categoryId: 2,
    className: 'Detection',
    classId: 2004,
    cloud: {
      account: { name: tenantName, type: 'AzureADAccount', typeId: '6', id: tenantId },
      organization: { name: tenantName, id: tenantId },
      provider: cloudProvider,
      region
    },
    time: '2026-12-02T19:30:00Z',
    remediation: {
      description: remediation,
      references
    }
  };
}

const DEMO_M365_TENANT = 'a4807c03-6119-4a9a-9da9-1e02458bd3ff';
const DEMO_AZURE_TENANT = '72f988bf-86f1-41af-91ab-2d7cd011db47';

const DEMO_SCANS = {
  'demo-m365-cis7': {
    id: 'demo-m365-cis7',
    name: 'Demo: Microsoft 365 & Entra ID (CIS v7.0)',
    isDemo: true,
    createdAt: '2026-12-02T19:30:00Z',
    provider: 'Microsoft365',
    tenantName: 'Contoso Corp Global',
    tenantId: DEMO_M365_TENANT,
    frameworkSummary: 'CIS Microsoft 365 Foundations Benchmark v7.0.0',
    entries: [
      makeOcsfEntry({
        eventCode: 'aad_mfa_global_admins_disabled',
        title: 'Ensure multifactor authentication is enabled for all Global Administrators',
        description: 'Global Administrators possess unrestricted access across Microsoft Entra ID and Microsoft 365 workloads. Accounts without strong phishing-resistant MFA expose the entire tenant to credential stuffing and token replay.',
        rationale: 'Multi-factor authentication requires an individual to present a minimum of two separate forms of authentication before access is granted, drastically reducing account takeover risk on privileged roles.',
        remediation: '1. Sign in to Microsoft Entra admin center.\n2. Browse to Protection > Conditional Access > Policies.\n3. Create a policy targeting Directory Role: Global Administrator.\n4. Under Grant, select Require authentication strength (Phishing-resistant MFA).\n5. Enable policy and save.',
        references: [
          'https://learn.microsoft.com/en-us/entra/identity/conditional-access/howto-conditional-access-policy-admin-mfa',
          'https://www.cisecurity.org/benchmark/microsoft_365'
        ],
        severity: 'Critical',
        severityId: 5,
        statusCode: 'fail',
        service: 'Microsoft Entra ID',
        provider: 'EntraID',
        pluginId: 'aad0008',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '1.1.1', profile: 'Level 1' }],
        resource: {
          name: 'admin-breakglass-legacy@contoso.com',
          type: 'User / Global Administrator',
          id: '/users/91b2c810-4f12-4099-9a30-ef1029384756',
          userPrincipalName: 'admin-breakglass-legacy@contoso.com',
          mfaState: 'Disabled',
          strongAuthMethodsCount: 0,
          lastSignInDateTime: '2026-11-29T08:14:22Z',
          assignedRole: 'Global Administrator'
        }
      }),
      makeOcsfEntry({
        eventCode: 'aad_mfa_global_admins_disabled',
        title: 'Ensure multifactor authentication is enabled for all Global Administrators',
        description: 'Global Administrators possess unrestricted access across Microsoft Entra ID and Microsoft 365 workloads. Accounts without strong phishing-resistant MFA expose the entire tenant to credential stuffing and token replay.',
        rationale: 'Multi-factor authentication requires an individual to present a minimum of two separate forms of authentication before access is granted, drastically reducing account takeover risk on privileged roles.',
        remediation: '1. Sign in to Microsoft Entra admin center.\n2. Browse to Protection > Conditional Access > Policies.\n3. Create a policy targeting Directory Role: Global Administrator.\n4. Under Grant, select Require authentication strength (Phishing-resistant MFA).\n5. Enable policy and save.',
        references: [
          'https://learn.microsoft.com/en-us/entra/identity/conditional-access/howto-conditional-access-policy-admin-mfa'
        ],
        severity: 'Critical',
        severityId: 5,
        statusCode: 'fail',
        service: 'Microsoft Entra ID',
        provider: 'EntraID',
        pluginId: 'aad0008',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '1.1.1', profile: 'Level 1' }],
        resource: {
          name: 'svc-sync-admin@contoso.com',
          type: 'User / Global Administrator',
          id: '/users/33c9a120-2b88-4c11-b9e1-778899001122',
          userPrincipalName: 'svc-sync-admin@contoso.com',
          mfaState: 'Disabled',
          strongAuthMethodsCount: 0,
          lastSignInDateTime: '2026-12-01T22:41:05Z',
          assignedRole: 'Global Administrator'
        }
      }),
      makeOcsfEntry({
        eventCode: 'aad_legacy_auth_not_blocked',
        title: 'Ensure Conditional Access policy blocks Legacy Authentication protocols',
        description: 'Legacy authentication protocols such as POP3, IMAP4, SMTP Auth, and older Office clients do not support modern MFA enforcement and are a primary vector for password spray attacks.',
        rationale: 'Blocking legacy authentication forces all sign-in attempts through modern authentication flows where Conditional Access and MFA policies are evaluated.',
        remediation: '1. Open Microsoft Entra admin center > Conditional Access.\n2. Create a new policy targeting All Users.\n3. Under Conditions > Client apps, select Exchange ActiveSync clients and Other clients.\n4. Under Grant, select Block access.\n5. Set Enable policy to On.',
        references: [
          'https://learn.microsoft.com/en-us/entra/identity/conditional-access/block-legacy-authentication'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'fail',
        service: 'Microsoft Entra ID',
        provider: 'EntraID',
        pluginId: 'aad0031',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '5.2.2.3', profile: 'Level 1' }],
        resource: {
          name: 'Tenant Conditional Access Baseline',
          type: 'ConditionalAccessPolicy',
          id: 'ca-legacy-auth-check',
          legacyProtocolsAllowed: ['IMAP4', 'POP3', 'Authenticated SMTP'],
          matchingBlockPolicies: 0
        }
      }),
      makeOcsfEntry({
        eventCode: 'exo_mail_forwarding_external_enabled',
        title: 'Ensure mail transport rules and outbound spam policies do not allow automatic external forwarding',
        description: 'Attackers frequently configure inbox or transport forwarding rules after compromising a mailbox to silently exfiltrate sensitive emails outside the organization.',
        rationale: 'Disabling automatic external mail forwarding prevents unauthorized data exfiltration from Exchange Online mailboxes.',
        remediation: '1. Navigate to Microsoft Defender Portal > Email & collaboration > Policies & rules > Threat policies.\n2. Open Anti-spam policies > Anti-spam outbound policy (Default).\n3. Edit Protection settings and set Automatic forwarding rules to Off - Forwarding is disabled.',
        references: [
          'https://learn.microsoft.com/en-us/defender-office-365/outbound-spam-policies-external-email-forwarding'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'fail',
        service: 'Exchange Online',
        provider: 'Microsoft365',
        pluginId: 'exo0019',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '2.1.1', profile: 'Level 1' }],
        resource: {
          name: 'HostedOutboundSpamFilterPolicy (Default)',
          type: 'ExchangeOutboundSpamPolicy',
          id: 'Default-Outbound-Spam-Policy',
          autoForwardingMode: 'Automatic',
          notifyOutboundSpam: false,
          recipientLimitExternalPerHour: 500
        }
      }),
      makeOcsfEntry({
        eventCode: 'spo_external_sharing_anyone_links',
        title: 'Ensure SharePoint and OneDrive external sharing is restricted from Anonymous "Anyone" links',
        description: 'Allowing "Anyone with the link" sharing enables users to generate unauthenticated links that can be forwarded and accessed without identity verification.',
        rationale: 'Restricting external sharing to authenticated guests ensures auditability and prevents accidental public exposure of corporate documents.',
        remediation: '1. Sign in to the SharePoint admin center.\n2. Navigate to Policies > Sharing.\n3. Slide SharePoint and OneDrive external sharing to "New and existing guests" or "Existing guests".\n4. Save changes.',
        references: [
          'https://learn.microsoft.com/en-us/sharepoint/turn-external-sharing-on-or-off'
        ],
        severity: 'Medium',
        severityId: 3,
        statusCode: 'fail',
        service: 'SharePoint Online',
        provider: 'Microsoft365',
        pluginId: 'spo0004',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '7.2.1', profile: 'Level 1' }],
        resource: {
          name: 'contoso-admin.sharepoint.com',
          type: 'SPOTenantSettings',
          id: 'spo-tenant-sharing-policy',
          sharingCapability: 'ExternalUserAndGuestSharing (Anyone)',
          defaultSharingLinkType: 'AnonymousAccess',
          requireAnonymousLinksExpireInDays: -1
        }
      }),
      makeOcsfEntry({
        eventCode: 'teams_anonymous_users_join_meeting',
        title: 'Ensure anonymous users cannot start or join unmanaged Microsoft Teams meetings without lobby approval',
        description: 'Permitting anonymous participants to bypass the meeting lobby or start meetings exposes internal discussions and screen shares to unverified external actors.',
        rationale: 'Enforcing lobby admission for external and anonymous attendees guarantees host verification prior to joining.',
        remediation: '1. Go to Microsoft Teams admin center > Meetings > Meeting policies.\n2. Select the Global (Org-wide default) policy.\n3. Turn off "Anonymous users can join a meeting" or set "Who can bypass the lobby" to "People in my org".',
        references: [
          'https://learn.microsoft.com/en-us/microsoftteams/Anonymous-users-in-meetings'
        ],
        severity: 'Medium',
        severityId: 3,
        statusCode: 'fail',
        service: 'Microsoft Teams',
        provider: 'Microsoft365',
        pluginId: 'teams0012',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '8.5.2', profile: 'Level 1' }],
        resource: {
          name: 'Global (Org-wide default)',
          type: 'CsTeamsMeetingPolicy',
          id: 'Tag:Global',
          allowAnonymousUsersToJoinMeeting: true,
          autoAdmittedUsers: 'Everyone',
          allowPSTNUsersToBypassLobby: true
        }
      }),
      makeOcsfEntry({
        eventCode: 'purview_dlp_policies_configured',
        title: 'Ensure Microsoft Purview Data Loss Prevention (DLP) policies cover Exchange, SharePoint, OneDrive, and Teams',
        description: 'Data Loss Prevention policies detect, warn, and block unauthorized sharing of PII, financial records, and credentials across collaboration channels.',
        rationale: 'Centralized DLP enforcement minimizes regulatory compliance violations and accidental leakage.',
        remediation: '1. Navigate to Microsoft Purview compliance portal > Data loss prevention > Policies.\n2. Create or edit DLP policies covering Exchange, SharePoint, OneDrive, and Teams.\n3. Enable policy enforcement mode.',
        references: [
          'https://learn.microsoft.com/en-us/purview/dlp-learn-about-dlp'
        ],
        severity: 'Low',
        severityId: 2,
        statusCode: 'manual',
        service: 'Microsoft Purview',
        provider: 'Microsoft365',
        pluginId: 'purview0003',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '3.2.1', profile: 'Level 2' }],
        resource: {
          name: 'DLP Financial Data Simulation Policy',
          type: 'DlpCompliancePolicy',
          id: 'dlp-fin-audit-01',
          mode: 'TestWithNotifications',
          workloads: ['Exchange', 'SharePoint']
        }
      }),
      makeOcsfEntry({
        eventCode: 'exo_dkim_spf_dmarc_enabled',
        title: 'Ensure SPF, DKIM, and DMARC records are published and enabled for all custom Exchange Online domains',
        description: 'Email authentication standards (SPF, DKIM, DMARC) protect corporate domains against spoofing and business email compromise (BEC).',
        rationale: 'Verified DKIM signing and strict DMARC reject/quarantine policies prevent attackers from forging emails appearing to originate from your organization.',
        remediation: 'Publish SPF, DKIM CNAMEs, and DMARC TXT records in DNS and enable DKIM signing in Microsoft Defender Portal.',
        references: [
          'https://learn.microsoft.com/en-us/defender-office-365/email-authentication-dkim-configure'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'pass',
        service: 'Exchange Online',
        provider: 'Microsoft365',
        pluginId: 'exo0007',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '2.1.8', profile: 'Level 1' }]
      }),
      makeOcsfEntry({
        eventCode: 'purview_unified_audit_log_enabled',
        title: 'Ensure Microsoft 365 Unified Audit Log ingestion is enabled',
        description: 'Unified Audit Logging records user and administrator operations across Exchange, SharePoint, OneDrive, Entra ID, and Teams for forensic investigation.',
        rationale: 'Without audit log collection, incident responders cannot reconstruct timelines or detect unauthorized administrative changes.',
        remediation: 'Run Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true in Exchange Online PowerShell.',
        references: [
          'https://learn.microsoft.com/en-us/purview/audit-log-enable-disable'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'pass',
        service: 'Microsoft Purview',
        provider: 'Microsoft365',
        pluginId: 'purview0001',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '6.1.1', profile: 'Level 1' }]
      }),
      makeOcsfEntry({
        eventCode: 'aad_user_consent_apps_restricted',
        title: 'Ensure user consent to third-party OAuth applications is restricted',
        description: 'Unrestricted OAuth app consent allows malicious third-party apps to request persistent mail and file permissions via illicit consent grants.',
        rationale: 'Requiring admin approval workflow for OAuth permissions eliminates illicit consent phishing attacks.',
        remediation: 'In Microsoft Entra admin center > Enterprise applications > Consent and permissions, select "Do not allow user consent" or "Allow user consent for apps from verified publishers, for selected permissions".',
        references: [
          'https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/configure-user-consent'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'pass',
        service: 'Microsoft Entra ID',
        provider: 'EntraID',
        pluginId: 'aad0018',
        cloudProvider: 'Microsoft365',
        tenantName: 'Contoso Corp Global',
        tenantId: DEMO_M365_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft 365 Foundations', version: '7.0.0', reference: '5.1.5.2', profile: 'Level 1' }]
      })
    ]
  },

  'demo-azure-cis6': {
    id: 'demo-azure-cis6',
    name: 'Demo: Azure Cloud Infrastructure (CIS v6.0)',
    isDemo: true,
    createdAt: '2026-12-02T18:10:00Z',
    provider: 'Azure',
    tenantName: 'Northwind Cloud Production',
    tenantId: DEMO_AZURE_TENANT,
    frameworkSummary: 'CIS Microsoft Azure Foundations Benchmark v6.0.0',
    entries: [
      makeOcsfEntry({
        eventCode: 'az_nsg_rdp_open_to_internet',
        title: 'Ensure that RDP access (Port 3389) from the Internet is restricted on Network Security Groups',
        description: 'Network Security Groups permitting inbound TCP/UDP port 3389 from 0.0.0.0/0, *, or Internet expose Windows virtual machines directly to brute-force and remote code execution attacks.',
        rationale: 'Restricting direct RDP exposure and requiring Azure Bastion or VPN private access eliminates public attack surface on management ports.',
        remediation: '1. Open Azure Portal > Network security groups.\n2. Select the affected NSG > Inbound security rules.\n3. Delete or restrict any rule allowing port 3389 from Any / Internet.\n4. Deploy Azure Bastion or Just-In-Time (JIT) VM access.',
        references: [
          'https://learn.microsoft.com/en-us/azure/Bastion/bastion-overview',
          'https://www.cisecurity.org/benchmark/azure'
        ],
        severity: 'Critical',
        severityId: 5,
        statusCode: 'fail',
        service: 'Azure Networking',
        provider: 'Azure',
        pluginId: 'az0042',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'eastus2',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '7.1', profile: 'Level 1' }],
        resource: {
          name: 'nsg-prod-erp-jumpbox',
          type: 'Microsoft.Network/networkSecurityGroups',
          id: '/subscriptions/40a1-prod/resourceGroups/rg-erp-core/providers/Microsoft.Network/networkSecurityGroups/nsg-prod-erp-jumpbox',
          ruleName: 'Allow-Public-RDP-Temp',
          sourceAddressPrefix: '*',
          destinationPortRange: '3389',
          access: 'Allow',
          priority: 110
        }
      }),
      makeOcsfEntry({
        eventCode: 'az_storage_public_blob_access_enabled',
        title: 'Ensure that "Allow Blob anonymous access" is set to Disabled on Storage Accounts',
        description: 'When anonymous public read access is permitted at the storage account level, any container misconfigured with public access exposes blobs directly over unauthenticated HTTPS URLs.',
        rationale: 'Disabling anonymous access at the Storage Account level overrides individual container settings and prevents accidental public data leaks.',
        remediation: '1. Navigate to Azure Portal > Storage accounts.\n2. Select the Storage Account > Settings > Configuration.\n3. Set "Allow Blob anonymous access" to Disabled and click Save.',
        references: [
          'https://learn.microsoft.com/en-us/azure/storage/blobs/anonymous-read-access-prevent'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'fail',
        service: 'Storage Accounts',
        provider: 'Azure',
        pluginId: 'az0015',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'eastus',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '4.17', profile: 'Level 1' }],
        resource: {
          name: 'stnorthwindinvoicesprod',
          type: 'Microsoft.Storage/storageAccounts',
          id: '/subscriptions/40a1-prod/resourceGroups/rg-billing/providers/Microsoft.Storage/storageAccounts/stnorthwindinvoicesprod',
          allowBlobPublicAccess: true,
          minimumTlsVersion: 'TLS1_2',
          sku: 'Standard_GRS'
        }
      }),
      makeOcsfEntry({
        eventCode: 'az_storage_public_blob_access_enabled',
        title: 'Ensure that "Allow Blob anonymous access" is set to Disabled on Storage Accounts',
        description: 'When anonymous public read access is permitted at the storage account level, any container misconfigured with public access exposes blobs directly over unauthenticated HTTPS URLs.',
        rationale: 'Disabling anonymous access at the Storage Account level overrides individual container settings and prevents accidental public data leaks.',
        remediation: '1. Navigate to Azure Portal > Storage accounts.\n2. Select the Storage Account > Settings > Configuration.\n3. Set "Allow Blob anonymous access" to Disabled and click Save.',
        references: [
          'https://learn.microsoft.com/en-us/azure/storage/blobs/anonymous-read-access-prevent'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'fail',
        service: 'Storage Accounts',
        provider: 'Azure',
        pluginId: 'az0015',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'westus2',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '4.17', profile: 'Level 1' }],
        resource: {
          name: 'stnorthwindbackups02',
          type: 'Microsoft.Storage/storageAccounts',
          id: '/subscriptions/40a1-prod/resourceGroups/rg-dr/providers/Microsoft.Storage/storageAccounts/stnorthwindbackups02',
          allowBlobPublicAccess: true,
          minimumTlsVersion: 'TLS1_0',
          sku: 'Standard_LRS'
        }
      }),
      makeOcsfEntry({
        eventCode: 'az_sql_auditing_disabled',
        title: 'Ensure that Azure SQL Server Auditing is set to On with retention >= 90 days',
        description: 'SQL Server auditing tracks database events and writes them to an audit log in Azure Storage, Log Analytics, or Event Hub.',
        rationale: 'Database-level auditing is essential to detect SQL injection, privilege escalation, and unauthorized queries on production data.',
        remediation: '1. Go to Azure Portal > SQL servers.\n2. Under Security, select Auditing.\n3. Toggle Enable Azure SQL Auditing to ON and configure Log Analytics or Storage destination with >= 90 days retention.',
        references: [
          'https://learn.microsoft.com/en-us/azure/azure-sql/database/auditing-overview'
        ],
        severity: 'Medium',
        severityId: 3,
        statusCode: 'fail',
        service: 'Azure Databases',
        provider: 'Azure',
        pluginId: 'az0064',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'centralus',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '5.1.1', profile: 'Level 1' }],
        resource: {
          name: 'sql-nw-orders-prod',
          type: 'Microsoft.Sql/servers',
          id: '/subscriptions/40a1-prod/resourceGroups/rg-orders/providers/Microsoft.Sql/servers/sql-nw-orders-prod',
          auditingState: 'Disabled',
          retentionDays: 0,
          publicNetworkAccess: 'Enabled'
        }
      }),
      makeOcsfEntry({
        eventCode: 'az_keyvault_purge_protection_disabled',
        title: 'Ensure Key Vault is recoverable (Soft Delete AND Purge Protection enabled)',
        description: 'Key Vaults store encryption keys, certificates, and secrets. Without Purge Protection, a malicious insider or compromised admin can permanently destroy cryptographic keys during the retention period.',
        rationale: 'Enabling both Soft Delete and Purge Protection guarantees mandatory retention and prevents ransomware-style key destruction.',
        remediation: '1. Open Azure Portal > Key vaults.\n2. Select the Key Vault > Properties.\n3. Select "Enable purge protection" and click Save.',
        references: [
          'https://learn.microsoft.com/en-us/azure/key-vault/general/soft-delete-overview'
        ],
        severity: 'High',
        severityId: 4,
        statusCode: 'fail',
        service: 'Key Vault',
        provider: 'Azure',
        pluginId: 'az0088',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'eastus',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '9.5', profile: 'Level 1' }],
        resource: {
          name: 'kv-nw-payments-prod',
          type: 'Microsoft.KeyVault/vaults',
          id: '/subscriptions/40a1-prod/resourceGroups/rg-payments/providers/Microsoft.KeyVault/vaults/kv-nw-payments-prod',
          enableSoftDelete: true,
          enablePurgeProtection: null,
          enableRbacAuthorization: true
        }
      }),
      makeOcsfEntry({
        eventCode: 'az_defender_plans_enabled',
        title: 'Ensure Microsoft Defender for Servers, Databases, and Containers plans are set to On',
        description: 'Microsoft Defender for Cloud provides continuous vulnerability assessment, behavioral threat detection, and runtime protection across Azure workloads.',
        rationale: 'Workload protection plans surface active threats and CVEs across compute and data tiers.',
        remediation: 'In Azure Portal > Microsoft Defender for Cloud > Environment settings, select the subscription and enable Defender plans.',
        references: [
          'https://learn.microsoft.com/en-us/azure/defender-for-cloud/defender-for-cloud-introduction'
        ],
        severity: 'Medium',
        severityId: 3,
        statusCode: 'pass',
        service: 'Microsoft Defender for Cloud',
        provider: 'Azure',
        pluginId: 'az0095',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '3.1.1', profile: 'Level 2' }]
      }),
      makeOcsfEntry({
        eventCode: 'az_vm_managed_disks_enabled',
        title: 'Ensure Virtual Machines utilize Azure Managed Disks with SSE encryption',
        description: 'Managed disks provide default server-side encryption (SSE) with platform-managed or customer-managed keys and eliminate storage account SPOFs.',
        rationale: 'All virtual machine OS and data disks are encrypted at rest.',
        remediation: 'Migrate any legacy unmanaged VHD disks to Azure Managed Disks.',
        references: [
          'https://learn.microsoft.com/en-us/azure/virtual-machines/managed-disks-overview'
        ],
        severity: 'Medium',
        severityId: 3,
        statusCode: 'pass',
        service: 'Virtual Machines',
        provider: 'Azure',
        pluginId: 'az0051',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'eastus',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '8.1', profile: 'Level 1' }]
      }),
      makeOcsfEntry({
        eventCode: 'az_rbac_custom_owner_roles_review',
        title: 'Ensure custom RBAC Subscription Owner roles with wildcard (*) actions are audited',
        description: 'Custom role definitions containing Actions: "*" and AssignableScopes at root or subscription scope grant shadow-Owner capabilities.',
        rationale: 'Periodic manual review ensures custom roles follow least privilege.',
        remediation: 'Inspect Azure Subscription > Access control (IAM) > Roles for custom definitions containing wildcard permissions and remove unused roles.',
        references: [
          'https://learn.microsoft.com/en-us/azure/role-based-access-control/custom-roles'
        ],
        severity: 'Low',
        severityId: 2,
        statusCode: 'manual',
        service: 'IAM & RBAC',
        provider: 'Azure',
        pluginId: 'az0029',
        cloudProvider: 'Azure',
        tenantName: 'Northwind Cloud Production',
        tenantId: DEMO_AZURE_TENANT,
        region: 'global',
        compliance: [{ name: 'CIS Microsoft Azure Foundations', version: '6.0.0', reference: '2.3', profile: 'Level 1' }]
      })
    ]
  }
};

module.exports = { DEMO_SCANS };
