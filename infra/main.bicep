targetScope = 'resourceGroup'

@minLength(3)
@maxLength(20)
@description('Lowercase resource prefix starting with a letter. Use a dedicated resource group.')
param baseName string = 'm365mcp'
@description('The private controller and sandbox API both require East US 2. Keep the resource group location independent.')
@allowed(['eastus2'])
param location string = 'eastus2'
@description('Keep an existing managed identity in its original region when retrying initial provisioning elsewhere.')
param identityLocation string = location

@description('Application ID from the Entra bootstrap.')
param entraClientId string

@description('Published sidecar SHA-256 digest, without the algorithm prefix.')
@minLength(64)
@maxLength(64)
param sidecarDigest string

@description('Reviewed controller and cleanup image SHA-256 digest, without the algorithm prefix.')
@minLength(64)
@maxLength(64)
param controllerDigest string

@description('Attested interpreter image SHA-256 digest imported into the dedicated sandbox group.')
@minLength(64)
@maxLength(64)
param runnerDigest string

@description('Private disk ID returned by the verified import of the runner digest.')
@minLength(1)
@maxLength(128)
param sandboxDiskImageId string

@secure()
@description('Independent base64-encoded 32-byte key shared only by the broker and controller.')
@minLength(44)
@maxLength(44)
param analysisSigningKey string

@secure()
@description('Separate base64-encoded 32-byte key for the cleanup job and controller.')
@minLength(44)
@maxLength(44)
param analysisReconcileKey string

@description('Enable admission on this revision. Use the private controller pause command for an immediate durable stop across revisions.')
param analysisEnabled bool = false
@minValue(1)
@maxValue(1000)
param analysisMonthlyLimit int = 1000

@description('Reviewed upstream manifest index SHA-256 digest, without the algorithm prefix.')
@minLength(64)
@maxLength(64)
param upstreamDigest string = '2016892088786b65182b5d92abc2b92bdd222eb24a0b2657d7cf8b977b04c85f'

@secure()
@description('Persist this JSON object of key IDs to base64-encoded 32-byte random keys across redeployments.')
@minLength(1)
param masterKeysJson string
param activeKid string = ''

@description('Tenant-wide domains or tenant GUIDs. Leave empty for individual-only access.')
param allowedTenants string[] = []
@description('Individual domain/oid or tid/oid pairs.')
param allowedSubjects string[] = []
@description('Approved CIMD document URLs. Supply [] explicitly to allow open discovery with mandatory user consent.')
param allowedCimdClients string[]
@minValue(0)
@maxValue(2147483647)
param absoluteGrantTtlS int = 0

param cosmosMode 'free-tier' | 'serverless' = 'free-tier'
@description('Optional principal for grant administration. Removing this parameter does not revoke an existing assignment.')
param operatorPrincipalId string = ''
param podProfile 'standard-075' | 'small-050' = 'standard-075'

param customDomainStage 'none' | 'prepare' | 'bind' = 'none'
param customDomain string = ''
param cloudflareProxyEnabled bool = false
@secure()
param originCertPfxBase64 string = ''
@secure()
param originCertPassword string = ''

@description('Recipient for resource group cost and identity activity alerts.')
@minLength(3)
param alertEmail string
@minValue(1)
param monthlyBudget int = 5
@description('Expected monthly cost in US cents for existing work in the resource group. Reserve this before allocating analysis capacity.')
@minValue(0)
param existingMonthlyCostCents int
@description('Maximum monthly feature allowance in US cents including cleanup and incidental costs. The resource group budget may reduce this further.')
@minValue(293)
@maxValue(500)
param analysisBudgetCents int = 500
@description('First day of the original budget month (YYYY-MM-01). Keep this value across redeployments.')
@minLength(10)
@maxLength(10)
param budgetStart string

// Cleanup and incidental costs reserve $2.9284 even with admission disabled.
// Round up to whole cents and allow at least one $0.008445 attempt if enabled.
var headroomCents = min(analysisBudgetCents, monthlyBudget * 100 - existingMonthlyCostCents)
var requiredCents = analysisEnabled ? 294 : 293

resource identity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${baseName}-identity'
  location: identityLocation
}

resource environment 'Microsoft.App/managedEnvironments@2025-07-01' = {
  name: '${baseName}-environment'
  location: location
  properties: {
    workloadProfiles: [
      { name: 'Consumption', workloadProfileType: 'Consumption' }
    ]
    peerTrafficConfiguration: {
      encryption: { enabled: true }
    }
    // Azure CLI maps --logs-destination none to an unset destination.
    appLogsConfiguration: {}
  }
}

resource controllerIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${baseName}-controller-identity'
  location: location
}

module group './modules/sandbox-group.bicep' = {
  name: '${baseName}-sandbox-group'
  params: { baseName: baseName }
}

module monitoring './modules/monitoring.bicep' = {
  name: '${baseName}-alerts'
  params: {
    baseName: baseName
    identityId: identity.id
    controllerIdentityId: controllerIdentity.id
    alertEmail: alertEmail
    monthlyBudget: monthlyBudget
    budgetStart: budgetStart
  }
}

module cosmos './modules/cosmos.bicep' = {
  name: '${baseName}-database'
  params: {
    baseName: baseName
    location: location
    mode: cosmosMode
    principalId: identity.properties.principalId
    controllerPrincipalId: controllerIdentity.properties.principalId
    operatorPrincipalId: operatorPrincipalId
  }
}

module sandboxes './modules/sandboxes.bicep' = {
  name: '${baseName}-sandboxes'
  params: {
    baseName: baseName
    location: location
    environmentId: environment.id
    environmentDomain: environment.properties.defaultDomain
    groupName: group.outputs.groupName
    identityId: controllerIdentity.id
    principalId: controllerIdentity.properties.principalId
    clientId: controllerIdentity.properties.clientId
    endpoint: cosmos.outputs.endpoint
    database: cosmos.outputs.leaseDatabase
    controllerDigest: controllerDigest
    runnerDigest: runnerDigest
    sandboxDiskImageId: sandboxDiskImageId
    analysisSigningKey: analysisSigningKey
    analysisReconcileKey: analysisReconcileKey == analysisSigningKey
      ? fail('Use distinct controller and reconciliation keys')
      : analysisReconcileKey
    analysisEnabled: analysisEnabled
    analysisMonthlyLimit: analysisMonthlyLimit
    analysisHeadroomCents: headroomCents >= requiredCents
      ? headroomCents
      : fail('Insufficient analysis headroom after existing costs. Reserve at least 294 cents enabled or 293 cents paused.')
    actionGroupId: monitoring.outputs.actionGroupId
  }
}

module aca './modules/aca.bicep' = {
  name: '${baseName}-compute'
  params: {
    baseName: baseName
    location: location
    environmentName: environment.name
    controllerUrl: sandboxes.outputs.controllerUrl
    analysisEnabled: analysisEnabled
    analysisSigningKey: analysisSigningKey
    identityId: identity.id
    uamiClientId: identity.properties.clientId
    entraClientId: entraClientId
    sidecarDigest: sidecarDigest
    upstreamDigest: upstreamDigest
    masterKeysJson: masterKeysJson
    activeKid: activeKid
    database: cosmos.outputs.database
    endpoint: cosmos.outputs.endpoint
    allowedTenants: empty(allowedTenants) && empty(allowedSubjects)
      ? fail('Provide allowedTenants or allowedSubjects')
      : allowedTenants
    allowedSubjects: allowedSubjects
    allowedCimdClients: allowedCimdClients
    absoluteGrantTtlS: absoluteGrantTtlS
    podProfile: podProfile
    customDomainStage: customDomainStage
    customDomain: customDomain
    cloudflareProxyEnabled: cloudflareProxyEnabled
    originCertPfxBase64: originCertPfxBase64
    originCertPassword: originCertPassword
  }
}

output uamiPrincipalId string = identity.properties.principalId
output uamiClientId string = identity.properties.clientId
output appName string = aca.outputs.appName
output defaultFqdn string = aca.outputs.defaultFqdn
output customDomainVerificationId string = aca.outputs.customDomainVerificationId
output publicBaseUrl string = aca.outputs.publicBaseUrl
output cosmosEndpoint string = cosmos.outputs.endpoint
output cosmosDatabase string = cosmos.outputs.database
output controllerPrincipalId string = controllerIdentity.properties.principalId
output controllerClientId string = controllerIdentity.properties.clientId
output sandboxGroupId string = group.outputs.groupId
output cosmosAccountId string = cosmos.outputs.accountId
