targetScope = 'resourceGroup'

@minLength(3)
@maxLength(20)
@description('Lowercase resource prefix starting with a letter. Use a dedicated resource group.')
param baseName string = 'm365mcp'
param location string = resourceGroup().location
@description('Keep an existing managed identity in its original region when retrying initial provisioning elsewhere.')
param identityLocation string = location

@description('Application ID from the Entra bootstrap.')
param entraClientId string

@description('Published sidecar SHA-256 digest, without the algorithm prefix.')
@minLength(64)
@maxLength(64)
param sidecarDigest string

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
@description('First day of the original budget month (YYYY-MM-01). Keep this value across redeployments.')
@minLength(10)
@maxLength(10)
param budgetStart string

resource identity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${baseName}-identity'
  location: identityLocation
}

module monitoring './modules/monitoring.bicep' = {
  name: '${baseName}-alerts'
  params: {
    baseName: baseName
    identityId: identity.id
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
    operatorPrincipalId: operatorPrincipalId
  }
}

module aca './modules/aca.bicep' = {
  name: '${baseName}-compute'
  params: {
    baseName: baseName
    location: location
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
  dependsOn: [monitoring]
}

output uamiPrincipalId string = identity.properties.principalId
output uamiClientId string = identity.properties.clientId
output appName string = aca.outputs.appName
output defaultFqdn string = aca.outputs.defaultFqdn
output customDomainVerificationId string = aca.outputs.customDomainVerificationId
output publicBaseUrl string = aca.outputs.publicBaseUrl
output cosmosEndpoint string = cosmos.outputs.endpoint
output cosmosDatabase string = cosmos.outputs.database
