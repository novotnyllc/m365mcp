param baseName string
param location string
param environmentName string
param controllerUrl string
param analysisEnabled bool
@secure()
param analysisSigningKey string
param identityId string
param uamiClientId string
param entraClientId string
param sidecarDigest string
param upstreamDigest string
@secure()
param masterKeysJson string
param activeKid string
param database string
param endpoint string
param allowedTenants string[]
param allowedSubjects string[]
param allowedCimdClients string[]
param absoluteGrantTtlS int
param podProfile 'standard-075' | 'small-050'
param customDomainStage 'none' | 'prepare' | 'bind'
param customDomain string
param cloudflareProxyEnabled bool
@secure()
param originCertPfxBase64 string
@secure()
param originCertPassword string

resource environment 'Microsoft.App/managedEnvironments@2025-07-01' existing = {
  name: environmentName
}

var name = '${baseName}-app'
var bind = customDomainStage == 'bind'
var proxy = cloudflareProxyEnabled && bind
var validDomain = customDomainStage == 'none' ? empty(customDomain) && !cloudflareProxyEnabled : !empty(customDomain)
var fqdn = '${name}.${environment.properties.defaultDomain}'
var host = validDomain
  ? (bind ? toLower(customDomain) : fqdn)
  : fail('Use prepare or bind with a custom domain and none without one')
var origin = 'https://${host}'

// ACA ingress security rules accept IPv4 CIDR. Review against https://www.cloudflare.com/ips-v4/ on upgrades.
var cloudflareRanges = [
  '173.245.48.0/20'
  '103.21.244.0/22'
  '103.22.200.0/22'
  '103.31.4.0/22'
  '141.101.64.0/18'
  '108.162.192.0/18'
  '190.93.240.0/20'
  '188.114.96.0/20'
  '197.234.240.0/22'
  '198.41.128.0/17'
  '162.158.0.0/15'
  '104.16.0.0/13'
  '104.24.0.0/14'
  '172.64.0.0/13'
  '131.0.72.0/22'
]

resource byoc 'Microsoft.App/managedEnvironments/certificates@2025-07-01' = if (proxy) {
  parent: environment
  name: 'origin-${uniqueString(customDomain)}'
  location: location
  properties: {
    value: empty(originCertPfxBase64) ? fail('Supply the Cloudflare origin certificate PFX') : originCertPfxBase64
    password: empty(originCertPassword) ? fail('Supply the origin PFX password') : originCertPassword
  }
}

var presets = [
  { name: 'Read-Only', origin: 'http://127.0.0.1:3001' }
  { name: 'Full Access', origin: 'http://127.0.0.1:3000' }
]
// PASSTHROUGH exposes GET only. Keep attachment listeners separate from the MCP listeners.
var attachments = [
  { path: '/attachment', origins: ['http://127.0.0.1:3100', 'http://127.0.0.1:3101'] }
]
var scopes = loadJsonContent('../m365-scopes.lock.json')
var permissionGroups = loadJsonContent('../m365-permissions.json')
var sidecarEnv = [
  { name: 'PUBLIC_BASE_URL', value: origin }
  { name: 'ALLOWED_HOSTS', value: host }
  { name: 'ENTRA_CLIENT_ID', value: entraClientId }
  { name: 'UAMI_CLIENT_ID', value: uamiClientId }
  { name: 'COSMOS_ENDPOINT', value: endpoint }
  { name: 'COSMOS_DATABASE', value: database }
  { name: 'MASTER_KEYS', secretRef: 'master-keys' }
  { name: 'ANALYSIS_CONTROLLER_URL', value: controllerUrl }
  { name: 'ANALYSIS_PAUSED', value: analysisEnabled ? 'false' : 'true' }
  { name: 'ANALYSIS_SIGNING_KEY', secretRef: 'analysis-signing' }
  { name: 'PRESETS', value: string(presets) }
  { name: 'M365_LISTENER_DIGEST', value: upstreamDigest }
  { name: 'PERMISSION_GROUPS', value: string(permissionGroups) }
  { name: 'PASSTHROUGH', value: string(attachments) }
  { name: 'ALLOWED_SCOPES', value: join(scopes, ',') }
  { name: 'TRUSTED_PROXY_MODE', value: proxy ? 'cloudflare' : 'aca' }
  { name: 'ALLOW_DCR', value: 'false' }
  ...(empty(activeKid) ? [] : [{ name: 'ACTIVE_KID', value: activeKid }])
  ...(empty(allowedTenants) ? [] : [{ name: 'ALLOWED_TENANTS', value: join(allowedTenants, ',') }])
  ...(empty(allowedSubjects) ? [] : [{ name: 'ALLOWED_SUBJECTS', value: join(allowedSubjects, ',') }])
  ...(empty(allowedCimdClients) ? [] : [{ name: 'ALLOWED_CIMD_CLIENTS', value: join(allowedCimdClients, ',') }])
  ...(absoluteGrantTtlS > 0 ? [{ name: 'ABSOLUTE_GRANT_TTL_S', value: string(absoluteGrantTtlS) }] : [])
]

var probeHeaders = [{ name: 'Host', value: host }]
var ready = { path: '/readyz', port: 8080, httpHeaders: probeHeaders }
var sidecar = {
  name: 'sidecar'
  image: 'ghcr.io/novotnyllc/entra-mcp-auth-proxy@sha256:${sidecarDigest}'
  resources: { cpu: json('0.25'), memory: '0.5Gi' }
  env: sidecarEnv
  probes: [
    {
      type: 'Startup'
      httpGet: ready
      // Allow 90 seconds between the first and last attempts for cold discovery.
      periodSeconds: 10
      timeoutSeconds: 2
      failureThreshold: 10
    }
    {
      type: 'Readiness'
      httpGet: ready
      periodSeconds: 5
      timeoutSeconds: 2
      failureThreshold: 3
    }
    {
      type: 'Liveness'
      httpGet: { path: '/healthz', port: 8080, httpHeaders: probeHeaders }
      periodSeconds: 10
      timeoutSeconds: 2
      failureThreshold: 3
    }
  ]
}

var small = podProfile == 'small-050'
var upstream = {
  image: 'ghcr.io/softeria/ms-365-mcp-server@sha256:${upstreamDigest}'
  resources: {
    cpu: json(small ? '0.125' : '0.25')
    memory: small ? '0.25Gi' : '0.5Gi'
  }
  env: [
    { name: 'MS365_MCP_DISABLE_CIMD', value: 'true' }
    { name: 'MS365_MCP_DISABLE_DCR', value: 'true' }
    { name: 'MS365_MCP_TRUST_PROXY_HOPS', value: '0' }
    { name: 'MS365_MCP_ATTACHMENT_URL_BASE', value: origin }
    { name: 'MS365_MCP_GRAPH_MAX_RETRIES', value: '0' }
    { name: 'MS365_MCP_AUDIT_LOG', value: 'false' }
    { name: 'MS365_MCP_REDACT_PII', value: 'true' }
    { name: 'LOG_LEVEL', value: 'error' }
  ]
}

resource app 'Microsoft.App/containerApps@2025-07-01' = {
  name: name
  location: location
  identity: {
    type: 'UserAssigned'
    userAssignedIdentities: { '${identityId}': {} }
  }
  properties: {
    environmentId: environment.id
    workloadProfileName: 'Consumption'
    configuration: {
      activeRevisionsMode: 'Single'
      secrets: [
        { name: 'master-keys', value: masterKeysJson }
        { name: 'analysis-signing', value: analysisSigningKey }
      ]
      ingress: {
        external: true
        allowInsecure: false
        targetPort: 8080
        transport: 'auto'
        customDomains: bind
          ? [
              proxy
                ? {
                    name: host
                    bindingType: 'SniEnabled'
                    certificateId: byoc!.id
                  }
                : {
                    name: host
                    bindingType: 'Auto'
                  }
            ]
          : []
        ipSecurityRestrictions: cloudflareProxyEnabled
          ? map(cloudflareRanges, (cidr, i) => {
              name: 'cloudflare-${i}'
              ipAddressRange: cidr
              action: 'Allow'
            })
          : []
      }
    }
    template: {
      scale: { minReplicas: 0, maxReplicas: 1 }
      containers: [
        sidecar
        {
          ...upstream
          name: 'upstream-full'
          args: [
            '--http'
            '127.0.0.1:3000'
            '--attachment-host'
            '127.0.0.1'
            '--attachment-port'
            '3100'
            '--org-mode'
            '--enable-attachment-urls'
          ]
        }
        {
          ...upstream
          name: 'upstream-ro'
          args: [
            '--http'
            '127.0.0.1:3001'
            '--attachment-host'
            '127.0.0.1'
            '--attachment-port'
            '3101'
            '--org-mode'
            '--read-only'
            '--enable-attachment-urls'
          ]
        }
      ]
    }
  }
}

// Auto binding registers the hostname before certificate validation starts.
resource managed 'Microsoft.App/managedEnvironments/managedCertificates@2025-07-01' = if (bind && !cloudflareProxyEnabled) {
  parent: environment
  name: 'managed-${uniqueString(customDomain)}'
  location: location
  properties: {
    subjectName: toLower(customDomain)
    domainControlValidation: 'CNAME'
  }
  dependsOn: [app]
}

output appName string = app.name
output defaultFqdn string = fqdn
output customDomainVerificationId string = app.properties.customDomainVerificationId
output publicBaseUrl string = origin
