// Offline only. Bicep evaluates the actual parameterized modules, leaving Azure-generated
// properties (such as the environment domain and UAMI IDs) as symbolic references.
import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { parseConfig } from '../../sidecar/src/config.ts'

const infra = join(import.meta.dirname, '..')
const cli = join(homedir(), '.azure/bin/bicep')
const scopes = JSON.parse(readFileSync(join(infra, 'm365-scopes.lock.json'), 'utf8'))
const operator = 'fedac9fa-3fdc-4d62-aec3-ac1700e50031'
const subject = 'partner.test/' + operator
const env = {
  ...process.env,
  ENTRA_CLIENT_ID: '6d1dd928-6609-4ac9-a7e9-4dbbe452f70a',
  SIDECAR_DIGEST_HEX: 'a'.repeat(64),
  MASTER_KEYS: JSON.stringify({ current: Buffer.alloc(32, 1).toString('base64') }),
  ALERT_EMAIL: 'operator@example.org',
  BUDGET_START: '2025-01-01',
}

function bicep(...args) {
  return execFileSync(process.env.BICEP || (existsSync(cli) ? cli : 'bicep'), args, {
    cwd: infra, env, encoding: 'utf8', stdio: ['ignore', 'pipe', 'inherit'],
  })
}

const arm = JSON.parse(bicep('build', 'main.bicep', '--stdout'))
assert.equal(arm.parameters.cosmosMode.defaultValue, 'free-tier')
assert.deepEqual(arm.parameters.cosmosMode.allowedValues.toSorted(), ['free-tier', 'serverless'])
assert.equal(arm.parameters.sidecarDigest.defaultValue, undefined)
assert.equal(arm.parameters.allowedCimdClients.defaultValue, undefined)
assert.match(arm.parameters.upstreamDigest.defaultValue, /^[a-f0-9]{64}$/)
const secretNames = ['masterKeysJson', 'originCertPfxBase64', 'originCertPassword']
for (const template of [arm, ...Object.values(arm.resources).map(r => r.properties?.template).filter(Boolean)]) {
  for (const output of Object.values(template.outputs ?? {})) {
    assert(!output.type.toLowerCase().includes('secure'))
  }
  for (const key of secretNames) {
    if (template === arm || template.parameters.sidecarDigest) {
      assert.equal(template.parameters[key].type.toLowerCase(), 'securestring')
    } else {
      assert.equal(template.parameters[key], undefined)
    }
    assert(!JSON.stringify(template.outputs ?? {}).includes(key))
  }
}

function verifyPermissions(raw) {
  assert.equal(typeof raw, 'string')
  const policy = JSON.parse(raw)
  assert.equal(raw, JSON.stringify(policy))
  assert.deepEqual(policy, JSON.parse(readFileSync(join(infra, 'm365-permissions.json'), 'utf8')))
  assert.equal(policy.readPreset, 'Read-Only')
  assert.equal(policy.writePreset, 'Full Access')
  assert.deepEqual(policy.writeCapableReadScopes, ['Files.ReadWrite', 'Tasks.ReadWrite'])
  assert.deepEqual(policy.groups.filter(group => group.read?.scopes.some(s =>
    policy.writeCapableReadScopes.includes(s))).map(group => group.id), ['excel', 'tasks', 'planner'])
  assert.deepEqual(policy.groups.filter(g => g.requiresAll).map(g => g.id), ['advanced'])
  const advanced = policy.groups.at(-1)
  assert.equal(advanced.id, 'advanced')
  assert.deepEqual(advanced.read.tools.toSorted(), [
    'copilot-retrieve', 'download-bytes', 'get-download-url', 'get-subscription', 'list-subscriptions', 'search-query',
  ])
  assert.deepEqual(advanced.write.tools.toSorted(), [
    'create-subscription', 'delete-subscription', 'get-upload-url', 'graph-batch', 'reauthorize-subscription', 'update-subscription',
  ])
  const byId = Object.fromEntries(policy.groups.map(group => [group.id, group]))
  const sections = Object.groupBy(policy.groups, group => group.section)
  assert.deepEqual(Object.fromEntries(Object.entries(sections).map(([name, groups]) => [name, groups.map(g => g.id)])), {
    'Mail': ['mail', 'send', 'shared-mail', 'shared-send', 'settings'],
    'Calendars and contacts': ['calendars', 'shared-calendars', 'contacts', 'rooms'],
    'Files and sites': ['files', 'sharing', 'excel', 'sites', 'lists'],
    'Notes and tasks': ['notes', 'site-notes', 'tasks', 'planner'],
    'Teams': ['chats', 'channels', 'teams', 'presence', 'apps'],
    'Meetings and calls': ['meetings', 'recordings', 'transcripts', 'attendance'],
    'People and groups': ['profile', 'directory', 'groups', 'group-members'],
    'Search, downloads and batch requests': ['advanced'],
  })
  for (const prefix of ['', 'shared-']) {
    const suffix = prefix ? '.Shared' : ''
    assert.equal(byId[prefix + 'send'].read, undefined)
    assert.deepEqual(byId[prefix + 'send'].write.scopes, ['Mail.Send' + suffix])
    assert.deepEqual(byId[prefix + 'mail'].write.scopes, ['Mail.ReadWrite' + suffix])
    assert.deepEqual(byId[prefix + 'calendars'].write.scopes, ['Calendars.ReadWrite' + suffix])
  }
  assert.deepEqual(byId.settings.write.scopes, ['MailboxSettings.ReadWrite'])
  for (const id of ['directory', 'sites', 'recordings', 'transcripts', 'attendance']) {
    assert.equal(byId[id].write, undefined)
  }
  // Identical Graph scope sets must not merge independently granted operations.
  const owner = new Map(policy.groups.flatMap(group => [group.read, group.write].filter(Boolean)
    .flatMap(level => level.tools.map(tool => [tool, group.id]))))
  for (const [tool, group] of [
    ['create-drive-item-share-link', 'sharing'], ['upload-file-content', 'files'], ['update-excel-range', 'excel'],
    ['list-sharepoint-site-lists', 'lists'], ['get-sharepoint-site', 'sites'],
    ['create-planner-task', 'planner'], ['create-todo-task', 'tasks'],
    ['add-group-owner', 'group-members'], ['reply-to-group-thread', 'groups'],
  ]) assert.equal(owner.get(tool), group, tool)
  for (const [wider, narrower] of Object.entries(policy.supersedes)) {
    assert.equal(wider, narrower + 'Write')
  }
  const levels = policy.groups.flatMap(g => [g.read, g.write].filter(Boolean))
  assert.deepEqual([...new Set(levels.flatMap(level => level.scopes))].sort(), scopes.toSorted())
  assert.equal(owner.size, 379)
  assert.equal(levels.flatMap(level => level.tools).length, owner.size)
  assert.equal(policy.groups.flatMap(g => g.read?.tools ?? []).length, 191)
}

function verify({ diagnostics, predictedResources: resources, outputs }, mode, stage, proxy, small, regions) {
  const { location = 'eastus', identityLocation = location } = regions
  assert.deepEqual(diagnostics, [])
  const all = suffix => resources.filter(r => r.type.endsWith('/' + suffix))
  function one(suffix) {
    const found = all(suffix)
    assert.equal(found.length, 1, suffix)
    return found[0]
  }
  assert.equal(all('roleAssignments').length, 0)
  assert.equal(all('workspaces').length, 0)
  assert.equal(all('diagnosticSettings').length, 0)
  assert(!JSON.stringify(outputs).includes('secret'))
  const identity = one('userAssignedIdentities')
  const account = one('databaseAccounts')
  assert.equal(identity.location, identityLocation)
  assert.equal(identity.name, 'm365mcp-identity')
  assert.equal(account.location, location)
  assert.equal(account.properties.locations[0].locationName, location)
  for (const resource of resources.filter(r => r.type.startsWith('Microsoft.App/'))) {
    assert.equal(resource.location, location, resource.type)
  }
  const db = one('sqlDatabases')
  const state = one('sqlDatabases/containers').properties
  const props = account.properties
  assert.equal(props.disableLocalAuth, true)
  assert.equal(props.enableMultipleWriteLocations, false)
  assert.equal(props.locations.length, 1)
  assert.deepEqual(props.backupPolicy, {
    type: 'Periodic',
    periodicModeProperties: {
      backupIntervalInMinutes: 240, backupRetentionIntervalInHours: 8, backupStorageRedundancy: 'Local',
    },
  })
  assert.equal(db.properties.options, undefined)
  assert.equal(state.resource.defaultTtl, -1)
  assert.deepEqual(state.resource.partitionKey.paths, ['/pk'])
  assert.equal(state.resource.id, 'auth_state')
  if (mode === 'free-tier') {
    assert.equal(props.enableFreeTier, true)
    assert.equal(props.capacity.totalThroughputLimit, 1000)
    assert.equal(props.capabilities, undefined)
    assert.deepEqual(state.options, { throughput: 400 })
  } else {
    assert.equal(props.enableFreeTier, undefined)
    assert.equal(props.capacity, undefined)
    assert.deepEqual(props.capabilities, [{ name: 'EnableServerless' }])
    assert.equal(state.options, undefined)
  }

  const assignments = all('sqlRoleAssignments')
  const principals = small ? [outputs.uamiPrincipalId, operator] : [outputs.uamiPrincipalId]
  assert.equal(all('sqlRoleDefinitions').length, 2)
  assert.equal(assignments.length, 2 * principals.length)
  const action = 'Microsoft.DocumentDB/databaseAccounts/'
  const roleActions = new Map([
    [account.id, [action + 'readMetadata']],
    [account.id + '/dbs/sessions/colls/auth_state',
      ['items/create', 'items/read', 'items/replace', 'items/upsert', 'items/delete', 'executeQuery', 'readChangeFeed']
        .map(name => action + 'sqlDatabases/containers/' + name)],
  ])
  for (const [scope, dataActions] of roleActions) {
    const role = all('sqlRoleDefinitions').find(r => r.properties.assignableScopes[0] === scope)
    assert.deepEqual(role.properties.assignableScopes, [scope])
    assert.deepEqual(role.properties.permissions, [{ dataActions }])
    for (const principalId of principals) {
      const assignment = assignments.find(a => a.properties.scope === scope && a.properties.principalId === principalId)
      assert.equal(assignment.properties.roleDefinitionId, role.id)
    }
  }

  const aca = one('managedEnvironments').properties
  assert.equal(aca.peerTrafficConfiguration.encryption.enabled, true)
  assert.deepEqual(aca.workloadProfiles, [{ name: 'Consumption', workloadProfileType: 'Consumption' }])
  assert.deepEqual(aca.appLogsConfiguration, {})
  const app = one('containerApps')
  const { configuration, template } = app.properties
  assert.deepEqual(app.identity.userAssignedIdentities, { [identity.id]: {} })
  assert.equal(app.properties.workloadProfileName, 'Consumption')
  assert.deepEqual(template.scale, { minReplicas: 0, maxReplicas: 1 })
  assert.equal(configuration.activeRevisionsMode, 'Single')
  const ingress = configuration.ingress
  assert.equal(ingress.external, true)
  assert.equal(ingress.allowInsecure, false)
  assert.equal(ingress.targetPort, 8080)
  assert.equal(ingress.additionalPortMappings, undefined)
  assert.deepEqual(configuration.secrets, [{ name: 'master-keys', value: "[parameters('masterKeysJson')]" }])
  assert.equal(JSON.stringify(resources).split('masterKeysJson').length, 2)
  const bound = stage === 'bind'
  const host = bound ? 'mcp.example.org' : outputs.defaultFqdn
  assert.match(outputs.defaultFqdn, /defaultDomain/)
  assert.match(outputs.customDomainVerificationId, /customDomainVerificationId/)
  assert.equal(all('managedCertificates').length, bound && !proxy ? 1 : 0)
  assert.equal(all('certificates').length, bound && proxy ? 1 : 0)
  if (bound) {
    assert.equal(outputs.publicBaseUrl, 'https://' + host)
    if (proxy) {
      const byoc = one('certificates')
      assert.match(byoc.properties.value, /originCertPfxBase64/)
      assert.match(byoc.properties.password, /originCertPassword/)
      assert.deepEqual(ingress.customDomains, [{ name: host, bindingType: 'SniEnabled', certificateId: byoc.id }])
    } else {
      assert.deepEqual(ingress.customDomains, [{ name: host, bindingType: 'Auto' }])
      assert.deepEqual(one('managedCertificates').properties, { subjectName: host, domainControlValidation: 'CNAME' })
    }
  } else {
    assert.deepEqual(ingress.customDomains, [])
    assert.match(outputs.publicBaseUrl, /https:.*defaultDomain/)
  }
  assert.equal(ingress.ipSecurityRestrictions.length, proxy ? 15 : 0)
  for (const rule of ingress.ipSecurityRestrictions) {
    assert.equal(rule.action, 'Allow')
    assert(!rule.ipAddressRange.endsWith('/0'))
  }

  const [sidecar, full, read] = template.containers
  assert.deepEqual(template.containers.map(c => c.name), ['sidecar', 'upstream-full', 'upstream-ro'])
  assert.equal(template.containers.reduce((sum, c) => sum + c.resources.cpu, 0), small ? 0.5 : 0.75)
  assert.equal(template.containers.reduce((sum, c) => sum + parseFloat(c.resources.memory), 0), small ? 1 : 1.5)
  const origin = outputs.publicBaseUrl
  for (const [i, container] of [full, read].entries()) {
    assert.equal(container.image, 'ghcr.io/softeria/ms-365-mcp-server@sha256:' + arm.parameters.upstreamDigest.defaultValue)
    assert.deepEqual(container.args, ['--http', '127.0.0.1:300' + i, '--attachment-host', '127.0.0.1',
      '--attachment-port', '310' + i, '--org-mode', ...(i ? ['--read-only'] : []), '--enable-attachment-urls'])
    assert(!JSON.stringify(container).includes('secretRef'))
    const vars = Object.fromEntries(container.env.map(e => [e.name, e.value]))
    assert.deepEqual(vars, {
      MS365_MCP_DISABLE_CIMD: 'true', MS365_MCP_DISABLE_DCR: 'true', MS365_MCP_TRUST_PROXY_HOPS: '0',
      MS365_MCP_GRAPH_MAX_RETRIES: '0', MS365_MCP_AUDIT_LOG: 'false',
      MS365_MCP_ATTACHMENT_URL_BASE: origin, MS365_MCP_REDACT_PII: 'true', LOG_LEVEL: 'error',
    })
  }
  assert.equal(sidecar.image, 'ghcr.io/novotnyllc/entra-mcp-auth-proxy@sha256:' + env.SIDECAR_DIGEST_HEX)
  assert.deepEqual(sidecar.env.filter(v => v.secretRef), [{ name: 'MASTER_KEYS', secretRef: 'master-keys' }])
  const vars = Object.fromEntries(sidecar.env.map(e => [e.name, e.value]))
  assert.equal(vars.ALLOWED_HOSTS, host)
  assert.equal(vars.PUBLIC_BASE_URL, origin)
  assert.equal(vars.TRUSTED_PROXY_MODE, proxy && bound ? 'cloudflare' : 'aca')
  assert.equal(vars.UAMI_CLIENT_ID, outputs.uamiClientId)
  assert.equal(vars.COSMOS_ENDPOINT, outputs.cosmosEndpoint)
  assert.equal(vars.COSMOS_DATABASE, outputs.cosmosDatabase)
  assert.equal(vars.ALLOWED_SCOPES, scopes.join(','))
  assert.equal(vars.M365_LISTENER_DIGEST, arm.parameters.upstreamDigest.defaultValue)
  verifyPermissions(vars.PERMISSION_GROUPS)
  assert.equal(vars.ENTRA_SCOPES, undefined)
  assert.equal(vars.ENTRA_CLIENT_SECRET, undefined)
  assert.deepEqual(JSON.parse(vars.PRESETS), [
    { name: 'Read-Only', origin: 'http://127.0.0.1:3001' },
    { name: 'Full Access', origin: 'http://127.0.0.1:3000' },
  ])
  assert.deepEqual(JSON.parse(vars.PASSTHROUGH),
    [{ path: '/attachment', origins: ['http://127.0.0.1:3100', 'http://127.0.0.1:3101'] }])
  assert.equal(vars.ALLOWED_TENANTS, small ? undefined : 'example.org')
  assert.equal(vars.ALLOWED_SUBJECTS, small ? subject : undefined)
  assert.equal(vars.ABSOLUTE_GRANT_TTL_S, small ? '2592000' : undefined)
  assert.equal(vars.ALLOWED_CIMD_CLIENTS, small ? 'https://client.example.org/metadata.json' : undefined)
  const synthetic = bound ? host : 'app.test.azurecontainerapps.io'
  const parsed = parseConfig({ ...vars, MASTER_KEYS: env.MASTER_KEYS, UAMI_CLIENT_ID: operator,
    PUBLIC_BASE_URL: 'https://' + synthetic, ALLOWED_HOSTS: synthetic, COSMOS_ENDPOINT: 'https://db.documents.azure.com:443/' })
  assert.equal(parsed.COSMOS_ENDPOINT, 'https://db.documents.azure.com')
  for (const type of ['Startup', 'Readiness', 'Liveness']) {
    const probe = sidecar.probes.find(p => p.type === type)
    assert.deepEqual(probe.httpGet, { path: type === 'Liveness' ? '/healthz' : '/readyz',
      port: 8080, httpHeaders: [{ name: 'Host', value: host }] })
    assert(probe.failureThreshold >= 1 && probe.failureThreshold <= 10, type + ' failureThreshold outside ACA limits')
    if (type === 'Startup') assert(probe.periodSeconds * (probe.failureThreshold - 1) > 30)
  }

  const budget = one('budgets').properties
  assert.equal(budget.amount, 5)
  assert.equal(budget.timeGrain, 'Monthly')
  assert.equal(budget.timePeriod.startDate, env.BUDGET_START + 'T00:00:00Z')
  assert.deepEqual(budget.notifications.actualCost.contactEmails, [env.ALERT_EMAIL])
  const alerts = all('activityLogAlerts')
  const operations = [
    'Microsoft.ManagedIdentity/userAssignedIdentities/assign/action',
    'Microsoft.ManagedIdentity/userAssignedIdentities/write',
    'Microsoft.ManagedIdentity/userAssignedIdentities/federatedIdentityCredentials/write',
  ]
  assert.equal(new Set(alerts.map(a => a.name)).size, operations.length)
  assert.equal(alerts.length, operations.length)
  for (const operation of operations) {
    const alert = alerts.find(a => a.properties.condition.allOf.some(c =>
      c.field === 'operationName' && c.equals === operation))?.properties
    assert(alert?.enabled, operation)
    assert.deepEqual(alert.scopes, [identity.id])
    assert.deepEqual(alert.condition.allOf, [
      { field: 'category', equals: 'Administrative' },
      { field: 'operationName', equals: operation },
    ])
    assert.deepEqual(alert.actions.actionGroups, [{ actionGroupId: one('actionGroups').id }])
  }
}

const example = readFileSync(join(infra, 'main.bicepparam.example'), 'utf8')
const dir = mkdtempSync(join(infra, 'test', '.render-'))
try {
  const fallback = { location: 'eastus2', identityLocation: 'eastus' }
  for (const [mode, stage, proxy, small, regions] of [
    ['free-tier', 'none', false, false, {}],
    ['serverless', 'prepare', true, false, { location: 'eastus2' }],
    ['free-tier', 'bind', false, true, fallback],
    ['serverless', 'bind', true, true, fallback],
  ]) {
    const params = example.replace("'./main.bicep'", "'../../main.bicep'")
      .replace("param cosmosMode = 'free-tier'", "param cosmosMode = '" + mode + "'")
      .replace("param customDomainStage = 'none'", "param customDomainStage = '" + stage + "'")
      .replace("param cloudflareProxyEnabled = false", "param cloudflareProxyEnabled = " + proxy)
      .replace("param customDomain = ''", stage === 'none' ? '' : "param customDomain = 'mcp.example.org'")
      .replace("param podProfile = 'standard-075'", small ? "param podProfile = 'small-050'" : '')
      .replace('param allowedCimdClients = []', small ? "param allowedCimdClients = ['https://client.example.org/metadata.json']" : 'param allowedCimdClients = []')
      .replace("param allowedTenants = ['example.org']", small ? [
        "param allowedSubjects = ['" + subject + "']",
        "param absoluteGrantTtlS = 2592000",
        "param operatorPrincipalId = '" + operator + "'",
      ].join('\n') : "param allowedTenants = ['example.org']")
      + (proxy && stage === 'bind' ? "\nparam originCertPfxBase64 = 'ZmFrZQ=='\nparam originCertPassword = 'test'\n" : '')
      + Object.entries(regions).map(([key, value]) => "\nparam " + key + " = '" + value + "'\n").join('')
    const input = join(dir, 'example.bicepparam')
    writeFileSync(input, params)
    bicep('lint', input)
    bicep('build-params', input, '--stdout')
    bicep('snapshot', input, '--mode', 'overwrite', '--location', 'eastus', '--resource-group', 'test-rg',
      '--subscription-id', '00000000-0000-0000-0000-000000000999')
    verify(JSON.parse(readFileSync(join(dir, 'example.snapshot.json'), 'utf8')), mode, stage, proxy, small, regions)
    console.log('Verified ARM', { mode, stage, proxy, small, ...regions })
  }
} finally {
  rmSync(dir, { recursive: true })
}
