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
  CONTROLLER_DIGEST_HEX: 'b'.repeat(64),
  RUNNER_DIGEST_HEX: 'c'.repeat(64),
  SANDBOX_DISK_IMAGE: 'disk_test-42',
  ANALYSIS_SIGNING_KEY: Buffer.alloc(32, 2).toString('base64'),
  SUBSCRIPTION: '00000000-0000-0000-0000-000000000999',
  RG: 'test-rg',
  KEY_VAULT_NAME: 'test-vault',
  MASTER_KEYS: JSON.stringify({ current: Buffer.alloc(32, 1).toString('base64') }),
  ALERT_EMAIL: 'operator@example.org',
  BUDGET_START: '2025-01-01',
  EXISTING_MONTHLY_COST_CENTS: '100',
}

function bicep(...args) {
  return execFileSync(process.env.BICEP || (existsSync(cli) ? cli : 'bicep'), args, {
    cwd: infra, env, encoding: 'utf8', stdio: ['ignore', 'pipe', args[1]?.endsWith('insufficient.bicepparam') ? 'pipe' : 'inherit'],
  })
}

const arm = JSON.parse(bicep('build', 'main.bicep', '--stdout'))
assert.equal(arm.parameters.location.defaultValue, 'eastus2')
assert.deepEqual(arm.parameters.location.allowedValues, ['eastus2'])
assert.equal(arm.parameters.cosmosMode.defaultValue, 'free-tier')
assert.deepEqual(arm.parameters.cosmosMode.allowedValues.toSorted(), ['free-tier', 'serverless'])
for (const digest of ['sidecarDigest', 'controllerDigest', 'runnerDigest']) {
  assert.equal(arm.parameters[digest].defaultValue, undefined)
  assert.equal(arm.parameters[digest].minLength, 64)
  assert.equal(arm.parameters[digest].maxLength, 64)
}
assert.equal(arm.parameters.sandboxDiskImageId.defaultValue, undefined)
assert.equal(arm.parameters.sandboxDiskImageId.minLength, 1)
assert.equal(arm.parameters.analysisEnabled.defaultValue, false)
assert.equal(arm.parameters.existingMonthlyCostCents.defaultValue, undefined)
assert.equal(arm.parameters.existingMonthlyCostCents.minValue, 0)
assert.equal(arm.parameters.analysisBudgetCents.minValue, 293)
assert.equal(arm.parameters.analysisBudgetCents.maxValue, 500)
assert.equal(arm.parameters.analysisMonthlyLimit.minValue, 1)
assert.equal(arm.parameters.analysisMonthlyLimit.maxValue, 1000)
assert.equal(arm.parameters.allowedCimdClients.defaultValue, undefined)
assert.match(arm.parameters.upstreamDigest.defaultValue, /^[a-f0-9]{64}$/)
const publicSecrets = ['masterKeysJson', 'originCertPfxBase64', 'originCertPassword', 'analysisSigningKey']
const privateSecrets = ['analysisSigningKey', 'analysisReconcileKey']
for (const template of [arm, ...Object.values(arm.resources).map(r => r.properties?.template).filter(Boolean)]) {
  const required = template === arm ? [...publicSecrets, 'analysisReconcileKey']
    : template.parameters.sidecarDigest ? publicSecrets
    : template.parameters.controllerDigest ? privateSecrets : []
  const secure = Object.keys(template.parameters).filter(k => template.parameters[k].type.toLowerCase().includes('secure'))
  assert.deepEqual(secure.sort(), required.toSorted())
  for (const output of Object.values(template.outputs ?? {})) assert(!output.type.toLowerCase().includes('secure'))
  for (const key of new Set([...publicSecrets, ...privateSecrets])) {
    if (!required.includes(key)) assert.equal(template.parameters[key], undefined)
    assert(!JSON.stringify(template.outputs ?? {}).includes(key))
  }
}

// Secure values in an ARM conditional are opaque in snapshots. Check both
// the guard and the actual secret sources before inspecting the resolved apps.
const sandboxModule = Object.values(arm.resources).find(r => r.properties?.parameters?.controllerDigest).properties
assert.match(sandboxModule.parameters.analysisReconcileKey,
  /^\[if\(equals\(parameters\('analysisReconcileKey'\), parameters\('analysisSigningKey'\)\), createObject\('value', fail\('[^']+'\)\), createObject\('value', parameters\('analysisReconcileKey'\)\)\)\]$/)
for (const suffix of ['containerApps', 'jobs']) {
  const resource = Object.values(sandboxModule.template.resources).find(r => r.type.endsWith('/' + suffix))
  const secrets = resource.properties.configuration.secrets
  assert.deepEqual(secrets.find(s => s.name === 'analysis-reconcile'),
    { name: 'analysis-reconcile', value: "[parameters('analysisReconcileKey')]" })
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
  const { location = 'eastus2', identityLocation = location } = regions
  assert.deepEqual(diagnostics, [])
  const all = suffix => resources.filter(r => r.type.endsWith('/' + suffix))
  function one(suffix) {
    const found = all(suffix)
    assert.equal(found.length, 1, suffix)
    return found[0]
  }
  for (const resource of resources.filter(r => r.type.startsWith('Microsoft.App/'))) {
    assert(['managedEnvironments', 'managedEnvironments/managedCertificates', 'managedEnvironments/certificates',
      'containerApps', 'jobs', 'sandboxGroups'].includes(resource.type.slice('Microsoft.App/'.length)), resource.type)
    assert.equal(resource.location, resource.type.endsWith('/sandboxGroups') ? 'eastus2' : location, resource.type)
  }
  assert.equal(all('workspaces').length, 0)
  assert.equal(all('diagnosticSettings').length, 0)
  assert(!JSON.stringify(outputs).includes('secret'))
  const identities = all('userAssignedIdentities')
  assert.equal(identities.length, 2)
  const identity = identities.find(r => r.name === 'm365mcp-identity')
  const controllerIdentity = identities.find(r => r.name === 'm365mcp-controller-identity')
  assert.equal(identity.location, identityLocation)
  assert.equal(controllerIdentity.location, location)
  for (const [id, prefix] of [[identity.id, 'uami'], [controllerIdentity.id, 'controller']]) {
    assert.equal(outputs[prefix + 'PrincipalId'], "[reference('" + id + "', '2023-01-31').principalId]")
    assert.equal(outputs[prefix + 'ClientId'], "[reference('" + id + "', '2023-01-31').clientId]")
  }
  const group = one('sandboxGroups')
  assert.equal(group.id, outputs.sandboxGroupId)
  assert.equal(group.name, 'm365mcp-analysis')
  assert.equal(group.apiVersion, '2026-07-01')
  assert.equal(group.identity, undefined)
  assert.deepEqual(group.properties, {})
  const owner = one('roleAssignments')
  assert(owner.id.startsWith("[extensionResourceId('" + group.id + "', 'Microsoft.Authorization/roleAssignments',"))
  assert.deepEqual(owner.properties, {
    principalType: 'ServicePrincipal', principalId: outputs.controllerPrincipalId,
    roleDefinitionId: '/subscriptions/00000000-0000-0000-0000-000000000999/providers/Microsoft.Authorization/roleDefinitions/c24cf47c-5077-412d-a19c-45202126392c',
  })

  const account = one('databaseAccounts')
  assert.equal(account.id, outputs.cosmosAccountId)
  assert.equal(account.location, location)
  assert.equal(account.properties.locations[0].locationName, location)
  assert.equal(outputs.cosmosDatabase, 'sessions')
  assert.equal(all('sqlDatabases').length, 2)
  assert.equal(all('sqlDatabases/containers').length, 2)
  for (const [database, id] of [['sessions', 'auth_state'], ['analysis', 'leases']]) {
    const db = all('sqlDatabases').find(r => r.name === account.name + '/' + database)
    assert.deepEqual(db.properties, { resource: { id: database } })
    const state = all('sqlDatabases/containers').find(r => r.name === db.name + '/' + id).properties
    assert.deepEqual(state.resource, { id, partitionKey: { paths: ['/pk'], kind: 'Hash', version: 2 }, defaultTtl: -1 })
    assert.deepEqual(state.options, mode === 'free-tier' ? { throughput: 400 } : undefined)
  }
  const props = account.properties
  assert.deepEqual(props.consistencyPolicy, { defaultConsistencyLevel: 'Strong' })
  assert.equal(props.disableKeyBasedMetadataWriteAccess, true)
  assert.equal(props.minimalTlsVersion, 'Tls12')
  assert.equal(props.disableLocalAuth, true)
  assert.equal(props.enableMultipleWriteLocations, false)
  assert.equal(props.locations.length, 1)
  assert.deepEqual(props.backupPolicy, {
    type: 'Periodic',
    periodicModeProperties: {
      backupIntervalInMinutes: 240, backupRetentionIntervalInHours: 8, backupStorageRedundancy: 'Local',
    },
  })
  if (mode === 'free-tier') {
    assert.equal(props.enableFreeTier, true)
    assert.equal(props.capacity.totalThroughputLimit, 1000)
    assert.equal(props.capabilities, undefined)
  } else {
    assert.equal(props.enableFreeTier, undefined)
    assert.equal(props.capacity, undefined)
    assert.deepEqual(props.capabilities, [{ name: 'EnableServerless' }])
  }

  const assignments = all('sqlRoleAssignments')
  const principals = small ? [outputs.uamiPrincipalId, operator] : [outputs.uamiPrincipalId]
  const controllers = [outputs.controllerPrincipalId]
  assert.equal(all('sqlRoleDefinitions').length, 3)
  assert.equal(assignments.length, 2 * (principals.length + 1))
  const action = 'Microsoft.DocumentDB/databaseAccounts/'
  const items = (...names) => names.map(name => action + 'sqlDatabases/containers/' + name)
  for (const [scope, allowed, dataActions] of [
    [account.id, [...principals, ...controllers], [action + 'readMetadata']],
    [account.id + '/dbs/sessions/colls/auth_state', principals, items('items/create', 'items/read',
      'items/replace', 'items/upsert', 'items/delete', 'executeQuery', 'readChangeFeed')],
    [account.id + '/dbs/analysis/colls/leases', controllers, items('items/create', 'items/read', 'items/replace')],
  ]) {
    const role = all('sqlRoleDefinitions').find(r => r.properties.assignableScopes[0] === scope)
    assert.deepEqual(role.properties.assignableScopes, [scope])
    assert.deepEqual(role.properties.permissions, [{ dataActions }])
    for (const principalId of allowed) {
      const assignment = assignments.find(a => a.properties.scope === scope && a.properties.principalId === principalId)
      assert.equal(assignment.properties.roleDefinitionId, role.id)
    }
  }

  const aca = one('managedEnvironments').properties
  assert.equal(aca.peerTrafficConfiguration.encryption.enabled, true)
  assert.deepEqual(aca.workloadProfiles, [{ name: 'Consumption', workloadProfileType: 'Consumption' }])
  assert.deepEqual(aca.appLogsConfiguration, {})
  assert.equal(all('containerApps').length, 2)
  const app = all('containerApps').find(r => r.name === 'm365mcp-app')
  const controller = all('containerApps').find(r => r.name === 'm365mcp-analysis')
  const job = one('jobs')
  const signing = { name: 'analysis-signing', value: "[parameters('analysisSigningKey')]" }
  const reconcile = { name: 'analysis-reconcile', value: '[unknown()]' }
  const signEnv = { name: 'ANALYSIS_SIGNING_KEY', secretRef: signing.name }
  const cleanupEnv = { name: 'ANALYSIS_RECONCILE_KEY', secretRef: reconcile.name }
  const audience = { name: 'ANALYSIS_CONTROLLER_URL',
    value: "[format('https://{0}.internal.{1}', '" + controller.name + "', reference('" +
      one('managedEnvironments').id + "', '2025-07-01').defaultDomain)]" }
  const image = 'ghcr.io/novotnyllc/m365mcp-controller@sha256:' + env.CONTROLLER_DIGEST_HEX
  const limits = { cpu: 0.25, memory: '0.5Gi' }
  for (const workload of [app, controller, job]) {
    assert.equal(workload.properties.environmentId, one('managedEnvironments').id)
    assert.equal(workload.properties.workloadProfileName, 'Consumption')
    assert.equal(workload.properties.template.volumes, undefined)
    assert.equal(workload.properties.template.initContainers, undefined)
    assert.equal(workload.properties.configuration.registries, undefined)
  }
  assert.deepEqual(controller.identity, { type: 'UserAssigned', userAssignedIdentities: { [controllerIdentity.id]: {} } })
  assert.deepEqual(controller.properties.configuration, {
    activeRevisionsMode: 'Single', secrets: [signing, reconcile],
    ingress: { external: false, allowInsecure: false, targetPort: 8080, transport: 'http' },
  })
  assert.deepEqual(controller.properties.template.scale, { minReplicas: 0, maxReplicas: 1, cooldownPeriod: 30 })
  assert.deepEqual(controller.properties.template.containers, [{
    name: 'controller', image, resources: limits,
    env: [
      audience, signEnv, cleanupEnv,
      { name: 'ANALYSIS_ENABLED', value: small ? 'false' : 'true' },
      { name: 'ANALYSIS_MONTHLY_LIMIT', value: small ? '37' : '1000' },
      { name: 'ANALYSIS_HEADROOM_CENTS', value: small ? '293' : proxy ? '500' : '400' },
      { name: 'AZURE_CLIENT_ID', value: outputs.controllerClientId },
      { name: 'COSMOS_ENDPOINT', value: outputs.cosmosEndpoint },
      { name: 'COSMOS_DATABASE', value: 'analysis' },
      { name: 'SANDBOX_ENDPOINT', value: 'https://management.eastus2.azuredevcompute.io' },
      { name: 'SANDBOX_GROUP', value: group.id },
      { name: 'SANDBOX_DISK_IMAGE', value: env.SANDBOX_DISK_IMAGE },
      { name: 'SANDBOX_RUNNER_IMAGE', value: 'ghcr.io/novotnyllc/m365mcp-runner@sha256:' + env.RUNNER_DIGEST_HEX },
    ],
    probes: [{ type: 'Readiness', httpGet: { path: '/healthz', port: 8080 },
      periodSeconds: 5, timeoutSeconds: 2, failureThreshold: 3 }],
  }])
  assert.equal(job.identity, undefined)
  assert.deepEqual(job.properties.configuration, {
    triggerType: 'Schedule', replicaTimeout: 105, replicaRetryLimit: 0, secrets: [reconcile],
    scheduleTriggerConfig: { cronExpression: '*/30 * * * *', parallelism: 1, replicaCompletionCount: 1 },
  })
  assert.deepEqual(job.properties.template.containers, [{
    name: 'cleanup', image, args: ['cleanup'], resources: limits, env: [audience, cleanupEnv],
  }])
  const metric = one('metricAlerts').properties
  assert(metric.enabled)
  assert.equal(metric.windowSize, 'PT15M')
  assert.equal(metric.evaluationFrequency, 'PT1M')
  assert.deepEqual(metric.scopes, [job.id])
  assert.deepEqual(metric.actions, [{ actionGroupId: one('actionGroups').id }])
  assert.deepEqual(metric.criteria.allOf, [{
    name: 'ReconciliationFailed', metricNamespace: 'Microsoft.App/jobs', metricName: 'Executions',
    dimensions: [{ name: 'state', operator: 'Include', values: ['Failed'] }],
    criterionType: 'StaticThresholdCriterion', timeAggregation: 'Total', operator: 'GreaterThan', threshold: 0,
  }])
  assert.equal(JSON.stringify(resources).split('analysisSigningKey').length, 3)
  assert.equal(JSON.stringify(resources).split('analysisReconcileKey').length, 1)

  const { configuration, template } = app.properties
  assert.deepEqual(app.identity, { type: 'UserAssigned', userAssignedIdentities: { [identity.id]: {} } })
  assert.deepEqual(template.scale, { minReplicas: 0, maxReplicas: 1 })
  assert.equal(configuration.activeRevisionsMode, 'Single')
  const ingress = configuration.ingress
  assert.equal(ingress.external, true)
  assert.equal(ingress.allowInsecure, false)
  assert.equal(ingress.targetPort, 8080)
  assert.equal(ingress.additionalPortMappings, undefined)
  assert.deepEqual(configuration.secrets, [{ name: 'master-keys', value: "[parameters('masterKeysJson')]" }, signing])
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
  assert.deepEqual(sidecar.env.filter(v => v.secretRef), [{ name: 'MASTER_KEYS', secretRef: 'master-keys' }, signEnv])
  assert.deepEqual(sidecar.env.filter(v => v.name.startsWith('ANALYSIS_')), [audience, { name: 'ANALYSIS_PAUSED', value: small ? 'true' : 'false' }, signEnv])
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
    ANALYSIS_SIGNING_KEY: env.ANALYSIS_SIGNING_KEY,
    ANALYSIS_CONTROLLER_URL: 'https://m365mcp-analysis.internal.test.eastus2.azurecontainerapps.io',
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
  assert.equal(budget.amount, small ? 4 : proxy ? 8 : 5)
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
    assert.deepEqual(alert.scopes, [identity.id, controllerIdentity.id])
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
        "param analysisMonthlyLimit = 37",
        "param analysisBudgetCents = 293",
        "param monthlyBudget = 4",
        "param operatorPrincipalId = '" + operator + "'",
      ].join('\n') : "param allowedTenants = ['example.org']\nparam analysisEnabled = true")
      + (!small && proxy ? "\nparam monthlyBudget = 8\n" : "")
      + (proxy && stage === 'bind' ? "\nparam originCertPfxBase64 = 'ZmFrZQ=='\nparam originCertPassword = 'test'\n" : '')
      + Object.entries(regions).map(([key, value]) => "\nparam " + key + " = '" + value + "'\n").join('')
    const input = join(dir, 'example.bicepparam')
    writeFileSync(input, params)
    bicep('lint', input)
    const compiled = JSON.parse(bicep('build-params', input, '--stdout'))
    const parameters = JSON.parse(compiled.parametersJson).parameters
    for (const [key, secretName] of Object.entries({
      masterKeysJson: 'master-keys', analysisSigningKey: 'analysis-signing', analysisReconcileKey: 'analysis-reconcile',
    })) {
      const id = '/subscriptions/' + env.SUBSCRIPTION + '/resourceGroups/test-rg/providers/Microsoft.KeyVault/vaults/test-vault'
      assert.deepEqual(parameters[key], { reference: { keyVault: { id }, secretName } })
    }
    bicep('snapshot', input, '--mode', 'overwrite', '--location', 'eastus', '--resource-group', 'test-rg',
      '--subscription-id', '00000000-0000-0000-0000-000000000999')
    verify(JSON.parse(readFileSync(join(dir, 'example.snapshot.json'), 'utf8')), mode, stage, proxy, small, regions)
    console.log('Verified ARM', { mode, stage, proxy, small, ...regions })
  }
  for (const [monthlyBudget, analysisEnabled, existing] of [[2, false, 0], [3, true, 7], [5, false, 208]]) {
    const input = join(dir, 'insufficient.bicepparam')
    const params = example.replace("'./main.bicep'", "'../../main.bicep'")
      .replace("int(readEnvironmentVariable('EXISTING_MONTHLY_COST_CENTS'))", String(existing))
      + "\nparam monthlyBudget = " + monthlyBudget + "\nparam analysisEnabled = " + analysisEnabled + "\n"
    writeFileSync(input, params)
    assert.throws(() => bicep('snapshot', input, '--mode', 'overwrite', '--location', 'eastus',
      '--resource-group', 'test-rg', '--subscription-id', '00000000-0000-0000-0000-000000000999'),
    error => error.status !== 0 && /Insufficient analysis headroom/.test(error.stderr))
  }
} finally {
  rmSync(dir, { recursive: true })
}
