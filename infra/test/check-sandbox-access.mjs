// Post-deployment release gate. Requires subscription Reader, managed identity
// attachment inventory and Graph directory read access for the
// two managed identities. Never fetch keys, listSecrets, tokens or tenant data.
import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { parseArgs } from 'node:util'

class Refused extends Error {}
function requireCheck(ok, reason) {
  if (!ok) throw new Refused(reason)
}

const uuid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i
const owner = 'c24cf47c-5077-412d-a19c-45202126392c'
const contributor = '11b23f7a-6229-4518-88db-0576f10dd2a0'
const lower = value => typeof value === 'string' ? value.toLowerCase() : ''
const same = (actual, expected) => !!expected && lower(actual) === lower(expected)
const eastUS2 = location => ['eastus2', 'east us 2'].includes(lower(location))
const empty = values => Array.isArray(values) && !values.length
function matches(actual, expected) {
  if (!Array.isArray(actual) || !Array.isArray(expected) || actual.length !== expected.length) return false
  const ordered = expected.map(lower).sort()
  return actual.map(lower).sort().every((entry, i) => entry && entry === ordered[i])
}

function target(args) {
  const option = { type: 'string' }
  const { values: v, tokens } = parseArgs({ args, tokens: true, options: {
    'tenant-id': option, subscription: option, 'sandbox-group-id': option, 'cosmos-account-id': option,
    'operator-principal-id': option, 'sandbox-operator-id': option, 'sidecar-digest': option, 'controller-digest': option,
    'runner-digest': option, 'upstream-digest': option, 'sandbox-disk-image': option,
  } })
  const tenant = v['tenant-id'], subscription = v.subscription, operator = v['operator-principal-id']
  const sandboxOperator = v['sandbox-operator-id']
  const group = v['sandbox-group-id'], account = v['cosmos-account-id']
  const path = /^\/subscriptions\/([^/]+)\/resourceGroups\/([a-z0-9_-][a-z0-9_.()-]{0,89})\/providers\//i
  const prefix = path.exec(group)
  const base = /^Microsoft\.App\/sandboxGroups\/([a-z][a-z0-9-]{2,19})-analysis$/i.exec(group?.slice(prefix?.[0].length))
  requireCheck(tokens.length === Object.keys(v).length && uuid.test(tenant) && uuid.test(subscription) &&
    (!operator || uuid.test(operator)) && (sandboxOperator === undefined || uuid.test(sandboxOperator)) && same(prefix?.[1], subscription) && base &&
    same(path.exec(account)?.[0], prefix[0]) &&
    /^Microsoft\.DocumentDB\/databaseAccounts\/[a-z0-9-]{3,44}$/i.test(account.slice(prefix[0].length)),
  'Supply --tenant-id, --subscription, --sandbox-group-id and --cosmos-account-id for one deployment')
  const sidecar = v['sidecar-digest'], controller = v['controller-digest']
  const runner = v['runner-digest'], disk = v['sandbox-disk-image']
  const pinned = JSON.parse(readFileSync(new URL('../m365-effects.json', import.meta.url), 'utf8')).image
  const upstream = v['upstream-digest'] ?? pinned
  requireCheck([sidecar, controller, runner, upstream].every(digest => /^[0-9a-f]{64}$/.test(digest)) &&
    upstream === pinned && disk && /^[a-zA-Z0-9_-][a-zA-Z0-9_.-]{0,127}$/.test(disk),
  'Supply reviewed sidecar, controller and runner digest hex values, pinned upstream and verified sandbox disk ID')
  return { tenant, subscription, group, account, operator, sandboxOperator, provider: prefix[0], name: base[1],
    pins: { sidecar, controller, runner, disk, upstream }, resourceGroup: prefix[2] }
}

function azure(args) {
  return JSON.parse(execFileSync('az', args, {
    encoding: 'utf8', stdio: 'pipe', timeout: 60_000, maxBuffer: 4 * 1024 * 1024,
  }))
}

// Only return the fields needed to verify isolation, even if a provider starts
// including additional configuration in a GET response.
const listenerSettings = {
  MS365_MCP_GRAPH_MAX_RETRIES: '0',
  MS365_MCP_AUDIT_LOG: 'false',
  MS365_MCP_REDACT_PII: 'true',
  LOG_LEVEL: 'error',
}
const brokerSettings = {
  PRESETS: JSON.stringify([
    { name: 'Read-Only', origin: 'http://127.0.0.1:3001' },
    { name: 'Full Access', origin: 'http://127.0.0.1:3000' },
  ]),
  PASSTHROUGH: JSON.stringify([{ path: '/attachment', origins: ['http://127.0.0.1:3100', 'http://127.0.0.1:3101'] }]),
  ALLOWED_SCOPES: JSON.parse(readFileSync(new URL('../m365-scopes.lock.json', import.meta.url), 'utf8')).join(','),
}
// Project ENTRA_SCOPES so even an empty override fails the exact key-set check.
const links = ['ANALYSIS_CONTROLLER_URL', 'SANDBOX_ENDPOINT', 'SANDBOX_GROUP', 'SANDBOX_DISK_IMAGE',
  'SANDBOX_RUNNER_IMAGE', 'AZURE_CLIENT_ID', 'UAMI_CLIENT_ID', 'M365_LISTENER_DIGEST', 'COSMOS_ENDPOINT',
  'COSMOS_DATABASE', 'ENTRA_SCOPES', ...Object.keys(brokerSettings), ...Object.keys(listenerSettings)]
const templateQuery = 'init:properties.template.initContainers[].name,volumes:properties.template.volumes[].name,' +
  'containers:properties.template.containers[].{name:name,image:image,command:command,args:args,' +
  'refs:env[?secretRef].secretRef,links:env[?' + links.map(link => "name=='" + link + "'").join(' || ') +
  '].{name:name,setting:value}}'
const workloadQuery = '{id:id,identity:identity,environment:properties.environmentId,' +
  'mode:properties.configuration.activeRevisionsMode,latest:properties.latestRevisionName,' +
  'ready:properties.latestReadyRevisionName,' +
  'ingress:properties.configuration.ingress.{external:external,allowInsecure:allowInsecure,transport:transport,' +
  'targetPort:targetPort,exposedPort:exposedPort,extra:additionalPortMappings,domains:customDomains[].name},' +
  templateQuery + '}'
const revisionQuery = '{name:name,active:properties.active,weight:properties.trafficWeight,' + templateQuery + '}'

export function checkSandboxAccess(args, execute = azure) {
  const { tenant, subscription, group, account, operator, sandboxOperator, provider, name, pins, resourceGroup } = target(args)
  function read(label, ...command) {
    try {
      return execute([...command, '--subscription', subscription, '--only-show-errors', '--output', 'json'])
    } catch {
      throw new Refused('Could not verify ' + label + '. Check read permissions and resource availability.')
    }
  }
  const context = read('Azure context', 'account', 'show', '--query', '{tenantId:tenantId,id:id,environmentName:environmentName}')
  requireCheck(context?.environmentName === 'AzureCloud' && same(context.tenantId, tenant) &&
    same(context.id, subscription), 'Wrong Azure tenant, subscription or cloud')
  function get(path, version, query) {
    const url = 'https://management.azure.com' + path + '?api-version=' + version
    const result = read('resource inventory', 'rest', '--method', 'GET', '--url', url, '--query', query)
    requireCheck(result && same(result.id, path), 'Wrong or missing resource')
    return result
  }
  function list(path, version, fields = '{id:id}') {
    const url = version ? 'https://management.azure.com' + path + '?api-version=' + version
      : 'https://graph.microsoft.com/v1.0' + path + '?$select=id'
    const result = read('access inventory', 'rest', '--method', 'GET', '--url', url, '--query',
      '{items:value[].' + fields + ',next:nextLink,more:"@odata.nextLink"}')
    requireCheck(Array.isArray(result?.items) && !result.next && !result.more, 'Incomplete inventory or unexpected pagination')
    return result.items
  }
  const app = provider + 'Microsoft.App/'
  const environment = app + 'managedEnvironments/' + name + '-environment'
  const appVersion = '2026-07-01'
  const cosmosVersion = '2024-11-15'
  function identity(kind) {
    const id = provider + 'Microsoft.ManagedIdentity/userAssignedIdentities/' + name + kind
    const uami = get(id, '2023-01-31', '{id:id,tenant:properties.tenantId,principal:properties.principalId,client:properties.clientId}')
    requireCheck(same(uami.tenant, tenant) && uuid.test(uami.principal) && uuid.test(uami.client), 'Wrong managed identity')
    const sp = '/servicePrincipals/' + uami.principal
    requireCheck(empty(list(id + '/federatedIdentityCredentials', '2023-01-31')) &&
      empty(list(sp + '/transitiveMemberOf')) && empty(list(sp + '/appRoleAssignments')),
    'Unexpected federation, membership or directory permissions on a managed identity')
    return uami
  }
  const shared = identity('-identity'), controller = identity('-controller-identity')
  const principals = [shared.principal, controller.principal, ...(operator ? [operator] : [])]
  requireCheck(new Set(principals.map(lower)).size === principals.length, 'Runtime and operator principals must be distinct')

  function unassigned(resource) {
    const i = resource.identity
    return !i || i.type === 'None' && !i.principalId && !Object.keys(i.userAssignedIdentities ?? {}).length
  }
  const sandbox = get(group, appVersion, '{id:id,location:location,identity:identity,environment:properties.environmentId}')
  requireCheck(unassigned(sandbox) && !sandbox.environment && eastUS2(sandbox.location) &&
    empty(list(group + '/vnetConnections', appVersion)), 'Unexpected sandbox identity, location or network attachment')
  const env = get(environment, appVersion, '{id:id,location:location,domain:properties.defaultDomain,encrypted:properties.peerTrafficConfiguration.encryption.enabled}')
  requireCheck(eastUS2(env.location) && env.encrypted === true, 'Unexpected environment location or disabled peer encryption')
  requireCheck(empty(list(environment + '/httpRouteConfigs', appVersion)), 'Unexpected environment HTTP route in dedicated deployment')

  requireCheck(/^[a-z0-9-]+\.eastus2\.azurecontainerapps\.io$/.test(env.domain), 'Unexpected environment domain')
  const origin = 'https://' + name + '-analysis.internal.' + env.domain
  const database = get(account, cosmosVersion, '{id:id,endpoint:properties.documentEndpoint,disabled:properties.disableLocalAuth,consistency:properties.consistencyPolicy.defaultConsistencyLevel}')
  requireCheck(database.disabled === true && database.consistency === 'Strong' &&
    /^https:\/\/[a-z0-9-]+\.documents\.azure\.com(?::443)?\/?$/.test(database.endpoint),
    'Cosmos requires managed identity and strong consistency')
  requireCheck(new URL(database.endpoint).hostname === lower(account.split('/').at(-1)) + '.documents.azure.com',
    'Cosmos endpoint does not match the deployed account')
  for (const [db, id] of [['sessions', 'auth_state'], ['analysis', 'leases']]) {
    const store = get(account + '/sqlDatabases/' + db + '/containers/' + id, cosmosVersion,
      '{id:id,name:properties.resource.id,ttl:properties.resource.defaultTtl,partition:properties.resource.partitionKey}')
    const key = store.partition
    requireCheck(store.name === id && store.ttl === -1 && key?.kind === 'Hash' && key.version === 2 &&
      Array.isArray(key.paths) && key.paths.length === 1 && key.paths[0] === '/pk',
      'Unexpected Cosmos TTL or partition key for ' + db + '/' + id)
  }
  const broker = get(app + 'containerApps/' + name + '-app', appVersion, workloadQuery)
  const privateApp = get(app + 'containerApps/' + name + '-analysis', appVersion, workloadQuery)
  const job = get(app + 'jobs/' + name + '-reconcile', appVersion,
    '{trigger:properties.configuration.triggerType,schedule:properties.configuration.scheduleTriggerConfig,' +
    'timeout:properties.configuration.replicaTimeout,retries:properties.configuration.replicaRetryLimit,' + workloadQuery.slice(1))
  requireCheck(job.trigger === 'Schedule' && job.timeout === 105 && job.retries === 0 &&
    job.schedule?.cronExpression === '*/30 * * * *' && job.schedule.parallelism === 1 &&
    job.schedule.replicaCompletionCount === 1, 'Unexpected cleanup schedule, timeout or retries')
  for (const [workload, expected] of [[broker, shared], [privateApp, controller]]) {
    const i = workload.identity
    requireCheck(i?.type === 'UserAssigned' && !i.principalId &&
      matches(Object.keys(i.userAssignedIdentities ?? {}), [expected.id]), 'Unexpected Container App identity')
    const attached = read('managed identity attachments', 'identity', 'list-resources',
      '--resource-group', resourceGroup, '--name', expected.id.split('/').at(-1), '--query', '[].id')
    requireCheck(matches(attached, [workload.id]), 'Unexpected managed identity attachment')
  }
  requireCheck(unassigned(job) && !job.ingress, 'Unexpected cleanup identity or ingress')
  for (const [workload, external, transport] of [[broker, true, 'auto'], [privateApp, false, 'http']]) {
    const ingress = workload.ingress
    requireCheck(ingress?.external === external && ingress.allowInsecure === false && ingress.targetPort === 8080 &&
      same(ingress.transport, transport) && !ingress.exposedPort && !ingress.extra?.length &&
      (external || !ingress.domains?.length), 'Unexpected broker or controller ingress')
    requireCheck(workload.mode === 'Single' && workload.latest && workload.ready === workload.latest,
      'Expected a single ready application revision')
    const revisions = list(workload.id + '/revisions', appVersion, revisionQuery)
    requireCheck(revisions.every(r => typeof r.active === 'boolean'), 'Incomplete active revision inventory')
    const current = revisions.filter(r => r.active)
    requireCheck(current.length === 1 && current[0].name === workload.latest && current[0].weight === 100 &&
      revisions.every(r => r.active || r.weight == null || r.weight === 0),
      'Unexpected active revision or traffic split')
    verifyTemplate(current[0], workload)
  }
  function verifyTemplate(template, workload) {
    const isBroker = workload === broker
    const expected = isBroker ? {
      sidecar: ['analysis-signing', 'master-keys'], 'upstream-ro': [], 'upstream-full': [],
    } : workload === privateApp ? { controller: ['analysis-signing', 'analysis-reconcile'] }
      : { cleanup: ['analysis-reconcile'] }
    requireCheck(!template.init?.length && !template.volumes?.length, 'Unexpected init container or volume')
    requireCheck(same(workload.environment, environment) && Array.isArray(template.containers) &&
      matches(template.containers.map(c => c.name), Object.keys(expected)) &&
      template.containers.every(c => matches(c.refs ?? [], expected[c.name])), 'Unexpected environment, container or secret reference')
    for (const container of template.containers) {
      const key = container.name
      const listener = key === 'upstream-ro' || key === 'upstream-full'
      const image = listener ? 'ghcr.io/softeria/ms-365-mcp-server@sha256:' + pins.upstream
        : key === 'sidecar' ? 'ghcr.io/novotnyllc/entra-mcp-auth-proxy@sha256:' + pins.sidecar
        : 'ghcr.io/novotnyllc/m365mcp-controller@sha256:' + pins.controller
      const args = listener ? ['--http', '127.0.0.1:' + (key === 'upstream-ro' ? 3001 : 3000),
        '--attachment-host', '127.0.0.1', '--attachment-port', key === 'upstream-ro' ? '3101' : '3100',
        '--org-mode', ...(key === 'upstream-ro' ? ['--read-only'] : []), '--enable-attachment-urls']
        : key === 'cleanup' ? ['cleanup'] : []
      requireCheck(container.image === image && !container.command?.length &&
        JSON.stringify(container.args ?? []) === JSON.stringify(args), 'Unexpected image digest or startup command')
      const values = listener ? listenerSettings : { ANALYSIS_CONTROLLER_URL: origin }
      if (key === 'sidecar') Object.assign(values, brokerSettings, {
        M365_LISTENER_DIGEST: pins.upstream, UAMI_CLIENT_ID: shared.client,
        COSMOS_ENDPOINT: database.endpoint, COSMOS_DATABASE: 'sessions',
      })
      if (key === 'controller') Object.assign(values, {
        SANDBOX_ENDPOINT: 'https://management.eastus2.azuredevcompute.io', SANDBOX_GROUP: group,
        SANDBOX_DISK_IMAGE: pins.disk, SANDBOX_RUNNER_IMAGE: 'ghcr.io/novotnyllc/m365mcp-runner@sha256:' + pins.runner,
        AZURE_CLIENT_ID: controller.client, COSMOS_ENDPOINT: database.endpoint, COSMOS_DATABASE: 'analysis',
      })
      const settings = container.links ?? []
      const reason = listener ? 'Unexpected listener retry or logging settings'
        : isBroker ? 'Unexpected broker routing, scope or identity link'
        : 'Unexpected controller, identity, sandbox, image or storage link'
      requireCheck(matches(settings.map(v => v.name), Object.keys(values)) && settings.every(v =>
        Object.hasOwn(values, v.name) && (v.name === 'SANDBOX_GROUP' ? same(v.setting, group) : v.setting === values[v.name])),
        reason + ' on ' + key + (template === workload ? ' in template' : ' in serving revision'))
    }
  }
  for (const workload of [broker, privateApp, job]) verifyTemplate(workload, workload)

  function roles(...scope) {
    const result = read('Azure role assignments', 'role', 'assignment', 'list', ...scope,
      '--fill-principal-name', 'false', '--fill-role-definition-name', 'false',
      '--query', '[].{scope:scope,principalId:principalId,principalType:principalType,roleDefinitionId:roleDefinitionId}')
    requireCheck(Array.isArray(result), 'Incomplete Azure role inventory')
    return result
  }
  const definition = '/subscriptions/' + subscription + '/providers/Microsoft.Authorization/roleDefinitions/'
  const allowedOwner = r => same(r.principalId, controller.principal) && same(r.scope, group) &&
    same(r.roleDefinitionId, definition + owner)
  const byPrincipal = principal => roles('--assignee-object-id', principal, '--all')
  const assigned = byPrincipal(controller.principal)
  requireCheck(empty(byPrincipal(shared.principal)) && assigned.length === 1 && allowedOwner(assigned[0]),
    'Unexpected runtime Azure assignment or missing sandbox owner')
  const inherited = roles('--scope', group, '--include-inherited')
  requireCheck(inherited.filter(allowedOwner).length === 1, 'Missing or duplicate group role')
  // Pin the human's existing three grants separately from either runtime and Cosmos access.
  const exceptions = new Set()
  if (sandboxOperator) {
    requireCheck(!same(sandboxOperator, controller.principal) && !same(sandboxOperator, shared.principal),
      'Sandbox operator must be distinct from both runtime identities')
    const rg = '/subscriptions/' + subscription + '/resourceGroups/' + resourceGroup
    for (const [scope, id] of [[group, contributor], [group, owner], [rg, owner]]) {
      const found = inherited.filter(r => r.principalType === 'User' && same(r.principalId, sandboxOperator) &&
        same(r.scope, scope) && same(r.roleDefinitionId, definition + id))
      requireCheck(found.length === 1, 'Missing or duplicate sandbox operator assignment')
      exceptions.add(found[0])
    }
  }
  // Owners who can administer ARM remain trusted. Reject inherited data-plane
  // rights, including wildcard custom roles and grants to retired principals.
  const definitions = new Set()
  for (const role of inherited) {
    if (allowedOwner(role) || exceptions.has(role)) continue
    const id = role.roleDefinitionId?.split('/').at(-1)
    requireCheck(uuid.test(id) && uuid.test(role.principalId) && role.scope && !same(role.scope, group) &&
      !same(role.principalId, shared.principal) && !same(role.principalId, controller.principal) && !same(id, owner),
    'Unexpected direct or inherited sandbox role')
    definitions.add(id)
  }
  for (const id of definitions) {
    const role = get(definition + id, '2022-04-01', '{id:id,permissions:properties.permissions}')
    const sandboxPrefix = 'microsoft.app/sandboxgroups/'
    requireCheck(Array.isArray(role.permissions) && role.permissions.length && role.permissions.every(p =>
      Array.isArray(p.dataActions) && p.dataActions.every(action => {
        const prefix = lower(action).split('*')[0]
        return !sandboxPrefix.startsWith(prefix) && !prefix.startsWith(sandboxPrefix)
      })), 'Unexpected inherited sandbox data access')
  }

  const sqlRoles = list(account + '/sqlRoleDefinitions', cosmosVersion, '{id:id,properties:properties}')
  const assignments = list(account + '/sqlRoleAssignments', cosmosVersion,
    '{scope:properties.scope,principalId:properties.principalId,roleDefinitionId:properties.roleDefinitionId}')
  const root = 'Microsoft.DocumentDB/databaseAccounts/'
  const items = (...actions) => actions.map(a => root + 'sqlDatabases/containers/' + a)
  const grants = [shared.principal, ...(operator ? [operator] : [])]
  requireCheck(assignments.length === principals.length + grants.length + 1, 'Unexpected Cosmos assignment count')
  for (const [scope, ids, actions] of [
    [account, principals, [root + 'readMetadata']],
    [account + '/dbs/sessions/colls/auth_state', grants, items('items/create', 'items/read', 'items/replace',
      'items/upsert', 'items/delete', 'executeQuery', 'readChangeFeed')],
    [account + '/dbs/analysis/colls/leases', [controller.principal], items('items/create', 'items/read', 'items/replace')],
  ]) {
    const bindings = assignments.filter(a => same(a.scope, scope))
    requireCheck(matches(bindings.map(b => b.principalId), ids), 'Unexpected Cosmos grant or lease principal')
    for (const binding of bindings) {
      const found = sqlRoles.filter(r => same(r.id, binding.roleDefinitionId))
      const role = found[0]?.properties
      requireCheck(found.length === 1 && role?.type === 'CustomRole' && matches(role.assignableScopes, [scope]) &&
        role.permissions?.length === 1 && matches(role.permissions[0].dataActions, actions), 'Unexpected Cosmos data actions')
    }
  }
}

if (import.meta.main) {
  try {
    checkSandboxAccess(process.argv.slice(2))
    console.log('Verified sandbox access, routing and Cosmos isolation')
  } catch (error) {
    console.error(error instanceof Refused ? error.message : 'Invalid arguments or incomplete Azure inventory')
    process.exitCode = 1
  }
}
