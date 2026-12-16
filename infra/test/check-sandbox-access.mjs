// Post-deployment release gate. Requires subscription Reader (including role,
// UAMI and Cosmos SQL role inventory) and Graph directory read access for the
// two managed identities. Never fetch keys, listSecrets, tokens or tenant data.
import { execFileSync } from 'node:child_process'
import { parseArgs } from 'node:util'

class Refused extends Error {}
function requireCheck(ok, reason) {
  if (!ok) throw new Refused(reason)
}

const uuid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i
const owner = 'c24cf47c-5077-412d-a19c-45202126392c'
const lower = value => typeof value === 'string' ? value.toLowerCase() : ''
const same = (actual, expected) => !!expected && lower(actual) === lower(expected)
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
    'operator-principal-id': option,
  } })
  const tenant = v['tenant-id'], subscription = v.subscription, operator = v['operator-principal-id']
  const group = v['sandbox-group-id'], account = v['cosmos-account-id']
  const path = /^\/subscriptions\/([^/]+)\/resourceGroups\/([a-z0-9_-][a-z0-9_.()-]{0,89})\/providers\//i
  const prefix = path.exec(group)
  const base = /^Microsoft\.App\/sandboxGroups\/([a-z][a-z0-9-]{2,19})-analysis$/i.exec(group?.slice(prefix?.[0].length))
  requireCheck(tokens.length === Object.keys(v).length && uuid.test(tenant) && uuid.test(subscription) &&
    (!operator || uuid.test(operator)) && same(prefix?.[1], subscription) && base &&
    same(path.exec(account)?.[0], prefix[0]) &&
    /^Microsoft\.DocumentDB\/databaseAccounts\/[a-z0-9-]{3,44}$/i.test(account.slice(prefix[0].length)),
  'Supply --tenant-id, --subscription, --sandbox-group-id and --cosmos-account-id for one deployment')
  return { tenant, subscription, group, account, operator, provider: prefix[0], name: base[1] }
}

function azure(args) {
  return JSON.parse(execFileSync('az', args, {
    encoding: 'utf8', stdio: 'pipe', timeout: 60_000, maxBuffer: 4 * 1024 * 1024,
  }))
}

// Only return the fields needed to verify isolation, even if a provider starts
// including additional configuration in a GET response.
const workloadQuery = '{id:id,identity:identity,environment:properties.environmentId,' +
  'ingress:properties.configuration.ingress.{external:external,allowInsecure:allowInsecure,' +
  'targetPort:targetPort,extra:additionalPortMappings,domains:customDomains[].name},' +
  'init:properties.template.initContainers[].name,volumes:properties.template.volumes[].name,' +
  'containers:properties.template.containers[].{name:name,refs:env[?secretRef].secretRef}}'

export function checkSandboxAccess(args, execute = azure) {
  const { tenant, subscription, group, account, operator, provider, name } = target(args)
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
    const uami = get(id, '2023-01-31', '{id:id,tenant:properties.tenantId,principal:properties.principalId}')
    requireCheck(same(uami.tenant, tenant) && uuid.test(uami.principal), 'Wrong managed identity')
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
  requireCheck(unassigned(sandbox) && !sandbox.environment && same(sandbox.location, 'eastus2') &&
    empty(list(group + '/vnetConnections', appVersion)), 'Unexpected sandbox identity, location or network attachment')
  const env = get(environment, appVersion, '{id:id,location:location,encrypted:properties.peerTrafficConfiguration.encryption.enabled}')
  requireCheck(same(env.location, 'eastus2') && env.encrypted === true, 'Unexpected environment location or disabled peer encryption')
  requireCheck(empty(list(environment + '/httpRouteConfigs', appVersion)), 'Unexpected environment HTTP route in dedicated deployment')

  const broker = get(app + 'containerApps/' + name + '-app', appVersion, workloadQuery)
  const privateApp = get(app + 'containerApps/' + name + '-analysis', appVersion, workloadQuery)
  const job = get(app + 'jobs/' + name + '-reconcile', appVersion, workloadQuery)
  for (const [workload, expected] of [[broker, shared], [privateApp, controller]]) {
    const i = workload.identity
    requireCheck(i?.type === 'UserAssigned' && !i.principalId &&
      matches(Object.keys(i.userAssignedIdentities ?? {}), [expected.id]), 'Unexpected Container App identity')
  }
  requireCheck(unassigned(job) && !job.ingress, 'Unexpected cleanup identity or ingress')
  const ingress = privateApp.ingress
  requireCheck(ingress?.external === false && ingress.allowInsecure === false && ingress.targetPort === 8080 &&
    !ingress.extra?.length && !ingress.domains?.length, 'Controller ingress is not private HTTPS')
  function verifyContainers(workload, expected) {
    requireCheck(!workload.init?.length && !workload.volumes?.length, 'Unexpected init container or volume')
    requireCheck(same(workload.environment, environment) && Array.isArray(workload.containers) &&
      matches(workload.containers.map(c => c.name), Object.keys(expected)) &&
      workload.containers.every(c => matches(c.refs ?? [], expected[c.name])), 'Unexpected environment, container or secret reference')
  }
  verifyContainers(broker, { sidecar: ['analysis-signing', 'master-keys'], 'upstream-ro': [], 'upstream-full': [] })
  verifyContainers(privateApp, { controller: ['analysis-signing', 'analysis-reconcile'] })
  verifyContainers(job, { cleanup: ['analysis-reconcile'] })

  function roles(...scope) {
    const result = read('Azure role assignments', 'role', 'assignment', 'list', ...scope,
      '--fill-principal-name', 'false', '--fill-role-definition-name', 'false',
      '--query', '[].{scope:scope,principalId:principalId,roleDefinitionId:roleDefinitionId}')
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
  // Owners who can administer ARM remain trusted. Reject inherited data-plane
  // rights, including wildcard custom roles and grants to retired principals.
  const definitions = new Set()
  for (const role of inherited) {
    if (allowedOwner(role)) continue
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

  const cosmos = get(account, cosmosVersion, '{id:id,disabled:properties.disableLocalAuth,consistency:properties.consistencyPolicy.defaultConsistencyLevel}')
  requireCheck(cosmos.disabled === true && cosmos.consistency === 'Strong', 'Cosmos requires managed identity and strong consistency')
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
