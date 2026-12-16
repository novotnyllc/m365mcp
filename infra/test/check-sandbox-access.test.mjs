import assert from 'node:assert/strict'
import test from 'node:test'
import { checkSandboxAccess } from './check-sandbox-access.mjs'

const tenant = '10000000-0000-0000-0000-000000000001'
const subscription = '20000000-0000-0000-0000-000000000002'
const controller = '30000000-0000-0000-0000-000000000003'
const shared = '40000000-0000-0000-0000-000000000004'
const administrator = '50000000-0000-0000-0000-000000000005'
const root = '/subscriptions/' + subscription
const provider = root + '/resourceGroups/test-rg/providers/'
const group = provider + 'Microsoft.App/sandboxGroups/mcp-analysis'
const cosmos = provider + 'Microsoft.DocumentDB/databaseAccounts/mcp-auth'
const environment = provider + 'Microsoft.App/managedEnvironments/mcp-environment'
const identity = provider + 'Microsoft.ManagedIdentity/userAssignedIdentities/mcp-'
const role = root + '/providers/Microsoft.Authorization/roleDefinitions/'
const owner = { principalId: controller, scope: group, roleDefinitionId: role + 'c24cf47c-5077-412d-a19c-45202126392c' }
const reader = { principalId: administrator, scope: root, roleDefinitionId: role + 'acdd72a7-3385-48ef-bd42-f606fba81ae7' }
const args = ['--tenant-id', tenant, '--subscription', subscription, '--sandbox-group-id', group, '--cosmos-account-id', cosmos]

function fixture(operator = false) {
  const workloads = (kind, name, uami, containers) => ({
    id: provider + 'Microsoft.App/' + kind + '/mcp-' + name, environment, containers,
    identity: uami && { type: 'UserAssigned', userAssignedIdentities: { [identity + uami]: {} } },
  })
  const broker = workloads('containerApps', 'app', 'identity', [
    { name: 'sidecar', refs: ['master-keys', 'analysis-signing'] }, { name: 'upstream-full' }, { name: 'upstream-ro' },
  ])
  const job = workloads('jobs', 'reconcile', null, [{ name: 'cleanup', refs: ['analysis-reconcile'] }])
  const privateApp = workloads('containerApps', 'analysis', 'controller-identity',
    [{ name: 'controller', refs: ['analysis-reconcile', 'analysis-signing'] }])
  privateApp.ingress = { external: false, allowInsecure: false, targetPort: 8080 }
  const sqlRoles = [], sqlAssignments = []
  function grant(scope, ids, actions) {
    const id = cosmos + '/sqlRoleDefinitions/' + sqlRoles.length
    const dataActions = actions.map(action => 'Microsoft.DocumentDB/databaseAccounts/' +
      (action === 'readMetadata' ? '' : 'sqlDatabases/containers/') + action)
    sqlRoles.push({ id, properties: { type: 'CustomRole', assignableScopes: [scope], permissions: [{ dataActions }] } })
    for (const principalId of ids) sqlAssignments.push({ principalId, scope, roleDefinitionId: id })
  }
  const readers = operator ? [shared, administrator] : [shared]
  grant(cosmos, [...readers, controller], ['readMetadata'])
  grant(cosmos + '/dbs/sessions/colls/auth_state', readers, ['items/read', 'items/create', 'items/replace',
    'items/upsert', 'items/delete', 'executeQuery', 'readChangeFeed'])
  grant(cosmos + '/dbs/analysis/colls/leases', [controller], ['items/read', 'items/create', 'items/replace'])
  const routes = { items: [] }
  const inherited = [{ ...owner }, { ...reader }], sharedRoles = []
  const membership = { items: [] }
  const sandbox = { id: group, location: 'eastus2' }
  const storage = { id: cosmos, disabled: true, consistency: 'Strong' }
  const admin = { id: reader.roleDefinitionId, permissions: [{ dataActions: [] }] }
  const resources = new Map([
    [environment, { id: environment, encrypted: true, location: 'eastus2' }],
    [environment + '/httpRouteConfigs', routes], [group, sandbox], [group + '/vnetConnections', { items: [] }],
    [broker.id, broker], [privateApp.id, privateApp], [job.id, job], [admin.id, admin], [cosmos, storage],
    [cosmos + '/sqlRoleAssignments', { items: sqlAssignments }], [cosmos + '/sqlRoleDefinitions', { items: sqlRoles }],
  ])
  for (const [id, principal] of [[identity + 'identity', shared], [identity + 'controller-identity', controller]]) {
    resources.set(id, { id, principal, tenant })
    resources.set(id + '/federatedIdentityCredentials', { items: [] })
    resources.set('/v1.0/servicePrincipals/' + principal + '/appRoleAssignments', { items: [] })
    resources.set('/v1.0/servicePrincipals/' + principal + '/transitiveMemberOf', membership)
  }
  const azure = command => {
    const arg = flag => command[command.indexOf(flag) + 1]
    assert.equal(arg('--subscription'), subscription)
    if (command[0] === 'account' && command[1] === 'show') return { tenantId: tenant, id: subscription, environmentName: 'AzureCloud' }
    if (command[0] === 'rest') {
      assert.equal(arg('--method'), 'GET')
      const url = new URL(arg('--url'))
      assert.equal(url.origin, url.pathname.startsWith('/v1.0/') ? 'https://graph.microsoft.com' : 'https://management.azure.com')
      assert(resources.has(url.pathname))
      assert(!/secrets|\.value\b|listKeys/i.test(arg('--query')))
      return resources.get(url.pathname)
    }
    assert.deepEqual(command.slice(0, 3), ['role', 'assignment', 'list'])
    if (command.includes('--include-inherited')) {
      assert.equal(arg('--scope'), group)
      return inherited
    }
    assert(command.includes('--all'))
    const principal = arg('--assignee-object-id')
    assert([controller, shared].includes(principal))
    return principal === controller ? [owner] : sharedRoles
  }
  return { azure, routes, sandbox, broker, job, privateApp, sharedRoles, inherited, admin, membership, sqlAssignments, sqlRoles, storage }
}

test('accepts the two isolated identities, optional grant operator and inherited ARM reader', () => {
  checkSandboxAccess(args, fixture().azure)
  checkSandboxAccess([...args, '--operator-principal-id', administrator], fixture(true).azure)
})

test('rejects wrong or untrusted targets and refuses raw CLI errors', () => {
  for (const account of [cosmos.replace(subscription, controller), cosmos.replace('test-rg', '..'), cosmos + '?x=1']) {
    assert.throws(() => checkSandboxAccess([...args.slice(0, -1), account], () => assert.fail()), /Supply/)
  }
  assert.throws(() => checkSandboxAccess(args, () => ({ tenantId: controller })), /Wrong Azure/)
  assert.throws(() => checkSandboxAccess(args, () => { throw Error('sensitive text') }),
    error => !error.message.includes('sensitive text') && error.message.includes('Could not verify'))
})

for (const [description, mutate, reason] of [
  ['HTTP route', f => f.routes.items.push({ id: 'route' }), /HTTP route/],
  ['pagination', f => { f.routes.next = 'https://external.invalid' }, /pagination/],
  ['inherited group membership', f => f.membership.items.push({ id: tenant }), /membership/],
  ['group link', f => { f.sandbox.environment = environment }, /network/],
  ['extra job identity', f => { f.job.identity = f.broker.identity }, /cleanup identity/],
  ['shared identity on controller', f => { f.privateApp.identity = f.broker.identity }, /App identity/],
  ['listener signing authority', f => { f.broker.containers[2].refs = ['analysis-signing'] }, /secret reference/],
  ['secret mount', f => { f.broker.volumes = ['shared'] }, /volume/],
  ['init container', f => { f.job.init = ['extra'] }, /init container/],
  ['public ingress', f => { f.privateApp.ingress.external = true }, /ingress/],
  ['unexpected app role', f => f.sharedRoles.push(reader), /runtime Azure/],
  ['inherited management role', f => f.inherited.push({ ...reader, principalId: shared }), /inherited/],
  ['inherited sandbox access', f => f.admin.permissions[0].dataActions.push('Microsoft.App/*'), /inherited/],
  ['retired group owner', f => f.inherited.push({ ...owner, principalId: administrator }), /sandbox role/],
  ['stale SQL assignment', f => f.sqlAssignments.push({ principalId: administrator }), /assignment count/],
  ['lease store crossover', f => { f.sqlAssignments.at(-1).principalId = shared }, /lease principal/],
  ['broadened SQL role', f => f.sqlRoles[2].properties.permissions[0].dataActions.push('*'), /Cosmos data/],
  ['weak consistency', f => { f.storage.consistency = 'Session' }, /strong consistency/],
]) test('rejects ' + description, () => {
  const state = fixture()
  mutate(state)
  assert.throws(() => checkSandboxAccess(args, state.azure), reason)
})
