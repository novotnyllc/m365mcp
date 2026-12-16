import assert from 'node:assert/strict'
import test from 'node:test'
import { readFileSync } from 'node:fs'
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
const sidecar = 'a'.repeat(64), runner = 'b'.repeat(64), image = 'c'.repeat(64)
const upstream = '2016892088786b65182b5d92abc2b92bdd222eb24a0b2657d7cf8b977b04c85f'
const disk = 'disk-test'
const args = ['--tenant-id', tenant, '--subscription', subscription, '--sandbox-group-id', group,
  '--sidecar-digest', sidecar, '--runner-digest', runner, '--controller-digest', image, '--sandbox-disk-image', disk,
  '--cosmos-account-id', cosmos]
const domain = 'example.eastus2.azurecontainerapps.io'
const endpoint = 'https://mcp-auth.documents.azure.com:443/'
const brokerClient = '60000000-0000-0000-0000-000000000006'
const privateClient = '70000000-0000-0000-0000-000000000007'

const listenerSettings = {
  MS365_MCP_GRAPH_MAX_RETRIES: '0', MS365_MCP_AUDIT_LOG: 'false', MS365_MCP_REDACT_PII: 'true', LOG_LEVEL: 'error',
}
function fixture(operator = false) {
  const workloads = (kind, name, uami, containers) => ({
    id: provider + 'Microsoft.App/' + kind + '/mcp-' + name, environment, containers,
    identity: uami && { type: 'UserAssigned', userAssignedIdentities: { [identity + uami]: {} } },
  })
  const broker = workloads('containerApps', 'app', 'identity', [
    { name: 'sidecar', refs: ['master-keys', 'analysis-signing'] }, { name: 'upstream-full' }, { name: 'upstream-ro' },
  ])
  const job = workloads('jobs', 'reconcile', null, [{ name: 'cleanup', refs: ['analysis-reconcile'] }])
  Object.assign(job, { trigger: 'Schedule', timeout: 105, retries: 0,
    schedule: { cronExpression: '*/30 * * * *', parallelism: 1, replicaCompletionCount: 1 } })
  const privateApp = workloads('containerApps', 'analysis', 'controller-identity',
    [{ name: 'controller', refs: ['analysis-reconcile', 'analysis-signing'] }])
  const audience = { ANALYSIS_CONTROLLER_URL: 'https://mcp-analysis.internal.' + domain }
  const links = env => Object.entries(env).map(([name, setting]) => ({ name, setting }))
  Object.assign(broker.containers[0], { image: 'ghcr.io/novotnyllc/entra-mcp-auth-proxy@sha256:' + sidecar,
    links: links({ ...audience, UAMI_CLIENT_ID: brokerClient, M365_LISTENER_DIGEST: upstream,
      COSMOS_ENDPOINT: endpoint, COSMOS_DATABASE: 'sessions',
      PRESETS: '[{"name":"Read-Only","origin":"http://127.0.0.1:3001"},{"name":"Full Access","origin":"http://127.0.0.1:3000"}]',
      PASSTHROUGH: '[{"path":"/attachment","origins":["http://127.0.0.1:3100","http://127.0.0.1:3101"]}]',
      ALLOWED_SCOPES: JSON.parse(readFileSync(new URL('../m365-scopes.lock.json', import.meta.url), 'utf8')).join(','),
    }) })
  for (const [index, suffix] of [[1, '0'], [2, '1']]) {
    Object.assign(broker.containers[index], { image: 'ghcr.io/softeria/ms-365-mcp-server@sha256:' + upstream,
      links: links(listenerSettings),
      args: ['--http', '127.0.0.1:300' + suffix, '--attachment-host', '127.0.0.1', '--attachment-port',
        '310' + suffix, '--org-mode', ...(index === 2 ? ['--read-only'] : []), '--enable-attachment-urls'] })
  }
  const controllerImage = 'ghcr.io/novotnyllc/m365mcp-controller@sha256:' + image
  Object.assign(job.containers[0], { image: controllerImage, args: ['cleanup'], links: links(audience) })
  Object.assign(privateApp.containers[0], { image: controllerImage, links: links({
    ...audience, SANDBOX_ENDPOINT: 'https://management.eastus2.azuredevcompute.io', SANDBOX_GROUP: group,
    SANDBOX_DISK_IMAGE: disk, SANDBOX_RUNNER_IMAGE: 'ghcr.io/novotnyllc/m365mcp-runner@sha256:' + runner,
    AZURE_CLIENT_ID: privateClient, COSMOS_ENDPOINT: endpoint, COSMOS_DATABASE: 'analysis',
  }) })
  broker.ingress = { external: true, allowInsecure: false, targetPort: 8080, transport: 'auto' }
  privateApp.ingress = { external: false, allowInsecure: false, targetPort: 8080, transport: 'http' }
  const attachments = { 'mcp-identity': [broker.id], 'mcp-controller-identity': [privateApp.id] }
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
  const storage = { id: cosmos, endpoint, disabled: true, consistency: 'Strong' }
  const admin = { id: reader.roleDefinitionId, permissions: [{ dataActions: [] }] }
  const resources = new Map([
    [environment, { id: environment, domain, encrypted: true, location: 'eastus2' }],
    [environment + '/httpRouteConfigs', routes], [group, sandbox], [group + '/vnetConnections', { items: [] }],
    [broker.id, broker], [privateApp.id, privateApp], [job.id, job], [admin.id, admin], [cosmos, storage],
    [cosmos + '/sqlRoleAssignments', { items: sqlAssignments }], [cosmos + '/sqlRoleDefinitions', { items: sqlRoles }],
  ])
  const stores = {}
  for (const [db, name] of [['sessions', 'auth_state'], ['analysis', 'leases']]) {
    const id = cosmos + '/sqlDatabases/' + db + '/containers/' + name
    stores[name] = { id, name, ttl: -1, partition: { kind: 'Hash', version: 2, paths: ['/pk'] } }
    resources.set(id, stores[name])
  }
  for (const workload of [broker, privateApp]) {
    const name = workload.id.split('/').at(-1) + '--latest'
    Object.assign(workload, { mode: 'Single', ready: name, latest: name })
    const revisions = [{ name, active: true, weight: 100, containers: structuredClone(workload.containers) }]
    workload.revisions = revisions
    resources.set(workload.id + '/revisions', { items: revisions })
  }
  for (const [id, principal] of [[identity + 'identity', shared], [identity + 'controller-identity', controller]]) {
    resources.set(id, { id, principal, tenant, client: principal === shared ? brokerClient : privateClient })
    resources.set(id + '/federatedIdentityCredentials', { items: [] })
    resources.set('/v1.0/servicePrincipals/' + principal + '/appRoleAssignments', { items: [] })
    resources.set('/v1.0/servicePrincipals/' + principal + '/transitiveMemberOf', membership)
  }
  const azure = command => {
    const arg = flag => command[command.indexOf(flag) + 1]
    assert.equal(arg('--subscription'), subscription)
    if (command[0] === 'account' && command[1] === 'show') return { tenantId: tenant, id: subscription, environmentName: 'AzureCloud' }
    if (command[0] === 'identity') {
      assert.equal(command[1], 'list-resources')
      assert.equal(arg('--resource-group'), 'test-rg')
      return attachments[arg('--name')]
    }
    if (command[0] === 'rest') {
      assert.equal(arg('--method'), 'GET')
      const url = new URL(arg('--url'))
      assert.equal(url.origin, url.pathname.startsWith('/v1.0/') ? 'https://graph.microsoft.com' : 'https://management.azure.com')
      assert(resources.has(url.pathname))
      const query = arg('--query')
      assert(!/secrets|\.value\b|listKeys/i.test(query))
      if (query.includes('containers:')) {
        const filter = /links:env\[\?([^\]]+)\]\.\{name:name,setting:value\}/.exec(query)
        const allowed = ['ANALYSIS_CONTROLLER_URL', 'SANDBOX_ENDPOINT', 'SANDBOX_GROUP', 'SANDBOX_DISK_IMAGE',
          'SANDBOX_RUNNER_IMAGE', 'AZURE_CLIENT_ID', 'UAMI_CLIENT_ID', 'M365_LISTENER_DIGEST', 'COSMOS_ENDPOINT',
          'COSMOS_DATABASE', 'ENTRA_SCOPES', 'PRESETS', 'PASSTHROUGH', 'ALLOWED_SCOPES', ...Object.keys(listenerSettings)]
        assert.deepEqual(filter[1].split(' || ').sort(), allowed.map(name => "name=='" + name + "'").sort())
        assert.equal((query.match(/\benv\b/g) ?? []).length, 2)
        assert(query.includes('refs:env[?secretRef].secretRef'))
      }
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
  return { azure, stores, routes, attachments, sandbox, broker, job, privateApp, sharedRoles, inherited, admin, membership, sqlAssignments, sqlRoles, storage }
}

test('accepts the two isolated identities, optional grant operator and inherited ARM reader', () => {
  checkSandboxAccess(args, fixture().azure)
  checkSandboxAccess([...args, '--operator-principal-id', administrator], fixture(true).azure)
})

test('accepts the pinned human sandbox grants independently of Cosmos access', () => {
  const f = fixture()
  f.sandbox.location = 'East US 2'
  const user = { ...owner, principalType: 'User', principalId: administrator }
  const byGroup = { ...user, roleDefinitionId: role + '11b23f7a-6229-4518-88db-0576f10dd2a0' }
  const byResourceGroup = { ...user, scope: root + '/resourceGroups/test-rg' }
  f.inherited.push(user, byGroup, byResourceGroup)
  const pinned = [...args, '--sandbox-operator-id', administrator]
  checkSandboxAccess(pinned, f.azure)
  assert.throws(() => checkSandboxAccess(args, f.azure), /sandbox role/)
  assert.throws(() => checkSandboxAccess([...args, '--sandbox-operator-id', shared], f.azure), /runtime identities/)
  for (const patch of [{ principalType: 'ServicePrincipal' }, { principalId: controller }, { scope: root }]) {
    f.inherited[4] = { ...byResourceGroup, ...patch }
    assert.throws(() => checkSandboxAccess(pinned, f.azure), /operator assignment/)
  }
  f.inherited[4] = byResourceGroup
  f.inherited.push({ ...user })
  assert.throws(() => checkSandboxAccess(pinned, f.azure), /duplicate/)
  f.inherited[5] = { ...user, principalId: shared }
  assert.throws(() => checkSandboxAccess(pinned, f.azure), /sandbox role/)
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
  ['extra identity consumer', f => f.attachments['mcp-controller-identity'].push(f.job.id), /attachment/],
  ['missing identity consumer', f => { f.attachments['mcp-identity'] = [] }, /attachment/],
  ['broker extra port', f => { f.broker.ingress.extra = [{targetPort:3000}] }, /ingress/],
  ['broker insecure ingress', f => { f.broker.ingress.allowInsecure = true }, /ingress/],
  ['controller custom domain', f => { f.privateApp.ingress.domains = ['public'] }, /ingress/],
  ['controller extra port', f => { f.privateApp.ingress.exposedPort = 8080 }, /ingress/],
  ['old active revision', f => f.broker.revisions.push({active:true,weight:0}), /active revision/],
  ['traffic to inactive revision', f => f.broker.revisions.push({ active: false, weight: 5 }), /traffic split/],
  ['partial revision rollout', f => { f.privateApp.ready = 'old' }, /single ready/],
  ['old active image', f => { f.privateApp.revisions[0].containers[0].image += '1' }, /digest/],
  ['broker digest drift', f => { f.broker.containers[0].image += '1' }, /digest/],
  ['job digest drift', f => { f.job.containers[0].image += '1' }, /digest/],
  ['unexpected command', f => { f.job.containers[0].args = ['resume'] }, /command/],
  ['listener command', f => { f.broker.containers[2].args = [] }, /command/],
  ['upstream digest', f => { f.broker.containers[2].image += '1' }, /digest/],
  ['wrong broker link', f => { f.broker.containers[0].links[0].setting += '.example' }, /link/],
  ['wrong job link', f => { f.job.containers[0].links[0].setting += '.example' }, /link/],
  ['wrong disk', f => { f.privateApp.containers[0].links[3].setting = 'other' }, /link/],
  ['wrong group', f => { f.privateApp.containers[0].links[2].setting = group + '2' }, /link/],
  ['wrong client ID', f => { f.privateApp.containers[0].links[5].setting = brokerClient }, /link/],
  ['wrong runner digest', f => { f.privateApp.containers[0].links[4].setting += '1' }, /link/],
  ['HTTP route', f => f.routes.items.push({ id: 'route' }), /HTTP route/],
  ['pagination', f => { f.routes.next = 'https://external.invalid' }, /pagination/],
  ['inherited group membership', f => f.membership.items.push({ id: tenant }), /membership/],
  ['group link', f => { f.sandbox.environment = environment }, /network/],
  ['wrong region', f => { f.sandbox.location = 'East US' }, /location/],
  ['wrong cleanup timeout', f => { f.job.timeout = 45 }, /cleanup schedule/],
  ['cleanup retries', f => { f.job.retries = 1 }, /cleanup schedule/],
  ['wrong cleanup interval', f => { f.job.schedule.cronExpression = '*/15 * * * *' }, /cleanup schedule/],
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
  ['wrong Cosmos endpoint', f => { f.storage.endpoint = 'https://unrelated.documents.azure.com/' }, /Cosmos endpoint/],
  ['weak consistency', f => { f.storage.consistency = 'Session' }, /strong consistency/],
]) test('rejects ' + description, () => {
  const state = fixture()
  mutate(state)
  assert.throws(() => checkSandboxAccess(args, state.azure), reason)
})

for (const source of ['template', 'serving revision']) {
  for (const listener of ['upstream-full', 'upstream-ro']) {
    test('requires exact retry and privacy settings on ' + listener + ' in the ' + source, () => {
      const cases = [
        ['MS365_MCP_GRAPH_MAX_RETRIES', '1'], ['MS365_MCP_AUDIT_LOG', 'true'],
        ['MS365_MCP_REDACT_PII', 'false'], ['LOG_LEVEL', 'debug'],
      ]
      for (const [key, unsafe] of cases) {
        for (const change of ['changed', 'missing', 'duplicate', 'non-string']) {
          const state = fixture()
          const template = source === 'template' ? state.broker : state.broker.revisions[0]
          const settings = template.containers.find(c => c.name === listener).links
          const index = settings.findIndex(s => s.name === key)
          if (change === 'changed') settings[index].setting = unsafe
          if (change === 'missing') settings.splice(index, 1)
          if (change === 'duplicate') settings.push({ ...settings[index] })
          if (change === 'non-string') settings[index].setting = null
          assert.throws(() => checkSandboxAccess(args, state.azure), /listener retry or logging/, change + ' ' + key)
        }
      }
    })
  }
}

for (const store of ['auth_state', 'leases']) {
  test('requires per-item TTL and exact partition on ' + store, () => {
    for (const change of [
      s => { s.ttl = 300 },
      s => { delete s.ttl },
      s => { s.partition.kind = 'MultiHash' },
      s => { s.partition.version = 1 },
      s => { s.partition.paths = ['/PK'] },
      s => { s.partition.paths.push('/other') },
    ]) {
      const state = fixture()
      change(state.stores[store])
      assert.throws(() => checkSandboxAccess(args, state.azure), /TTL or partition/)
    }
  })
}

for (const source of ['template', 'serving revision']) {
  test('checks the production broker routes and scopes in the ' + source, () => {
    for (const change of [
      settings => settings.push({ name: 'ENTRA_SCOPES', setting: '' }),
      settings => settings.push({ name: 'ENTRA_SCOPES', setting: 'Mail.ReadWrite' }),
      settings => { settings.find(s => s.name === 'PRESETS').setting = '[]' },
      settings => { settings.find(s => s.name === 'PASSTHROUGH').setting = '[]' },
      settings => { settings.find(s => s.name === 'ALLOWED_SCOPES').setting += ',extra' },
      settings => settings.splice(settings.findIndex(s => s.name === 'PASSTHROUGH'), 1),
    ]) {
      const state = fixture()
      const template = source === 'template' ? state.broker : state.broker.revisions[0]
      change(template.containers[0].links)
      assert.throws(() => checkSandboxAccess(args, state.azure), /link/)
    }
  })
}
