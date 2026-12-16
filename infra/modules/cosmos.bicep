param baseName string
param location string
param mode 'free-tier' | 'serverless'
param principalId string
param operatorPrincipalId string
param controllerPrincipalId string

var free = mode == 'free-tier'
var principals = empty(operatorPrincipalId) ? [principalId] : [principalId, operatorPrincipalId]

resource account 'Microsoft.DocumentDB/databaseAccounts@2024-11-15' = {
  name: '${baseName}-${uniqueString(resourceGroup().id, baseName)}'
  location: location
  kind: 'GlobalDocumentDB'
  properties: {
    databaseAccountOfferType: 'Standard'
    // All clients inherit the account default. Restart existing SDK instances on upgrade.
    consistencyPolicy: { defaultConsistencyLevel: 'Strong' }
    disableLocalAuth: true
    disableKeyBasedMetadataWriteAccess: true
    enableMultipleWriteLocations: false
    minimalTlsVersion: 'Tls12'
    locations: [
      { locationName: location, failoverPriority: 0 }
    ]
    backupPolicy: {
      type: 'Periodic'
      periodicModeProperties: {
        backupIntervalInMinutes: 240
        backupRetentionIntervalInHours: 8
        backupStorageRedundancy: 'Local'
      }
    }
    ...(free
      ? {
          enableFreeTier: true
          capacity: { totalThroughputLimit: 1000 }
        }
      : {
          capabilities: [{ name: 'EnableServerless' }]
        })
  }
}

resource db 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases@2024-11-15' = {
  parent: account
  name: 'sessions'
  properties: {
    resource: { id: 'sessions' }
  }
}

resource state 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases/containers@2024-11-15' = {
  parent: db
  name: 'auth_state'
  properties: {
    resource: {
      id: 'auth_state'
      partitionKey: {
        paths: ['/pk']
        kind: 'Hash'
        version: 2
      }
      defaultTtl: -1
    }
    ...(free ? { options: { throughput: 400 } } : {})
  }
}

var itemScope = '${account.id}/dbs/${db.name}/colls/${state.name}'
var containerActions = 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases/containers'

resource metadata 'Microsoft.DocumentDB/databaseAccounts/sqlRoleDefinitions@2024-11-15' = {
  parent: account
  name: guid(account.id, 'metadata')
  properties: {
    roleName: 'SDK account metadata'
    type: 'CustomRole'
    assignableScopes: [account.id]
    permissions: [
      { dataActions: ['Microsoft.DocumentDB/databaseAccounts/readMetadata'] }
    ]
  }
}

resource items 'Microsoft.DocumentDB/databaseAccounts/sqlRoleDefinitions@2024-11-15' = {
  parent: account
  name: guid(account.id, 'auth-state')
  properties: {
    roleName: 'Auth state items'
    type: 'CustomRole'
    assignableScopes: [itemScope]
    permissions: [
      {
        dataActions: [
          '${containerActions}/items/create'
          '${containerActions}/items/read'
          '${containerActions}/items/replace'
          '${containerActions}/items/upsert'
          '${containerActions}/items/delete'
          // SDK queries require both actions on the target container.
          '${containerActions}/executeQuery'
          '${containerActions}/readChangeFeed'
        ]
      }
    ]
  }
}

// The controller has no item permissions on grants. Neither the shared app
// nor the grant operator receives access to launch claims or admission state.
resource analysis 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases@2024-11-15' = {
  parent: account
  name: 'analysis'
  properties: { resource: { id: 'analysis' } }
}

resource leases 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases/containers@2024-11-15' = {
  parent: analysis
  name: 'leases'
  properties: {
    resource: {
      id: 'leases'
      partitionKey: { paths: ['/pk'], kind: 'Hash', version: 2 }
      // Only explicit per-item TTLs expire. Keep admission and pending cleanup durable.
      defaultTtl: -1
    }
    ...(free ? { options: { throughput: 400 } } : {})
  }
}

var leaseScope = '${account.id}/dbs/${analysis.name}/colls/${leases.name}'

resource leaseItems 'Microsoft.DocumentDB/databaseAccounts/sqlRoleDefinitions@2024-11-15' = {
  parent: account
  name: guid(account.id, 'analysis-leases')
  properties: {
    roleName: 'Analysis leases'
    type: 'CustomRole'
    assignableScopes: [leaseScope]
    permissions: [
      {
        dataActions: [
          '${containerActions}/items/create'
          '${containerActions}/items/read'
          '${containerActions}/items/replace'
        ]
      }
    ]
  }
}

resource leaseAssignment 'Microsoft.DocumentDB/databaseAccounts/sqlRoleAssignments@2024-11-15' = {
  parent: account
  name: guid(leaseItems.id, controllerPrincipalId)
  properties: {
    principalId: controllerPrincipalId
    roleDefinitionId: leaseItems.id
    scope: leaseScope
  }
}

resource metadataAssignments 'Microsoft.DocumentDB/databaseAccounts/sqlRoleAssignments@2024-11-15' = [
  for principal in concat(principals, [controllerPrincipalId]): {
    parent: account
    name: guid(metadata.id, principal)
    properties: {
      principalId: principal
      roleDefinitionId: metadata.id
      scope: account.id
    }
  }
]

resource itemAssignments 'Microsoft.DocumentDB/databaseAccounts/sqlRoleAssignments@2024-11-15' = [
  for principal in principals: {
    parent: account
    // Reject accidental reuse of the controller as an optional grant operator.
    name: toLower(principal) == toLower(controllerPrincipalId)
      ? fail('The controller cannot administer grants')
      : guid(items.id, principal)
    properties: {
      principalId: principal
      roleDefinitionId: items.id
      scope: itemScope
    }
  }
]

output endpoint string = account.properties.documentEndpoint
output database string = db.name
output leaseDatabase string = analysis.name
output accountId string = account.id
