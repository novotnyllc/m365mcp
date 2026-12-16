param baseName string
param location string
param environmentId string
param environmentDomain string
param groupName string
param identityId string
param principalId string
param clientId string
param endpoint string
param database string
param controllerDigest string
param runnerDigest string
param sandboxDiskImageId string
@secure()
param analysisSigningKey string
@secure()
param analysisReconcileKey string
param analysisEnabled bool
param analysisMonthlyLimit int
@minValue(293)
@maxValue(500)
param analysisHeadroomCents int
param actionGroupId string

resource group 'Microsoft.App/sandboxGroups@2026-07-01' existing = {
  name: groupName
}

// Container Apps SandboxGroup Data Owner, scoped to this feature's group only.
// The public app and job never receive a sandbox role.
var dataOwnerRoleId = 'c24cf47c-5077-412d-a19c-45202126392c'
resource dataOwner 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(group.id, principalId, dataOwnerRoleId)
  scope: group
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', dataOwnerRoleId)
    principalId: principalId
    principalType: 'ServicePrincipal'
  }
}

var controllerName = '${baseName}-analysis'
var origin = 'https://${controllerName}.internal.${environmentDomain}'
var controllerImage = 'ghcr.io/novotnyllc/m365mcp-controller@sha256:${controllerDigest}'
var runnerImage = 'ghcr.io/novotnyllc/m365mcp-runner@sha256:${runnerDigest}'
var resources = { cpu: json('0.25'), memory: '0.5Gi' }
var audience = { name: 'ANALYSIS_CONTROLLER_URL', value: origin }
var cleanupKey = { name: 'ANALYSIS_RECONCILE_KEY', secretRef: 'analysis-reconcile' }

resource controller 'Microsoft.App/containerApps@2025-07-01' = {
  name: controllerName
  location: location
  identity: {
    type: 'UserAssigned'
    userAssignedIdentities: { '${identityId}': {} }
  }
  properties: {
    environmentId: environmentId
    workloadProfileName: 'Consumption'
    configuration: {
      activeRevisionsMode: 'Single'
      secrets: [
        { name: 'analysis-signing', value: analysisSigningKey }
        { name: 'analysis-reconcile', value: analysisReconcileKey }
      ]
      ingress: {
        external: false
        allowInsecure: false
        targetPort: 8080
        transport: 'http'
      }
    }
    template: {
      // Budget a 30-second cooldown after each call. Actual scale-down can lag.
      scale: { minReplicas: 0, maxReplicas: 1, cooldownPeriod: 30 }
      containers: [
        {
          name: 'controller'
          image: controllerImage
          resources: resources
          env: [
            audience
            { name: 'ANALYSIS_SIGNING_KEY', secretRef: 'analysis-signing' }
            cleanupKey
            { name: 'ANALYSIS_ENABLED', value: analysisEnabled ? 'true' : 'false' }
            { name: 'ANALYSIS_MONTHLY_LIMIT', value: string(analysisMonthlyLimit) }
            { name: 'ANALYSIS_HEADROOM_CENTS', value: string(analysisHeadroomCents) }
            { name: 'AZURE_CLIENT_ID', value: clientId }
            { name: 'COSMOS_ENDPOINT', value: endpoint }
            { name: 'COSMOS_DATABASE', value: database }
            { name: 'SANDBOX_ENDPOINT', value: 'https://management.eastus2.azuredevcompute.io' }
            { name: 'SANDBOX_GROUP', value: group.id }
            { name: 'SANDBOX_DISK_IMAGE', value: sandboxDiskImageId }
            { name: 'SANDBOX_RUNNER_IMAGE', value: runnerImage }
          ]
          probes: [
            {
              type: 'Readiness'
              httpGet: { path: '/healthz', port: 8080 }
              periodSeconds: 5
              timeoutSeconds: 2
              failureThreshold: 3
            }
          ]
        }
      ]
    }
  }
  dependsOn: [dataOwner]
}

// Always reconcile, including during a launch stop. No identity, storage access,
// launch key, or caller-selected job parameters.
resource cleanup 'Microsoft.App/jobs@2025-07-01' = {
  name: '${baseName}-reconcile'
  location: location
  properties: {
    environmentId: environmentId
    workloadProfileName: 'Consumption'
    configuration: {
      triggerType: 'Schedule'
      replicaTimeout: 105
      replicaRetryLimit: 0
      scheduleTriggerConfig: {
        // Up to 1,488 scheduled attempts per 31-day month. Budget 105s each
        // for job and controller plus 30s cooldown at the configured size.
        // Immediate cleanup and overdue admission checks run independently.
        cronExpression: '*/30 * * * *'
        parallelism: 1
        replicaCompletionCount: 1
      }
      secrets: [
        { name: 'analysis-reconcile', value: analysisReconcileKey }
      ]
    }
    template: {
      containers: [
        {
          name: 'cleanup'
          image: controllerImage
          args: ['cleanup']
          resources: resources
          env: [audience, cleanupKey]
        }
      ]
    }
  }
  dependsOn: [controller]
}

// Use platform counters only. A failed request or unresolved overdue lease
// must produce a failed execution, without retaining guest or application logs.
resource failedCleanup 'Microsoft.Insights/metricAlerts@2018-03-01' = {
  name: '${baseName}-reconciliation-failed'
  location: 'global'
  properties: {
    description: 'Check sandbox cleanup and outstanding leases before resuming launches.'
    enabled: true
    severity: 1
    scopes: [cleanup.id]
    evaluationFrequency: 'PT1M'
    windowSize: 'PT15M'
    criteria: {
      'odata.type': 'Microsoft.Azure.Monitor.SingleResourceMultipleMetricCriteria'
      allOf: [
        {
          name: 'ReconciliationFailed'
          metricNamespace: 'Microsoft.App/jobs'
          metricName: 'Executions'
          dimensions: [
            { name: 'state', operator: 'Include', values: ['Failed'] }
          ]
          criterionType: 'StaticThresholdCriterion'
          timeAggregation: 'Total'
          operator: 'GreaterThan'
          threshold: 0
        }
      ]
    }
    actions: [{ actionGroupId: actionGroupId }]
  }
}

output controllerUrl string = origin
