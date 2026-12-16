param baseName string
param identityId string
param controllerIdentityId string
param alertEmail string
param monthlyBudget int
param budgetStart string

resource actionGroup 'Microsoft.Insights/actionGroups@2023-01-01' = {
  name: '${baseName}-operators'
  location: 'global'
  properties: {
    groupShortName: take(baseName, 12)
    enabled: true
    emailReceivers: [
      {
        name: 'operator'
        emailAddress: alertEmail
        useCommonAlertSchema: true
      }
    ]
  }
}

// Azure Monitor rejects containsAny on operationName. Match one operation per rule.
var identityOperations = [
  { suffix: 'activity', operation: 'assign/action' }
  { suffix: 'write', operation: 'write' }
  { suffix: 'federation-write', operation: 'federatedIdentityCredentials/write' }
]

resource identityActivity 'Microsoft.Insights/activityLogAlerts@2020-10-01' = [for item in identityOperations: {
  name: '${baseName}-identity-${item.suffix}'
  location: 'global'
  properties: {
    enabled: true
    scopes: [identityId, controllerIdentityId]
    condition: {
      allOf: [
        { field: 'category', equals: 'Administrative' }
        {
          field: 'operationName'
          equals: 'Microsoft.ManagedIdentity/userAssignedIdentities/${item.operation}'
        }
      ]
    }
    actions: {
      actionGroups: [{ actionGroupId: actionGroup.id }]
    }
  }
}]

resource budget 'Microsoft.Consumption/budgets@2023-11-01' = {
  name: '${baseName}-monthly'
  properties: {
    amount: monthlyBudget
    category: 'Cost'
    timeGrain: 'Monthly'
    timePeriod: {
      startDate: '${budgetStart}T00:00:00Z'
    }
    notifications: {
      actualCost: {
        enabled: true
        operator: 'GreaterThanOrEqualTo'
        threshold: 100
        thresholdType: 'Actual'
        contactEmails: [alertEmail]
      }
    }
  }
}

output actionGroupId string = actionGroup.id
