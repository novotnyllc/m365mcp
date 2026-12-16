param baseName string
param identityId string
param alertEmail string
param monthlyBudget int
param budgetStart string = utcNow('yyyy-MM-01')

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

resource identityActivity 'Microsoft.Insights/activityLogAlerts@2020-10-01' = {
  name: '${baseName}-identity-activity'
  location: 'global'
  properties: {
    enabled: true
    scopes: [identityId]
    condition: {
      allOf: [
        { field: 'category', equals: 'Administrative' }
        {
          field: 'operationName'
          containsAny: [
            'Microsoft.ManagedIdentity/userAssignedIdentities/assign/action'
            'Microsoft.ManagedIdentity/userAssignedIdentities/write'
            'Microsoft.ManagedIdentity/userAssignedIdentities/federatedIdentityCredentials/write'
          ]
        }
      ]
    }
    actions: {
      actionGroups: [{ actionGroupId: actionGroup.id }]
    }
  }
}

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
