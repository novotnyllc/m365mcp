// Deploy this module alone before the first disk import. Data-plane provisioning
// uses a trusted release identity outside this template. Never link the group
// to a managed environment or network, including on subsequent PUTs.
@minLength(3)
@maxLength(20)
param baseName string = 'm365mcp'

resource group 'Microsoft.App/sandboxGroups@2026-07-01' = {
  name: '${baseName}-analysis'
  location: 'eastus2'
  properties: {}
}

output groupName string = group.name
output groupId string = group.id
