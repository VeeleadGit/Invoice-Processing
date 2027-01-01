// Invoice Processing: every Azure resource, its settings and the code. Microsoft Graph and Business Central
// permissions are not here: the Azure setup page grants them.

@description('Short name used to build every resource name: 3-10 lowercase letters or digits.')
@minLength(3)
@maxLength(10)
param appName string

param location string = resourceGroup().location

@description('SharePoint site, for example https://contoso.sharepoint.com/sites/InvoiceProcessing')
param siteUrl string

@description('Azure OpenAI model. The version must match the model.')
param modelName string = 'gpt-4.1-mini'
param modelVersion string = '2025-04-14'
@description('Thousand tokens per minute.')
@minValue(10)
param modelCapacity int = 50

@description('Business Central environment name. Start with a sandbox.')
param bcEnvironment string = 'Sandbox'
@description('Company name exactly as shown in Business Central.')
param bcCompanyName string

@description('Origin of the installer page, allowed to run the setup check.')
param installerOrigin string = 'https://veeleadgit.github.io'

@description('The installer page turns this off first, gives the app its permissions, then installs the code.')
param installCode bool = true

param packageUri string = 'https://github.com/${loadJsonContent('release.json').repo}/releases/download/${loadJsonContent('release.json').tag}/app.zip'

var suffix = take(uniqueString(resourceGroup().id), 6)
var siteParts = split(replace(siteUrl, 'https://', ''), '/')
var spHost = siteParts[0]
var spSitePath = '/${join(filter(skip(siteParts, 1), part => !empty(part)), '/')}'
var deployContainer = 'app-package'
// Document Intelligence is not offered everywhere. South India uses Central India, so the data stays in India.
var documentRegions = [
  'australiaeast', 'brazilsouth', 'canadacentral', 'centralindia', 'centralus', 'eastasia', 'eastus', 'eastus2'
  'francecentral', 'germanywestcentral', 'italynorth', 'japaneast', 'japanwest', 'koreacentral', 'northcentralus'
  'northeurope', 'norwayeast', 'qatarcentral', 'southafricanorth', 'southcentralus', 'southeastasia', 'swedencentral'
  'switzerlandnorth', 'uaenorth', 'uksouth', 'westcentralus', 'westeurope', 'westus', 'westus2', 'westus3'
]
var documentLocation = contains(documentRegions, location) ? location : (location == 'southindia' ? 'centralindia' : 'eastus')
var openAiUserRole = '5e0bd9bd-7b93-4f28-af87-19fc36ad61bd' // Cognitive Services OpenAI User

resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: toLower('st${appName}${suffix}')
  location: location
  kind: 'StorageV2'
  sku: { name: 'Standard_LRS' }
  properties: {
    allowBlobPublicAccess: false
    minimumTlsVersion: 'TLS1_2'
    supportsHttpsTrafficOnly: true
  }
}

resource blobService 'Microsoft.Storage/storageAccounts/blobServices@2023-05-01' = {
  parent: storage
  name: 'default'
}

resource packageContainer 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = {
  parent: blobService
  name: deployContainer
}

var storageConnection = 'DefaultEndpointsProtocol=https;AccountName=${storage.name};AccountKey=${storage.listKeys().keys[0].value};EndpointSuffix=${environment().suffixes.storage}'

resource workspace 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: 'log-${appName}-${suffix}'
  location: location
  properties: { sku: { name: 'PerGB2018' }, retentionInDays: 30 }
}

resource insights 'Microsoft.Insights/components@2020-02-02' = {
  name: 'appi-${appName}-${suffix}'
  location: location
  kind: 'web'
  properties: { Application_Type: 'web', WorkspaceResourceId: workspace.id }
}

resource openAi 'Microsoft.CognitiveServices/accounts@2024-10-01' = {
  name: 'aoai-${appName}-${suffix}'
  location: location
  kind: 'OpenAI'
  sku: { name: 'S0' }
  properties: {
    customSubDomainName: 'aoai-${appName}-${suffix}'
    publicNetworkAccess: 'Enabled'
    disableLocalAuth: true // managed identity only, no API key
  }
}

resource model 'Microsoft.CognitiveServices/accounts/deployments@2024-10-01' = {
  parent: openAi
  name: modelName
  sku: { name: 'GlobalStandard', capacity: modelCapacity }
  properties: { model: { format: 'OpenAI', name: modelName, version: modelVersion } }
}

resource documentIntelligence 'Microsoft.CognitiveServices/accounts@2024-10-01' = {
  name: 'di-${appName}-${suffix}'
  location: documentLocation
  kind: 'FormRecognizer'
  sku: { name: 'S0' }
  properties: {
    customSubDomainName: 'di-${appName}-${suffix}'
    publicNetworkAccess: 'Enabled'
  }
}

resource plan 'Microsoft.Web/serverfarms@2024-04-01' = {
  name: 'plan-${appName}-${suffix}'
  location: location
  kind: 'functionapp'
  sku: { tier: 'FlexConsumption', name: 'FC1' }
  properties: { reserved: true }
}

resource func 'Microsoft.Web/sites@2024-04-01' = {
  name: 'func-${appName}-${suffix}'
  location: location
  kind: 'functionapp,linux'
  identity: { type: 'SystemAssigned' }
  properties: {
    serverFarmId: plan.id
    httpsOnly: true
    functionAppConfig: {
      deployment: {
        storage: {
          type: 'blobContainer'
          value: '${storage.properties.primaryEndpoints.blob}${deployContainer}'
          authentication: {
            type: 'StorageAccountConnectionString'
            storageAccountConnectionStringName: 'DEPLOYMENT_STORAGE_CONNECTION_STRING'
          }
        }
      }
      scaleAndConcurrency: { maximumInstanceCount: 40, instanceMemoryMB: 2048 }
      runtime: { name: 'node', version: '22' }
    }
    siteConfig: {
      minTlsVersion: '1.2'
      ftpsState: 'Disabled'
      cors: { allowedOrigins: [ 'https://${spHost}', installerOrigin ], supportCredentials: false }
      appSettings: [
        { name: 'AzureWebJobsStorage', value: storageConnection }
        { name: 'DEPLOYMENT_STORAGE_CONNECTION_STRING', value: storageConnection }
        { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', value: insights.properties.ConnectionString }
        { name: 'SP_HOSTNAME', value: spHost }
        { name: 'SP_SITE_PATH', value: spSitePath }
        { name: 'AOAI_ENDPOINT', value: openAi.properties.endpoint }
        { name: 'AOAI_DEPLOYMENT', value: model.name }
        { name: 'DOCINTEL_ENDPOINT', value: documentIntelligence.properties.endpoint }
        { name: 'DOCINTEL_KEY', value: documentIntelligence.listKeys().key1 }
        // Secret that Microsoft Graph sends back with each mail notification; the same on every redeployment.
        { name: 'MAIL_CLIENT_STATE', value: guid(resourceGroup().id, storage.listKeys().keys[0].value) }
        { name: 'BC_TENANT_ID', value: subscription().tenantId }
        { name: 'BC_ENVIRONMENT', value: bcEnvironment }
        { name: 'BC_COMPANY_NAME', value: bcCompanyName }
      ]
    }
  }
}

resource openAiAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: openAi
  name: guid(openAi.id, func.id, openAiUserRole)
  properties: {
    principalId: func.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', openAiUserRole)
  }
}

resource code 'Microsoft.Web/sites/extensions@2022-09-01' = if (installCode) {
  parent: func
  name: 'onedeploy'
  properties: { packageUri: packageUri, remoteBuild: false }
  dependsOn: [ packageContainer ]
}

output apiBaseUrl string = 'https://${func.properties.defaultHostName}/api'
output setupCheckUrl string = 'https://${func.properties.defaultHostName}/api/setup/check'
output functionAppName string = func.name
output functionAppResourceId string = func.id
output grantTo string = func.identity.principalId
output managedIdentityObjectId string = func.identity.principalId
output templateVersion string = loadJsonContent('release.json').tag
output keyLocation string = 'Azure portal > ${func.name} > Functions > App keys > default'
output nextSteps string = 'Azure resources are created. Permissions are NOT granted yet: use the Azure setup page (docs/TEMPLATE.md).'
