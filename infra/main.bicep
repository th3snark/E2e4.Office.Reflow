// E2e4.Office.Reflow on Azure Functions (Flex Consumption), deployed into an existing resource group:
//
//   az group create --name <resource-group> --location <region>
//   az deployment group what-if --resource-group <resource-group> --template-file infra/main.bicep
//   az deployment group create  --resource-group <resource-group> --template-file infra/main.bicep
//
// Everything signs in with the function app's system-assigned managed identity: no keys, connection strings or secrets. Graph access
// is granted separately (infra/Grant-GraphSite.ps1), because it is a Graph permission, not an Azure resource.
//
// The function app and storage account names must be unique across Azure, so their defaults end in a hash of the resource group's id.
// Once deployed, keep passing the same names (infra/main.parameters.json), or a redeployment creates new resources.

targetScope = 'resourceGroup'

@description('Where to put everything. Defaults to the resource group\'s region; it must offer Flex Consumption.')
param location string = resourceGroup().location

@description('The function app\'s name, which is also its host name (<name>.azurewebsites.net). Unique across Azure.')
param functionAppName string = 'func-reflow-${uniqueString(resourceGroup().id)}'

@description('The storage account\'s name: 3 to 24 lowercase letters and digits, unique across Azure.')
@minLength(3)
@maxLength(24)
param storageAccountName string = 'streflow${uniqueString(resourceGroup().id)}'

@description('The Application Insights resource\'s name.')
param appInsightsName string = 'appi-reflow'

@description('The Log Analytics workspace behind Application Insights.')
param logAnalyticsName string = 'log-reflow'

@description('The drive Graph works in, as drives/{drive-id}: the document library of the site the identity is granted. Grant-GraphSite.ps1 prints it. Empty until then; jobs fail until it is set.')
param graphDrive string = ''

@description('The client id of the API app registration (infra/Register-ReflowApi.ps1) that recalc callers sign in for. Empty: the host refuses recalc, because the Excel API does not accept app identities.')
param apiClientId string = ''

@description('The most instances each function group may scale out to. Kept low so that Graph does not throttle.')
@minValue(1)
@maxValue(1000)
param maximumInstanceCount int = 2

@description('Memory per instance, in MB (512, 2048 or 4096). Graph does the heavy work, so the smallest size is enough.')
@allowed([512, 2048, 4096])
param instanceMemoryMB int = 512

@description('The most log data Log Analytics ingests per day, in GB, so that verbose logging cannot run up a bill.')
param dailyLogCapGb string = '0.1'

param tags object = {
  project: 'E2e4.Office.Reflow'
}

var deploymentContainerName = 'app-package'
var jobContainerName = 'reflow-jobs' // Startup.JobContainerName
var jobQueueName = 'reflow-jobs' // JobFunctions.QueueName

// Built-in role ids (https://learn.microsoft.com/azure/role-based-access-control/built-in-roles).
var storageBlobDataOwner = 'b7e6dc6d-f1e8-4753-8033-0f276bb0955b'
var storageQueueDataContributor = '974c5e8b-45b9-4653-ba55-5f855dd0fb88'
var monitoringMetricsPublisher = '3913510d-42f4-4e42-8a64-420c390055eb'

resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: storageAccountName
  location: location
  tags: tags
  kind: 'StorageV2'
  sku: {
    name: 'Standard_LRS'
  }
  properties: {
    accessTier: 'Hot'
    allowBlobPublicAccess: false
    allowSharedKeyAccess: false // Managed identity only.
    defaultToOAuthAuthentication: true
    minimumTlsVersion: 'TLS1_2'
    supportsHttpsTrafficOnly: true
  }

  resource blobService 'blobServices' = {
    name: 'default'

    resource deploymentContainer 'containers' = {
      name: deploymentContainerName
    }

    resource jobContainer 'containers' = {
      name: jobContainerName
    }
  }

  resource queueService 'queueServices' = {
    name: 'default'

    resource jobQueue 'queues' = {
      name: jobQueueName
    }

    resource poisonQueue 'queues' = {
      name: '${jobQueueName}-poison'
    }
  }

  // A backstop for the clean-up timer: job blobs go after two days even if the app stops running.
  resource lifecycle 'managementPolicies' = {
    name: 'default'
    properties: {
      policy: {
        rules: [
          {
            name: 'delete-old-jobs'
            enabled: true
            type: 'Lifecycle'
            definition: {
              filters: {
                blobTypes: ['blockBlob']
                prefixMatch: ['${jobContainerName}/']
              }
              actions: {
                baseBlob: {
                  delete: {
                    daysAfterModificationGreaterThan: 2
                  }
                }
              }
            }
          }
        ]
      }
    }
  }
}

resource logAnalytics 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: logAnalyticsName
  location: location
  tags: tags
  properties: {
    sku: {
      name: 'PerGB2018'
    }
    retentionInDays: 30
    workspaceCapping: {
      dailyQuotaGb: json(dailyLogCapGb)
    }
  }
}

resource appInsights 'Microsoft.Insights/components@2020-02-02' = {
  name: appInsightsName
  location: location
  tags: tags
  kind: 'web'
  properties: {
    Application_Type: 'web'
    WorkspaceResourceId: logAnalytics.id
    DisableLocalAuth: true // Telemetry is sent with the managed identity.
  }
}

resource plan 'Microsoft.Web/serverfarms@2024-04-01' = {
  name: 'asp-${functionAppName}'
  location: location
  tags: tags
  kind: 'functionapp'
  sku: {
    name: 'FC1'
    tier: 'FlexConsumption'
  }
  properties: {
    reserved: true // Linux.
  }
}

resource functionApp 'Microsoft.Web/sites@2024-04-01' = {
  name: functionAppName
  location: location
  tags: tags
  kind: 'functionapp,linux'
  identity: {
    type: 'SystemAssigned'
  }
  properties: {
    serverFarmId: plan.id
    httpsOnly: true
    functionAppConfig: {
      deployment: {
        storage: {
          type: 'blobContainer'
          value: '${storage.properties.primaryEndpoints.blob}${deploymentContainerName}'
          authentication: {
            type: 'SystemAssignedIdentity'
          }
        }
      }
      scaleAndConcurrency: {
        maximumInstanceCount: maximumInstanceCount
        instanceMemoryMB: instanceMemoryMB
      }
      runtime: {
        name: 'dotnet-isolated'
        version: '11.0'
      }
    }
    siteConfig: {
      minTlsVersion: '1.2'
      appSettings: [
        // The host and the job store both read this and sign in with the system-assigned identity (Startup.CreateJobContainer).
        {
          name: 'AzureWebJobsStorage__accountName'
          value: storage.name
        }
        {
          name: 'APPLICATIONINSIGHTS_CONNECTION_STRING'
          value: appInsights.properties.ConnectionString
        }
        {
          name: 'APPLICATIONINSIGHTS_AUTHENTICATION_STRING'
          value: 'Authorization=AAD'
        }
        {
          name: 'Reflow__Drive'
          value: graphDrive
        }
        {
          name: 'Reflow__TenantId'
          value: subscription().tenantId
        }
        {
          name: 'Reflow__ApiClientId'
          value: apiClientId
        }
      ]
    }
  }
}

resource blobOwner 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(storage.id, functionApp.id, storageBlobDataOwner)
  scope: storage
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', storageBlobDataOwner)
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

resource queueContributor 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(storage.id, functionApp.id, storageQueueDataContributor)
  scope: storage
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', storageQueueDataContributor)
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

resource metricsPublisher 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(appInsights.id, functionApp.id, monitoringMetricsPublisher)
  scope: appInsights
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', monitoringMetricsPublisher)
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

@description('The function app\'s name, for func azure functionapp publish.')
output functionAppName string = functionApp.name

@description('The API\'s base URL, for the demo\'s --service.')
output serviceUrl string = 'https://${functionApp.properties.defaultHostName}/api'

@description('The managed identity\'s object id, for Grant-GraphSite.ps1.')
output principalId string = functionApp.identity.principalId
