<#
.SYNOPSIS
    Registers the API app that lets the hosted service recalculate workbooks as the caller (On-Behalf-Of), with no secret.

.DESCRIPTION
    The Excel API accepts only delegated permissions, so the function app cannot use its own identity for recalc. Instead callers
    sign in for this API, and the app exchanges their token On-Behalf-Of them for Graph. This script sets up that API app
    registration, and is safe to run again (it finds what already exists):

      1. an app registration "E2e4.Office.Reflow API" (single tenant) with the identifier URI api://{appId}, v2.0 access tokens,
         and one delegated scope, access_as_user;
      2. the client app (the demo's app registration) pre-authorised for that scope, so signing in asks for no further consent;
      3. delegated Graph permissions Files.ReadWrite and User.Read, with tenant-wide admin consent, which the exchange needs;
      4. a federated identity credential that trusts the function app's managed identity, so the app proves who it is with a token
         from that identity instead of a client secret or certificate.

    It uses the Azure CLI (az ad, az rest), signed in as an administrator who can register apps and grant admin consent. It changes
    Entra ID, so run it only when you mean to. At the end it prints the apiClientId for main.bicep and the scope for the demo.

.PARAMETER PrincipalId
    The function app's managed identity object id: main.bicep's principalId output.

.PARAMETER ClientAppId
    The application (client) id of the app registration callers sign in with (the demo's public client).

.EXAMPLE
    ./infra/Register-ReflowApi.ps1 -PrincipalId <principalId> -ClientAppId <client app id>
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [guid] $PrincipalId,

    [Parameter(Mandatory)]
    [guid] $ClientAppId,

    [string] $DisplayName = 'E2e4.Office.Reflow API'
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$graphAppId = '00000003-0000-0000-c000-000000000000'
$filesReadWrite = '5c28f0bf-8a70-41f1-8ab2-9032436ddb65' # Graph delegated Files.ReadWrite
$userRead = 'e1fe6dd8-ba31-4d61-89e7-88639da4683d' # Graph delegated User.Read
$ficName = 'function-app-managed-identity'

function Invoke-Az {
    $output = & az @args --only-show-errors
    if ($LASTEXITCODE -ne 0) { throw "az $($args -join ' ') failed." }
    return $output
}

function Invoke-GraphPatch([string] $Path, $Body) {
    $file = New-TemporaryFile
    try {
        $Body | ConvertTo-Json -Depth 10 | Set-Content -Path $file -Encoding utf8NoBOM
        Invoke-Az rest --method PATCH --url "https://graph.microsoft.com/v1.0/$Path" --headers 'Content-Type=application/json' --body "@$file" | Out-Null
    }
    finally {
        Remove-Item $file
    }
}

$tenantId = Invoke-Az account show --query tenantId -o tsv

# 1. The app registration and its scope.
$app = Invoke-Az ad app list --display-name $DisplayName --query '[0]' -o json | ConvertFrom-Json
if ($null -eq $app) {
    $app = Invoke-Az ad app create --display-name $DisplayName --sign-in-audience AzureADMyOrg -o json | ConvertFrom-Json
    Write-Host "Created the app registration $DisplayName ($($app.appId))."
}
else {
    Write-Host "Found the app registration $DisplayName ($($app.appId))."
}
$app = Invoke-Az ad app show --id $app.appId -o json | ConvertFrom-Json
Invoke-Az ad app update --id $app.appId --identifier-uris "api://$($app.appId)" | Out-Null

$scope = $app.api.oauth2PermissionScopes | Where-Object { $_.value -eq 'access_as_user' } | Select-Object -First 1
$scopeId = if ($scope) { $scope.id } else { [guid]::NewGuid().ToString() }
Invoke-GraphPatch "applications/$($app.id)" @{
    api = @{
        requestedAccessTokenVersion = 2
        oauth2PermissionScopes      = @(@{
                id                      = $scopeId
                value                   = 'access_as_user'
                type                    = 'User'
                isEnabled               = $true
                adminConsentDisplayName = 'Use E2e4 Office Reflow as you'
                adminConsentDescription = 'Lets the app recalculate workbooks in your OneDrive on your behalf.'
                userConsentDisplayName  = 'Use E2e4 Office Reflow as you'
                userConsentDescription  = 'Lets the app recalculate workbooks in your OneDrive on your behalf.'
            })
    }
    requiredResourceAccess = @(@{
            resourceAppId  = $graphAppId
            resourceAccess = @(
                @{ id = $filesReadWrite; type = 'Scope' },
                @{ id = $userRead; type = 'Scope' })
        })
}
Write-Host 'Set the identifier URI, the access_as_user scope, v2.0 tokens and the Graph permissions.'

# 2. Pre-authorise the client for the scope (only once the scope exists).
Invoke-GraphPatch "applications/$($app.id)" @{
    api = @{
        preAuthorizedApplications = @(@{ appId = $ClientAppId.ToString(); delegatedPermissionIds = @($scopeId) })
    }
}
Write-Host "Pre-authorised the client $ClientAppId."

# 3. The service principal and admin consent for the Graph permissions.
$sp = Invoke-Az ad sp list --filter "appId eq '$($app.appId)'" --query '[0]' -o json | ConvertFrom-Json
if ($null -eq $sp) {
    Invoke-Az ad sp create --id $app.appId | Out-Null
    Write-Host 'Created the service principal.'
}
Start-Sleep -Seconds 10 # Let the new service principal replicate before consenting.
Invoke-Az ad app permission admin-consent --id $app.appId | Out-Null
Write-Host 'Granted admin consent for Files.ReadWrite and User.Read.'

# 4. Trust the managed identity instead of a secret.
$existing = Invoke-Az ad app federated-credential list --id $app.appId --query "[?name=='$ficName']" -o json | ConvertFrom-Json
if (@($existing).Count -eq 0) {
    $file = New-TemporaryFile
    try {
        @{
            name        = $ficName
            issuer      = "https://login.microsoftonline.com/$tenantId/v2.0"
            subject     = $PrincipalId.ToString()
            description = 'The E2e4.Office.Reflow function app proves the API app''s identity with its managed identity.'
            audiences   = @('api://AzureADTokenExchange')
        } | ConvertTo-Json | Set-Content -Path $file -Encoding utf8NoBOM
        Invoke-Az ad app federated-credential create --id $app.appId --parameters "@$file" | Out-Null
    }
    finally {
        Remove-Item $file
    }
    Write-Host 'Added the federated identity credential for the managed identity.'
}
else {
    Write-Host 'The federated identity credential already exists.'
}

Write-Host ''
Write-Host "apiClientId = $($app.appId)"
Write-Host "Deploy with: --parameters graphDrive=<drive> apiClientId=$($app.appId)"
Write-Host "Demo scope:  --api-scope api://$($app.appId)/access_as_user"
