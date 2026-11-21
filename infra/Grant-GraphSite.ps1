<#
.SYNOPSIS
    Gives the function app's managed identity write access to one SharePoint site through Graph, and prints that site's drive.

.DESCRIPTION
    Sites.Selected is an application permission that grants nothing by itself: the identity can then reach only the sites it is
    explicitly given. This script
      1. assigns Microsoft Graph's Sites.Selected app role to the managed identity (skipped if it is already assigned),
      2. grants the identity the 'write' role on the site (skipped if it already has it),
      3. prints the site's default document library as drives/{id}: the value for main.bicep's graphDrive parameter.

    It signs in with the Microsoft Graph PowerShell SDK (Microsoft.Graph.Authentication), asking for AppRoleAssignment.ReadWrite.All,
    Application.Read.All and Sites.FullControl.All. A Global Administrator (or Privileged Role Administrator plus SharePoint
    Administrator) has to consent to those once. It changes Entra ID and SharePoint permissions, so run it only when you mean to.

.PARAMETER SiteUrl
    The site the jobs run in, such as https://contoso.sharepoint.com/sites/E2e4ReflowJobs. Create it first (an empty team or
    communication site); nothing else should be kept in it.

.PARAMETER PrincipalId
    The managed identity's object id: main.bicep's principalId output, or
    az functionapp identity show --name <app> --resource-group <group> --query principalId.

.PARAMETER WhatIf
    Shows what would be granted without changing anything.

.EXAMPLE
    ./infra/Grant-GraphSite.ps1 -SiteUrl https://contoso.sharepoint.com/sites/E2e4ReflowJobs -PrincipalId 00000000-0000-0000-0000-000000000000
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [uri] $SiteUrl,

    [Parameter(Mandatory)]
    [guid] $PrincipalId
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$graphAppId = '00000003-0000-0000-c000-000000000000' # Microsoft Graph, the same in every tenant.

if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
    throw 'This script needs the Microsoft Graph PowerShell SDK: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
}
Import-Module Microsoft.Graph.Authentication
# Reuses a connection the caller already made (Connect-MgGraph, with these scopes) rather than signing in again.
if (-not (Get-MgContext)) {
    Connect-MgGraph -NoWelcome -Scopes 'AppRoleAssignment.ReadWrite.All', 'Application.Read.All', 'Sites.FullControl.All'
}

function Invoke-Graph([string] $Method, [string] $Path, $Body) {
    $uri = 'https://graph.microsoft.com/v1.0/' + $Path
    if ($null -eq $Body) {
        return Invoke-MgGraphRequest -Method $Method -Uri $uri -OutputType PSObject
    }
    return Invoke-MgGraphRequest -Method $Method -Uri $uri -Body ($Body | ConvertTo-Json -Depth 5) -ContentType 'application/json' -OutputType PSObject
}

# The identity, and Graph's Sites.Selected role.
$identity = Invoke-Graph GET "servicePrincipals/$PrincipalId"
$graph = (Invoke-Graph GET "servicePrincipals?`$filter=appId eq '$graphAppId'&`$select=id,appRoles").value[0]
$sitesSelected = $graph.appRoles | Where-Object { $_.value -eq 'Sites.Selected' -and $_.allowedMemberTypes -contains 'Application' }
Write-Host "Managed identity: $($identity.displayName) (app id $($identity.appId))"

# 1. The app role.
$assigned = (Invoke-Graph GET "servicePrincipals/$PrincipalId/appRoleAssignments").value |
    Where-Object { $_.resourceId -eq $graph.id -and $_.appRoleId -eq $sitesSelected.id }
if ($assigned) {
    Write-Host 'Sites.Selected is already assigned.'
}
elseif ($PSCmdlet.ShouldProcess($identity.displayName, 'Assign the Microsoft Graph Sites.Selected application permission')) {
    Invoke-Graph POST "servicePrincipals/$PrincipalId/appRoleAssignments" @{
        principalId = $PrincipalId
        resourceId  = $graph.id
        appRoleId   = $sitesSelected.id
    } | Out-Null
    Write-Host 'Assigned Sites.Selected.'
}

# 2. The site permission.
$site = Invoke-Graph GET ("sites/{0}:{1}" -f $SiteUrl.Host, $SiteUrl.AbsolutePath.TrimEnd('/'))
Write-Host "Site: $($site.displayName) ($($site.webUrl))"
$granted = (Invoke-Graph GET "sites/$($site.id)/permissions").value | Where-Object {
    $grantees = @($_.PSObject.Properties['grantedToIdentitiesV2'] ? $_.grantedToIdentitiesV2 : @()) + @($_.PSObject.Properties['grantedToIdentities'] ? $_.grantedToIdentities : @())
    $grantees | Where-Object { $_.PSObject.Properties['application'] -and $_.application.id -eq $identity.appId }
}
if ($granted) {
    Write-Host "The identity already has a permission on the site ($(@($granted)[0].roles -join ', '))."
}
elseif ($PSCmdlet.ShouldProcess($site.webUrl, "Grant $($identity.displayName) the write role")) {
    Invoke-Graph POST "sites/$($site.id)/permissions" @{
        roles               = @('write')
        grantedToIdentities = @(@{ application = @{ id = $identity.appId; displayName = $identity.displayName } })
    } | Out-Null
    Write-Host 'Granted write on the site.'
}

# 3. The drive.
$drive = Invoke-Graph GET "sites/$($site.id)/drive?`$select=id,name"
Write-Host ''
Write-Host "graphDrive = drives/$($drive.id)   ($($drive.name))"
Write-Host 'Pass it to the deployment: --parameters graphDrive=drives/<id>'
