<#
.SYNOPSIS
Creates an Entra ID App Registration with the 11 Delegated Microsoft Graph permissions.
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$TenantId,
    [string]$DisplayName = "foundry-graph-tool-sample",
    [string]$RedirectUri = "http://localhost:8000/auth/callback"
)

$ErrorActionPreference = "Stop"

$GraphAppId = "00000003-0000-0000-c000-000000000000"
$RequiredScopes = @(
    "User.Read",
    "Calendars.Read",
    "Chat.Read",
    "Channel.ReadBasic.All",
    "ChannelMessage.Read.All",
    "Team.ReadBasic.All",
    "OnlineMeetings.Read",
    "OnlineMeetingTranscript.Read.All",
    "Files.Read.All",
    "Files.ReadWrite.All",
    "Sites.Read.All"
)

Write-Host "Ensuring az CLI is signed in to tenant $TenantId ..."
$currentTenant = az account show --query tenantId -o tsv 2>$null
if ($currentTenant -ne $TenantId) {
    az login --tenant $TenantId | Out-Null
}

Write-Host "Resolving Microsoft Graph Delegated permission IDs..."
$graphSp = az ad sp show --id $GraphAppId --query "oauth2PermissionScopes[].{id:id,value:value}" -o json | ConvertFrom-Json
$scopeMap = @{}
foreach ($s in $graphSp) {
    $scopeMap[$s.value] = $s.id
}

$resourceAccess = @()
foreach ($scope in $RequiredScopes) {
    if (-not $scopeMap.ContainsKey($scope)) {
        throw "Could not resolve Graph scope ID for '$scope'."
    }
    $resourceAccess += @{
        id   = $scopeMap[$scope]
        type = "Scope"
    }
}

$requiredResourceAccess = @(
    @{
        resourceAppId  = $GraphAppId
        resourceAccess = $resourceAccess
    }
)
$tempJson = [System.IO.Path]::GetTempFileName()
$requiredResourceAccess | ConvertTo-Json -Depth 5 | Set-Content -Path $tempJson -Encoding utf8

try {
    Write-Host "Creating Entra App Registration '$DisplayName'..."
    $app = az ad app create `
        --display-name $DisplayName `
        --sign-in-audience "AzureADMyOrg" `
        --web-redirect-uris $RedirectUri `
        --required-resource-accesses "@$tempJson" `
        -o json | ConvertFrom-Json

    $appId = $app.appId
    Write-Host "Creating client secret (valid 1 year)..."
    $cred = az ad app credential reset --id $appId --display-name "sample-secret" --years 1 -o json | ConvertFrom-Json

    Write-Host ""
    Write-Host "=== Entra ID App Registration Ready ===" -ForegroundColor Green
    Write-Host "ENTRA_TENANT_ID=$TenantId"
    Write-Host "ENTRA_CLIENT_ID=$appId"
    Write-Host "ENTRA_CLIENT_SECRET=$($cred.password)"
    Write-Host "ENTRA_REDIRECT_URI=$RedirectUri"
    Write-Host ""
    Write-Host "Note: If any scope requires admin consent in your tenant, run:"
    Write-Host "  az ad app permission admin-consent --id $appId"
}
finally {
    Remove-Item -Path $tempJson -Force -ErrorAction SilentlyContinue
}
