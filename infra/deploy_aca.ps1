<#
.SYNOPSIS
Builds and deploys the FastAPI Chat + Foundry Graph Function Calling app to Azure Container Apps.
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$SubscriptionId,
    [Parameter(Mandatory = $true)]
    [string]$TenantId,
    [string]$ResourceGroup = "rg-foundry-graph-sample",
    [string]$Location = "eastus2",
    [string]$EnvironmentName = "cae-foundry-graph-sample",
    [string]$AppName = "ca-foundry-graph-sample",
    [Parameter(Mandatory = $true)]
    [string]$FoundryProjectEndpoint,
    [string]$FoundryAgentName = "graph-daily-report-agent",
    [string]$EntraClientId = "",
    [string]$EntraClientSecret = ""
)

$ErrorActionPreference = "Stop"
$env:PYTHONUTF8 = "1"
$env:PYTHONIOENCODING = "utf-8"

Write-Host "Setting Azure subscription to $SubscriptionId ..."
az account set --subscription $SubscriptionId

Write-Host "Ensuring resource group $ResourceGroup exists in $Location ..."
az group create --name $ResourceGroup --location $Location --output none

Write-Host "Deploying Container App '$AppName' from local Dockerfile..."
az containerapp up `
    --name $AppName `
    --resource-group $ResourceGroup `
    --environment $EnvironmentName `
    --location $Location `
    --source . `
    --ingress external `
    --target-port 8000

Write-Host "Enabling System-Assigned Managed Identity for Foundry access..."
$principalId = az containerapp identity assign `
    --name $AppName `
    --resource-group $ResourceGroup `
    --system-assigned `
    --query principalId -o tsv

$fqdn = az containerapp show `
    --name $AppName `
    --resource-group $ResourceGroup `
    --query "properties.configuration.ingress.fqdn" -o tsv

$redirectUri = "https://$fqdn/auth/callback"

$envVars = @(
    "FOUNDRY_PROJECT_ENDPOINT=$FoundryProjectEndpoint",
    "FOUNDRY_AGENT_NAME=$FoundryAgentName",
    "AZURE_SUBSCRIPTION_ID=$SubscriptionId",
    "ENTRA_TENANT_ID=$TenantId",
    "ENTRA_REDIRECT_URI=$redirectUri",
    "MOCK_MODE=false"
)
if ($EntraClientId) {
    $envVars += "ENTRA_CLIENT_ID=$EntraClientId"
}
if ($EntraClientSecret) {
    az containerapp secret set `
        --name $AppName `
        --resource-group $ResourceGroup `
        --secrets "entra-client-secret=$EntraClientSecret" `
        --output none
    $envVars += "ENTRA_CLIENT_SECRET=secretref:entra-client-secret"
}

az containerapp update `
    --name $AppName `
    --resource-group $ResourceGroup `
    --min-replicas 1 `
    --set-env-vars @envVars `
    --output none

Write-Host ""
Write-Host "=== Container App Deployed ===" -ForegroundColor Green
Write-Host "App URL:               https://$fqdn"
Write-Host "Managed Identity OID:  $principalId"
Write-Host "OAuth Redirect URI:    $redirectUri"
Write-Host ""
Write-Host "Next steps:"
Write-Host "  1. Grant 'Foundry User' (53ca6127-db72-4b80-b1b0-d745d6d5456d) role on your Foundry account to Managed Identity: $principalId"
Write-Host "  2. Add '$redirectUri' to your Entra App Registration web redirect URIs."
