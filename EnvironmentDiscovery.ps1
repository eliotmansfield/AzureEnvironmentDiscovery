param(
  [string]$Tenant
)
#This tool will run Graph API queries against a tenant or specific subscriptions in a tenant and generate a formatted Excel Spreadsheet with the results in the current folder.
#Copy this file to a local folder, say c:\code  You may need to run "set-ExecutionPolicy -scope CurrentUser -ExecutionPolicy Unrestricted"
#usage: ./EnvironmentDiscovery.ps1 -Tenant "xxxxx-xxxxxx-xxxxxx" #Customer's tenant
#v1

if (-not $Tenant) {
  Write-Host "Tenant ID not provided. Using default or prompting..."
  # Optionally, prompt the user:
  $Tenant = Read-Host "Enter Tenant ID:"
  # or hard code the tenant id
  #$tenant = "xxxxx-xxxxxx-xxxxxx" #Customer's hard coded tenant
}



# Excel Module documentation https://github.com/dfinke/ImportExcel
write-host "Installing Excel Module....you will need to accept untrusted source."
#Install-Module -Name ImportExcel
write-host "Checking the correct PS modules are installed..." -ForegroundColor Yellow
if (-not (Get-Module ImportExcel -ListAvailable)) {
  Write-Host "Installing missing PS modules...." -ForegroundColor Yellow
  Install-Module ImportExcel -Scope CurrentUser -Force
  Write-Host "Install Completed" -ForegroundColor Green
}
else {
  Write-Host "Modules already installed" -ForegroundColor Green
}



login-azaccount -Tenant $Tenant


$sublist = Get-AzSubscription -TenantId $tenant

# Display the list of subscriptions with indexes
for ($i = 0; $i -lt $sublist.Count; $i++) {
  Write-Host "[$i] $($sublist[$i].Name) - $($sublist[$i].Id)"
}

# Prompt user to select one or more subscriptions
write-host ""
$selection = Read-Host "Enter the numbers corresponding to the subscriptions you want to select, separated by commas (e.g., 0,1,2) or Press Enter for TENANT WIDE search"

# Split the input into an array and trim any whitespace
$selectedIndexes = $selection -split ',' | ForEach-Object { $_.Trim() }

# Validate and process the selection
$subscriptions = @()

foreach ($index in $selectedIndexes) {
  if ($index -match '^\d+$' -and [int]$index -lt $sublist.Count) {
    $subscriptions += $sublist[$index]
  }
}

if ($subscriptions.Count -gt 0) {
  foreach ($subscription in $subscriptions) {
    Write-Host "   Selected subscription: $($subscription.Name)" -ForegroundColor DarkMagenta
  }
}
else {
  Write-Host "  No valid subscriptions selected - Continuing with tenant-wide context." -ForegroundColor DarkMagenta
}


$tenantdomain = ((Get-AzTenant -TenantId $tenant).ExtendedProperties.DefaultDomain -split "\.")[0]  #extract out the tenant domain name to use as file name.
$outputExcel = ".\$($tenantdomain)-discovery.xlsx"

write-host "About to delete the existing spreadsheet for Tenant: $outputexcel" -ForegroundColor red
pause
Remove-Item $outputExcel -ErrorAction SilentlyContinue




write-host "Dump Management Groups..." -ForegroundColor Green
$Query = @"
Resourcecontainers
| where type == "microsoft.management/managementgroups"
| project name,properties['details']['parent']['name'],properties['details']['managementGroupAncestorsChain'][0]['displayName']
|order by name
"@
$scratch1 = Search-AzGraph -Query $query -UseTenantScope -First 1000
if ($scratch1.count -eq "0") { write-host "  No management groups found." -ForegroundColor DarkMagenta }
else {
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "ManGroups" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "ManGroups" 
}




$results = @()
$Query = @"
resourcecontainers | where type == "microsoft.resources/subscriptions" | project subscriptionId,name, properties.subscriptionPolicies.quotaId
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump subscription types, such as CSP , EA etc for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Sort-Object -Property 'properties_subscriptionPolicies_quotaId' -Descending | Export-Excel -Path $outputExcel -WorkSheetName "Subscriptions" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Subscriptions"
}
else {
  foreach ($Sub in $subscriptions ) {
    write-host "Dump subscription types, such as CSP , EA etc for subscription id $($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) | Sort-Object -Property 'properties_subscriptionPolicies_quotaId' -Descending 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "Subscriptions" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Subscriptions"
}

#Management Group and Subscription Structure
write-host "Dump Management Groups and Subscription structure..." -ForegroundColor Green
$results = @()
$Query = @"
ResourceContainers
| where type == 'microsoft.management/managementgroups'
| extend mgName = name, `
         mgDisplayName = tostring(properties.displayName), `
         parentManagementGroup = tostring(properties.details.parent.name), `
         topLevelManagementGroup = tostring(properties.details.managementGroupAncestorsChain[0].displayName)
| extend mgId = tostring(name)
| join kind=leftouter (
    ResourceContainers
    | where type == 'microsoft.resources/subscriptions'
    | extend managementGroupId = tostring(properties.managementGroupAncestorsChain[0].name)
    | project subscriptionName = name, subscriptionId, managementGroupId
) on `$left.mgId == `$right.managementGroupId
| project mgName, mgDisplayName, parentManagementGroup, topLevelManagementGroup, subscriptionName, subscriptionId
| order by mgName
"@


$scratch1 = Search-AzGraph -Query $query -UseTenantScope -First 1000
if ($scratch1.count -eq "0") { write-host "  No management groups found." -ForegroundColor DarkMagenta }
else {
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "MGandSubs" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "MGandSubs" 
}



$results = @()
$Query = @"
AdvisorResources
| where type == 'microsoft.advisor/recommendations'
| where properties.category == 'Cost'
| extend
  resources = tostring(properties.resourceMetadata.resourceId),
  savings = todouble(properties.extendedProperties.savingsAmount),
  solution = tostring(properties.shortDescription.solution),
  currency = tostring(properties.extendedProperties.savingsCurrency)
| summarize
  dcount(resources),
  bin(sum(savings), 0.01)
  by solution, currency
| project solution, dcount_resources, sum_savings, currency
| order by sum_savings desc
"@


if ($subscriptions.Count -eq 0) {
  write-host "Dump Azure Advisor Report for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Sort-Object -Property 'sum_savings' -Descending | Export-Excel -Path $outputExcel -WorkSheetName "AzureAdvisor" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "AzureAdvisor" 
}
else {
  foreach ($Sub in $subscriptions) {
    
    write-host "Dump Azure Advisor Report for for subscription: $($Sub.Name)" -ForegroundColor Green
    $queryResults = (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) | Sort-Object -Property 'sum_savings' -Descending
    
    foreach ($result in $queryResults) {
      $result | Add-Member -MemberType NoteProperty -Name "SubscriptionName" -Value $Sub.Name #Modify the results to include the subscription name for clarity
    }
    $results += $queryResults     
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "AzureAdvisor" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "AzureAdvisor"
}




$results = @()
$Query = @"
ServiceHealthResources
| where type =~ 'Microsoft.ResourceHealth/events'
| extend eventType = properties.EventType, status = properties.Status, description = properties.Title, trackingId = properties.TrackingId, summary = properties.Summary, priority = properties.Priority, impactStartTime = properties.ImpactStartTime, impactMitigationTime = properties.ImpactMitigationTime
| where (eventType in ('HealthAdvisory', 'SecurityAdvisory', 'PlannedMaintenance') and impactMitigationTime > now()) or (eventType == 'ServiceIssue' and status == 'Active')
| join kind=leftouter (ResourceContainers | where type == 'microsoft.resources/subscriptions' | project subscriptionId = subscriptionId, subscriptionName = name) on subscriptionId
| project subscriptionName, eventType, status, description, trackingId, summary, priority, impactStartTime, impactMitigationTime
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump active service health info for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "ServiceHealth" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "ServiceHealth"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump active service health info for subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "ServiceHealth" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "ServiceHealth"
}


$results = @()
$Query = @"
resources
| join kind=inner (resourceContainers
                   | where type == "microsoft.resources/subscriptions"
                   | project subscriptionId, subscriptionName = name)
  on subscriptionId
| summarize UniqueResourceTypes = count() by subscriptionName, type
| order by subscriptionName, UniqueResourceTypes desc
"@
if ($subscriptions.Count -eq 0) {
  write-host "Dump unique resource type count Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "QtyResourceTypes" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "QtyResourceTypes"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump unique resource type count subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "QtyResourceTypes" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "QtyResourceTypes"
}


$results = @()
$Query = @"
Resources
| where type =~ 'microsoft.compute/virtualmachines'
| extend nics=array_length(properties.networkProfile.networkInterfaces), subscriptionId = subscriptionId, resourceGroup = resourceGroup
| mv-expand nic=properties.networkProfile.networkInterfaces
| where nics == 1 or nic.properties.primary =~ 'true' or isempty(nic)
| project vmId = id, vmName = name, vmSize=tostring(properties.hardwareProfile.vmSize), nicId = tostring(nic.id), subscriptionId, resourceGroup
| join kind=leftouter (
  Resources
  | where type =~ 'microsoft.network/networkinterfaces'
  | extend ipConfigsCount=array_length(properties.ipConfigurations)
  | mv-expand ipconfig=properties.ipConfigurations
  | where ipConfigsCount == 1 or ipconfig.properties.primary =~ 'true'
  | project nicId = id, 
           publicIpId = tostring(ipconfig.properties.publicIPAddress.id),
           privateIpAddress = tostring(ipconfig.properties.privateIPAddress),
           subnetId = tostring(ipconfig.properties.subnet.id))
  on nicId
| project-away nicId1
| summarize by vmId, vmName, vmSize, nicId, publicIpId, privateIpAddress, subnetId, subscriptionId, resourceGroup
| join kind=leftouter (
  Resources
  | where type =~ 'microsoft.network/publicipaddresses'
  | project publicIpId = id, publicIpName = name, PublicIP = properties.ipAddress)
on publicIpId
| project-away publicIpId1
| extend subnetName = tostring(split(subnetId, '/')[10]),
         vnetName = tostring(split(subnetId, '/')[8])
| join kind=leftouter (
  resourcecontainers
  | where type == 'microsoft.resources/subscriptions'
  | project subscriptionId, subscriptionName = name)
on subscriptionId
| extend publicIpAddress =
    iff(isnull(PublicIP),
        iff(isnotnull(publicIpName),
            "No public IP returned but if public IP name is populated VM might be powered down",
            "No public IP"),
        PublicIP)
| project subscriptionName, resourceGroup, vmName, vmSize, privateIpAddress, publicIpAddress, publicIpName, vnetName, subnetName
"@


if ($subscriptions.Count -eq 0) {
  write-host "Dump VMs and IPs for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $Query -UseTenantScope -First 1000) | Sort-Object -Property 'publicIpAddress' -Descending | Export-Excel -Path $outputExcel -WorkSheetName "VMs" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VMs" 
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump VMs and IPs for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) | Sort-Object -Property 'publicIpAddress' -Descending 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "VMs" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VMs" 
}



$results = @()
$Query = @"
PolicyResources
| where type =~ 'Microsoft.PolicyInsights/PolicyStates'
| extend complianceState = tostring(properties.complianceState)
| extend
	resourceId = tostring(properties.resourceId),
	policyAssignmentId = tostring(properties.policyAssignmentId),
	policyAssignmentScope = tostring(properties.policyAssignmentScope),
	policyAssignmentName = tostring(properties.policyAssignmentName),
	policyDefinitionId = tostring(properties.policyDefinitionId),
	policyDefinitionReferenceId = tostring(properties.policyDefinitionReferenceId),
	stateWeight = iff(complianceState == 'NonCompliant', int(300), iff(complianceState == 'Compliant', int(200), iff(complianceState == 'Conflict', int(100), iff(complianceState == 'Exempt', int(50), int(0)))))
| summarize max(stateWeight) by resourceId, policyAssignmentId, policyAssignmentScope, policyAssignmentName
| summarize counts = count() by policyAssignmentId, policyAssignmentScope, max_stateWeight, policyAssignmentName
| summarize overallStateWeight = max(max_stateWeight),
nonCompliantCount = sumif(counts, max_stateWeight == 300),
compliantCount = sumif(counts, max_stateWeight == 200),
conflictCount = sumif(counts, max_stateWeight == 100),
exemptCount = sumif(counts, max_stateWeight == 50) by policyAssignmentId, policyAssignmentScope, policyAssignmentName
| extend totalResources = todouble(nonCompliantCount + compliantCount + conflictCount + exemptCount)
| extend compliancePercentage = iff(totalResources == 0, todouble(100), 100 * todouble(compliantCount + exemptCount) / totalResources)
| project policyAssignmentName, scope = policyAssignmentScope,
complianceState = iff(overallStateWeight == 300, 'noncompliant', iff(overallStateWeight == 200, 'compliant', iff(overallStateWeight == 100, 'conflict', iff(overallStateWeight == 50, 'exempt', 'notstarted')))),
compliancePercentage,
compliantCount,
nonCompliantCount,
conflictCount,
exemptCount
"@

$condition = New-ConditionalText -ConditionalType LessThanOrEqual -text '70' -ConditionalTextColor Red -Range 'D:D' -BackgroundColor white #not overly great, wanted to apply a range of colours - cant see how to

if ($subscriptions.Count -eq 0) {
  write-host "Dump Azure Policy Compliance Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Sort-Object -Property 'compliancePercentage' -Descending | Export-Excel -Path $outputExcel -WorkSheetName "PolCompliance"  -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "PolCompliance" -ConditionalFormat $condition
}
else {
  foreach ($Sub in $subscriptions) {
    
    write-host "Dump Azure Policy Compliance for subscription: $($Sub.Name)" -ForegroundColor Green
    $queryResults = (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) | Sort-Object -Property 'compliancePercentage' -Descending
    
    foreach ($result in $queryResults) {
      $result | Add-Member -MemberType NoteProperty -Name "SubscriptionName" -Value $Sub.Name #Modify the results to include the subscription name for clarity
    }
    $results += $queryResults     
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "PolCompliance"  -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "PolCompliance" -ConditionalFormat $condition
}


$results = @()
$Query = @"
PolicyResources
| where type == 'microsoft.authorization/policyassignments'
| extend properties_displayName = properties.displayName, subscriptionId = tostring(subscriptionId)
| join kind=inner (
    ResourceContainers
    | where type == 'microsoft.resources/subscriptions'
    | project subscriptionId = tostring(subscriptionId), subscriptionName = name
) on subscriptionId
| project subscriptionName,properties_displayName, properties.description, name, tenantId, location, resourceGroup, assignmentId = id
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Policy Assignments Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "PolAssignments" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "PolAssignments"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Policy Assignments for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) | Sort-Object -Property 'subscriptionName' -Descending 
  }
  $results |  Export-Excel -Path $outputExcel -WorkSheetName "PolAssignments" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "PolAssignments"
}


$results = @()
$Query = @"
ResourceContainers
| where type == 'microsoft.resources/subscriptions'
| project subscriptionId = subscriptionId, subscriptionName = name
| join kind=inner (
    SecurityResources
    | where type == 'microsoft.security/securescores/securescorecontrols'
    | extend controlName=properties.displayName,
        controlId=properties.definition.name,
        notApplicableResourceCount=properties.notApplicableResourceCount,
        unhealthyResourceCount=properties.unhealthyResourceCount,
        healthyResourceCount=properties.healthyResourceCount,
        percentageScore=properties.score.percentage,
        currentScore=properties.score.current,
        maxScore=properties.definition.properties.maxScore,
        weight=properties.weight,
        controlType=properties.definition.properties.source.sourceType,
        controlRecommendationIds=properties.definition.properties.assessmentDefinitions
    | project tenantId, subscriptionId, controlName, controlId, unhealthyResourceCount, healthyResourceCount, notApplicableResourceCount, percentageScore, currentScore, maxScore, weight, controlType, controlRecommendationIds
) on subscriptionId
| project subscriptionName, controlName, unhealthyResourceCount, healthyResourceCount, notApplicableResourceCount, percentageScore, currentScore, maxScore, weight, controlType
"@

if ($subscriptions.Count -eq 0) {
  write-host "Defender for Cloud Score for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Sort-Object -Property 'unhealthyResourceCount' -Descending | Export-Excel -Path $outputExcel -WorkSheetName "DefenderForCloud" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "DefenderForCloud"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Defender for Cloud Score for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) | Sort-Object -Property 'unhealthyResourceCount' -Descending 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "DefenderForCloud" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "DefenderForCloud"
}

#Virtual Networks

$results = @()
$Query = @"
Resources
| where type == "microsoft.network/virtualnetworks"
| project subscriptionId, vnetName = name, location, vnetAddressSpaceObj = properties.addressSpace.addressPrefixes, dnsserversobj = properties.dhcpOptions.dnsServers
| extend vnetAddressSpace = tostring(vnetAddressSpaceObj)
| extend dnsServers = tostring(dnsserversobj)
| join kind=leftouter (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project subscriptionId, subscriptionName = name
) on subscriptionId
| project subscriptionName, vnetName, location, vnetAddressSpace, dnsServers
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Vnets for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "Vnets" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Vnets" -ConditionalText $ContainsBlanks
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Vnets for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "Vnets" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Vnets" -ConditionalText $ContainsBlanks
}


#Subnets

#todo: have another go at expanding out the privatelink ip address.
$results = @()
$Query = @"
Resources
| where type == "microsoft.network/virtualnetworks"
| project subscriptionId, vnetName = name, vnetAddressSpaceObj = properties.addressSpace.addressPrefixes, subnets = properties.subnets
| extend vnetAddressSpace = tostring(vnetAddressSpaceObj)
| mv-expand subnets
| project subscriptionId, vnetName, vnetAddressSpace, subnetName = subnets.name, privateLinkServiceNetworkPolicies = subnets.properties.privateLinkServiceNetworkPolicies, privateEndpointNetworkPolicies =  subnets.properties.privateEndpointNetworkPolicies,
          subnetId = subnets.id, subnetAddressRange = subnets.properties.addressPrefix,
          nsgId = tostring(subnets.properties.networkSecurityGroup.id),
          routeTableId = tostring(subnets.properties.routeTable.id)
| extend subnetId = tostring(subnetId)
| join kind=leftouter (
    Resources
    | where type == "microsoft.network/networksecuritygroups"
    | project nsgId = id, nsgName = name
) on nsgId
| join kind=leftouter (
    Resources
    | where type == "microsoft.network/routetables"
    | project routeTableId = id, routeTableName = name
) on routeTableId
| join kind=leftouter (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project subscriptionId, subscriptionName = name
) on subscriptionId
| join kind=leftouter (
    Resources
    | where type == "microsoft.network/networkinterfaces"
    | extend subnetId = tostring(properties.ipConfigurations[0].properties.subnet.id)
    | summarize connectedDevices = count() by subnetId
) on subnetId
| project subscriptionName, vnetName, vnetAddressSpace, subnetName, subnetAddressRange, nsgName, routeTableName, privateLinkServiceNetworkPolicies, privateEndpointNetworkPolicies, connectedDevices = coalesce(connectedDevices, 0)
"@
$ContainsBlanks = New-ConditionalText -ConditionalType ContainsBlanks -Range 'F:G' -BackgroundColor 'Red' #Add conditional formatting to highlight nsg and udr that are blank

if ($subscriptions.Count -eq 0) {
  write-host "Dump Subnets for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "Subnets" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Subnets" -ConditionalText $ContainsBlanks
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Subnets for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "Subnets" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Subnets" -ConditionalText $ContainsBlanks
}

#Vnet Peerings
$results = @()
$Query = @"
Resources
| where type == "microsoft.network/virtualnetworks"
| project subscriptionId, vnetName = name, vnetAddressSpaceObj = properties.addressSpace.addressPrefixes, peerings = properties.virtualNetworkPeerings
| extend vnetAddressSpace = tostring(vnetAddressSpaceObj)
|mv-expand peerings
| project subscriptionId, vnetName, vnetAddressSpace,
          peeringName = peerings.name, peeringRemoteVnetId = peerings.properties.remoteVirtualNetwork.id, 
          peeringState = peerings.properties.peeringState
| join kind=leftouter (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project subscriptionId, subscriptionName = name
) on subscriptionId
| project subscriptionName, vnetName, vnetAddressSpace, peeringName, peeringRemoteVnetId, peeringState

"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Virtual Netowrking Peerings for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "VnetPeerings" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VnetPeerings"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Virtual Netowrking Peerings for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "VnetPeerings" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VnetPeerings"
}

### NSG Rules
$results = @()
$Query = @"
Resources
| where type == "microsoft.network/networksecuritygroups"
| extend nsgName = name, location = location, rg = resourceGroup
| mv-expand securityRule = properties.securityRules
| project
    subscriptionId,
    rg,
    location,
    nsgName,
    ruleName = tostring(securityRule.name),
    direction = tostring(securityRule.properties.direction),
    priority = toint(securityRule.properties.priority),
    access = tostring(securityRule.properties.access),
    protocol = tostring(securityRule.properties.protocol),
    sourceAddressPrefix = iif(isnotempty(securityRule.properties.sourceAddressPrefix),securityRule.properties.sourceAddressPrefix,strcat_array(securityRule.properties.sourceAddressPrefixes,",")),
	  sourcePortRange = iif(isnotempty(securityRule.properties.sourcePortRange),securityRule.properties.sourcePortRange,strcat_array(securityRule.properties.sourcePortRanges,";")),
    destinationAddressPrefix = iif(isnotempty(securityRule.properties.destinationAddressPrefix),securityRule.properties.destinationAddressPrefix,strcat_array(securityRule.properties.destinationAddressPrefixes,",")),
    destinationPortRange = iif(isnotempty(securityRule.properties.destinationPortRange),securityRule.properties.destinationPortRange,strcat_array(securityRule.properties.destinationPortRanges,";")),

    Description = tostring(securityRule.properties.description)
"@

$batchSize = 1000
$skipResult = 0 

if ($subscriptions.Count -eq 0) {
  write-host "Dump NSG Rules for Entire Tenant" -ForegroundColor Green
  while ($true) {
    if ($skipResult -gt 0) {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize -SkipToken $sratch1.skipToken
    
    }
    else {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize

    }
    $results += $sratch1
    #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
    if ($sratch1.Data.count -lt $batchSize) {
      break;
    }
    $skipResult += $skipResult + $batchSize
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "NSG Rules" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "NSG_Rules"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump NSG Rules for Subscription:$($Sub.Name)" -ForegroundColor Green
    while ($true) {
      if ($skipResult -gt 0) {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize -SkipToken $sratch1.skipToken
      
      }
      else {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize
  
      }
      $results += $sratch1
      #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
      if ($sratch1.Data.count -lt $batchSize) {
        break;
      }
      $skipResult += $skipResult + $batchSize
    }
         
  }
  
  $results | Export-Excel -Path $outputExcel -WorkSheetName "NSG Rules" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "NSG_Rules"
  Write-host "    Dumped $($results.Count) resources across $($subscriptions.count) Subscriptions" -ForegroundColor DarkMagenta
}


###UDR Routes
$results = @()
$Query = @"
Resources
| where type == "microsoft.network/routetables"
| extend routeTableName = name, location = location, rg = resourceGroup
| mv-expand route = properties.routes
| project
    subscriptionId,
    rg,
    location,
    routeTableName,
    routeName = tostring(route.name),
    addressPrefix = tostring(route.properties.addressPrefix),
    nextHopType = tostring(route.properties.nextHopType),
    nextHopIpAddress = tostring(route.properties.nextHopIpAddress)
"@

$batchSize = 1000
$skipResult = 0 

if ($subscriptions.Count -eq 0) {
  write-host "Dump UDR Routes for Entire Tenant" -ForegroundColor Green
  while ($true) {
    if ($skipResult -gt 0) {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize -SkipToken $sratch1.skipToken
    
    }
    else {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize

    }
    $results += $sratch1
    #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
    if ($sratch1.Data.count -lt $batchSize) {
      break;
    }
    $skipResult += $skipResult + $batchSize
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "UDR Routes" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "UDR_Routes"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump UDR Routes for Subscription:$($Sub.Name)" -ForegroundColor Green
    while ($true) {
      if ($skipResult -gt 0) {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize -SkipToken $sratch1.skipToken
      
      }
      else {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize
  
      }
      $results += $sratch1
      #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
      if ($sratch1.Data.count -lt $batchSize) {
        break;
      }
      $skipResult += $skipResult + $batchSize
    }
         
  }
  
  $results | Export-Excel -Path $outputExcel -WorkSheetName "UDR Routes" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "UDR_Routes"
  Write-host "    Dumped $($results.Count) resources across $($subscriptions.count) Subscriptions" -ForegroundColor DarkMagenta
}






#Virtual WAN

$results = @()
$Query = @"
Resources
| where type == "microsoft.network/virtualwans"
| extend VirtualWanName = name, VirtualWanId = id, ResourceGroupName = resourceGroup, AllowBranchToBranchTraffic = properties.allowBranchToBranchTraffic, AllowVnetToVnetTraffic = properties.allowVnetToVnetTraffic, DisableVpnEncryption = properties.disableVpnEncryption
| join kind=leftouter (
    Resources
    | where type == "microsoft.network/virtualhubs"
    | extend VirtualHubName = name, VirtualHubId = id, VirtualWanId = tostring(properties.virtualWan.id), Location = location, HubAddressPrefix = properties.addressPrefix
    | project VirtualHubName, VirtualHubId, VirtualWanId, Location, HubAddressPrefix
) on `$left.VirtualWanId == `$right.VirtualWanId
| project VirtualWanName, VirtualWanId, ResourceGroupName, Location , AllowBranchToBranchTraffic, AllowVnetToVnetTraffic, DisableVpnEncryption,VirtualHubName, VirtualHubId, HubAddressPrefix
| order by VirtualWanName

"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Virtual WAN for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "VirtualWAN" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VirtualWAN"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Virtual WAN for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "VirtualWAN" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VirtualWAN"
}



###Private DNS Zones
$results = @()
$Query = @"
Resources
| where type == "microsoft.network/privatednszones/virtualnetworklinks"
| extend dnsZoneId = tostring(substring(id, 0, indexof(id, '/virtualNetworkLinks'))), 
         vnetId = tostring(properties.virtualNetwork.id), 
         registrationEnabled = tostring(properties.registrationEnabled)
| join kind=leftouter (
    Resources
    | where type == "microsoft.network/privatednszones"
    | project dnsZoneId = id, dnsZoneName = name
) on dnsZoneId
| extend dnsZoneName = coalesce(dnsZoneName, dnsZoneId)  // Ensure there's always a value
| project dnsZoneName, resourceGroup, vnetId, registrationEnabled
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Private DNS Zones for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "PrivateDNS" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "PrivateDNS"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Private DNS Zones for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "PrivateDNS" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "PrivateDNS"
}




$results = @()
$Query = @"
ResourceContainers
| where type == 'microsoft.resources/subscriptions'
| project subscriptionId = subscriptionId, subscriptionName = name
| join kind=inner(
resources
| where type == "microsoft.web/sites"
| project name,kind,location,resourceGroup,properties.state, tostring(properties.hostNames), properties.repositorySiteName,properties.publicNetworkAccess,tostring(properties.privateEndpointConnections),subscriptionId
) on subscriptionId
"@


if ($subscriptions.Count -eq 0) {
  write-host "Dump Webapps for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "Webapp" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Webapp"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Webapps for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) | Sort-Object -Property 'unhealthyResourceCount' -Descending 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "Webapp" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "Webapp"
}


##Application Insights

$results = @()
$Query = @"
Resources
| where type == "microsoft.insights/components"
| extend 
    Version = tostring(properties.Ver),
    IngestionMode = tostring(properties.IngestionMode),
    RetentionInDays = tostring(properties.RetentionInDays),
    ApplicationId = tostring(properties.ApplicationId),
    LogAnalyticsWorkspace = tostring(properties.WorkspaceResourceId),
    publicNetworkAccessForIngestion = tostring(properties.publicNetworkAccessForIngestion),
    publicNetworkAccessForQuery = tostring(properties.publicNetworkAccessForQuery)
| project name, id, location, resourceGroup, subscriptionId, kind, 
          Version, IngestionMode, RetentionInDays, ApplicationId, LogAnalyticsWorkspace, 
          publicNetworkAccessForIngestion, publicNetworkAccessForQuery
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Application Insights for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "ApplicationInsights" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "ApplicationInsights"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Application Insights for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "ApplicationInsights" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "ApplicationInsights"
}



#Log Analytics Workspaces

$results = @()
$Query = @"
Resources
| where type == "microsoft.operationalinsights/workspaces"
| extend 
    Sku = tostring(properties.sku.name),
    RetentionInDays = tostring(properties.retentionInDays),
    publicNetworkAccessForIngestion = tostring(properties.publicNetworkAccessForIngestion),
    publicNetworkAccessForQuery = tostring(properties.publicNetworkAccessForQuery)
| project name, location, resourceGroup, Sku, RetentionInDays, publicNetworkAccessForIngestion, publicNetworkAccessForQuery, id
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Log Analytics Workspaces for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "LogAnalyticsWS" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "LogAnalyticsWS"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Log Analytics Workspaces for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "LogAnalyticsWS" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "LogAnalyticsWS"
}




$results = @()
$Query = @"
resources
| where type =~ 'microsoft.sql/servers'
| join kind=leftouter (
    ResourceContainers
    | where type == 'microsoft.resources/subscriptions'
    | project subscriptionId, subscriptionName = name
) on subscriptionId
| project 
    subscriptionId,
    subscriptionName,
    name,
    type,
    location,
    resourceGroup,   
    properties.version,
    properties.fullyQualifiedDomainName,
    properties.administratorLogin,
    properties.state,
    properties.minimalTlsVersion,
    properties.publicNetworkAccess,
    properties.defaultSecondaryLocation,
    sku.name,
    sku.tier,
    sku.family,
    sku.capacity
"@

if ($subscriptions.Count -eq 0) {
  write-host "Dump Azure SQL Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "AzureSQL" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "AzureSQL"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Azure SQL for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "AzureSQL" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "AzureSQL"
}




$results = @()
$Query = @"
Resources
| where type == 'microsoft.network/frontdoors'
| project id, name, location, subscriptionId, frontendEndpoints = properties.frontendEndpoints
| join kind=leftouter (ResourceContainers | where type == 'microsoft.resources/subscriptions' | project subscriptionId, subscriptionName = name) on subscriptionId
| mv-expand frontendEndpoints
| extend frontendproperties = frontendEndpoints.properties
| mv-expand frontendproperties.hostName
| project subscriptionName, name, location , frontendproperties.hostName
"@


if ($subscriptions.Count -eq 0) {
  write-host "Dump Front Doors Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "FrontDoor" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "FrontDoor"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Front Doors for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000) 
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "FrontDoor" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "FrontDoor"
}





#Resource Groups

$results = @()
$Query = @"
ResourceContainers
| where type == "microsoft.resources/subscriptions/resourcegroups"
| join kind=inner (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project subscriptionId, subscriptionName = name
) on subscriptionId
| project name, subscriptionName, subscriptionId, location, tostring(tags)
| order by ['subscriptionName'] asc
"@

$batchSize = 1000
$skipResult = 0 

if ($subscriptions.Count -eq 0) {
  write-host "Dump Resource Groups and Tags Entire Tenant" -ForegroundColor Green
  while ($true) {
    if ($skipResult -gt 0) {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize -SkipToken $sratch1.skipToken
    
    }
    else {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize

    }
    $results += $sratch1
    #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
    if ($sratch1.Data.count -lt $batchSize) {
      break;
    }
    $skipResult += $skipResult + $batchSize
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "RGandTags" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "RGandTags"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Resource Groups and Tags for Subscription:$($Sub.Name)" -ForegroundColor Green
    while ($true) {
      if ($skipResult -gt 0) {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize -SkipToken $sratch1.skipToken
      
      }
      else {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize
  
      }
      $results += $sratch1
      #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
      if ($sratch1.Data.count -lt $batchSize) {
        break;
      }
      $skipResult += $skipResult + $batchSize
    }
         
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "RGandTags" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "RGandTags"
}


#Search for Orphaned (unattached) NICS

$results = @()
$Query = @"
// Find orphaned Network Interface Cards (NICs) in Azure
Resources
| where type == "microsoft.network/networkinterfaces"
| where properties.virtualMachine == "" or isnull(properties.virtualMachine)
| where properties.privateEndpoint == "" or isnull(properties.privateEndpoint)
| extend subnetId = properties.ipConfigurations[0].properties.subnet.id
| extend vnetName = split(subnetId, "/")[8]
| extend subnetName = split(subnetId, "/")[10]
| extend publicIpName = split(properties.ipConfigurations[0].properties.publicIPAddress.id, "/")[8]
| project 
    name,
    resourceGroup,
    location,
    subscriptionId,
    vnetName,
    subnetName,
    provisioningState = properties.provisioningState,
    privateIpAddress = properties.ipConfigurations[0].properties.privateIPAddress,
    publicIpName,
    createdTime = properties.timeCreated
| order by resourceGroup, name
"@

if ($subscriptions.Count -eq 0) {
  write-host "Search for Orphaned (unattached) NICS Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedNICS" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedNICS"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Search for Orphaned (unattached) NICS for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedNICS" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedNICS"
}


#Search for Orphaned (unattached) Managed disks
$results = @()
$Query = @"
// Find orphaned Azure Managed Disks (not attached to VMs)
Resources
| where type == "microsoft.compute/disks"
| where properties.diskState == "Unattached"
| project 
    name,
    resourceGroup,
    location,
    subscriptionId,
    diskSizeGB = properties.diskSizeGB,
    diskSizeBytes = properties.diskSizeBytes,
    skuName = sku.name,
    skuTier = sku.tier,
    diskState = properties.diskState,
    osType = properties.osType,
    creationData = properties.creationData.createOption,
    sourceImage = properties.creationData.imageReference.id,
    timeCreated = properties.timeCreated,
    encryption = properties.encryption.type
| order by tolong(diskSizeGB) desc, tostring(resourceGroup), tostring(name)
"@

if ($subscriptions.Count -eq 0) {
  write-host "Search for Orphaned (unattached) Managed disks Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedDisks" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedDisks"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Search for Orphaned (unattached) Managed disks for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedDisks" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedDisks"
}


#Search for Orphaned (unattached) Public IP's
$results = @()
$Query = @"
// Find orphaned Public IP Addresses (not attached to NICs or other resources)
Resources
| where type == "microsoft.network/publicipaddresses"
| where isnull(properties.ipConfiguration) and isnull(properties.natGateway)
| project 
    name,
    resourceGroup,
    location,
    subscriptionId,
    publicIpAddress = properties.ipAddress,
    allocationMethod = properties.publicIPAllocationMethod,
    skuName = sku.name,
    skuTier = sku.tier,
    provisioningState = properties.provisioningState,
    idleTimeoutInMinutes = properties.idleTimeoutInMinutes,
    dnsSettings = properties.dnsSettings.fqdn,
    zones = tostring(zones),
    timeCreated = properties.timeCreated
| order by tostring(resourceGroup), tostring(name)
"@

if ($subscriptions.Count -eq 0) {
  write-host "Search for Orphaned (unattached) Public IPs Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedPublicIP" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedPublicIP"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Search for Orphaned (unattached) Public IP's for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedPublicIP" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedPublicIP"
}


#Search for Orphaned vnets
$results = @()
$Query = @"
// Find Virtual Networks that have no connected devices
// This query identifies VNets where all subnets have no connected resources

Resources
| where type == "microsoft.network/virtualnetworks"
| extend subnets = properties.subnets
| mv-expand subnet = subnets
| extend connectedDevices = array_length(subnet.properties.ipConfigurations)
| extend serviceEndpoints = array_length(subnet.properties.serviceEndpoints)
| extend delegations = array_length(subnet.properties.delegations)
| extend privateEndpoints = array_length(subnet.properties.privateEndpoints)
| extend natGateway = isnotnull(subnet.properties.natGateway)
| extend networkSecurityGroup = isnotnull(subnet.properties.networkSecurityGroup)
| extend routeTable = isnotnull(subnet.properties.routeTable)
| summarize 
    totalConnectedDevices = sum(connectedDevices),
    totalServiceEndpoints = sum(serviceEndpoints), 
    totalDelegations = sum(delegations),
    totalPrivateEndpoints = sum(privateEndpoints),
    hasNatGateway = max(case(natGateway, 1, 0)),
    hasNSG = max(case(networkSecurityGroup, 1, 0)),
    hasRouteTable = max(case(routeTable, 1, 0)),
    subnetsCount = count(),
    addressSpace = any(properties.addressSpace.addressPrefixes[0]),
    location = any(location),
    resourceGroup = any(resourceGroup),
    subscriptionId = any(subscriptionId)
    by name, id
| where totalConnectedDevices == 0 
    and totalServiceEndpoints == 0 
    and totalDelegations == 0 
    and totalPrivateEndpoints == 0
    and hasNatGateway == 0
| project 
    name,
    resourceGroup,
    location,
    subscriptionId,
    addressSpace,
    subnetsCount,
    hasNSG = case(hasNSG == 1, "Yes", "No"),
    hasRouteTable = case(hasRouteTable == 1, "Yes", "No")
| order by tostring(resourceGroup), tostring(name)
"@

if ($subscriptions.Count -eq 0) {
  write-host "Search for empty vNets Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedvNet" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedvNet"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Search for empty vNets for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "OrphanedvNet" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "OrphanedvNet"
}



#DUMP ALL Resources the powershell command it limited to a maximum of 1000 rows
$results = @()
$Query = @"
resources
| join kind=inner (
    resourcecontainers
    | where type == 'microsoft.resources/subscriptions'
    | project subscriptionId, subscriptionName = name)
    on subscriptionId
| project subscriptionName, resourceGroup, name, type,kind, tags,location
"@


if ($subscriptions.Count -eq 0) {
  write-host "Dump all resources for entire Tenant" -ForegroundColor Green
  while ($true) {
    if ($skipResult -gt 0) {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize -SkipToken $sratch1.skipToken
    
    }
    else {
      $sratch1 = Search-AzGraph -Query $query -UseTenantScope -First $batchSize

    }
    $results += $sratch1
    #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
    if ($sratch1.Data.count -lt $batchSize) {
      break;
    }
    $skipResult += $skipResult + $batchSize
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "AllResources" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "AllResources"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Dump Resource Groups and Tags for Subscription:$($Sub.Name)" -ForegroundColor Green
    while ($true) {
      if ($skipResult -gt 0) {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize -SkipToken $sratch1.skipToken
      
      }
      else {
        $sratch1 = Search-AzGraph -Query $query -Subscription $Sub.id -First $batchSize
  
      }
      $results += $sratch1
      #if ($sratch1.Count -ge 1000) { write-host "   Warning More than 1000 resources returned - truncated to first 1000"-ForegroundColor Yellow }
      if ($sratch1.Data.count -lt $batchSize) {
        break;
      }
      $skipResult += $skipResult + $batchSize
    }
         
  }
  
  $results | Export-Excel -Path $outputExcel -WorkSheetName "AllResources" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "AllResources"
  Write-host "    Dumped $($results.Count) resources accross $($subscriptions.count) Subscriptions" -ForegroundColor DarkMagenta
}


# Find the count of resources per location to identify resource sprawl
$results = @()
$Query = @"
resources
| join kind=inner (
    resourcecontainers
    | where type == 'microsoft.resources/subscriptions'
    | project subscriptionId, subscriptionName = name)
    on subscriptionId
| summarize ResourceCount = count() by location
| order by ResourceCount desc
"@
#Alternate query to break down the quantity of each type of resource per location
# resources
# | join kind=inner (
#     resourcecontainers
#     | where type == 'microsoft.resources/subscriptions'
#     | project subscriptionId, subscriptionName = name)
#     on subscriptionId
# | summarize ResourceCount = count() by location, type
# | order by location, ResourceCount desc

if ($subscriptions.Count -eq 0) {
  write-host "Querying ResourceSprawl for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "ResourceSprawl" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "ResourceSprawl"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Querying ResourceSprawl for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "ResourceSprawl" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "ResourceSprawl"
}



# Azure Recovery Services Vault Audit Query
# Lists vaults with backup configuration and security settings
$results = @()
$Query = @"
// Azure Recovery Services Vault Audit Query
// Lists vaults with backup configuration and security settings

Resources
| where type == "microsoft.recoveryservices/vaults"
| extend vaultName = name
| extend resourceGroup = resourceGroup
| extend location = location
// Join with ResourceContainers to get subscription name
| join kind=leftouter (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project subscriptionId, subscriptionName = name
) on subscriptionId
// BCDR Security Level
| extend bcdrSecurityLevel = properties.bcdrSecurityLevel
| extend secureScore = coalesce(properties.secureScore, "None")
// Immutable Vault Settings
| extend immutabilityState = properties.securitySettings.immutabilitySettings.state
| extend immutableVaultEnabled = iff(isnotnull(immutabilityState), "Yes", "No")
| extend immutableVaultLocked = case(
    immutabilityState == "Locked", "Yes",
    immutabilityState == "Unlocked", "No",
    "N/A"
)
// Storage Replication Type
| extend storageReplicationType = properties.redundancySettings.standardTierStorageRedundancy
| extend storageTypeDisplay = case(
    storageReplicationType == "LocallyRedundant", "Locally Redundant (LRS)",
    storageReplicationType == "GeoRedundant", "Geo-Redundant (GRS)",
    storageReplicationType == "ZoneRedundant", "Zone-Redundant (ZRS)",
    storageReplicationType
)
// Cross Region Restore
| extend crossRegionRestore = properties.redundancySettings.crossRegionRestore
| extend crossRegionRestoreStatus = coalesce(crossRegionRestore, "Disabled")
// Cross Subscription Restore
| extend crossSubscriptionRestore = properties.restoreSettings.crossSubscriptionRestoreSettings.crossSubscriptionRestoreState
| extend crossSubscriptionRestoreStatus = coalesce(crossSubscriptionRestore, "Disabled")
// Network Access Settings
| extend publicNetworkAccess = coalesce(properties.publicNetworkAccess, "Unknown")
| extend privateEndpointBackup = coalesce(properties.privateEndpointStateForBackup, "None")
| extend privateEndpointSiteRecovery = coalesce(properties.privateEndpointStateForSiteRecovery, "None")
// Monitoring Settings - Classic Alerts
| extend classicAlertsCriticalOps = properties.monitoringSettings.classicAlertSettings.alertsForCriticalOperations
| extend classicAlertsSiteRecovery = properties.monitoringSettings.classicAlertSettings.emailNotificationsForSiteRecovery
| extend alertsClassic = iff(isnotnull(classicAlertsCriticalOps) and classicAlertsCriticalOps != "", classicAlertsCriticalOps, "None")
// Monitoring Settings - Azure Monitor Alerts
| extend azureMonitorJobFailures = coalesce(properties.monitoringSettings.azureMonitorAlertSettings.alertsForAllJobFailures, "None")
| extend azureMonitorReplicationIssues = coalesce(properties.monitoringSettings.azureMonitorAlertSettings.alertsForAllReplicationIssues, "None")
| extend azureMonitorFailoverIssues = coalesce(properties.monitoringSettings.azureMonitorAlertSettings.alertsForAllFailoverIssues, "None")
// Soft Delete Settings
| extend softDeleteEnabled = properties.securitySettings.softDeleteSettings.softDeleteState
| extend softDeleteRetentionDays = properties.securitySettings.softDeleteSettings.softDeleteRetentionPeriodInDays
| extend enhancedSecurityEnabled = properties.securitySettings.softDeleteSettings.enhancedSecurityState
// Multi-User Authorization (MUA)
| extend multiUserAuthEnabled = properties.securitySettings.multiUserAuthorization
// Security Features Summary
| extend dataRetention = strcat("Soft Delete: ", softDeleteEnabled, " (", softDeleteRetentionDays, " days)")
| extend minimumRetentionChecks = iff(softDeleteRetentionDays >= 14, "Compliant (≥14 days)", "Non-Compliant (<14 days)")
// Project final columns
| project
    vaultName,
    resourceGroup,
    subscriptionId,
    subscriptionName,
    location,
    // Security Scores
    bcdrSecurityLevel,
    secureScore,
    // Immutable Vault
    immutableVaultEnabled,
    immutableVaultLocked,
    // Storage
    storageTypeDisplay,
    // Restore Settings
    crossRegionRestoreStatus,
    crossSubscriptionRestoreStatus,
    // Network Access
    publicNetworkAccess,
    privateEndpointBackup,
    privateEndpointSiteRecovery,
    // Monitoring - Classic Alerts
    alertsClassic,
    // Monitoring - Azure Monitor Alerts
    azureMonitorJobFailures,
    azureMonitorReplicationIssues,
    azureMonitorFailoverIssues,
    // Security Features
    dataRetention,
    minimumRetentionChecks,
    enhancedSecurityEnabled,
    multiUserAuthEnabled
| order by subscriptionId, resourceGroup, vaultName asc
"@

if ($subscriptions.Count -eq 0) {
  write-host "Recovery service vault properties for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "RSVVaults" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "RSVVaults"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Recovery service vault properties for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "RSVVaults" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "RSVVaults"
}



# Azure Recovery Services Vault Backup Health
$results = @()
$Query = @"
RecoveryServicesResources
| where type == "microsoft.recoveryservices/vaults/backupfabrics/protectioncontainers/protecteditems"
| extend backupManagementType = tostring(properties.backupManagementType)
| extend workloadType = tostring(properties.workloadType)
| extend resourceGroupName = tostring(split(id, "/")[4])
| extend vaultName = tostring(split(id, "/")[8])
| extend lastBackupStatus = tostring(properties.lastBackupStatus)
| extend lastBackupTime = todatetime(properties.lastBackupTime)
| extend policyName = tostring(split(tostring(properties.policyId), "/")[10])
| extend protectionState = tostring(properties.protectionState)
| extend healthStatus = tostring(properties.healthStatus)
| extend sourceResourceId = tostring(properties.sourceResourceId)
| extend friendlyName = tostring(properties.friendlyName)
| extend BackupManagementType = case(
    backupManagementType == "AzureIaasVM", "Azure Virtual Machine",
    backupManagementType == "AzureStorage", "Azure Storage (Azure Files)",
    backupManagementType == "AzureWorkload" and workloadType == "SQLDataBase", "SQL Database in Azure VM",
    backupManagementType == "AzureWorkload" and workloadType == "SAPHanaDatabase", "SAP HANA in Azure VM",
    backupManagementType == "AzureWorkload" and workloadType == "SAPAseDatabase", "SAP ASE (Sybase) in Azure VM",
    backupManagementType == "MAB", "Azure Backup Agent (MARS)",
    backupManagementType == "AzureBackupServer", "Azure Backup Server (MABS)",
    backupManagementType == "DPM", "DPM",
    backupManagementType
)
| extend ResourceName = tostring(iff(backupManagementType == "AzureIaasVM", split(friendlyName, ";")[0], friendlyName))
| extend DaysSinceLastBackup = datetime_diff('day', now(), lastBackupTime)
| project
    BackupManagementType,
    ResourceName,
    ResourceGroup = resourceGroupName,
    VaultName = vaultName,
    LastBackupStatus = lastBackupStatus,
    LastBackupTime = lastBackupTime,
    DaysSinceLastBackup,
    PolicyName = policyName,
    ProtectionState = protectionState,
    HealthStatus = healthStatus,
    WorkloadType = workloadType,
    SubscriptionId = subscriptionId
| join kind=leftouter (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project SubscriptionId = subscriptionId, SubscriptionName = name
) on `$left.SubscriptionId == `$right.SubscriptionId
| project
    BackupManagementType,
    ResourceName,
    ResourceGroup,
    VaultName,
    LastBackupStatus,
    LastBackupTime,
    DaysSinceLastBackup,
    PolicyName,
    ProtectionState,
    HealthStatus,
    WorkloadType,
    SubscriptionName,
    SubscriptionId
| order by VaultName asc, BackupManagementType asc, ResourceName asc
"@

if ($subscriptions.Count -eq 0) {
  write-host "Recovery service vault backup health for Entire Tenant" -ForegroundColor Green
  $results = Search-AzGraph -Query $query -UseTenantScope -First 1000
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Recovery service vault backup health for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
}

# Export to Excel
$results | Export-Excel -Path $outputExcel -WorkSheetName "RSVBackupStatus" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "RSVBackupStatus"

# Apply conditional formatting for backups older than 7 days
$excel = Open-ExcelPackage -Path $outputExcel
$ws = $excel.Workbook.Worksheets["RSVBackupStatus"]

if ($null -ne $ws -and $ws.Dimension) {
  $rowCount = $ws.Dimension.Rows
    
  # Find LastBackupTime column (column F, index 6) and DaysSinceLastBackup column (column G, index 7)
  $lastBackupTimeCol = 6
  $daysSinceBackupCol = 7
    
  # Apply red background to cells where backup is more than 7 days old
  for ($row = 2; $row -le $rowCount; $row++) {
    $daysSinceBackup = $ws.Cells[$row, $daysSinceBackupCol].Value
        
    if ($null -ne $daysSinceBackup -and $daysSinceBackup -gt 7) {
      # Highlight LastBackupTime cell in red
      $ws.Cells[$row, $lastBackupTimeCol].Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
      $ws.Cells[$row, $lastBackupTimeCol].Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(255, 199, 206))
      $ws.Cells[$row, $lastBackupTimeCol].Style.Font.Color.SetColor([System.Drawing.Color]::FromArgb(156, 0, 6))
      $ws.Cells[$row, $lastBackupTimeCol].Style.Font.Bold = $true
            
      # Highlight DaysSinceLastBackup cell in red
      $ws.Cells[$row, $daysSinceBackupCol].Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
      $ws.Cells[$row, $daysSinceBackupCol].Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(255, 199, 206))
      $ws.Cells[$row, $daysSinceBackupCol].Style.Font.Color.SetColor([System.Drawing.Color]::FromArgb(156, 0, 6))
      $ws.Cells[$row, $daysSinceBackupCol].Style.Font.Bold = $true
    }
  }
    
  Close-ExcelPackage $excel
  Write-Host "Applied conditional formatting: Backups older than 7 days highlighted in red" -ForegroundColor Yellow
}
else {
  Close-ExcelPackage $excel
}



# #// Query to find Azure Virtual Machines status (i.e yes or no)
$results = @()
$Query = @"
Resources
| where type == "microsoft.compute/virtualmachines"
| extend resourceIdLower = tolower(id)
| extend vmSize = tostring(properties.hardwareProfile.vmSize)
| extend osType = tostring(properties.storageProfile.osDisk.osType)
| project resourceIdLower, ResourceType = "Virtual Machine", ResourceName = name, ResourceGroup = resourceGroup, Location = location, Details = strcat("Size: ", vmSize, ", OS: ", osType), subscriptionId
| join kind=leftouter (
    RecoveryServicesResources
    | where type == "microsoft.recoveryservices/vaults/backupfabrics/protectioncontainers/protecteditems"
    | extend sourceResourceId = tolower(tostring(properties.sourceResourceId))
    | where isnotempty(sourceResourceId)
    | distinct sourceResourceId
    | extend IsBackedUp = "Yes"
) on `$left.resourceIdLower == `$right.sourceResourceId
| join kind=leftouter (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project SubscriptionId = subscriptionId, SubscriptionName = name
) on `$left.subscriptionId == `$right.SubscriptionId
| project ResourceType, ResourceName, ResourceGroup, Location, Details, SubscriptionName, SubscriptionId = subscriptionId, BackupStatus = iff(isempty(IsBackedUp), "Not Protected", "Protected")
| order by BackupStatus asc, ResourceName asc
"@

if ($subscriptions.Count -eq 0) {
  write-host "Querying VM backup status for Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "VMBackupStatus" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VMBackupStatus"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Querying VM backup status for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "VMBackupStatus" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "VMBackupStatus"
}





#// Azure SQL Database AUDIT
$results = @()
$Query = @"
resources
| where type =~ 'microsoft.sql/servers/databases'
| where name !in ('master', 'model', 'msdb', 'tempdb')
| extend serverName = tostring(split(id, '/')[8])
| extend databaseName = name
| extend resourceGroupName = resourceGroup
| extend subscriptionId = subscriptionId
| extend location = location
| extend status = properties.status
| extend sku = properties.currentSku.name
| extend tier = properties.currentSku.tier
| extend capacity = properties.currentSku.capacity
| extend requestedBackupStorageRedundancy = properties.requestedBackupStorageRedundancy
| extend currentBackupStorageRedundancy = properties.currentBackupStorageRedundancy
| extend maintenanceConfigurationId = properties.maintenanceConfigurationId
| extend maintenanceConfig = tostring(split(maintenanceConfigurationId, '/')[8])
| extend earliestRestoreDate = properties.earliestRestoreDate
| extend creationDate = properties.creationDate
| extend defaultSecondaryLocation = properties.defaultSecondaryLocation
| extend zoneRedundant = properties.zoneRedundant
| extend isInfraEncryptionEnabled = properties.isInfraEncryptionEnabled
| extend maxSizeBytes = properties.maxSizeBytes
| extend readScale = properties.readScale
| extend retentionDays = datetime_diff('day', now(), todatetime(earliestRestoreDate))
| extend redundancyMismatch = iff(tostring(requestedBackupStorageRedundancy) != tostring(currentBackupStorageRedundancy), true, false)
| extend isLocalRedundancyOnly = iff(tostring(currentBackupStorageRedundancy) =~ 'Local', true, false)
| extend shortRetentionPeriod = iff(toint(retentionDays) < 7, true, false)
| extend noGeoRedundancy = iff(tostring(currentBackupStorageRedundancy) !in~ ('Geo', 'GeoZone'), true, false)
| extend isProductionTier = iff(tostring(tier) in~ ('Premium', 'BusinessCritical', 'GeneralPurpose'), true, false)
| extend productionWithoutGeoBackup = iff(isProductionTier == true and noGeoRedundancy == true, true, false)
| extend complianceScore =
    (iff(redundancyMismatch, 1, 0)) +
    (iff(noGeoRedundancy and isProductionTier, 2, 0)) +
    (iff(isLocalRedundancyOnly, 1, 0)) +
    (iff(shortRetentionPeriod, 1, 0))
| extend complianceStatus = case(
    complianceScore == 0, 'Compliant',
    complianceScore <= 2, 'Warning',
    'Critical'
)
| extend alertList =
    strcat(
        iff(redundancyMismatch, 'Backup redundancy mismatch; ', ''),
        iff(noGeoRedundancy, 'No geo-redundant backups; ', ''),
        iff(shortRetentionPeriod, 'Retention period < 7 days; ', ''),
        iff(productionWithoutGeoBackup, 'Production DB without geo-backup; ', '')
    )
| extend alerts = iff(alertList == '', 'None', trim_end(';', trim_end(' ', alertList)))
| join kind=leftouter (
    ResourceContainers
    | where type == "microsoft.resources/subscriptions"
    | project SubscriptionId = subscriptionId, SubscriptionName = name
) on `$left.subscriptionId == `$right.SubscriptionId
| project
    complianceStatus,
    complianceScore,
    alerts,
    SubscriptionName,
    resourceGroupName,
    serverName,
    databaseName,
    location,
    status,
    tier,
    sku,
    currentBackupStorageRedundancy,
    requestedBackupStorageRedundancy,
    redundancyMismatch,
    maintenanceConfig,
    retentionDays,
    earliestRestoreDate,
    defaultSecondaryLocation,
    zoneRedundant,
    creationDate
| order by complianceScore desc, serverName asc, databaseName asc
"@

if ($subscriptions.Count -eq 0) {
  write-host "Querying SQL DAtabase audit Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "SQLDBAudit" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "SQLDBAudit"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Querying QL DAtabase audit  for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "SQLDBAudit" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "SQLDBAudit"
}


#// Strorag Account Backup Status - Looks for accounts that are backed up with backup vault (very few do)
$results = @()
$Query = @"
RecoveryServicesResources
| where type =~ 'Microsoft.AzureBusinessContinuity/UnifiedProtectedItems'
| where name startswith "AzureBlobs" or name startswith "AzureFileshare"
| extend securityLevel = case(
    tostring(properties.maximumBCDRDataSecurity) =~ "Maximum" or tostring(properties.maximumBcdrDataSecurity) =~ "Maximum", "Excellent",
    tostring(properties.maximumBCDRDataSecurity) =~ "Minimum" or tostring(properties.maximumBcdrDataSecurity) =~ "Minimum", "Fair",
    tostring(properties.maximumBCDRDataSecurity) =~ "Adequate" or tostring(properties.maximumBcdrDataSecurity) =~ "Adequate", "Good",
    tostring(properties.maximumBCDRDataSecurity) =~ "NotAvailable" or tostring(properties.maximumBcdrDataSecurity) =~ "NotAvailable", "Not available",
    tostring(properties.maximumBCDRDataSecurity) =~ "None" or tostring(properties.maximumBcdrDataSecurity) =~ "None", "Poor",
    "--")
| extend vaultId = case(
    array_length(properties.protectedItems) == 2 and tostring(properties.protectedItems[1].solutionDisplayName) =~ "Azure Backup", tostring(properties.protectedItems[1].providerSpecificProperties.vaultId),
    tostring(properties.protectedItems[0].providerSpecificProperties.vaultId))
| extend storageAccountName = tostring(split(id, '/')[8])
| join kind=leftouter (
    ResourceContainers
    | where type =~ 'microsoft.resources/subscriptions'
    | project subscriptionId, subscriptionName = name
) on subscriptionId
| project Id = id, Name = name, Type = type, ['Tenant id'] = tenantId, ["Storage account"] = storageAccountName, ["Resource name"] = properties.dataSourceInformation.dataSourceId, ["Protected item"] = properties.friendlyName, ["Configured solutions"] = properties.distinctSolutionNames, ["Primary region retention"] = properties.protectedItems[0].primaryRegionProtectionDetails.configuredMaximumRetentionInDays.propertyValue, ["Secondary region retention"] = properties.protectedItems[0].secondaryRegionProtectionDetails.configuredMaximumRetentionInDays.propertyValue, ["Subscription"] = subscriptionName, ["Resource group"] = resourceGroup, ["Location"] = location, securityLevel

"@

if ($subscriptions.Count -eq 0) {
  write-host "Querying Storage Account backup status Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "StorageAccBackups" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "StorageAccBackups"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Querying Storage Account backup status for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "StorageAccBackups" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "StorageAccBackups"
}


#Storage account audit
$results = @()
$Query = @"
resources
| where type == "microsoft.storage/storageaccounts"
| project
    name,
    resourceGroup,
    location,
    subscriptionId,
    kind,
    storageAccountType = sku.name,
    allowBlobPublicAccess = properties.allowBlobPublicAccess,
    allowSharedKeyAccess = properties.allowSharedKeyAccess,
    accessTier = properties.accessTier,
    defaultNetworkAction = properties.networkAcls.defaultAction,
    networkAclsBypass = properties.networkAcls.bypass,
    ipRules = iff(array_length(properties.networkAcls.ipRules) > 0, "Present", "Not Present"),
    virtualNetworkRules = iff(array_length(properties.networkAcls.virtualNetworkRules) > 0, "Present", "Not Present"),
    privateEndpointConnections = iff(array_length(properties.privateEndpointConnections) > 0, "Present", "Not Present"),
    minimumTlsVersion = properties.minimumTlsVersion,
    supportsHttpsTrafficOnly = properties.supportsHttpsTrafficOnly
| join kind=leftouter (
    resourcecontainers
    | where type == "microsoft.resources/subscriptions"
    | project subscriptionId, subscriptionName = name
) on subscriptionId
| project-away subscriptionId1
| project
    subscriptionName,
    name,
    resourceGroup,
    location,
    kind,
    storageAccountType,
    allowBlobPublicAccess,
    allowSharedKeyAccess,
    accessTier,
    defaultNetworkAction,
    networkAclsBypass,
    ipRules,
    virtualNetworkRules,
    privateEndpointConnections,
    minimumTlsVersion,
    supportsHttpsTrafficOnly
| order by subscriptionName asc, name asc
"@

if ($subscriptions.Count -eq 0) {
  write-host "Querying Storage Account Audit status Entire Tenant" -ForegroundColor Green
  (Search-AzGraph -Query $query -UseTenantScope -First 1000) | Export-Excel -Path $outputExcel -WorkSheetName "StorageAccounts" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "StorageAccounts"
}
else {
  foreach ($Sub in $subscriptions) {
    write-host "Querying Storage Account backup status for Subscription:$($Sub.Name)" -ForegroundColor Green
    $results += (Search-AzGraph -Query $query -Subscription $Sub.id -First 1000)
  }
  $results | Export-Excel -Path $outputExcel -WorkSheetName "StorageAccounts" -Append -BoldTopRow -AutoFilter -FreezeTopRow -Autosize -TableName "StorageAccounts"
}




write-host "Finished." 










