<#
    CVSizing.CloudRewind.Azure.ps1 - Azure Cloud Rewind taxonomy + inclusion rules.

    SOURCE: the Cloud Rewind Azure supported-resources list (billable / non-billable tables) as of 2026-11-23,
    mapped to ARM resource types below. Three deliberate departures from that list, each confirmed with the owner:
      - Virtual Machines are NOT on either table; the owner confirmed (2026-12-07) they are NON-BILLABLE. They are
        still counted, as non-billable Data, so the summary shows them. VM scale sets are billable (on the list).
      - Managed Disks are on neither table; the owner confirmed (2026-12-07) that a disk ATTACHED to a VM (OS or data)
        is NON-BILLABLE and a standalone (unattached) disk is BILLABLE. Billability is therefore per disk, not per
        type - see Get-CVAzureCloudRewindItemBillable. Every disk is listed, either way.
      - SQL Databases are on neither table and stay BILLABLE (as in support article 89349) - pending confirmation
        from the Cloud Rewind team, flagged PendingConfirmation in the type table.
      - The remaining exclusion rules from article 89349 are kept: attached public IPs only, attached NICs only,
        Uniform VM scale sets only, never the SQL 'master' DB.
      - Listed child types that would need one extra API call per parent are only enumerated when BILLABLE (File
        Share, Cosmos DB Table) - plus the Cosmos keyspaces/databases that come back from the same calls. The other
        call-per-parent non-billable children (Key Vault certificates/keys/secrets, Service Bus queues/topics/
        subscriptions, Function App functions) are on the list but NOT counted; they only affect the non-billable
        summary total. Key Vault certificates would also need data-plane access beyond Reader.

    How each type is discovered (the Source column):
      Top    - a top-level ARM resource: one row in Resource Graph's `resources` table / Get-AzResource.
      Props  - a child read from its parent's properties (subnets, peerings, AKS agent pools, firewall rule
               collection groups): free in the Resource Graph query, one expanded GET per parent on the ARM fallback.
      Table  - another Resource Graph table (VMSS VMs: computeresources; resource groups: resourcecontainers).
      Call   - one management-plane call per parent (File Shares, Cosmos DB children). File Shares are reused from
               the Data Protection pass for every storage account it listed, so a default run makes no extra
               storage calls; accounts it skipped (or a -SkipDataProtection run) are listed here instead.

    Shared engine lives in CVSizing.CloudRewind.ps1.
#>

# ---------------------------------------------------------------------------
# Type table - the single source of truth. Billable/NonBillable lists, labels, the Graph query and the child
# discovery are all derived from it, so a type can never be classified but not discovered (or vice versa).
# ---------------------------------------------------------------------------
function New-CVAzureCRType {
    param([string]$Type, [string]$Label, [bool]$Billable, [string]$Source = 'Top', [switch]$PendingConfirmation)
    [pscustomobject]@{ Type = $Type; Label = $Label; Billable = $Billable; Source = $Source; PendingConfirmation = [bool]$PendingConfirmation }
}

function Get-CVAzureCloudRewindTypeTable {
    [CmdletBinding()] param()
    $B = $true; $N = $false
    @(
        # ---- Billable ----------------------------------------------------------------------------------------
        # Application & Web Services
        New-CVAzureCRType 'Microsoft.AppConfiguration/configurationStores' 'App Configuration'            $B
        New-CVAzureCRType 'Microsoft.Web/sites'                            'App Service / Function App'   $B   # both are Microsoft.Web/sites
        # Containers & Kubernetes
        New-CVAzureCRType 'Microsoft.ContainerRegistry/registries'         'Container Registry'           $B
        New-CVAzureCRType 'Microsoft.ContainerService/managedClusters'     'Managed Cluster (AKS)'        $B
        # Databases & Data Services
        New-CVAzureCRType 'Microsoft.DocumentDB/mongoClusters'             'Azure Cosmos DocumentDB Cluster' $B
        New-CVAzureCRType 'Microsoft.DocumentDB/cassandraClusters'         'Cassandra Managed Instance'   $B
        New-CVAzureCRType 'Microsoft.DocumentDB/databaseAccounts'          'Cosmos DB Account'            $B
        New-CVAzureCRType 'Microsoft.DBforPostgreSQL/serverGroupsv2'       'Cosmos DB PostgreSQL Cluster' $B
        New-CVAzureCRType 'Microsoft.DocumentDB/databaseAccounts/tables'   'Cosmos DB Table'              $B 'Call'
        New-CVAzureCRType 'Microsoft.DocumentDB/fleets'                    'Cosmos DB Fleet'              $B
        New-CVAzureCRType 'Microsoft.DBforMySQL/flexibleServers'           'MySQL Flexible Server'        $B
        New-CVAzureCRType 'Microsoft.DBforPostgreSQL/flexibleServers'      'PostgreSQL Flexible Server'   $B
        New-CVAzureCRType 'Microsoft.Cache/Redis'                          'Redis Cache'                  $B
        New-CVAzureCRType 'Microsoft.Cache/redisEnterprise'                'Managed Redis'                $B
        New-CVAzureCRType 'Microsoft.Sql/servers/elasticPools'             'SQL Elastic Pool'             $B
        New-CVAzureCRType 'Microsoft.Sql/managedInstances'                 'SQL Managed Instance'         $B
        New-CVAzureCRType 'Microsoft.Sql/instancePools'                    'SQL Managed Instance Pool'    $B
        New-CVAzureCRType 'Microsoft.Sql/servers'                          'SQL Server'                   $B
        New-CVAzureCRType 'Microsoft.Sql/servers/databases'                'SQL Database'                 $B 'Top' -PendingConfirmation  # not on the 2026-11 list
        # Data Integration
        New-CVAzureCRType 'Microsoft.DataFactory/factories'                'Data Factory'                 $B
        # Storage
        New-CVAzureCRType 'Microsoft.Storage/storageAccounts'              'Storage Account'              $B
        New-CVAzureCRType 'Microsoft.Storage/storageAccounts/fileServices/shares' 'File Share'            $B 'Call'
        # Security & Secrets
        New-CVAzureCRType 'Microsoft.KeyVault/vaults'                      'Key Vault'                    $B
        # Compute & VM Infrastructure
        New-CVAzureCRType 'Microsoft.Compute/diskAccesses'                 'Disk Access'                  $B
        New-CVAzureCRType 'Microsoft.Compute/diskEncryptionSets'           'Disk Encryption Set'          $B
        New-CVAzureCRType 'Microsoft.Compute/virtualMachineScaleSets'      'VM Scale Set'                 $B   # Uniform only (see inclusion)
        New-CVAzureCRType 'Microsoft.Compute/virtualMachines'              'Virtual Machine'              $N   # not on the 2026-11 list; owner confirmed non-billable (2026-12-07)
        New-CVAzureCRType 'Microsoft.Compute/disks'                        'Managed Disk'                 $B 'Top'  # not on the 2026-11 list; billable only when unattached (Get-CVAzureCloudRewindItemBillable)
        # Networking - Core
        New-CVAzureCRType 'Microsoft.Network/virtualNetworks'              'Virtual Network'              $B
        New-CVAzureCRType 'Microsoft.Network/publicIPAddresses'            'Public IP Address'            $B   # attached only
        New-CVAzureCRType 'Microsoft.Network/natGateways'                  'NAT Gateway'                  $B
        New-CVAzureCRType 'Microsoft.Network/loadBalancers'                'Load Balancer'                $B
        # Networking - Application Delivery
        New-CVAzureCRType 'Microsoft.Network/applicationGateways'          'Application Gateway'          $B
        New-CVAzureCRType 'Microsoft.Cdn/profiles'                         'Azure Front Door'             $B   # Front Door Standard/Premium SKUs only (CDN profiles share this type)
        New-CVAzureCRType 'Microsoft.Network/frontDoors'                   'Azure Front Door (classic)'   $B
        New-CVAzureCRType 'Microsoft.Network/trafficManagerProfiles'       'Traffic Manager Profile'      $B
        # Networking - Security
        New-CVAzureCRType 'Microsoft.Network/azureFirewalls'               'Azure Firewall'               $B
        # Networking - Hybrid Connectivity
        New-CVAzureCRType 'Microsoft.Network/localNetworkGateways'         'Local Network Gateway'        $B
        New-CVAzureCRType 'Microsoft.Network/virtualNetworkGateways'       'Virtual Network Gateway'      $B
        # Messaging & Eventing
        New-CVAzureCRType 'Microsoft.EventGrid/domains'                    'Event Grid Domain'            $B
        New-CVAzureCRType 'Microsoft.Relay/namespaces'                     'Relay'                        $B
        New-CVAzureCRType 'Microsoft.ServiceBus/namespaces'                'Service Bus'                  $B
        # Real-Time Communication
        New-CVAzureCRType 'Microsoft.SignalRService/SignalR'               'SignalR'                      $B
        New-CVAzureCRType 'Microsoft.SignalRService/WebPubSub'             'Web PubSub'                   $B

        # ---- Non-billable (non-billable does NOT mean excluded from recovery) ------------------------------------
        # Monitoring & Alerts
        New-CVAzureCRType 'Microsoft.Insights/activityLogAlerts'           'Activity Log Alert Rule'      $N
        New-CVAzureCRType 'Microsoft.Insights/actionGroups'                'Alert Action Group'           $N
        New-CVAzureCRType 'Microsoft.Insights/metricAlerts'                'Alert Metric Rule'            $N
        New-CVAzureCRType 'Microsoft.Insights/components'                  'Application Insights'         $N
        New-CVAzureCRType 'Microsoft.OperationalInsights/workspaces'       'Log Analytics Workspace'      $N
        New-CVAzureCRType 'Microsoft.Insights/dataCollectionRules'         'Data Collection Rule'         $N
        New-CVAzureCRType 'Microsoft.Insights/dataCollectionEndpoints'     'Data Collection Endpoint'     $N
        # Application & Web Services
        New-CVAzureCRType 'Microsoft.Web/serverfarms'                      'App Service Plan'             $N
        # Containers & Kubernetes
        New-CVAzureCRType 'Microsoft.ContainerInstance/containerGroups'    'Container Group / Instance'   $N
        New-CVAzureCRType 'Microsoft.ContainerService/managedClusters/agentPools' 'AKS Agent Pool'        $N 'Props'
        # Databases & Data Services (from the same per-account calls that find Cosmos DB Tables)
        New-CVAzureCRType 'Microsoft.DocumentDB/databaseAccounts/cassandraKeyspaces' 'Cosmos DB Cassandra Keyspace' $N 'Call'
        New-CVAzureCRType 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases'       'Cosmos NoSQL Database'        $N 'Call'
        # Compute & VM Infrastructure
        New-CVAzureCRType 'Microsoft.Compute/availabilitySets'             'Availability Set'             $N
        New-CVAzureCRType 'Microsoft.Compute/galleries'                    'Gallery'                      $N
        New-CVAzureCRType 'Microsoft.Compute/galleries/images'             'Gallery Image'                $N
        New-CVAzureCRType 'Microsoft.Compute/proximityPlacementGroups'     'Proximity Placement Group'    $N
        New-CVAzureCRType 'Microsoft.Compute/virtualMachineScaleSets/virtualMachines' 'VM Scale Set VM'   $N 'Table'
        # Networking - Core
        New-CVAzureCRType 'Microsoft.Network/applicationSecurityGroups'    'Application Security Group'   $N
        New-CVAzureCRType 'Microsoft.Network/networkInterfaces'            'Network Interface'            $N   # attached only
        New-CVAzureCRType 'Microsoft.Network/networkSecurityGroups'        'Network Security Group'       $N
        New-CVAzureCRType 'Microsoft.Network/networkSecurityPerimeters'    'Network Security Perimeter'   $N
        New-CVAzureCRType 'Microsoft.Network/routeTables'                  'Route Table'                  $N
        New-CVAzureCRType 'Microsoft.Network/virtualNetworks/subnets'      'Subnet'                       $N 'Props'
        New-CVAzureCRType 'Microsoft.Network/virtualNetworks/virtualNetworkPeerings' 'Virtual Network Peering' $N 'Props'
        # Networking - Private Connectivity
        New-CVAzureCRType 'Microsoft.Network/privateDnsZones'              'Private DNS Zone'             $N
        New-CVAzureCRType 'Microsoft.Network/privateEndpoints'             'Private Endpoint'             $N
        New-CVAzureCRType 'Microsoft.Network/privateLinkServices'          'Private Link Service'         $N
        # Networking - Security
        New-CVAzureCRType 'Microsoft.Network/ApplicationGatewayWebApplicationFirewallPolicies' 'Web App Firewall Policy' $N
        New-CVAzureCRType 'Microsoft.Network/FrontDoorWebApplicationFirewallPolicies'          'Web App Firewall Policy (Front Door)' $N
        New-CVAzureCRType 'Microsoft.Network/firewallPolicies'             'Firewall Policy'              $N
        New-CVAzureCRType 'Microsoft.Network/firewallPolicies/ruleCollectionGroups' 'Firewall Policy Rule Collection Group' $N 'Props'
        New-CVAzureCRType 'Microsoft.Network/ipGroups'                     'IP Group'                     $N
        New-CVAzureCRType 'Microsoft.Network/ddosProtectionPlans'          'DDoS Protection Plan'         $N
        # Networking - Hybrid Connectivity / Administrative Access
        New-CVAzureCRType 'Microsoft.Network/connections'                  'Virtual Network Gateway Connection' $N
        New-CVAzureCRType 'Microsoft.Network/bastionHosts'                 'Bastion Host'                 $N
        # Messaging & Eventing
        New-CVAzureCRType 'Microsoft.EventGrid/systemTopics'               'Event Grid System Topic'      $N
        New-CVAzureCRType 'Microsoft.EventGrid/topics'                     'Event Grid Topic'             $N
        # Resource Organization
        New-CVAzureCRType 'Microsoft.Resources/subscriptions/resourceGroups' 'Resource Group'             $N 'Table'
    )
}

# Billable vs non-billable native ARM types. TopLevel = discovered by the main Resource Graph query /
# Get-AzResource; the other Source groups are discovered as children (see the file header).
function Get-CVAzureCloudRewindTaxonomy {
    [CmdletBinding()] param()
    $t = Get-CVAzureCloudRewindTypeTable
    return @{
        Billable    = @($t | Where-Object {      $_.Billable } | ForEach-Object Type)
        NonBillable = @($t | Where-Object { -not $_.Billable } | ForEach-Object Type)
        TopLevel    = @($t | Where-Object { $_.Source -eq 'Top' } | ForEach-Object Type)
        Pending     = @($t | Where-Object { $_.PendingConfirmation } | ForEach-Object Type)
    }
}

# Per-resource billability. The type decides, except for managed disks: owner-confirmed (2026-12-07), a disk
# attached to a VM (OS or data; ManagedBy set) is non-billable and a standalone disk is billable. Pure.
# Returns $null for a type outside the taxonomy, like Get-CVCloudRewindBillable.
function Get-CVAzureCloudRewindItemBillable {
    param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)][hashtable]$Taxonomy)
    $billable = Get-CVCloudRewindBillable -ResourceType $Item.Type -Taxonomy $Taxonomy
    if ($null -ne $billable -and $Item.Type -eq 'Microsoft.Compute/disks') {
        return [string]::IsNullOrEmpty([string]$Item.ManagedBy)
    }
    return $billable
}

# Data vs Config: Data = VM or managed disk; everything else Config.
function Get-CVAzureCloudRewindClass {
    param([string]$ResourceType)
    if ($ResourceType -eq 'Microsoft.Compute/virtualMachines' -or $ResourceType -eq 'Microsoft.Compute/disks') { return 'Data' }
    return 'Config'
}

# Friendly category label for the CSV (case-insensitive; Resource Graph returns lower-case types).
function Get-CVAzureCloudRewindCategory {
    param([string]$ResourceType)
    foreach ($e in (Get-CVAzureCloudRewindTypeTable)) { if ($e.Type -ieq $ResourceType) { return $e.Label } }
    return ("$ResourceType" -replace '.*/', '')
}

# Reason a resource is / isn't counted (for the BillableReason column; also drives the console log). Pure.
function Get-CVAzureCloudRewindReason {
    param([string]$ResourceType, [bool]$Billable = $true)
    if (-not $Billable) {
        if ($ResourceType -eq 'Microsoft.Compute/disks') { return 'Disk attached to a VM' }
        return 'Non-billable resource type'
    }
    switch ($ResourceType) {
        'Microsoft.Compute/disks'             { 'Unattached disk';      break }
        'Microsoft.Network/publicIPAddresses' { 'Attached public IP';   break }
        'Microsoft.Compute/virtualMachineScaleSets' { 'Uniform scale set'; break }
        'Microsoft.Cdn/profiles'              { 'Front Door profile';   break }
        default { 'Billable resource type' }
    }
}

# Inclusion test - returns $true to COUNT the resource, $false to EXCLUDE it (unattached public IP / NIC /
# system master DB / Flexible VMSS / CDN-only profile). Disks are never excluded: every disk is listed, and
# Get-CVAzureCloudRewindItemBillable splits attached (non-billable) from standalone (billable). Ported from the reference sizer's Test-IsAttachedResource +
# inline guards. Issues targeted read-only Az calls; the caller must have the current subscription context set.
function Test-CVAzureCloudRewindInclude {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Resource)   # a Get-AzResource item: .ResourceType, .ResourceGroupName, .Name, .Sku

    $type = $Resource.ResourceType
    $rg   = $Resource.ResourceGroupName
    $name = $Resource.Name

    switch ($type) {
        'Microsoft.Sql/servers/databases' {
            # Exclude the system master DB.
            return (-not ($name -match '/master$'))
        }
        'Microsoft.Cdn/profiles' {
            # Microsoft.Cdn/profiles also holds classic Azure CDN profiles; only Front Door Standard/Premium count.
            return ("$($Resource.Sku.Name)" -like '*AzureFrontDoor*')
        }
        'Microsoft.Compute/virtualMachineScaleSets' {
            # Count Uniform scale sets only (Flexible excluded).
            $vmss = Get-AzVmss -ResourceGroupName $rg -VMScaleSetName $name -ErrorAction SilentlyContinue
            if ($vmss -and $vmss.OrchestrationMode -ne 'Uniform') { return $false }
            return $true
        }
        'Microsoft.Network/publicIPAddresses' {
            $pip = Get-AzPublicIpAddress -ResourceGroupName $rg -Name $name -ErrorAction SilentlyContinue
            if ($null -eq $pip) { return $false }
            return ($null -ne $pip.IpConfiguration)
        }
        'Microsoft.Network/networkInterfaces' {
            $nic = Get-AzNetworkInterface -ResourceGroupName $rg -Name $name -ErrorAction SilentlyContinue
            if ($null -eq $nic) { return $false }
            return ($null -ne $nic.VirtualMachine)
        }
        default { return $true }
    }
}

# Children read from a parent's properties: which array, and which child type each element becomes.
function Get-CVAzureCloudRewindPropChildSpecs {
    [CmdletBinding()] param()
    @(
        [pscustomobject]@{ Parent = 'Microsoft.Network/virtualNetworks';          Property = 'subnets';                Type = 'Microsoft.Network/virtualNetworks/subnets' }
        [pscustomobject]@{ Parent = 'Microsoft.Network/virtualNetworks';          Property = 'virtualNetworkPeerings'; Type = 'Microsoft.Network/virtualNetworks/virtualNetworkPeerings' }
        [pscustomobject]@{ Parent = 'Microsoft.ContainerService/managedClusters'; Property = 'agentPoolProfiles';      Type = 'Microsoft.ContainerService/managedClusters/agentPools' }
        [pscustomobject]@{ Parent = 'Microsoft.Network/firewallPolicies';         Property = 'ruleCollectionGroups';   Type = 'Microsoft.Network/firewallPolicies/ruleCollectionGroups' }
    )
}

# Pure. A child discovery item in the common shape, inheriting scope (RG, location, subscription, tags) from its
# parent so the run-wide -ResourceGroups / -Tags filters apply to children the same way they apply to the parent.
function New-CVAzureCloudRewindChildItem {
    param([Parameter(Mandatory)]$Parent, [Parameter(Mandatory)][string]$Type, [string]$Name, [string]$Id)
    $leaf = $Type.Split('/')[-1]
    if (-not $Name -and $Id) { $Name = $Id.TrimEnd('/').Split('/')[-1] }
    if (-not $Id)            { $Id   = "$($Parent.Id)/$leaf/$Name" }
    [pscustomobject]@{
        Type = $Type; Name = "$($Parent.Name)/$Name"; ResourceGroup = $Parent.ResourceGroup; Location = $Parent.Location
        SubscriptionId = $Parent.SubscriptionId; SubscriptionName = $Parent.SubscriptionName; TenantId = $Parent.TenantId
        Id = $Id; Tags = $Parent.Tags
    }
}

# ---------------------------------------------------------------------------
# Azure Resource Graph discovery (default backend). One paged Search-AzGraph query across all subscriptions
# replaces the per-subscription Get-AzResource sweep AND the per-resource Get-Az* attach calls above. The ARM
# path (Get-AzResource + Test-CVAzureCloudRewindInclude) is retained as an automatic fallback.
# ---------------------------------------------------------------------------

# Pure. Build the KQL query FROM the taxonomy (types never drift). Non-conditional types go in one `type in~ (...)`
# list; the conditional types each get a guarded clause carrying the attach/exclusion rule (mirrors
# Test-CVAzureCloudRewindInclude). Returns billable AND non-billable top-level types (the summary counts both).
# `id` MUST stay in the projection or Resource Graph returns no SkipToken and paging breaks.
function Get-CVAzureCloudRewindGraphQuery {
    [CmdletBinding()]
    param([hashtable]$Taxonomy = (Get-CVAzureCloudRewindTaxonomy))

    $conditional = [ordered]@{
        'Microsoft.Network/publicIPAddresses'       = "isnotempty(tostring(properties.ipConfiguration.id))"
        'Microsoft.Compute/virtualMachineScaleSets' = "tostring(properties.orchestrationMode) =~ 'Uniform'"
        'Microsoft.Sql/servers/databases'           = "name !~ 'master'"
        'Microsoft.Network/networkInterfaces'       = "isnotempty(tostring(properties.virtualMachine.id))"
        'Microsoft.Cdn/profiles'                    = "tostring(sku.name) has 'AzureFrontDoor'"
    }

    $allTypes = @($Taxonomy.TopLevel)
    if (-not $allTypes.Count) { $allTypes = @(@($Taxonomy.Billable) + @($Taxonomy.NonBillable)) }   # hand-built taxonomies in tests
    $uncond   = @($allTypes | Where-Object { -not $conditional.Contains($_) })

    $clauses = New-Object System.Collections.Generic.List[string]
    if ($uncond.Count) {
        $clauses.Add("type in~ (" + (($uncond | ForEach-Object { "'$_'" }) -join ', ') + ")")
    }
    foreach ($t in $conditional.Keys) {
        if ($allTypes -contains $t) { $clauses.Add("(type =~ '$t' and $($conditional[$t]))") }
    }
    $where = ($clauses -join "`n     or ")

    return @"
resources
| where $where
| project id, name, type, resourceGroup, location, subscriptionId, tenantId, tags, managedBy
"@
}

# Pure. The extra Resource Graph queries for child types that the `resources` table has no row for. Each returns
# the same projection as the main query, so rows go through the same normalizer. Children read from parent
# properties carry the PARENT's resourceGroup/location/tags (filters apply to them like the parent) and are named
# "<parent>/<child>". An element without an id (AKS agent pools) gets "<parent id>/<leaf>/<name>".
# mv-expand caps each row at 128 elements unless told otherwise - a VNet with 129 subnets would silently undercount -
# so the limit is set explicitly to Resource Graph's 2000.
function Get-CVAzureCloudRewindChildGraphQueries {
    [CmdletBinding()] param()
    $q = [ordered]@{}
    foreach ($s in (Get-CVAzureCloudRewindPropChildSpecs)) {
        $leaf = $s.Type.Split('/')[-1]
        $q[$s.Type] = @"
resources
| where type =~ '$($s.Parent)'
| mv-expand child = properties.$($s.Property) limit 2000
| where isnotempty(tostring(child))
| extend cid = tostring(child.id), cname = tostring(child.name)
| extend cname = iff(isempty(cname), tostring(split(cid, '/')[-1]), cname)
| extend cid = iff(isempty(cid), strcat(id, '/$leaf/', cname), cid)
| project id = cid, name = strcat(name, '/', cname), type = '$($s.Type)', resourceGroup, location, subscriptionId, tenantId, tags
"@
    }
    $q['Microsoft.Compute/virtualMachineScaleSets/virtualMachines'] = @"
computeresources
| where type =~ 'microsoft.compute/virtualmachinescalesets/virtualmachines'
| project id, name, type, resourceGroup, location, subscriptionId, tenantId, tags
"@
    $q['Microsoft.Resources/subscriptions/resourceGroups'] = @"
resourcecontainers
| where type =~ 'microsoft.resources/subscriptions/resourcegroups'
| project id, name, type, resourceGroup = name, location, subscriptionId, tenantId, tags
"@
    return $q
}

# Pure. Resource Graph 'tags' is a dynamic column - PSCustomObject in current Az.ResourceGraph, IDictionary in
# older builds. Normalize to a (case-insensitive) hashtable that Test-CVResourceMatch / New-CVCloudRewindRow accept.
function ConvertTo-CVAzureGraphTagHashtable {
    param($Tags)
    $h = @{}
    if ($null -eq $Tags) { return $h }
    if ($Tags -is [System.Collections.IDictionary]) {
        foreach ($k in $Tags.Keys) { $h["$k"] = "$($Tags[$k])" }
        return $h
    }
    foreach ($p in $Tags.PSObject.Properties) { $h[$p.Name] = "$($p.Value)" }
    return $h
}

# Pure. Resource Graph stores 'type' lowercase; map it back to the taxonomy's canonical ARM casing so the CSV
# ResourceType column reads identically to the ARM backend (classifiers are case-insensitive, so this is cosmetic).
function Get-CVAzureCloudRewindCanonicalType {
    param([string]$Type, [hashtable]$Taxonomy = (Get-CVAzureCloudRewindTaxonomy))
    foreach ($t in (@($Taxonomy.Billable) + @($Taxonomy.NonBillable))) { if ($t -ieq $Type) { return $t } }
    return $Type
}

# Pure. Normalize ONE Resource Graph row into the common discovery shape consumed by the sweep.
function ConvertFrom-CVAzureGraphRow {
    param($Row, [hashtable]$NameById = @{}, [hashtable]$TenantById = @{}, [hashtable]$Taxonomy = (Get-CVAzureCloudRewindTaxonomy))
    $subId = [string]$Row.subscriptionId
    [pscustomobject]@{
        Type             = (Get-CVAzureCloudRewindCanonicalType -Type ([string]$Row.type) -Taxonomy $Taxonomy)
        Name             = [string]$Row.name
        ResourceGroup    = [string]$Row.resourceGroup
        Location         = [string]$Row.location
        SubscriptionId   = $subId
        SubscriptionName = $(if ($NameById.ContainsKey($subId))   { $NameById[$subId] }   else { $subId })
        TenantId         = $(if ($TenantById.ContainsKey($subId)) { $TenantById[$subId] } else { [string]$Row.tenantId })
        Id               = [string]$Row.id
        Tags             = (ConvertTo-CVAzureGraphTagHashtable $Row.tags)
        ManagedBy        = [string]$Row.managedBy   # disks: the VM it is attached to (empty = standalone)
    }
}

# Live. Run ONE query, all pages, for the given subscriptions (current context's tenant), appending normalized rows
# to $Out. Kept free of try/catch so callers decide whether a failure is fatal (main query) or skippable (children).
function Invoke-CVAzureGraphPagedQuery {
    param([string]$Query, [string[]]$SubIds, $Out, [hashtable]$NameById, [hashtable]$TenantById, [hashtable]$Taxonomy)
    $skip = $null; $guard = 0
    do {
        $p = @{ Query = $Query; Subscription = $SubIds; First = 1000 }   # -First defaults to 100 - must set 1000
        if ($skip) { $p.SkipToken = $skip }
        $page = Search-AzGraph @p
        $rows = $page
        if ($page -and $page.PSObject.Properties['Data']) { $rows = $page.Data }
        foreach ($row in $rows) {
            if ($null -eq $row) { continue }
            $Out.Add((ConvertFrom-CVAzureGraphRow -Row $row -NameById $NameById -TenantById $TenantById -Taxonomy $Taxonomy))
        }
        $skip = $null
        if ($page -and $page.PSObject.Properties['SkipToken']) { $skip = $page.SkipToken }
        $guard++
        if ($guard -gt 10000) { throw 'Cloud Rewind Graph paging exceeded safety cap' }
    } while ($skip)
}

# Live. TENANT-AWARE paged Search-AzGraph -> normalized, already-attach-filtered discovery list. A single
# Search-AzGraph call only sees the CURRENT context's tenant, so subscriptions are grouped by TenantId and
# queried one tenant at a time (switching context per tenant), then merged. Tenants that can't be reached
# (MFA / conditional access) are skipped with a warning. The original context is restored at the end.
# The main query failing throws (the dispatcher falls back to ARM); a child query failing only skips that type.
function Invoke-CVAzureCloudRewindGraphDiscovery {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Subs, [hashtable]$Taxonomy = (Get-CVAzureCloudRewindTaxonomy))

    $query        = Get-CVAzureCloudRewindGraphQuery -Taxonomy $Taxonomy
    $childQueries = Get-CVAzureCloudRewindChildGraphQueries
    # $byTenant is ORDERED so tenants are always processed in the order their subscriptions were supplied.
    # A plain @{} enumerates by hash bucket, which made the whole sweep order-dependent: whether a given tenant
    # was visited before or after the context moved decided if its resources were found at all.
    $nameById = @{}; $tenantById = @{}; $byTenant = [ordered]@{}
    foreach ($s in $Subs) {
        $sid = "$($s.Id)"; $tid = "$($s.TenantId)"
        $nameById[$sid] = $s.Name; $tenantById[$sid] = $s.TenantId
        # .Contains, not .ContainsKey - [ordered]@{} is an OrderedDictionary, which has no ContainsKey method.
        if (-not $byTenant.Contains($tid)) { $byTenant[$tid] = New-Object System.Collections.Generic.List[psobject] }
        $byTenant[$tid].Add($s)
    }

    $out = New-Object System.Collections.Generic.List[psobject]
    $origContext = $null
    try { $origContext = Get-AzContext } catch { }
    $currentTenant = ''
    if ($origContext -and $origContext.Tenant) { $currentTenant = "$($origContext.Tenant.Id)" }

    # NOTE: no try/finally around this loop and no @()/if-expressions inside it - both force the PowerShell
    # interpreter, whose array-subexpression binder throws "Argument types do not match". Use .ToArray(),
    # plain foreach (handles $null/single/array), and if-statements instead.
    foreach ($tid in $byTenant.Keys) {
        $tenantSubs = $byTenant[$tid].ToArray()
        $subIds = New-Object System.Collections.Generic.List[string]
        foreach ($ts in $tenantSubs) { $subIds.Add("$($ts.Id)") }

        # Switch context to this tenant so Search-AzGraph queries it with the right token (skip if already current).
        # $currentTenant MUST be updated after every successful switch. Leaving it pinned to the ORIGINAL context
        # means the tenant matching that original value is never switched to - and once the loop has already moved
        # the context elsewhere, its subscriptions are queried under the wrong tenant's token and Resource Graph
        # returns zero rows for them, with no error. Hashtable key order then decides which tenant silently
        # vanishes, so the same code undercounts on one run and not the next.
        if ($tid -ne $currentTenant) {
            try {
                Set-AzContext -TenantId $tid -SubscriptionId $tenantSubs[0].Id -ErrorAction Stop | Out-Null
                $currentTenant = $tid
            }
            catch {
                Write-CVLog "Cloud Rewind: cannot access tenant $tid ($($_.Exception.Message)); skipping $($tenantSubs.Count) subscription(s) there." -Level Warning -Source 'CloudRewind'
                continue
            }
        }

        $ids = $subIds.ToArray()
        Invoke-CVAzureGraphPagedQuery -Query $query -SubIds $ids -Out $out -NameById $nameById -TenantById $tenantById -Taxonomy $Taxonomy
        foreach ($ct in $childQueries.Keys) {
            try { Invoke-CVAzureGraphPagedQuery -Query $childQueries[$ct] -SubIds $ids -Out $out -NameById $nameById -TenantById $tenantById -Taxonomy $Taxonomy }
            catch { Write-CVLog "Cloud Rewind: could not count $ct via Resource Graph ($($_.Exception.Message)); continuing without them." -Level Warning -Source 'CloudRewind' }
        }
    }

    # Restore the original context (best-effort). On a mid-loop throw the dispatcher falls back to ARM (which resets context per subscription).
    if ($origContext) { try { Set-AzContext -Context $origContext -ErrorAction SilentlyContinue | Out-Null } catch { } }
    return $out.ToArray()
}

# Live. ARM-fallback equivalents of the child Resource Graph queries, for ONE subscription (context already set):
# props children via one expanded GET per parent, VMSS VMs via Get-AzVmssVM, resource groups via Get-AzResourceGroup.
function Get-CVAzureCloudRewindArmChildItems {
    param([Parameter(Mandatory)]$Sub, [Parameter(Mandatory)][AllowEmptyCollection()]$Parents)
    $out = New-Object System.Collections.Generic.List[psobject]
    foreach ($spec in (Get-CVAzureCloudRewindPropChildSpecs)) {
        foreach ($p in $Parents) {
            if ($p.Type -ne $spec.Parent) { continue }
            $full = $null
            try { $full = Get-AzResource -ResourceId $p.Id -ExpandProperties -ErrorAction Stop } catch { continue }
            if ($null -eq $full -or $null -eq $full.Properties) { continue }
            foreach ($c in $full.Properties.($spec.Property)) {
                if ($null -eq $c) { continue }
                $out.Add((New-CVAzureCloudRewindChildItem -Parent $p -Type $spec.Type -Name "$($c.name)" -Id "$($c.id)"))
            }
        }
    }
    foreach ($p in $Parents) {
        if ($p.Type -ne 'Microsoft.Compute/virtualMachineScaleSets') { continue }
        $vms = $null
        try { $vms = Get-AzVmssVM -ResourceGroupName $p.ResourceGroup -VMScaleSetName $p.Name -ErrorAction Stop } catch { continue }
        foreach ($v in $vms) { if ($v) { $out.Add((New-CVAzureCloudRewindChildItem -Parent $p -Type 'Microsoft.Compute/virtualMachineScaleSets/virtualMachines' -Name "$($v.Name)" -Id "$($v.Id)")) } }
    }
    $rgs = $null
    try { $rgs = Get-AzResourceGroup -ErrorAction Stop } catch { }
    foreach ($g in $rgs) {
        if ($null -eq $g) { continue }
        $out.Add([pscustomobject]@{
            Type = 'Microsoft.Resources/subscriptions/resourceGroups'; Name = $g.ResourceGroupName; ResourceGroup = $g.ResourceGroupName
            Location = $g.Location; SubscriptionId = $Sub.Id; SubscriptionName = $Sub.Name; TenantId = $Sub.TenantId; Id = $g.ResourceId; Tags = $g.Tags
        })
    }
    return $out.ToArray()
}

# Live. The original Get-AzResource + Test-CVAzureCloudRewindInclude sweep, normalized to the same discovery shape.
function Get-CVAzureCloudRewindArmDiscovery {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Subs, [hashtable]$Taxonomy = (Get-CVAzureCloudRewindTaxonomy))
    $out      = New-Object System.Collections.Generic.List[psobject]
    $shownErr = $false
    foreach ($sub in $Subs) {
        try { Set-AzContext -SubscriptionId $sub.Id | Out-Null }
        catch { Write-CVLog "Cloud Rewind: cannot set context for $($sub.Name): $($_.Exception.Message)" -Level Warning -Source 'CloudRewind'; continue }
        $resources = @()
        try { $resources = @(Get-AzResource) }
        catch { Write-CVLog "Cloud Rewind: Get-AzResource failed in $($sub.Name): $($_.Exception.Message)" -Level Warning -Source 'CloudRewind'; continue }
        $subItems = New-Object System.Collections.Generic.List[psobject]
        foreach ($r in $resources) {
            if ($null -eq (Get-CVCloudRewindBillable -ResourceType $r.ResourceType -Taxonomy $Taxonomy)) { continue }
            try { if (-not (Test-CVAzureCloudRewindInclude -Resource $r)) { continue } }
            catch {
                if (-not $shownErr) { $shownErr = $true; Write-Host "[CloudRewind] inclusion check error on $($r.ResourceType): $($_.Exception.Message)" -ForegroundColor DarkYellow }
                continue
            }
            $subItems.Add([pscustomobject]@{
                Type = $r.ResourceType; Name = $r.Name; ResourceGroup = $r.ResourceGroupName; Location = $r.Location
                SubscriptionId = $sub.Id; SubscriptionName = $sub.Name; TenantId = $sub.TenantId; Id = $r.ResourceId; Tags = $r.Tags
                ManagedBy = [string]$r.ManagedBy
            })
        }
        foreach ($i in $subItems) { $out.Add($i) }
        foreach ($c in (Get-CVAzureCloudRewindArmChildItems -Sub $sub -Parents $subItems.ToArray())) { $out.Add($c) }
    }
    return $out.ToArray()
}

# Live. Dispatcher: Graph (default) with automatic ARM fallback when Az.ResourceGraph is missing or Search-AzGraph throws.
function Invoke-CVAzureCloudRewindDiscovery {
    [CmdletBinding()]
    param([ValidateSet('Graph','Arm')][string]$Backend = 'Graph', [Parameter(Mandatory)]$Subs)
    $tax = Get-CVAzureCloudRewindTaxonomy
    if ($Backend -eq 'Graph') {
        $ready = $false
        try { if (-not (Get-Module Az.ResourceGraph)) { Import-Module Az.ResourceGraph -ErrorAction Stop }; $ready = $true }
        catch { Write-CVLog "Cloud Rewind: Az.ResourceGraph not available ($($_.Exception.Message)); falling back to ARM (Get-AzResource) discovery." -Level Warning -Source 'CloudRewind' }
        if ($ready) {
            try {
                $items = Invoke-CVAzureCloudRewindGraphDiscovery -Subs $Subs -Taxonomy $tax
                Write-CVLog ("Cloud Rewind: Resource Graph returned {0} in-taxonomy resource(s) across {1} subscription(s)." -f @($items).Count, @($Subs).Count) -Level Info -Source 'CloudRewind'
                return $items          # emit elements; the caller wraps with @() (do NOT ,@()-wrap - it nests)
            } catch {
                Write-CVLog "Cloud Rewind: Search-AzGraph failed ($($_.Exception.Message)); falling back to ARM (Get-AzResource) discovery." -Level Warning -Source 'CloudRewind'
            }
        }
    }
    Write-CVLog "Cloud Rewind: using ARM (Get-AzResource) discovery." -Level Info -Source 'CloudRewind'
    $armItems = Get-CVAzureCloudRewindArmDiscovery -Subs $Subs -Taxonomy $tax
    return $armItems          # emit elements; the caller wraps with @() (do NOT ,@()-wrap - it nests)
}

# ---------------------------------------------------------------------------
# Call-per-parent children (Source = 'Call'): File Shares and Cosmos DB children. Runs after discovery, for both
# backends, over the storage and Cosmos accounts discovery returned (already filtered to the run's scope).
# ---------------------------------------------------------------------------

# Pure. Which Cosmos DB API an account serves, from its kind + capabilities. Decides which child list to fetch.
function Get-CVAzureCosmosApi {
    param([string]$Kind, [string[]]$Capabilities = @())
    if ($Kind -ieq 'MongoDB' -or ($Capabilities -contains 'EnableMongo')) { return 'Mongo' }
    if ($Capabilities -contains 'EnableTable')     { return 'Table' }
    if ($Capabilities -contains 'EnableCassandra') { return 'Cassandra' }
    if ($Capabilities -contains 'EnableGremlin')   { return 'Gremlin' }
    return 'NoSQL'
}

# Pure. The storage account a File Share belongs to: everything before '/fileServices/' in the share's ARM id.
function Get-CVAzureShareParentId {
    param([string]$ShareId)
    $i = "$ShareId".IndexOf('/fileServices/', [StringComparison]::OrdinalIgnoreCase)
    if ($i -lt 0) { return '' }
    return "$ShareId".Substring(0, $i).ToLowerInvariant()
}

function Invoke-CVAzureCloudRewindCallChildDiscovery {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()]$Items,
        $FileShares,                 # the Data Protection pass's $FileShares (ResourceId per share)
        $ListedStorageAccountIds     # lower-case ids of storage accounts whose shares the DP pass listed completely
    )
    $listed = @{}
    foreach ($id in $ListedStorageAccountIds) { if ($id) { $listed["$id".ToLowerInvariant()] = $true } }
    $out = New-Object System.Collections.Generic.List[psobject]
    $parents = New-Object System.Collections.Generic.List[psobject]
    foreach ($i in $Items) {
        if ($i.Type -eq 'Microsoft.Storage/storageAccounts' -or $i.Type -eq 'Microsoft.DocumentDB/databaseAccounts') { $parents.Add($i) }
    }
    if (-not $parents.Count) { return $out.ToArray() }

    # File Shares the Data Protection pass already listed, keyed by their storage account's id.
    $dpShares = @{}
    if ($listed.Count) {
        foreach ($fs in $FileShares) {
            if ($null -eq $fs) { continue }
            $said = Get-CVAzureShareParentId -ShareId "$($fs.ResourceId)"
            if (-not $said) { continue }
            if (-not $dpShares.ContainsKey($said)) { $dpShares[$said] = New-Object System.Collections.Generic.List[psobject] }
            $dpShares[$said].Add($fs)
        }
    }

    $origContext = $null
    try { $origContext = Get-AzContext } catch { }
    $currentSub = ''
    $failed = @{ 'File Shares' = 0; 'Cosmos DB children' = 0 }
    foreach ($p in $parents) {
        $isStorage = ($p.Type -eq 'Microsoft.Storage/storageAccounts')

        $key = "$($p.Id)".ToLowerInvariant()
        if ($isStorage -and $listed.ContainsKey($key)) {
            if ($dpShares.ContainsKey($key)) {
                foreach ($fs in $dpShares[$key]) { $out.Add((New-CVAzureCloudRewindChildItem -Parent $p -Type 'Microsoft.Storage/storageAccounts/fileServices/shares' -Name "$($fs.Name)" -Id "$($fs.ResourceId)")) }
            }
            continue
        }

        if ("$($p.SubscriptionId)" -ne $currentSub) {
            try {
                Set-AzContext -SubscriptionId $p.SubscriptionId -TenantId $p.TenantId -ErrorAction Stop | Out-Null
                $currentSub = "$($p.SubscriptionId)"
            } catch {
                if ($isStorage) { $failed['File Shares']++ } else { $failed['Cosmos DB children']++ }
                continue
            }
        }

        if ($isStorage) {
            $shares = $null
            try { $shares = Get-AzRmStorageShare -ResourceGroupName $p.ResourceGroup -StorageAccountName $p.Name -ErrorAction Stop }
            catch {
                # Blob-only account kinds have no Azure Files: that is "zero shares", not a failure.
                if ("$($_.Exception.Message)" -notmatch 'FeatureNotSupported|not supported') { $failed['File Shares']++ }
                continue
            }
            foreach ($s in $shares) { if ($s) { $out.Add((New-CVAzureCloudRewindChildItem -Parent $p -Type 'Microsoft.Storage/storageAccounts/fileServices/shares' -Name "$($s.Name)" -Id "$($s.Id)")) } }
            continue
        }

        # Cosmos DB account: Tables (billable), or Cassandra keyspaces / NoSQL databases (non-billable).
        $acct = $null
        try { $acct = Get-AzCosmosDBAccount -ResourceGroupName $p.ResourceGroup -Name $p.Name -ErrorAction Stop }
        catch { $failed['Cosmos DB children']++; continue }
        $caps = New-Object System.Collections.Generic.List[string]
        foreach ($c in $acct.Capabilities) { if ($c) { $caps.Add("$($c.Name)") } }
        $api = Get-CVAzureCosmosApi -Kind "$($acct.Kind)" -Capabilities $caps.ToArray()
        $childType = $null; $children = $null
        try {
            switch ($api) {
                'Table'     { $childType = 'Microsoft.DocumentDB/databaseAccounts/tables';             $children = Get-AzCosmosDBTable             -ResourceGroupName $p.ResourceGroup -AccountName $p.Name -ErrorAction Stop }
                'Cassandra' { $childType = 'Microsoft.DocumentDB/databaseAccounts/cassandraKeyspaces'; $children = Get-AzCosmosDBCassandraKeyspace -ResourceGroupName $p.ResourceGroup -AccountName $p.Name -ErrorAction Stop }
                'NoSQL'     { $childType = 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases';       $children = Get-AzCosmosDBSqlDatabase       -ResourceGroupName $p.ResourceGroup -AccountName $p.Name -ErrorAction Stop }
            }
        } catch { $failed['Cosmos DB children']++; continue }
        if (-not $childType) { continue }   # Mongo / Gremlin accounts: no listed child type
        foreach ($c in $children) { if ($c) { $out.Add((New-CVAzureCloudRewindChildItem -Parent $p -Type $childType -Name "$($c.Name)" -Id "$($c.Id)")) } }
    }

    if ($currentSub -and $origContext) { try { Set-AzContext -Context $origContext -ErrorAction SilentlyContinue | Out-Null } catch { } }
    foreach ($k in $failed.Keys) {
        if ($failed[$k]) { Write-CVLog "Cloud Rewind: could not list $k for $($failed[$k]) account(s); those are not counted." -Level Warning -Source 'CloudRewind' }
    }
    return $out.ToArray()
}
