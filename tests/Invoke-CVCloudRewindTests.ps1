#requires -Version 7.2
<#  Dependency-free tests for the Cloud Rewind engine + Azure taxonomy
    (src/common/CVSizing.CloudRewind.ps1 and CVSizing.CloudRewind.Azure.ps1).

    The attach/exclusion branches of Test-CVAzureCloudRewindInclude call Az cmdlets; small stub functions below
    shadow them so the logic is exercised deterministically without the Az modules installed. #>
[CmdletBinding()] param()
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..' 'src' 'common' 'CVSizing.CloudRewind.ps1')
. (Join-Path $PSScriptRoot '..' 'src' 'common' 'CVSizing.CloudRewind.Azure.ps1')
. (Join-Path $PSScriptRoot '..' 'src' 'common' 'CVSizing.CloudRewind.AWS.ps1')
. (Join-Path $PSScriptRoot '..' 'src' 'common' 'CVSizing.CloudRewind.GCP.ps1')

$script:Pass = 0; $script:Fail = 0
function Assert-CV { param([string]$Name, $Actual, $Expected)
    if ("$Actual" -eq "$Expected") { $script:Pass++; Write-Host "  PASS  $Name" -ForegroundColor Green }
    else { $script:Fail++; Write-Host "  FAIL  $Name (expected '$Expected', got '$Actual')" -ForegroundColor Red } }

function NewRes { param($Type, $Name, $Rg = 'rg1') [pscustomobject]@{ ResourceType = $Type; Name = $Name; ResourceGroupName = $Rg } }

# --- Az stubs (shadow the real cmdlets; key off the resource name) ---
function Get-AzDisk { throw 'disk inclusion must not call Get-AzDisk (every disk is listed; billability comes from ManagedBy)' }
function Get-AzPublicIpAddress { param($ResourceGroupName, $Name, $ErrorAction)
    switch -Wildcard ($Name) {
        '*unattached*' { return [pscustomobject]@{ IpConfiguration = $null } }
        '*missing*'    { return $null }
        default        { return [pscustomobject]@{ IpConfiguration = [pscustomobject]@{ Id = '/ipcfg' } } } } }
function Get-AzNetworkInterface { param($ResourceGroupName, $Name, $ErrorAction)
    switch -Wildcard ($Name) {
        '*unattached*' { return [pscustomobject]@{ VirtualMachine = $null } }
        '*missing*'    { return $null }
        default        { return [pscustomobject]@{ VirtualMachine = [pscustomobject]@{ Id = '/vm1' } } } } }
function Get-AzVmss { param($ResourceGroupName, $VMScaleSetName, $ErrorAction)
    switch -Wildcard ($VMScaleSetName) {
        '*flexible*' { return [pscustomobject]@{ OrchestrationMode = 'Flexible' } }
        '*missing*'  { return $null }
        default      { return [pscustomobject]@{ OrchestrationMode = 'Uniform' } } } }

$tax = Get-CVAzureCloudRewindTaxonomy

Write-Host "`n[1] Billable classification (in/out of taxonomy)"
Assert-CV 'VM is NOT billable'        (Get-CVCloudRewindBillable -ResourceType 'Microsoft.Compute/virtualMachines' -Taxonomy $tax) $false
Assert-CV 'VM scale set is billable'  (Get-CVCloudRewindBillable -ResourceType 'Microsoft.Compute/virtualMachineScaleSets' -Taxonomy $tax) $true
Assert-CV 'serverfarm non-billable'   (Get-CVCloudRewindBillable -ResourceType 'Microsoft.Web/serverfarms'         -Taxonomy $tax) $false
Assert-CV 'unlisted type -> null'     ($null -eq (Get-CVCloudRewindBillable -ResourceType 'Microsoft.Foo/bar'      -Taxonomy $tax)) $true

Write-Host "`n[2] Data vs Config class"
Assert-CV 'VM   -> Data'    (Get-CVAzureCloudRewindClass 'Microsoft.Compute/virtualMachines') 'Data'
Assert-CV 'disk -> Data'    (Get-CVAzureCloudRewindClass 'Microsoft.Compute/disks')           'Data'
Assert-CV 'storage-> Config'(Get-CVAzureCloudRewindClass 'Microsoft.Storage/storageAccounts') 'Config'
Assert-CV 'LB    -> Config' (Get-CVAzureCloudRewindClass 'Microsoft.Network/loadBalancers')   'Config'

Write-Host "`n[3] Category + reason labels"
Assert-CV 'VM category'       (Get-CVAzureCloudRewindCategory 'Microsoft.Compute/virtualMachines') 'Virtual Machine'
Assert-CV 'unknown -> leaf'   (Get-CVAzureCloudRewindCategory 'Microsoft.Foo/bar')                 'bar'
Assert-CV 'disk reason'       (Get-CVAzureCloudRewindReason   'Microsoft.Compute/disks')           'Unattached disk'
Assert-CV 'attached disk reason' (Get-CVAzureCloudRewindReason 'Microsoft.Compute/disks' -Billable $false) 'Disk attached to a VM'
Assert-CV 'non-billable reason'  (Get-CVAzureCloudRewindReason 'Microsoft.Compute/virtualMachines' -Billable $false) 'Non-billable resource type'
Assert-CV 'pip reason'        (Get-CVAzureCloudRewindReason   'Microsoft.Network/publicIPAddresses') 'Attached public IP'

Write-Host "`n[4] Inclusion - pure branches (master DB, default)"
Assert-CV 'SQL master excluded' (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Sql/servers/databases' 'srv/master')) $false
Assert-CV 'SQL app db included'  (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Sql/servers/databases' 'srv/appdb'))  $true
Assert-CV 'storage default true' (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Storage/storageAccounts' 'sa1'))      $true

Write-Host "`n[5] Inclusion - attach/exclusion via Az stubs"
# Disks are never excluded (attached ones are listed as non-billable) - and the check makes no Get-AzDisk call.
foreach ($dn in 'datadisk1','osdisk1','unattacheddisk1') {
    Assert-CV "disk listed: $dn" (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Compute/disks' $dn)) $true }
Assert-CV 'attached PIP'         (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Network/publicIPAddresses' 'pip1'))          $true
Assert-CV 'unattached PIP excl'  (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Network/publicIPAddresses' 'unattachedpip')) $false
Assert-CV 'attached NIC'         (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Network/networkInterfaces' 'nic1'))          $true
Assert-CV 'unattached NIC excl'  (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Network/networkInterfaces' 'unattachednic')) $false
Assert-CV 'uniform VMSS'         (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Compute/virtualMachineScaleSets' 'vmss1'))        $true
Assert-CV 'flexible VMSS excl'   (Test-CVAzureCloudRewindInclude -Resource (NewRes 'Microsoft.Compute/virtualMachineScaleSets' 'flexiblevmss')) $false

Write-Host "`n[6] Run-wide filter predicate (union semantics)"
$tg = @{ Environment = 'Production'; App = 'Billing' }
Assert-CV 'no filter -> include'   (Test-CVResourceMatch -ResourceGroup 'rgA' -Tags $tg) $true
Assert-CV 'RG match'               (Test-CVResourceMatch -ResourceGroup 'rgA' -Tags $tg -FilterResourceGroups @('rgA','rgB')) $true
Assert-CV 'RG no match'            (Test-CVResourceMatch -ResourceGroup 'rgZ' -Tags $tg -FilterResourceGroups @('rgA','rgB')) $false
Assert-CV 'tag match (ci value)'   (Test-CVResourceMatch -ResourceGroup 'rgZ' -Tags $tg -FilterTags @('Environment=production')) $true
Assert-CV 'tag no match'           (Test-CVResourceMatch -ResourceGroup 'rgZ' -Tags $tg -FilterTags @('Environment=Dev')) $false
Assert-CV 'union: RG hits'         (Test-CVResourceMatch -ResourceGroup 'rgA' -Tags $tg -FilterResourceGroups @('rgA') -FilterTags @('Environment=Dev')) $true
Assert-CV 'union: tag hits'        (Test-CVResourceMatch -ResourceGroup 'rgZ' -Tags $tg -FilterResourceGroups @('rgA') -FilterTags @('App=Billing')) $true
Assert-CV 'union: neither hits'    (Test-CVResourceMatch -ResourceGroup 'rgZ' -Tags $tg -FilterResourceGroups @('rgA') -FilterTags @('App=Other')) $false

Write-Host "`n[7] Filter tag key extraction (distinct)"
Assert-CV 'keys deduped' ((Get-CVFilterTagKeys -FilterTags @('Env=Prod','App=Bill','Env=Dev')) -join ',') 'Env,App'

Write-Host "`n[8] Tag helpers"
Assert-CV 'tag string sorted' (ConvertTo-CVTagString @{ b = '2'; a = '1' }) 'a=1; b=2'
Assert-CV 'tag value hit'     (Get-CVTagValue -Tags @{ Environment = 'Prod' } -Key 'Environment') 'Prod'
Assert-CV 'tag value miss'    (Get-CVTagValue -Tags @{ Environment = 'Prod' } -Key 'Missing') ''

Write-Host "`n[9] Row builder (stable columns + filter tag columns)"
$row = New-CVCloudRewindRow -Fields @{
    CloudProvider='Azure'; Account='sub1'; AccountName='Sub One'; TenantOrOrg='ten1'; Region='eastus'
    ResourceGroup='rg1'; ResourceName='vm1'; ResourceId='/id'; ResourceType='Microsoft.Compute/virtualMachines'
    ResourceState=''; BillableReason='Billable resource type'
    VpcOrVNet=''; Subnet=''; AvailabilityZone=''; HasPublicIp=''; DiscoveredAt='2026-08-04_120000'
} -Tags @{ Environment='Prod' } -FilterTagKeys @('Environment')
$cols = @($row.PSObject.Properties.Name)
Assert-CV 'first column CloudProvider' $cols[0] 'CloudProvider'
Assert-CV 'Billable = Yes (default)'   $row.Billable 'Yes'
# Non-billable resources get rows too, marked No.
$nbRow = New-CVCloudRewindRow -Fields @{ CloudProvider='Azure'; ResourceName='nsg1'; Billable=$false; BillableReason='Non-billable resource type' }
Assert-CV 'Billable = No for non-billable'  $nbRow.Billable 'No'
Assert-CV 'Billable column position kept'   (@($nbRow.PSObject.Properties.Name).IndexOf('Billable')) (@($row.PSObject.Properties.Name).IndexOf('Billable'))
$ybRow = New-CVCloudRewindRow -Fields @{ CloudProvider='Azure'; ResourceName='vm1'; Billable=$true }
Assert-CV 'Billable = Yes when true'        $ybRow.Billable 'Yes'
Assert-CV 'ResourceType renamed'       $row.ResourceType 'Microsoft.Compute/virtualMachines'
Assert-CV 'filter tag column present'  ($cols -contains 'Tag_Environment') $true
Assert-CV 'filter tag column value'    $row.'Tag_Environment' 'Prod'

# Readability contract: the wide columns sit at the far right, and the dropped columns stay dropped.
Assert-CV 'Tags is last column'        $cols[-1] 'Tags'
Assert-CV 'Tag_<key> just before Tags' $cols[-2] 'Tag_Environment'
Assert-CV 'ResourceId near the end'    $cols[-3] 'ResourceId'
foreach ($dropped in 'RunId','ResourceClass','CloudRewindCategory','NativeResourceType') {
    Assert-CV "$dropped column removed" ($cols -contains $dropped) $false
}

# Without a -Tags filter there are no Tag_<key> columns, but Tags must still be last.
$rowNoFilter = New-CVCloudRewindRow -Fields @{ CloudProvider='Azure'; ResourceName='vm1' } -Tags @{ Environment='Prod' }
Assert-CV 'Tags last without filter' (@($rowNoFilter.PSObject.Properties.Name))[-1] 'Tags'

Write-Host "`n[10] Summary rollup (billable/non-billable x Data/Config)"
$classified = @(
    [pscustomobject]@{ Account='sub1'; AccountName='Sub One'; Billable=$true;  ResourceClass='Data'   }
    [pscustomobject]@{ Account='sub1'; AccountName='Sub One'; Billable=$true;  ResourceClass='Config' }
    [pscustomobject]@{ Account='sub1'; AccountName='Sub One'; Billable=$false; ResourceClass='Config' }
)
$sum = @(Get-CVCloudRewindSummary -Classified $classified)
Assert-CV 'one account row'      $sum.Count 1
Assert-CV 'BillableData = 1'     $sum[0].BillableDataResources 1
Assert-CV 'BillableConfig = 1'   $sum[0].BillableConfigResources 1
Assert-CV 'NonBillableConfig = 1'$sum[0].NonBillableConfigResources 1
Assert-CV 'TotalBillable = 2'    $sum[0].TotalBillableResources 2
Assert-CV 'TotalCount = 3'       $sum[0].TotalClassifiedResources 3

# Every count column names its unit, and AccountName leads (matching the details CSV).
$sumCols = @($sum[0].PSObject.Properties.Name)
Assert-CV 'AccountName leads'    $sumCols[0] 'AccountName'
Assert-CV 'Account second'       $sumCols[1] 'Account'
foreach ($c in $sumCols | Where-Object { $_ -notin 'AccountName','Account' }) {
    Assert-CV "$c names its unit" ($c -like '*Resources') $true
}
Assert-CV 'empty -> no rows'     (@(Get-CVCloudRewindSummary -Classified @()).Count) 0

Write-Host "`n[11] AWS - ARN token parsing + classification (derived taxonomy)"
$awsTax = Get-CVAwsCloudRewindTaxonomy
Assert-CV 'arn ec2 instance'  (Get-CVAwsArnType 'arn:aws:ec2:us-east-1:123456789012:instance/i-abc') 'ec2:instance'
Assert-CV 'arn rds db'        (Get-CVAwsArnType 'arn:aws:rds:us-east-1:123:db:mydb') 'rds:db'
Assert-CV 'arn elb'           (Get-CVAwsArnType 'arn:aws:elasticloadbalancing:us-east-1:123:loadbalancer/app/my-lb/50dc') 'elasticloadbalancing:loadbalancer'
Assert-CV 'arn sqs (bare id)' (Get-CVAwsArnType 'arn:aws:sqs:us-east-1:123:myqueue') 'sqs:myqueue'
Assert-CV 'arn empty'         (Get-CVAwsArnType '') ''
Assert-CV 'EC2 billable'      (Get-CVAwsCloudRewindBillable 'arn:aws:ec2:us-east-1:123:instance/i-abc' $awsTax) $true
Assert-CV 'subnet non-bill'   (Get-CVAwsCloudRewindBillable 'arn:aws:ec2:us-east-1:123:subnet/subnet-abc' $awsTax) $false
Assert-CV 'sqs svc fallback'  (Get-CVAwsCloudRewindBillable 'arn:aws:sqs:us-east-1:123:myqueue' $awsTax) $false
Assert-CV 's3 not in taxonomy'($null -eq (Get-CVAwsCloudRewindBillable 'arn:aws:s3:::mybucket' $awsTax)) $true
Assert-CV 'EC2 -> Data'       (Get-CVAwsCloudRewindClass 'ec2:instance') 'Data'
Assert-CV 'EBS -> Data'       (Get-CVAwsCloudRewindClass 'ec2:volume') 'Data'
Assert-CV 'RDS -> Config'     (Get-CVAwsCloudRewindClass 'rds:db') 'Config'
Assert-CV 'EC2 category'      (Get-CVAwsCloudRewindCategory 'ec2:instance') 'EC2 Instance'

Write-Host "`n[12] GCP - asset-type classification (derived taxonomy, via shared engine)"
$gcpTax = Get-CVGcpCloudRewindTaxonomy
Assert-CV 'instance billable' (Get-CVCloudRewindBillable -ResourceType 'compute.googleapis.com/Instance' -Taxonomy $gcpTax) $true
Assert-CV 'subnet non-bill'   (Get-CVCloudRewindBillable -ResourceType 'compute.googleapis.com/Subnetwork' -Taxonomy $gcpTax) $false
Assert-CV 'unknown -> null'   ($null -eq (Get-CVCloudRewindBillable -ResourceType 'foo.googleapis.com/Bar' -Taxonomy $gcpTax)) $true
Assert-CV 'instance -> Data'  (Get-CVGcpCloudRewindClass 'compute.googleapis.com/Instance') 'Data'
Assert-CV 'network -> Config' (Get-CVGcpCloudRewindClass 'compute.googleapis.com/Network') 'Config'
Assert-CV 'asset types = 18'  (@(Get-CVGcpCloudRewindAssetTypes).Count) 18
Assert-CV 'GCP category'      (Get-CVGcpCloudRewindCategory 'compute.googleapis.com/Instance') 'Compute Engine Instance'

function CountOf { param([string]$Haystack, [string]$Needle) ([regex]::Matches($Haystack, [regex]::Escape($Needle))).Count }

Write-Host "`n[13] Azure Resource Graph KQL builder"
$kql  = Get-CVAzureCloudRewindGraphQuery
$aztx = Get-CVAzureCloudRewindTaxonomy
# Every top-level taxonomy type is present (types can never silently drop out of the query) ...
foreach ($t in @($aztx.TopLevel)) { Assert-CV "kql has $t" ($kql.Contains("'$t'")) $true }
# ... and child types are NOT: the resources table has no row for them, they come from the child queries.
foreach ($t in @(@($aztx.Billable) + @($aztx.NonBillable) | Where-Object { $aztx.TopLevel -notcontains $_ })) {
    Assert-CV "child $t not in main kql" ($kql.Contains("'$t'")) $false
}
# Each attach/exclusion predicate is present.
# Disks are unconditional now: every disk is listed, and managedBy is projected so each one can be classified.
Assert-CV 'no disk predicate'  ($kql.Contains("type =~ 'Microsoft.Compute/disks'")) $false
Assert-CV 'disks in the in~ list' (CountOf $kql "'Microsoft.Compute/disks'") 1
Assert-CV 'projects managedBy' ($kql.Contains(', managedBy')) $true
Assert-CV 'pip predicate'   ($kql.Contains("isnotempty(tostring(properties.ipConfiguration.id))")) $true
Assert-CV 'vmss predicate'  ($kql.Contains("tostring(properties.orchestrationMode) =~ 'Uniform'")) $true
Assert-CV 'sqldb predicate' ($kql.Contains("name !~ 'master'")) $true
Assert-CV 'nic predicate'   ($kql.Contains("isnotempty(tostring(properties.virtualMachine.id))")) $true
Assert-CV 'front door predicate' ($kql.Contains("tostring(sku.name) has 'AzureFrontDoor'")) $true
# Paging contract: query targets the resources table and projects id.
Assert-CV 'targets resources' ($kql.TrimStart().StartsWith('resources')) $true
Assert-CV 'projects id'       ($kql.Contains('| project id')) $true
# GUARD (the important regression test): each conditional type appears EXACTLY ONCE - inside its guarded clause,
# never also in the unconditional in~ list (a leak there would count unattached disks/IPs/NICs and the master DB).
foreach ($ct in @('Microsoft.Network/publicIPAddresses','Microsoft.Compute/virtualMachineScaleSets','Microsoft.Sql/servers/databases','Microsoft.Network/networkInterfaces','Microsoft.Cdn/profiles')) {
    Assert-CV "$ct appears once (guarded)" (CountOf $kql "'$ct'") 1
    Assert-CV "$ct is guarded"             ($kql.Contains("type =~ '$ct' and")) $true
}

Write-Host "`n[14] ARG row normalization (pure)"
$nameById = @{ 'sub1' = 'Sub One' }; $tenantById = @{ 'sub1' = 'ten1' }
$argRow = [pscustomobject]@{ id='/r'; name='vm1'; type='microsoft.compute/virtualmachines'; resourceGroup='rg1'; location='eastus'; subscriptionId='sub1'; tenantId='rawten'; tags=[pscustomobject]@{ Env='Prod' } }
$n = ConvertFrom-CVAzureGraphRow -Row $argRow -NameById $nameById -TenantById $tenantById
Assert-CV 'type canonicalized'    $n.Type 'Microsoft.Compute/virtualMachines'
Assert-CV 'sub name mapped'       $n.SubscriptionName 'Sub One'
Assert-CV 'tenant mapped'         $n.TenantId 'ten1'
Assert-CV 'tags -> IDictionary'   ($n.Tags -is [System.Collections.IDictionary]) $true
Assert-CV 'tag value'             (Get-CVTagValue -Tags $n.Tags -Key 'Env') 'Prod'
Assert-CV 'canonical type miss'   (Get-CVAzureCloudRewindCanonicalType 'foo/bar') 'foo/bar'
Assert-CV 'null tags -> empty'    ((ConvertTo-CVAzureGraphTagHashtable $null).Count) 0
Assert-CV 'idict tags preserved'  ((ConvertTo-CVAzureGraphTagHashtable @{ A='1' })['A']) '1'
Assert-CV 'no managedBy -> empty' $n.ManagedBy ''
$diskRow = [pscustomobject]@{ id='/d'; name='d1'; type='microsoft.compute/disks'; resourceGroup='rg1'; location='eastus'; subscriptionId='sub1'; tenantId='t'; tags=$null; managedBy='/subscriptions/sub1/resourceGroups/rg1/providers/Microsoft.Compute/virtualMachines/vm1' }
Assert-CV 'managedBy carried'     ((ConvertFrom-CVAzureGraphRow -Row $diskRow).ManagedBy) $diskRow.managedBy

Write-Host "`n[15] Discovery dispatcher (ARM path) returns a FLAT normalized array (not nested)"
function Write-CVLog { param($Message, $Level, $Source) }            # no-op stub (console layer not loaded in tests)
function Set-AzContext { param($SubscriptionId) }                    # no-op
function Get-AzResource {
    @(
        [pscustomobject]@{ ResourceType='Microsoft.Compute/virtualMachines'; Name='vm1'; ResourceGroupName='rg1'; Location='eastus'; ResourceId='/id1'; Tags=@{ Env='Prod' } }
        [pscustomobject]@{ ResourceType='Microsoft.Storage/storageAccounts'; Name='sa1'; ResourceGroupName='rg2'; Location='westus'; ResourceId='/id2'; Tags=@{} }
        [pscustomobject]@{ ResourceType='Microsoft.Foo/bar';                  Name='x';   ResourceGroupName='rg3'; Location='eastus'; ResourceId='/id3'; Tags=@{} }  # not in taxonomy -> dropped
        [pscustomobject]@{ ResourceType='Microsoft.Compute/disks';            Name='osdisk1'; ResourceGroupName='rg1'; Location='eastus'; ResourceId='/id4'; Tags=@{}; ManagedBy='/vm1' }
    )
}
function Get-AzResourceGroup { @([pscustomobject]@{ ResourceGroupName='rg1'; Location='eastus'; ResourceId='/subscriptions/sub1/resourceGroups/rg1'; Tags=@{} }) }
$dispSubs = @([pscustomobject]@{ Id='sub1'; Name='Sub One'; TenantId='ten1' })
$disc = @(Invoke-CVAzureCloudRewindDiscovery -Backend Arm -Subs $dispSubs)
Assert-CV 'dispatcher returns 4 (foo dropped, + 1 resource group)' $disc.Count 4
Assert-CV 'ARM path carries disk ManagedBy' (@($disc | Where-Object Type -eq 'Microsoft.Compute/disks')[0].ManagedBy) '/vm1'
Assert-CV 'ARM path counts resource groups' (@($disc | Where-Object Type -eq 'Microsoft.Resources/subscriptions/resourceGroups').Count) 1
Assert-CV 'element is NOT a nested array'      ($disc[0] -is [System.Array]) $false
Assert-CV 'ResourceGroup is a plain string'    ($disc[0].ResourceGroup -is [string]) $true
Assert-CV 'SubscriptionName mapped'            $disc[0].SubscriptionName 'Sub One'
Assert-CV 'Type preserved'                     $disc[0].Type 'Microsoft.Compute/virtualMachines'

Write-Host "`n[16] Tenant-aware Graph discovery (multi-tenant coverage + context switching)"
# Context starts on tenantB; subs span tenantA (2) + tenantB (1).
#
# The Search-AzGraph stub is deliberately CONTEXT-AWARE: it returns rows only for subscriptions belonging to the
# tenant the context is currently on, exactly like the real cmdlet (one Graph query only ever sees the current
# context's tenant). A context-blind stub cannot catch the bug this test exists for - a $currentTenant left
# pinned to the ORIGINAL context means the loop never switches back to that tenant after moving away, and its
# subscriptions silently return zero rows. Whichever tenant that is depends on hashtable key order, so the
# real-world symptom was an undercount that came and went between runs with no code change.
$script:SetCtxTenants  = @()
$script:CtxTenant      = 'tenantB'
$script:MtTenantOfSub  = @{ subA1 = 'tenantA'; subA2 = 'tenantA'; subB1 = 'tenantB' }
function Get-AzContext { [pscustomobject]@{ Tenant = [pscustomobject]@{ Id = $script:CtxTenant }; Subscription = [pscustomobject]@{ Id = 'subB1' } } }
function Set-AzContext { param($TenantId, $SubscriptionId, $Context, $ErrorAction) if ($TenantId) { $script:SetCtxTenants += "$TenantId"; $script:CtxTenant = "$TenantId" } }
function Search-AzGraph { param($Query, $Subscription, $First, $SkipToken)
    if ($Query -notmatch '^\s*resources\s*\|\s*where type in~') { return @() }   # child queries: no rows in this test
    @($Subscription | Where-Object { $script:MtTenantOfSub["$_"] -eq $script:CtxTenant } | ForEach-Object { [pscustomobject]@{ id="/subs/$_/vm"; name="vm-$_"; type='microsoft.compute/virtualmachines'; resourceGroup='rg'; location='eastus'; subscriptionId=$_; tenantId='t'; tags=$null } }) }
$mtSubs = @(
    [pscustomobject]@{ Id='subA1'; Name='A1'; TenantId='tenantA' }
    [pscustomobject]@{ Id='subA2'; Name='A2'; TenantId='tenantA' }
    [pscustomobject]@{ Id='subB1'; Name='B1'; TenantId='tenantB' }
)
$g = @(Invoke-CVAzureCloudRewindGraphDiscovery -Subs $mtSubs)
Assert-CV 'covers all 3 subs across 2 tenants' $g.Count 3
Assert-CV 'switched context to tenantA'        ($script:SetCtxTenants -contains 'tenantA') $true
Assert-CV 'subA2 present (2nd sub of tenantA)'  ([bool](@($g | Where-Object { $_.Name -eq 'vm-subA2' }).Count)) $true
# The regression guard: tenantB is the STARTING context, so it is the tenant a stale $currentTenant strands.
Assert-CV 'subB1 present (starting tenant)'     ([bool](@($g | Where-Object { $_.Name -eq 'vm-subB1' }).Count)) $true

Write-Host "`n[17] Azure type table (Cloud Rewind supported-resources list, 2026-11-23)"
$tt = @(Get-CVAzureCloudRewindTypeTable)
Assert-CV 'no type listed twice'           (@($tt.Type | Group-Object | Where-Object Count -gt 1).Count) 0
Assert-CV 'every type has a label'         (@($tt | Where-Object { -not $_.Label }).Count) 0
Assert-CV 'billable count'                 $aztx.Billable.Count 43
Assert-CV 'non-billable count'             $aztx.NonBillable.Count 39
# The type kept billable although the 2026-11 list omits it (owner's call, pending CR confirmation).
Assert-CV 'pending = SQL DB'               (($aztx.Pending | Sort-Object) -join ',') 'Microsoft.Sql/servers/databases'
# Disks: owner-confirmed (2026-12-07) - attached to a VM (OS or data) = non-billable, standalone = billable.
$dk = 'Microsoft.Compute/disks'
Assert-CV 'attached data disk non-billable' (Get-CVAzureCloudRewindItemBillable -Item ([pscustomobject]@{ Type=$dk; ManagedBy='/subscriptions/s/resourceGroups/rg/providers/Microsoft.Compute/virtualMachines/vm1' }) -Taxonomy $aztx) $false
Assert-CV 'standalone disk billable'        (Get-CVAzureCloudRewindItemBillable -Item ([pscustomobject]@{ Type=$dk; ManagedBy='' }) -Taxonomy $aztx) $true
Assert-CV 'disk w/o ManagedBy prop billable' (Get-CVAzureCloudRewindItemBillable -Item ([pscustomobject]@{ Type=$dk }) -Taxonomy $aztx) $true
Assert-CV 'disk is Data'                    (Get-CVAzureCloudRewindClass $dk) 'Data'
Assert-CV 'item billable: other types by type' (Get-CVAzureCloudRewindItemBillable -Item ([pscustomobject]@{ Type='Microsoft.KeyVault/vaults'; ManagedBy='/x' }) -Taxonomy $aztx) $true
Assert-CV 'item billable: VM non-billable'  (Get-CVAzureCloudRewindItemBillable -Item ([pscustomobject]@{ Type='Microsoft.Compute/virtualMachines' }) -Taxonomy $aztx) $false
Assert-CV 'item billable: unknown -> null'  ($null -eq (Get-CVAzureCloudRewindItemBillable -Item ([pscustomobject]@{ Type='Microsoft.Foo/bar' }) -Taxonomy $aztx)) $true
# VMs are also absent from the list; the owner confirmed non-billable. Still counted (non-billable Data) so the
# summary shows them, rather than dropped from the taxonomy.
Assert-CV 'VM counted as non-billable Data' ("$(Get-CVCloudRewindBillable -ResourceType 'Microsoft.Compute/virtualMachines' -Taxonomy $aztx)/$(Get-CVAzureCloudRewindClass 'Microsoft.Compute/virtualMachines')") 'False/Data'
foreach ($pt in $aztx.Pending) { Assert-CV "$pt still billable" (Get-CVCloudRewindBillable -ResourceType $pt -Taxonomy $aztx) $true }
# Spot checks across the new categories, both sides.
foreach ($bt in 'Microsoft.ContainerService/managedClusters','Microsoft.DocumentDB/databaseAccounts','Microsoft.Cache/redisEnterprise',
                'Microsoft.Storage/storageAccounts/fileServices/shares','Microsoft.DocumentDB/databaseAccounts/tables','Microsoft.Network/virtualNetworkGateways',
                'Microsoft.ServiceBus/namespaces','Microsoft.SignalRService/WebPubSub','Microsoft.Cdn/profiles','Microsoft.Compute/diskEncryptionSets') {
    Assert-CV "billable: $bt" (Get-CVCloudRewindBillable -ResourceType $bt -Taxonomy $aztx) $true }
foreach ($nt in 'Microsoft.Insights/components','Microsoft.Network/bastionHosts','Microsoft.Network/virtualNetworks/subnets',
                'Microsoft.ContainerService/managedClusters/agentPools','Microsoft.Resources/subscriptions/resourceGroups','Microsoft.Network/privateDnsZones') {
    Assert-CV "non-billable: $nt" (Get-CVCloudRewindBillable -ResourceType $nt -Taxonomy $aztx) $false }
# Dropped (not on the 2026-11 list): managed images.
Assert-CV 'managed images no longer counted' ($null -eq (Get-CVCloudRewindBillable -ResourceType 'Microsoft.Compute/images' -Taxonomy $aztx)) $true
# Not enumerated on purpose (call-per-parent, non-billable): absent from the table, so never half-counted.
foreach ($skip in 'Microsoft.KeyVault/vaults/secrets','Microsoft.ServiceBus/namespaces/queues','Microsoft.Web/sites/functions') {
    Assert-CV "not enumerated: $skip" ($null -eq (Get-CVCloudRewindBillable -ResourceType $skip -Taxonomy $aztx)) $true }
# Every non-top-level type has a discovery path: a props spec, a dedicated Graph query, or the call-child pass.
$propTypes  = @((Get-CVAzureCloudRewindPropChildSpecs).Type)
$graphChild = @((Get-CVAzureCloudRewindChildGraphQueries).Keys)
foreach ($e in @($tt | Where-Object Source -ne 'Top')) {
    $covered = switch ($e.Source) { 'Props' { $propTypes -contains $e.Type } 'Table' { $graphChild -contains $e.Type } 'Call' { $e.Type -like 'Microsoft.Storage/*' -or $e.Type -like 'Microsoft.DocumentDB/databaseAccounts/*' } default { $false } }
    Assert-CV "discovery path for $($e.Type)" $covered $true }
Assert-CV 'category: lower-case Graph type'   (Get-CVAzureCloudRewindCategory 'microsoft.cdn/profiles') 'Azure Front Door'
Assert-CV 'category: function apps share sites' (Get-CVAzureCloudRewindCategory 'Microsoft.Web/sites') 'App Service / Function App'
# Front Door Standard/Premium share Microsoft.Cdn/profiles with classic CDN profiles; only Front Door counts.
Assert-CV 'Front Door Premium counted' (Test-CVAzureCloudRewindInclude -Resource ([pscustomobject]@{ ResourceType='Microsoft.Cdn/profiles'; Name='fd'; ResourceGroupName='rg'; Sku=[pscustomobject]@{ Name='Premium_AzureFrontDoor' } })) $true
Assert-CV 'classic CDN profile excluded' (Test-CVAzureCloudRewindInclude -Resource ([pscustomobject]@{ ResourceType='Microsoft.Cdn/profiles'; Name='cdn'; ResourceGroupName='rg'; Sku=[pscustomobject]@{ Name='Standard_Microsoft' } })) $false

Write-Host "`n[18] Child Resource Graph queries (free: read from parent properties / other tables)"
$cq = Get-CVAzureCloudRewindChildGraphQueries
foreach ($k in $cq.Keys) {
    Assert-CV "$k projects id (paging)"           ($cq[$k].Contains('| project id')) $true
    Assert-CV "$k projects the shared columns"    ($cq[$k] -match 'resourceGroup' -and $cq[$k] -match 'subscriptionId' -and $cq[$k] -match 'tags') $true
}
foreach ($s in (Get-CVAzureCloudRewindPropChildSpecs)) {
    Assert-CV "$($s.Type): expands parent property" ($cq[$s.Type].Contains("mv-expand child = properties.$($s.Property)")) $true
    # The default mv-expand cap is 128 per row; a bigger VNet would silently undercount.
    Assert-CV "$($s.Type): mv-expand limit raised"   ($cq[$s.Type].Contains('limit 2000')) $true
    Assert-CV "$($s.Type): emits the child type"     ($cq[$s.Type].Contains("type = '$($s.Type)'")) $true
}
Assert-CV 'VMSS VMs come from computeresources'   ($cq['Microsoft.Compute/virtualMachineScaleSets/virtualMachines'].TrimStart().StartsWith('computeresources')) $true
Assert-CV 'resource groups from resourcecontainers' ($cq['Microsoft.Resources/subscriptions/resourceGroups'].TrimStart().StartsWith('resourcecontainers')) $true

Write-Host "`n[19] Child item shape (inherits the parent's scope)"
$par = [pscustomobject]@{ Type='Microsoft.Network/virtualNetworks'; Name='vnet1'; ResourceGroup='rgN'; Location='westus'; SubscriptionId='s1'; SubscriptionName='S1'; TenantId='t1'; Id='/subs/s1/vnet1'; Tags=@{ Env='Prod' } }
$ci = New-CVAzureCloudRewindChildItem -Parent $par -Type 'Microsoft.Network/virtualNetworks/subnets' -Name 'default' -Id '/subs/s1/vnet1/subnets/default'
Assert-CV 'child name is parent/child'   $ci.Name 'vnet1/default'
Assert-CV 'child inherits RG'            $ci.ResourceGroup 'rgN'
Assert-CV 'child inherits tags (filters)' (Get-CVTagValue -Tags $ci.Tags -Key 'Env') 'Prod'
$ap = New-CVAzureCloudRewindChildItem -Parent $par -Type 'Microsoft.ContainerService/managedClusters/agentPools' -Name 'pool1'
Assert-CV 'missing id synthesized'       $ap.Id '/subs/s1/vnet1/agentPools/pool1'
$rc = New-CVAzureCloudRewindChildItem -Parent $par -Type 'Microsoft.Network/firewallPolicies/ruleCollectionGroups' -Id '/p/ruleCollectionGroups/rcg9'
Assert-CV 'missing name taken from id'   $rc.Name 'vnet1/rcg9'

Write-Host "`n[20] Cosmos API + share-parent helpers"
Assert-CV 'Table account'      (Get-CVAzureCosmosApi -Kind 'GlobalDocumentDB' -Capabilities @('EnableTable')) 'Table'
Assert-CV 'Cassandra account'  (Get-CVAzureCosmosApi -Kind 'GlobalDocumentDB' -Capabilities @('EnableCassandra')) 'Cassandra'
Assert-CV 'Gremlin account'    (Get-CVAzureCosmosApi -Kind 'GlobalDocumentDB' -Capabilities @('EnableGremlin')) 'Gremlin'
Assert-CV 'Mongo by kind'      (Get-CVAzureCosmosApi -Kind 'MongoDB') 'Mongo'
Assert-CV 'plain = NoSQL'      (Get-CVAzureCosmosApi -Kind 'GlobalDocumentDB') 'NoSQL'
Assert-CV 'serverless cap ignored' (Get-CVAzureCosmosApi -Kind 'GlobalDocumentDB' -Capabilities @('EnableServerless')) 'NoSQL'
Assert-CV 'share parent id'    (Get-CVAzureShareParentId '/subscriptions/S/resourceGroups/R/providers/Microsoft.Storage/storageAccounts/SA1/fileServices/default/shares/x') '/subscriptions/s/resourcegroups/r/providers/microsoft.storage/storageaccounts/sa1'
Assert-CV 'non-share id -> empty' (Get-CVAzureShareParentId '/subscriptions/S/x') ''

Write-Host "`n[21] Call-per-parent children: File Shares (DP reuse) + Cosmos DB children"
$script:CallLog = New-Object System.Collections.Generic.List[string]
$script:Warnings = New-Object System.Collections.Generic.List[string]
function Write-CVLog { param($Message, $Level, $Source) if ($Level -eq 'Warning') { $script:Warnings.Add("$Message") } }
function Get-AzContext { [pscustomobject]@{ Tenant = [pscustomobject]@{ Id = 't1' } } }
function Set-AzContext { param($SubscriptionId, $TenantId, $Context, $ErrorAction) }
function Get-AzRmStorageShare { param($ResourceGroupName, $StorageAccountName, $ErrorAction)
    $script:CallLog.Add("share:$StorageAccountName")
    switch ($StorageAccountName) {
        'blobonly' { throw 'FeatureNotSupportedForAccount: File is not supported for the account.' }
        'broken'   { throw 'AuthorizationFailed' }
        default    { @([pscustomobject]@{ Name = 'live1'; Id = "/sa/$StorageAccountName/fileServices/default/shares/live1" }) } } }
function Get-AzCosmosDBAccount { param($ResourceGroupName, $Name, $ErrorAction)
    $script:CallLog.Add("cosmos:$Name")
    switch ($Name) {
        'tbl'   { [pscustomobject]@{ Kind = 'GlobalDocumentDB'; Capabilities = @([pscustomobject]@{ Name = 'EnableTable' }) } }
        'mongo' { [pscustomobject]@{ Kind = 'MongoDB'; Capabilities = @() } }
        default { [pscustomobject]@{ Kind = 'GlobalDocumentDB'; Capabilities = @() } } } }
function Get-AzCosmosDBTable { param($ResourceGroupName, $AccountName, $ErrorAction) @(1..3 | ForEach-Object { [pscustomobject]@{ Name = "t$_"; Id = "/c/$AccountName/tables/t$_" } }) }
function Get-AzCosmosDBSqlDatabase { param($ResourceGroupName, $AccountName, $ErrorAction) @([pscustomobject]@{ Name = 'db1'; Id = "/c/$AccountName/sqlDatabases/db1" }) }
function Get-AzCosmosDBCassandraKeyspace { param($ResourceGroupName, $AccountName, $ErrorAction) $script:CallLog.Add('keyspace'); @() }
function P { param($Type, $Name) [pscustomobject]@{ Type=$Type; Name=$Name; ResourceGroup='rg'; Location='eastus'; SubscriptionId='s1'; SubscriptionName='S1'; TenantId='t1'
    Id="/subscriptions/s1/resourceGroups/rg/providers/$Type/$Name"; Tags=@{} } }
$sa = 'Microsoft.Storage/storageAccounts'; $cd = 'Microsoft.DocumentDB/databaseAccounts'
$parents = @( (P $sa 'dpsa'), (P $sa 'dpempty'), (P $sa 'notlisted'), (P $sa 'blobonly'), (P $sa 'broken'),
              (P $cd 'tbl'), (P $cd 'nosql'), (P $cd 'mongo'), (P 'Microsoft.Compute/virtualMachines' 'vm1') )
$dpShares = @(
    [pscustomobject]@{ Name = 'a'; ResourceId = "/subscriptions/s1/resourceGroups/rg/providers/$sa/dpsa/fileServices/default/shares/a" }
    [pscustomobject]@{ Name = 'b'; ResourceId = "/subscriptions/s1/resourceGroups/rg/providers/$sa/dpsa/fileServices/default/shares/b" }
)
$listedIds = @("/subscriptions/s1/resourceGroups/rg/providers/$sa/dpsa".ToLowerInvariant(), "/subscriptions/s1/resourceGroups/rg/providers/$sa/dpempty".ToLowerInvariant())
$kids = @(Invoke-CVAzureCloudRewindCallChildDiscovery -Items $parents -FileShares $dpShares -ListedStorageAccountIds $listedIds)
$shares = @($kids | Where-Object Type -eq 'Microsoft.Storage/storageAccounts/fileServices/shares')
Assert-CV 'DP-listed account: its 2 shares reused'      (@($shares | Where-Object Name -like 'dpsa/*').Count) 2
Assert-CV 'DP-listed accounts: no share call made'      (@($script:CallLog | Where-Object { $_ -in 'share:dpsa','share:dpempty' }).Count) 0
Assert-CV 'DP-listed empty account: zero shares'        (@($shares | Where-Object Name -like 'dpempty/*').Count) 0
Assert-CV 'not-listed account: listed live'             (@($shares | Where-Object Name -eq 'notlisted/live1').Count) 1
Assert-CV 'blob-only account: zero shares'             (@($shares | Where-Object Name -like 'blobonly/*').Count) 0
# 'broken' is a real failure and is reported; 'blobonly' (FeatureNotSupported) is not, so the count is 1, not 2.
Assert-CV 'only the real failure is reported'           ([bool]($script:Warnings -match 'could not list File Shares for 1 account')) $true
Assert-CV 'Cosmos Table account: 3 tables (billable)'   (@($kids | Where-Object Type -eq 'Microsoft.DocumentDB/databaseAccounts/tables').Count) 3
Assert-CV 'Cosmos NoSQL account: 1 database'            (@($kids | Where-Object Type -eq 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases').Count) 1
Assert-CV 'Mongo account: no child call'                ($script:CallLog -contains 'keyspace') $false
Assert-CV 'non-parent types ignored'                    (@($kids | Where-Object Name -like 'vm1*').Count) 0
$tblKid = @($kids | Where-Object Type -eq 'Microsoft.DocumentDB/databaseAccounts/tables')[0]
$dbKid  = @($kids | Where-Object Type -eq 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases')[0]
Assert-CV 'Cosmos table classifies billable'            (Get-CVCloudRewindBillable -ResourceType $tblKid.Type -Taxonomy $aztx) $true
Assert-CV 'Cosmos NoSQL db classifies non-billable'     (Get-CVCloudRewindBillable -ResourceType $dbKid.Type -Taxonomy $aztx) $false
Assert-CV 'File Share classifies billable'              (Get-CVCloudRewindBillable -ResourceType $shares[0].Type -Taxonomy $aztx) $true
Assert-CV 'no parents -> no calls, empty'               (@(Invoke-CVAzureCloudRewindCallChildDiscovery -Items @((P 'Microsoft.Compute/virtualMachines' 'x'))).Count) 0

Write-Host ("`n{0}  {1} passed, {2} failed  {0}" -f ('=' * 6), $script:Pass, $script:Fail) -ForegroundColor ($script:Fail ? 'Red' : 'Green')
exit ($script:Fail -gt 0 ? 1 : 0)
