#Requires -Version 5.1
#Requires -Modules FailoverClusters, Hyper-V

<#
.SYNOPSIS
    Gathers comprehensive details about a Windows Server 2025 Failover Cluster
    and its Hyper-V virtual machines, then generates an HTML report.

.DESCRIPTION
    Collects and reports on:
      - Cluster general properties and ALL advanced cluster settings
      - Cluster nodes (hardware, OS, CPU, memory, uptime, Hyper-V host settings)
      - Cluster networks and network adapters
      - Cluster shared volumes (CSV)
      - Cluster resources and resource groups (roles)
      - Hyper-V host settings per node (live migration, NUMA, storage paths)
      - Virtual machines - full config including CPU, memory, integration services,
        security (TPM/Shielded), firmware/boot order, disks, NICs, snapshots
      - Per-VM detailed settings panel
      - Cluster events (last N hours, Warning/Error/Critical)

.PARAMETER ClusterName
    Name or IP of the cluster to query. Defaults to the local cluster.

.PARAMETER ReportPath
    Full path for the HTML output file.
    Defaults to ".\ClusterReport_<timestamp>.html".

.PARAMETER EventHours
    Number of hours back to collect cluster-related events. Default: 24.

.EXAMPLE
    .\Get-ClusterHyperVReport.ps1 -ClusterName "MYCLUSTER" -ReportPath "C:\Reports\cluster.html"

.NOTES
    Requires administrative privileges and the FailoverClusters + Hyper-V
    PowerShell modules. Compatible with Windows Server 2025.
#>

[CmdletBinding()]
param(
    [string]$ClusterName = ".",
    [string]$ReportPath  = ".\ClusterReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').html",
    [int]$EventHours     = 24
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Load System.Web early so HtmlEncode is available during data collection
Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

#region -- Helper functions ---------------------------------------------------

function Format-Bytes {
    param([long]$Bytes)
    switch ($Bytes) {
        { $_ -ge 1TB } { return "{0:N2} TB" -f ($_ / 1TB) }
        { $_ -ge 1GB } { return "{0:N2} GB" -f ($_ / 1GB) }
        { $_ -ge 1MB } { return "{0:N2} MB" -f ($_ / 1MB) }
        { $_ -ge 1KB } { return "{0:N2} KB" -f ($_ / 1KB) }
        default        { return "$_ B" }
    }
}

function Get-UptimeString {
    param([TimeSpan]$ts)
    "$($ts.Days)d $($ts.Hours)h $($ts.Minutes)m"
}

# Safe: guards a value already in hand (null/empty check only)
function Safe {
    param($Value, [string]$Default = "N/A")
    if ($null -eq $Value -or "$Value" -eq "") { return $Default }
    return "$Value"
}

# Get-Prop: safely reads a named property under Set-StrictMode.
# Catches PropertyNotFoundException so missing properties return N/A.
function Get-Prop {
    param([object]$Obj, [string]$Prop, [string]$Default = "N/A")
    if ($null -eq $Obj) { return $Default }
    try {
        $val = $Obj.$Prop
        if ($null -eq $val -or "$val" -eq "") { return $Default }
        return "$val"
    } catch { return $Default }
}

function New-HtmlTable {
    param(
        [string]$Id,
        [string[]]$Headers,
        [string[][]]$Rows,
        [string]$EmptyMessage = "No data available."
    )
    if (-not $Rows -or @($Rows).Count -eq 0) {
        return "<p class='empty'>$EmptyMessage</p>"
    }
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append("<table id='$Id'><thead><tr>")
    foreach ($h in $Headers) { [void]$sb.Append("<th>$h</th>") }
    [void]$sb.Append("</tr></thead><tbody>")
    foreach ($row in $Rows) {
        [void]$sb.Append("<tr>")
        foreach ($cell in $row) { [void]$sb.Append("<td>$cell</td>") }
        [void]$sb.Append("</tr>")
    }
    [void]$sb.Append("</tbody></table>")
    return $sb.ToString()
}

function New-KvTable {
    param([string]$Id, [System.Collections.Specialized.OrderedDictionary]$Data)
    if (-not $Data -or $Data.Count -eq 0) { return "<p class='empty'>No data available.</p>" }
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append("<table id='$Id' class='kv-table'><tbody>")
    foreach ($key in $Data.Keys) {
        $raw = $Data[$key]
        if ($null -eq $raw -or "$raw" -eq "") {
            # Section divider row - key is the label, value cell empty
            [void]$sb.Append("<tr class='section-divider'><th>$key</th><td></td></tr>")
        } else {
            $val = [System.Web.HttpUtility]::HtmlEncode("$raw")
            [void]$sb.Append("<tr><th>$key</th><td>$val</td></tr>")
        }
    }
    [void]$sb.Append("</tbody></table>")
    return $sb.ToString()
}

function Get-StatusBadge {
    param([string]$Status)
    $class = switch -Wildcard ($Status) {
        "Up"         { "badge-ok"   }
        "Online"     { "badge-ok"   }
        "Running"    { "badge-ok"   }
        "Normal*"    { "badge-ok"   }
        "Healthy"    { "badge-ok"   }
        "True"       { "badge-ok"   }
        "Enabled"    { "badge-ok"   }
        "Down"       { "badge-crit" }
        "Offline"    { "badge-crit" }
        "Failed"     { "badge-crit" }
        "Critical*"  { "badge-crit" }
        "False"      { "badge-info" }
        "Disabled"   { "badge-info" }
        "Paused"     { "badge-warn" }
        "Warn*"      { "badge-warn" }
        "Degraded*"  { "badge-warn" }
        default      { "badge-info" }
    }
    return "<span class='badge $class'>$Status</span>"
}

function New-Section {
    param([string]$Id, [string]$Icon, [string]$Title, [string]$Content, [switch]$Collapsed)
    if ($Collapsed) { $collClass = " collapsed" } else { $collClass = "" }
    if ($Collapsed) { $bodyClass = " hidden" } else { $bodyClass = "" }
    return @"
<section id="$Id" class="section">
  <div class="section-header$collClass">
    <span class="section-icon">$Icon</span>
    <h2>$Title</h2>
  </div>
  <div class="section-body$bodyClass">$Content</div>
</section>
"@
}

function New-SearchBar {
    param([string]$InputId, [string]$TableId, [string]$Placeholder = "Type to filter...")
    return "<div class='search-row'><label>Filter:</label><input type='text' id='$InputId' " +
           "onkeyup='filterTable(this,`"$TableId`")' placeholder='$Placeholder'></div>"
}

#endregion

#region -- Data collection ----------------------------------------------------

Write-Host "[*] Connecting to cluster: $ClusterName" -ForegroundColor Cyan
$cluster     = Get-Cluster -Name $ClusterName
$clusterName = $cluster.Name
Write-Host "[+] Cluster: $clusterName" -ForegroundColor Green

#-- Cluster: Basic Properties -------------------------------------------------
Write-Host "[*] Collecting cluster properties..." -ForegroundColor Cyan
$quorum = Get-ClusterQuorum -Cluster $clusterName

$clusterBasicProps = [ordered]@{
    "Cluster Name"              = $cluster.Name
    "Domain"                    = $cluster.Domain
    "Cluster Functional Level"  = $cluster.ClusterFunctionalLevel
    "Quorum Type"               = $quorum.QuorumType
    "Quorum Resource"           = (Get-Prop $quorum 'QuorumResource')
    "Shared Volumes Root"       = $cluster.SharedVolumesRoot
    "Enable Shared Volumes"     = $cluster.EnableSharedVolumes
    "Report Generated"          = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
}

#-- Cluster: Advanced Settings ------------------------------------------------
Write-Host "[*] Collecting advanced cluster settings..." -ForegroundColor Cyan
$clusterAdvProps = [ordered]@{
    "--- Failover and Health ---"                      = ""
    "Same Subnet Delay (ms)"                           = (Get-Prop $cluster 'SameSubnetDelay')
    "Same Subnet Threshold"                            = (Get-Prop $cluster 'SameSubnetThreshold')
    "Cross Subnet Delay (ms)"                          = (Get-Prop $cluster 'CrossSubnetDelay')
    "Cross Subnet Threshold"                           = (Get-Prop $cluster 'CrossSubnetThreshold')
    "Route History Length"                             = (Get-Prop $cluster 'RouteHistoryLength')
    "Request Reply Timeout (ms)"                       = (Get-Prop $cluster 'RequestReplyTimeout')
    "Node Connection Timeout (ms)"                     = (Get-Prop $cluster 'NodeConnectionTimeout')
    "Hung Registration Action"                         = (Get-Prop $cluster 'HungRegistrationAction')
    "Health Check Interval (ms)"                       = (Get-Prop $cluster 'HealthCheckInterval')
    "Drain on Shutdown"                                = (Get-Prop $cluster 'DrainOnShutdown')
    "Shutdown Timeout (min)"                           = (Get-Prop $cluster 'ShutdownTimeoutInMinutes')
    "Add Evict Delay (s)"                              = (Get-Prop $cluster 'AddEvictDelay')
    "Group Dependency Timeout"                         = (Get-Prop $cluster 'GroupDependencyTimeout')
    "Ignore Persistent State On Startup"               = (Get-Prop $cluster 'IgnorePersistentStateOnStartup')
    "Placement Options"                                = (Get-Prop $cluster 'PlacementOptions')
    "Resiliency Default Period (s)"                    = (Get-Prop $cluster 'ResiliencyDefaultPeriod')
    "Resiliency Level"                                 = (Get-Prop $cluster 'ResiliencyLevel')
    "--- Quorum ---"                                   = ""
    "Dynamic Quorum"                                   = (Get-Prop $cluster 'DynamicQuorum')
    "Dynamic Tie Breaker"                              = (Get-Prop $cluster 'DynamicTieBreaker')
    "Lower Quorum Priority Node ID"                    = (Get-Prop $cluster 'LowerQuorumPriorityNodeId')
    "Witness Dynamic Weight"                           = (Get-Prop $cluster 'WitnessDynamicWeight')
    "Witness Restart Interval (min)"                   = (Get-Prop $cluster 'WitnessRestartInterval')
    "Witness Database Write Timeout"                   = (Get-Prop $cluster 'WitnessDatabaseWriteTimeout')
    "--- Auto-Balancing ---"                           = ""
    "Auto Balancer Mode"                               = (Get-Prop $cluster 'AutoBalancerMode')
    "Auto Balancer Level"                              = (Get-Prop $cluster 'AutoBalancerLevel')
    "--- Storage ---"                                  = ""
    "Block Cache Size (MB)"                            = (Get-Prop $cluster 'BlockCacheSize')
    "CSV Balancer"                                     = (Get-Prop $cluster 'CsvBalancer')
    "Use Client Access Networks for CSV"               = (Get-Prop $cluster 'UseClientAccessNetworksForCsv')
    "S2D Enabled"                                      = (Get-Prop $cluster 'S2DEnabled')
    "S2D Optimizations"                                = (Get-Prop $cluster 'S2DOptimizations')
    "S2D Cache Desired State"                          = (Get-Prop $cluster 'S2DCacheDesiredState')
    "S2D Cache Flash Reserve Percent"                  = (Get-Prop $cluster 'S2DCacheFlashReservePercent')
    "S2D Cache Metadata Reserve Bytes"                 = (Get-Prop $cluster 'S2DCacheMetadataReserveBytes')
    "S2D Cache Page Size KB"                           = (Get-Prop $cluster 'S2DCachePageSizeKBytes')
    "S2D IO Latency Threshold (us)"                    = (Get-Prop $cluster 'S2DIOLatencyThreshold')
    "--- Security ---"                                 = ""
    "Security Level"                                   = (Get-Prop $cluster 'SecurityLevel')
    "Security Challenge Response"                      = (Get-Prop $cluster 'SecurityChallengeResponse')
    "Net FT IPSec Enabled"                             = (Get-Prop $cluster 'NetftIPSecEnabled')
    "Admin Access Point"                               = (Get-Prop $cluster 'AdminAccessPoint')
    "--- Virtual Machines ---"                         = ""
    "VM Monitoring Interval (s)"                       = (Get-Prop $cluster 'VmMonitoringInterval')
    "VM Monitoring Time (ms)"                          = (Get-Prop $cluster 'VmMonitoringTime')
    "--- Diagnostics ---"                              = ""
    "Cluster Log Level"                                = (Get-Prop $cluster 'ClusterLogLevel')
    "Cluster Log Size (MB)"                            = (Get-Prop $cluster 'ClusterLogSize')
    "Message Buffer Length"                            = (Get-Prop $cluster 'MessageBufferLength')
    "Backup In Progress"                               = (Get-Prop $cluster 'BackupInProgress')
    "Max Node Count"                                   = (Get-Prop $cluster 'MaxNumberOfNodes')
    "Preferred Site"                                   = (Get-Prop $cluster 'PreferredSite')
    "Default Flow Control Period (ms)"                 = (Get-Prop $cluster 'DefaultFlowControlPeriod')
}

#-- Nodes ---------------------------------------------------------------------
Write-Host "[*] Collecting node information..." -ForegroundColor Cyan
$nodeRows    = @()
$nodeDetails = [ordered]@{}

$nodes = Get-ClusterNode -Cluster $clusterName
foreach ($node in $nodes) {
    try {
        $os   = Get-CimInstance -ClassName Win32_OperatingSystem -ComputerName $node.Name -EA Stop
        $cs   = Get-CimInstance -ClassName Win32_ComputerSystem  -ComputerName $node.Name -EA Stop
        $cpu  = Get-CimInstance -ClassName Win32_Processor       -ComputerName $node.Name -EA Stop | Select-Object -First 1
        $bios = Get-CimInstance -ClassName Win32_BIOS            -ComputerName $node.Name -EA Stop
        $uptime   = (Get-Date) - $os.LastBootUpTime
        $totalRAM = Format-Bytes ($cs.TotalPhysicalMemory)
        $freeRAM  = Format-Bytes ($os.FreePhysicalMemory * 1KB)
        $usedRAM  = Format-Bytes ($cs.TotalPhysicalMemory - ($os.FreePhysicalMemory * 1KB))
        $cpuCount = $cs.NumberOfLogicalProcessors
        $physCPU  = $cs.NumberOfProcessors
        $osVer    = $os.Caption
        $upStr    = Get-UptimeString $uptime
        $cpuName  = $cpu.Name.Trim()
        $cpuCores = $cpu.NumberOfCores
        $biosVer  = "$($bios.Manufacturer) $($bios.SMBIOSBIOSVersion)"
    } catch {
        $totalRAM = $freeRAM = $usedRAM = $cpuCount = $osVer = $upStr = "N/A"
        $physCPU  = $cpuName = $cpuCores = $biosVer = "N/A"
    }

    $nodeStateBadge = Get-StatusBadge $node.State.ToString()
    $nodeRows += ,@(
        $node.Name, $nodeStateBadge, $node.NodeWeight,
        $osVer, $physCPU, $cpuCount, $cpuName,
        $totalRAM, $usedRAM, $freeRAM, $upStr, $biosVer
    )

    $hvHost = $null
    try { $hvHost = Get-VMHost -ComputerName $node.Name -EA Stop } catch {}

    $nd = [ordered]@{
        "--- Identity ---"                  = ""
        "Node Name"                         = $node.Name
        "Cluster"                           = $clusterName
        "Node State"                        = $node.State
        "Node Weight"                       = $node.NodeWeight
        "Fault Domain"                      = (Get-Prop $node 'FaultDomain')
        "Dynamic Weight"                    = (Get-Prop $node 'DynamicWeight')
        "--- Hardware ---"                  = ""
        "Operating System"                  = $osVer
        "BIOS Version"                      = $biosVer
        "Physical CPU Sockets"              = $physCPU
        "Logical Processors"                = $cpuCount
        "CPU Model"                         = $cpuName
        "CPU Cores per Socket"              = $cpuCores
        "Total RAM"                         = $totalRAM
        "Used RAM"                          = $usedRAM
        "Free RAM"                          = $freeRAM
        "Uptime"                            = $upStr
    }
    if ($hvHost) {
        $nd["--- Hyper-V Host Settings ---"]                    = ""
        $nd["Hyper-V Version"]                                  = (Get-Prop $hvHost 'HyperVVersion')
        $nd["Logical Processor Count"]                          = (Get-Prop $hvHost 'LogicalProcessorCount')
        $ndMemCap = Format-Bytes $hvHost.MemoryCapacity
        $nd["Memory Capacity"]                                  = $ndMemCap
        $nd["VM Default Path"]                                  = (Get-Prop $hvHost 'VirtualMachinePath')
        $nd["VHD Default Path"]                                 = (Get-Prop $hvHost 'VirtualHardDiskPath')
        $nd["--- Live Migration ---"]                           = ""
        $nd["Live Migration Enabled"]                           = (Get-Prop $hvHost 'VirtualMachineMigrationEnabled')
        $nd["Max Concurrent Live Migrations"]                   = (Get-Prop $hvHost 'MaximumVirtualMachineMigrations')
        $nd["Max Concurrent Storage Migrations"]                = (Get-Prop $hvHost 'MaximumStorageMigrations')
        $nd["Auth Protocol"]                                    = (Get-Prop $hvHost 'VirtualMachineMigrationAuthenticationType')
        $nd["Performance Option"]                               = (Get-Prop $hvHost 'VirtualMachineMigrationPerformanceOption')
        $nd["Use Any Network for Migration"]                    = (Get-Prop $hvHost 'UseAnyNetworkForMigration')
        $nd["--- NUMA and Resources ---"]                       = ""
        $nd["NUMA Spanning Enabled"]                            = (Get-Prop $hvHost 'NumaSpanningEnabled')
        $nd["SR-IOV Support"]                                   = (Get-Prop $hvHost 'IovSupport')
        $nd["Resource Metering Enabled"]                        = (Get-Prop $hvHost 'ResourceMeteringEnabled')
        $nd["Enhanced Session Mode Policy"]                     = (Get-Prop $hvHost 'EnableEnhancedSessionMode')
        $nd["--- MAC Address Pool ---"]                         = ""
        $nd["MAC Address Min"]                                  = (Get-Prop $hvHost 'MacAddressMinimum')
        $nd["MAC Address Max"]                                  = (Get-Prop $hvHost 'MacAddressMaximum')
        $nd["Fibre Channel WWN Min"]                            = (Get-Prop $hvHost 'FibreChannelWwnnMinimum')
        $nd["Fibre Channel WWN Max"]                            = (Get-Prop $hvHost 'FibreChannelWwnnMaximum')
    }
    $nodeDetails[$node.Name] = $nd
}

#-- Cluster Networks ----------------------------------------------------------
Write-Host "[*] Collecting network information..." -ForegroundColor Cyan
$netRows = @()
foreach ($net in (Get-ClusterNetwork -Cluster $clusterName)) {
    $netBadge   = Get-StatusBadge $net.State.ToString()
    $netAutoMet = Get-Prop $net 'AutoMetric'
    $netIpv6    = $net.Ipv6Addresses -join ", "
    $netIpv6Pfx = $net.Ipv6PrefixLengths -join ", "
    $netRows += ,@(
        $net.Name, $net.Address, $net.AddressMask,
        $netBadge, $net.Role, $net.Metric,
        $netAutoMet, $netIpv6, $netIpv6Pfx
    )
}

$netAdapterRows = @()
foreach ($nic in (Get-ClusterNetworkInterface -Cluster $clusterName)) {
    $nicBadge   = Get-StatusBadge $nic.State.ToString()
    $nicDhcp    = Get-Prop $nic 'DhcpEnabled'
    $nicAdpId   = Get-Prop $nic 'AdapterId'
    $nicIpv4    = $nic.Ipv4Addresses -join ", "
    $nicIpv6    = $nic.Ipv6Addresses -join ", "
    $netAdapterRows += ,@(
        $nic.Node, $nic.Name, $nic.Network,
        $nicIpv4, $nicIpv6, $nicBadge, $nicDhcp, $nicAdpId
    )
}

#-- Cluster Shared Volumes ----------------------------------------------------
Write-Host "[*] Collecting Cluster Shared Volumes..." -ForegroundColor Cyan
$csvRows = @()
try {
    foreach ($csv in (Get-ClusterSharedVolume -Cluster $clusterName)) {
        $info      = $csv.SharedVolumeInfo
        if ($info.Partition.Size)      { $totalSize = Format-Bytes $info.Partition.Size }      else { $totalSize = "N/A" }
        if ($info.Partition.FreeSpace) { $freeSize  = Format-Bytes $info.Partition.FreeSpace } else { $freeSize  = "N/A" }
        if ($info.Partition.PercentFree -gt 0) {
            $p = [math]::Round(100 - $info.Partition.PercentFree, 1)
            $usedPct = "<div class='progress-bar-wrap'><div class='progress-bar' style='width:{0}%'></div><span>{0}%</span></div>" -f $p
        } else { $usedPct = "N/A" }
        $csvBadge   = Get-StatusBadge $csv.State.ToString()
        $csvBlkRedir = Get-Prop $info 'BlockRedirectedIOReason'
        $csvFsRedir  = Get-Prop $info 'FileSystemRedirectedIOReason'
        $csvMaint    = Get-Prop $csv  'MaintenanceMode'
        $csvRows += ,@(
            $csv.Name, $info.FriendlyVolumeName, $csv.OwnerNode,
            $csvBadge, $totalSize, $freeSize, $usedPct,
            $csvBlkRedir, $csvFsRedir, $csvMaint
        )
    }
} catch {
    Write-Warning "Could not retrieve CSVs: $_"
}

#-- Cluster Roles -------------------------------------------------------------
Write-Host "[*] Collecting cluster roles/resource groups..." -ForegroundColor Cyan
$roleRows = @()
$roles = Get-ClusterGroup -Cluster $clusterName
foreach ($role in $roles) {
    $roleBadge    = Get-StatusBadge $role.State.ToString()
    $roleFailThr  = Get-Prop $role 'FailoverThreshold'
    $roleFailPer  = Get-Prop $role 'FailoverPeriod'
    $roleFbStart  = Get-Prop $role 'FailbackWindowStart'
    $roleFbEnd    = Get-Prop $role 'FailbackWindowEnd'
    $rolePersist  = Get-Prop $role 'PersistentState'
    $roleAntiAff  = Get-Prop $role 'AntiAffinityClassNames'
    $roleRows += ,@(
        $role.Name, $role.GroupType, $role.OwnerNode,
        $roleBadge, $role.Priority, $role.AutoFailbackType,
        $roleFailThr, $roleFailPer, $roleFbStart, $roleFbEnd,
        $rolePersist, $roleAntiAff
    )
}

#-- Cluster Resources ---------------------------------------------------------
Write-Host "[*] Collecting cluster resources..." -ForegroundColor Cyan
$resRows = @()
foreach ($res in (Get-ClusterResource -Cluster $clusterName)) {
    $resBadge     = Get-StatusBadge $res.State.ToString()
    $resIsAlive   = Get-Prop $res 'IsAlivePollInterval'
    $resLooksAlive= Get-Prop $res 'LooksAlivePollInterval'
    $resRestAct   = Get-Prop $res 'RestartAction'
    $resRestDel   = Get-Prop $res 'RestartDelay'
    $resRestPer   = Get-Prop $res 'RestartPeriod'
    $resRestThr   = Get-Prop $res 'RestartThreshold'
    $resPendTO    = Get-Prop $res 'PendingTimeout'
    $resDeadTO    = Get-Prop $res 'DeadlockTimeout'
    $resRows += ,@(
        $res.Name, $res.ResourceType, $res.OwnerGroup, $res.OwnerNode,
        $resBadge, $resIsAlive, $resLooksAlive, $resRestAct,
        $resRestDel, $resRestPer, $resRestThr, $resPendTO, $resDeadTO
    )
}

#-- Hyper-V VMs + detailed settings -------------------------------------------
Write-Host "[*] Collecting Hyper-V VM information..." -ForegroundColor Cyan
$vmRows      = @()
$vmDiskRows  = @()
$vmNicRows   = @()
$vmSnapRows  = @()
$vmDetailMap = [ordered]@{}

foreach ($node in $nodes) {
    if ($node.State -ne 'Up') { continue }
    try {
        $vms = @(Get-VM -ComputerName $node.Name -ErrorAction Stop)
        foreach ($vm in $vms) {

            if ($vm.Uptime.TotalSeconds -gt 0) { $uptime = Get-UptimeString $vm.Uptime } else { $uptime = "--" }
            $replication = try { (Get-VMReplication -VMName $vm.Name -ComputerName $node.Name -EA Stop).ReplicationHealth } catch { "N/A" }

            $vmStateBadge  = Get-StatusBadge $vm.State.ToString()
            $vmMemAssigned = Format-Bytes $vm.MemoryAssigned
            $vmMemStartup  = Format-Bytes $vm.MemoryStartup
            $vmMemMax      = Format-Bytes $vm.MemoryMaximum
            $vmRows += ,@(
                $vm.Name, $node.Name, $vmStateBadge,
                $vm.Generation, $vm.Version, $vm.ProcessorCount,
                $vmMemAssigned, $vmMemStartup, $vm.DynamicMemoryEnabled,
                $vmMemMax, $uptime, $vm.Path, $vm.CheckpointType, $replication
            )

            # Per-VM detail data - gather objects
            $vmProc = try { Get-VMProcessor           -VM $vm -EA Stop } catch { $null }
            $vmMem  = try { Get-VMMemory              -VM $vm -EA Stop } catch { $null }
            $vmIS   = try { @(Get-VMIntegrationService -VM $vm -EA Stop) } catch { @() }
            $vmSec  = try { Get-VMSecurity            -VM $vm -EA Stop } catch { $null }
            $vmFW   = try { Get-VMFirmware            -VM $vm -EA Stop } catch { $null }
            $vmBIOS = try { Get-VMBios                -VM $vm -EA Stop } catch { $null }
            $vmCOM  = try { @(Get-VMComPort           -VM $vm -EA Stop) } catch { @() }
            $vmDVD  = try { @(Get-VMDvdDrive          -VM $vm -EA Stop) } catch { @() }

            $clusterRole = try {
                $r = $roles | Where-Object { $_.Name -eq $vm.Name } | Select-Object -First 1
                if ($r) { $r.Name } else { "N/A" }
            } catch { "N/A" }

            # Pre-compute all values that require expressions so the hashtable
            # contains only simple variable references (avoids "if is not a cmdlet" errors)
            $ddVmId          = Get-Prop $vm 'VMId'
            $ddVersion       = Get-Prop $vm 'Version'
            $ddVmPath        = Get-Prop $vm 'Path'
            $ddConfigLoc     = Get-Prop $vm 'ConfigurationLocation'
            $ddSnapLoc       = Get-Prop $vm 'SnapshotFileLocation'
            $ddSmartPagPath  = Get-Prop $vm 'SmartPagingFilePath'
            $ddCompatMode    = Get-Prop $vmProc 'CompatibilityForOlderOperatingSystemsEnabled'
            $ddNumaNodes     = Get-Prop $vmProc 'MaximumCountPerNumaNode'
            $ddNumaSockets   = Get-Prop $vmProc 'MaximumCountPerNumaSocket'
            $ddCpuReserve    = Get-Prop $vmProc 'Reserve'
            $ddCpuLimit      = Get-Prop $vmProc 'Limit'
            $ddCpuWeight     = Get-Prop $vmProc 'RelativeWeight'
            $ddVirtExts      = Get-Prop $vmProc 'ExposeVirtualizationExtensions'
            $ddHostResProt   = Get-Prop $vmProc 'EnableHostResourceProtection'
            $ddStartupRam    = Format-Bytes $vm.MemoryStartup
            $ddAssignedRam   = Format-Bytes $vm.MemoryAssigned
            $ddDynEnabled    = "$($vm.DynamicMemoryEnabled)"
            $ddSmartPagActive= Get-Prop $vm 'SmartPagingFileInUse'
            $ddCheckpointType= Get-Prop $vm 'CheckpointType'
            $ddAutoCheckpoint= Get-Prop $vm 'AutomaticCheckpointsEnabled'
            if ($vmMem) {
                $ddMemMin    = Format-Bytes $vmMem.Minimum
                $ddMemMax    = Format-Bytes $vmMem.Maximum
                $ddMemBuf    = Get-Prop $vmMem 'Buffer'
                $ddMemWeight = Get-Prop $vmMem 'Priority'
            } else {
                $ddMemMin = $ddMemMax = $ddMemBuf = $ddMemWeight = "N/A"
            }

            # Build the detail hashtable using only pre-computed variables
            $dd = [ordered]@{
                "--- Identity ---"                   = ""
                "VM Name"                            = $vm.Name
                "Host Node"                          = $node.Name
                "VM ID"                              = $ddVmId
                "Configuration Version"              = $ddVersion
                "Generation"                         = "$($vm.Generation)"
                "State"                              = "$($vm.State)"
                "Uptime"                             = $uptime
                "Cluster Role"                       = $clusterRole
                "--- Paths ---"                      = ""
                "VM Path"                            = $ddVmPath
                "Configuration Location"             = $ddConfigLoc
                "Snapshot File Location"             = $ddSnapLoc
                "Smart Paging File Location"         = $ddSmartPagPath
                "--- Processor ---"                  = ""
                "Virtual CPU Count"                  = "$($vm.ProcessorCount)"
                "Compatibility Mode (older OS)"      = $ddCompatMode
                "NUMA Nodes Spanned"                 = $ddNumaNodes
                "NUMA Sockets per VM"                = $ddNumaSockets
                "Reserve % (host)"                   = $ddCpuReserve
                "Limit % (host)"                     = $ddCpuLimit
                "Relative Weight"                    = $ddCpuWeight
                "Expose Virtualization Extensions"   = $ddVirtExts
                "Enable Host Resource Protection"    = $ddHostResProt
                "--- Memory ---"                     = ""
                "Startup RAM"                        = $ddStartupRam
                "Assigned RAM"                       = $ddAssignedRam
                "Dynamic Memory Enabled"             = $ddDynEnabled
                "Dynamic Minimum RAM"                = $ddMemMin
                "Dynamic Maximum RAM"                = $ddMemMax
                "Memory Buffer %"                    = $ddMemBuf
                "Memory Weight"                      = $ddMemWeight
                "Smart Paging Active"                = $ddSmartPagActive
            }

            if ($vmSec) {
                $ddTpm      = Get-Prop $vmSec 'TpmEnabled'
                $ddShielded = Get-Prop $vmSec 'Shielded'
                if ($vmFW) { $ddSBoot = Get-Prop $vmFW 'SecureBoot' } else { $ddSBoot = "N/A (Gen1)" }
                if ($vmFW) { $ddSBootTpl = Get-Prop $vmFW 'SecureBootTemplate' } else { $ddSBootTpl = "N/A" }
                $ddEncrypt  = Get-Prop $vmSec 'EncryptStateAndVmMigrationTraffic'
                $ddVbs      = Get-Prop $vmSec 'VirtualizationBasedSecurityOptOut'
                $dd["--- Security ---"]                     = ""
                $dd["TPM Enabled"]                          = $ddTpm
                $dd["Shielded"]                             = $ddShielded
                $dd["Secure Boot Enabled"]                  = $ddSBoot
                $dd["Secure Boot Template"]                 = $ddSBootTpl
                $dd["Encrypt State and Migration Traffic"]  = $ddEncrypt
                $dd["Virtualization Based Security Opt-Out"]= $ddVbs
            }

            if ($vmFW) {
                $ddBootOrder = ($vmFW.BootOrder | ForEach-Object { "$($_.BootType): $($_.Device)" }) -join " | "
                $ddPauseAfterBoot = Get-Prop $vmFW 'PauseAfterBootFailure'
                $ddConsoleMode    = Get-Prop $vmFW 'ConsoleMode'
                $dd["--- Firmware (Gen2) ---"]  = ""
                $dd["Boot Order"]               = $ddBootOrder
                $dd["Pause After Boot Failure"] = $ddPauseAfterBoot
                $dd["Console Mode"]             = $ddConsoleMode
            } elseif ($vmBIOS) {
                $ddNumLock      = Get-Prop $vmBIOS 'NumLock'
                $ddStartupOrder = $vmBIOS.StartupOrder -join " | "
                $dd["--- BIOS (Gen1) ---"] = ""
                $dd["Num Lock Enabled"]    = $ddNumLock
                $dd["Startup Order"]       = $ddStartupOrder
            }

            $dd["--- Checkpoints ---"]           = ""
            $dd["Checkpoint Type"]               = $ddCheckpointType
            $dd["Automatic Checkpoints Enabled"] = $ddAutoCheckpoint

            if (@($vmIS).Count -gt 0) {
                $dd["--- Integration Services ---"] = ""
                foreach ($svc in $vmIS) {
                    if ($svc.Enabled) { $svcState = "Enabled" } else { $svcState = "Disabled" }
                    $dd[$svc.Name] = $svcState
                }
            }

            foreach ($com in $vmCOM) {
                if ($com.Path) { $comPath = $com.Path } else { $comPath = "Not connected" }
                $dd["COM Port $($com.Name)"] = $comPath
            }

            $dd["--- Replication ---"]  = ""
            $dd["Replication Health"]   = $replication

            $vmDetailMap[$vm.Name] = New-KvTable -Id "vmdet-tbl-$($vm.Name -replace '[^a-z0-9]','-')" -Data $dd

            # Disks
            foreach ($vhd in @(Get-VMHardDiskDrive -VM $vm -EA SilentlyContinue)) {
                try {
                    $vi       = Get-VHD -Path $vhd.Path -ComputerName $node.Name -EA Stop
                    $size     = Format-Bytes $vi.Size
                    $fileSize = Format-Bytes $vi.FileSize
                    $vhdType  = $vi.VhdType
                    $fragPct  = (Get-Prop $vi 'FragmentationPercentage')
                    $parent   = (Get-Prop $vi 'ParentPath')
                    if ($vi.Size -gt 0) {
                        $p = [math]::Round(($vi.FileSize / $vi.Size) * 100, 1)
                        $pctUsed = "<div class='progress-bar-wrap'><div class='progress-bar' style='width:{0}%'></div><span>{0}%</span></div>" -f $p
                    } else { $pctUsed = "N/A" }
                } catch {
                    $size = $fileSize = $vhdType = $fragPct = $parent = "N/A"; $pctUsed = "N/A"
                }
                $vmDiskRows += ,@(
                    $vm.Name, $node.Name, $vhd.ControllerType,
                    "$($vhd.ControllerNumber):$($vhd.ControllerLocation)",
                    $vhd.Path, $vhdType, $size, $fileSize, $pctUsed, $fragPct, $parent
                )
            }
            foreach ($dvd in $vmDVD) {
                if ($dvd.Path) { $dvdPath = $dvd.Path } else { $dvdPath = "(empty)" }
                $dvdCtrl = "$($dvd.ControllerType) (DVD)"
                $dvdPort = "$($dvd.ControllerNumber):$($dvd.ControllerLocation)"
                $vmDiskRows += ,@(
                    $vm.Name, $node.Name, $dvdCtrl, $dvdPort,
                    $dvdPath, "DVD", "N/A", "N/A", "N/A", "N/A", "N/A"
                )
            }

            # NICs
            foreach ($nic in @(Get-VMNetworkAdapter -VM $vm -EA SilentlyContinue)) {
                $ip4 = ($nic.IPAddresses | Where-Object { $_ -match '\.' }) -join ", "
                $ip6 = ($nic.IPAddresses | Where-Object { $_ -match ':' })  -join ", "
                $vlanId = try {
                    $vi = Get-VMNetworkAdapterVlan -VMNetworkAdapter $nic -EA Stop
                    if ($vi.OperationMode -eq 'Access')    { $vi.AccessVlanId }
                    elseif ($vi.OperationMode -eq 'Trunk') { "Trunk (native $($vi.NativeVlanId))" }
                    else                                    { $vi.OperationMode }
                } catch { "N/A" }
                if ($nic.Status) { $nicStatus = $nic.Status -join ", " } else { $nicStatus = "Unknown" }
                $nicMacSpoof  = Get-Prop $nic 'MacAddressSpoofing'
                $nicDhcpGuard = Get-Prop $nic 'DhcpGuard'
                $nicRtrGuard  = Get-Prop $nic 'RouterGuard'
                $nicMirror    = Get-Prop $nic 'PortMirroring'
                $nicBW        = Get-Prop $nic 'BandwidthSetting'
                $nicIovWt     = Get-Prop $nic 'IovWeight'
                $nicIovQP     = Get-Prop $nic 'IovQueuePairsRequested'
                $nicBadge     = Get-StatusBadge $nicStatus
                $vmNicRows += ,@(
                    $vm.Name, $node.Name, $nic.Name, $nic.SwitchName, $nic.MacAddress,
                    $nicMacSpoof, $nicDhcpGuard, $nicRtrGuard,
                    $nicMirror, $ip4, $ip6, $vlanId,
                    $nicBW, $nicIovWt, $nicIovQP, $nicBadge
                )
            }

            # Snapshots
            foreach ($snap in @(Get-VMSnapshot -VM $vm -EA SilentlyContinue)) {
                $snapParentName = Get-Prop $snap 'ParentSnapshotName'
                $snapParentId   = Get-Prop $snap 'ParentSnapshotId'
                $snapPath       = Get-Prop $snap 'Path'
                $vmSnapRows += ,@(
                    $vm.Name, $node.Name, $snap.Name, $snap.SnapshotType,
                    $snap.CreationTime.ToString("yyyy-MM-dd HH:mm:ss"),
                    $snapParentName, $snapParentId, $snapPath
                )
            }
        }
    } catch {
        Write-Warning "Could not query VMs on node $($node.Name): $_"
    }
}

#-- Cluster Events ------------------------------------------------------------
Write-Host "[*] Collecting recent cluster events..." -ForegroundColor Cyan
$eventRows = @()
$since = (Get-Date).AddHours(-$EventHours)
foreach ($node in $nodes) {
    if ($node.State -ne 'Up') { continue }
    try {
        $evts = @(Get-WinEvent -ComputerName $node.Name -FilterHashtable @{
            LogName   = 'Microsoft-Windows-FailoverClustering/Operational', 'System'
            Level     = 1, 2, 3
            StartTime = $since
        } -MaxEvents 300 -ErrorAction Stop)
        foreach ($evt in $evts) {
            $lc = switch ($evt.Level) { 1 {"badge-crit"} 2 {"badge-crit"} 3 {"badge-warn"} default {"badge-info"} }
            $ln = switch ($evt.Level) { 1 {"Critical"} 2 {"Error"} 3 {"Warning"} default {"Info"} }
            $msg = [System.Web.HttpUtility]::HtmlEncode($evt.Message) -replace "`r`n","<br>"
            $eventRows += ,@(
                $evt.TimeCreated.ToString("yyyy-MM-dd HH:mm:ss"),
                $node.Name,
                "<span class='badge $lc'>$ln</span>",
                $evt.Id, $evt.ProviderName, $msg
            )
        }
    } catch {
        Write-Warning "Could not retrieve events from $($node.Name): $_"
    }
}
$eventRows = @($eventRows | Sort-Object { $_[0] } -Descending)

#endregion

#region -- HTML Report --------------------------------------------------------

Write-Host "[*] Generating HTML report..." -ForegroundColor Cyan

$vmCount       = @($vmRows).Count
$nodeCount     = @($nodes).Count
$csvCount      = @($csvRows).Count
$snapCount     = @($vmSnapRows).Count
$nodeUpCount   = @($nodes | Where-Object { $_.State -eq 'Up' }).Count
$nodeDownCount = $nodeCount - $nodeUpCount
$vmRunCount    = @($vmRows | Where-Object { $_[2] -match 'badge-ok' }).Count
$vmOtherCount  = $vmCount - $vmRunCount

# Build all tables
$clusterBasicTable = New-KvTable -Id "tbl-cl-basic" -Data $clusterBasicProps
$clusterAdvTable   = New-KvTable -Id "tbl-cl-adv"   -Data $clusterAdvProps

$nodeTable = New-HtmlTable -Id "tbl-nodes" `
    -Headers @("Node","State","Weight","OS","Phys CPUs","Logical CPUs","CPU Model","Total RAM","Used RAM","Free RAM","Uptime","BIOS") `
    -Rows $nodeRows

$nodeDetailHtml = ""
foreach ($nodeName in $nodeDetails.Keys) {
    $safeId = $nodeName -replace '[^a-z0-9A-Z]','-'
    $nodeDetailHtml += New-Section -Id "ndet-$safeId" -Icon "[NODE]" `
        -Title "Node Details: $nodeName" `
        -Content (New-KvTable -Id "ndkv-$safeId" -Data $nodeDetails[$nodeName]) -Collapsed
}

$netTable = New-HtmlTable -Id "tbl-nets" `
    -Headers @("Name","Address","Mask","State","Role","Metric","Auto Metric","IPv6 Addr","IPv6 Prefix") `
    -Rows $netRows

$nicTable = New-HtmlTable -Id "tbl-nics" `
    -Headers @("Node","Adapter","Network","IPv4","IPv6","State","DHCP","Adapter ID") `
    -Rows $netAdapterRows

$csvTable = New-HtmlTable -Id "tbl-csv" `
    -Headers @("Name","Friendly Name","Owner","State","Total","Free","Used %","Block Redirect","FS Redirect","Maintenance") `
    -Rows $csvRows

$roleTable = New-HtmlTable -Id "tbl-roles" `
    -Headers @("Name","Type","Owner","State","Priority","Auto Failback","Failover Threshold","Failover Period","Failback Start","Failback End","Persistent","Anti-Affinity") `
    -Rows $roleRows

$resTable = New-HtmlTable -Id "tbl-res" `
    -Headers @("Name","Type","Group","Owner","State","IsAlive Poll","LooksAlive Poll","Restart Action","Restart Delay","Restart Period","Restart Threshold","Pending Timeout","Deadlock Timeout") `
    -Rows $resRows

$vmTable = New-HtmlTable -Id "tbl-vms" `
    -Headers @("VM Name","Host","State","Gen","Ver","vCPU","Assigned RAM","Startup RAM","Dyn Mem","Max RAM","Uptime","VM Path","Checkpoint Type","Replication") `
    -Rows $vmRows

$vmDetailHtml = ""
foreach ($vmName in $vmDetailMap.Keys) {
    $safeId = $vmName -replace '[^a-z0-9A-Z]','-'
    $vmDetailHtml += New-Section -Id "vmdet-$safeId" -Icon "[VM]" `
        -Title "VM Settings: $vmName" `
        -Content $vmDetailMap[$vmName] -Collapsed
}

$vmDiskTable = New-HtmlTable -Id "tbl-vmdisks" `
    -Headers @("VM Name","Host","Controller","Port","Path","Type","Max Size","File Size","Usage","Frag %","Parent") `
    -Rows $vmDiskRows

$vmNicTable = New-HtmlTable -Id "tbl-vmnics" `
    -Headers @("VM Name","Host","Adapter","vSwitch","MAC","MAC Spoof","DHCP Guard","Router Guard","Port Mirror","IPv4","IPv6","VLAN","Bandwidth","IOV Weight","IOV Queue Pairs","Status") `
    -Rows $vmNicRows

$vmSnapTable = New-HtmlTable -Id "tbl-snaps" `
    -Headers @("VM Name","Host","Snapshot Name","Type","Created","Parent Snapshot","Parent ID","Path") `
    -Rows $vmSnapRows

$eventTable = New-HtmlTable -Id "tbl-events" `
    -Headers @("Time","Node","Level","Event ID","Source","Message") `
    -Rows $eventRows -EmptyMessage "No Warning/Error/Critical events found in the last $EventHours hours."

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>Cluster Report -- $clusterName</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600&family=Syne:wght@400;600;800&display=swap" rel="stylesheet">
<style>
  :root {
    --bg:#0b0e14;--surface:#111520;--surface2:#161b28;--border:#1e2535;
    --accent:#00c8ff;--accent2:#7b5ea7;--ok:#22d3a5;--warn:#f59e0b;
    --crit:#f43f5e;--info:#60a5fa;--text:#d4dff7;--text-muted:#6b7fa8;
    --font-head:'Syne',sans-serif;--font-mono:'JetBrains Mono',monospace;--radius:6px;
  }
  *,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
  body{background:var(--bg);color:var(--text);font-family:var(--font-mono);font-size:13px;line-height:1.6;min-height:100vh}
  .topbar{background:var(--surface);border-bottom:1px solid var(--border);padding:0 2rem;display:flex;align-items:center;justify-content:space-between;height:56px;position:sticky;top:0;z-index:100}
  .topbar-brand{font-family:var(--font-head);font-weight:800;font-size:1.1rem;color:var(--accent);letter-spacing:.04em;display:flex;align-items:center;gap:.6rem}
  .topbar-brand .dot{width:8px;height:8px;border-radius:50%;background:var(--ok);display:inline-block;animation:pulse 2s infinite}
  @keyframes pulse{0%,100%{opacity:1}50%{opacity:.3}}
  .topbar-meta{font-size:.75rem;color:var(--text-muted)}
  .wrapper{display:flex;min-height:calc(100vh - 56px)}
  nav{width:235px;min-width:235px;background:var(--surface);border-right:1px solid var(--border);padding:1.5rem 0;position:sticky;top:56px;height:calc(100vh - 56px);overflow-y:auto}
  nav ul{list-style:none}
  nav li a{display:flex;align-items:center;gap:.6rem;padding:.42rem 1.4rem;color:var(--text-muted);text-decoration:none;font-size:.75rem;border-left:2px solid transparent;transition:all .15s}
  nav li a:hover,nav li a.active{color:var(--accent);border-left-color:var(--accent);background:rgba(0,200,255,.04)}
  nav .nav-group{font-size:.62rem;font-family:var(--font-head);letter-spacing:.12em;text-transform:uppercase;color:var(--text-muted);padding:1rem 1.4rem .35rem}
  main{flex:1;padding:2rem;overflow-x:hidden}
  .hero{background:linear-gradient(135deg,var(--surface2) 0%,rgba(123,94,167,.12) 100%);border:1px solid var(--border);border-radius:var(--radius);padding:2rem 2.5rem;margin-bottom:2rem;position:relative;overflow:hidden}
  .hero::before{content:'';position:absolute;top:-60px;right:-60px;width:240px;height:240px;border-radius:50%;background:radial-gradient(circle,rgba(0,200,255,.08) 0%,transparent 70%);pointer-events:none}
  .hero h1{font-family:var(--font-head);font-size:2rem;font-weight:800;color:#fff;margin-bottom:.3rem}
  .hero h1 span{color:var(--accent)}
  .hero-sub{color:var(--text-muted);font-size:.8rem}
  .cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(155px,1fr));gap:1rem;margin-bottom:2rem}
  .card{background:var(--surface2);border:1px solid var(--border);border-radius:var(--radius);padding:1rem 1.2rem;position:relative;overflow:hidden;transition:border-color .2s}
  .card:hover{border-color:var(--accent)}
  .card-label{font-size:.67rem;color:var(--text-muted);text-transform:uppercase;letter-spacing:.1em;margin-bottom:.3rem}
  .card-value{font-family:var(--font-head);font-size:2rem;font-weight:800;color:#fff;line-height:1}
  .card-sub{font-size:.71rem;color:var(--text-muted);margin-top:.3rem}
  .card-accent-bar{position:absolute;bottom:0;left:0;right:0;height:2px;background:linear-gradient(90deg,var(--accent),var(--accent2))}
  .section{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);margin-bottom:1rem;overflow:hidden}
  .section-header{display:flex;align-items:center;gap:.75rem;padding:.85rem 1.4rem;background:var(--surface2);border-bottom:1px solid var(--border);cursor:pointer;user-select:none}
  .section-header:hover{background:rgba(0,200,255,.04)}
  .section-icon{font-size:1rem}
  .section-header h2{font-family:var(--font-head);font-size:.88rem;font-weight:600;color:#fff;flex:1}
  .section-header::after{content:'v';color:var(--text-muted);font-size:.75rem;transition:transform .2s}
  .section-header.collapsed::after{transform:rotate(-90deg)}
  .section-body{padding:1.2rem 1.4rem;overflow-x:auto}
  .section-body.hidden{display:none}
  table{width:100%;border-collapse:collapse;font-size:.77rem}
  th{background:var(--surface2);color:var(--accent);font-family:var(--font-head);font-weight:600;font-size:.68rem;text-transform:uppercase;letter-spacing:.07em;padding:.55rem .85rem;text-align:left;border-bottom:1px solid var(--border);white-space:nowrap}
  td{padding:.5rem .85rem;border-bottom:1px solid var(--border);vertical-align:middle;max-width:380px;word-break:break-word}
  tr:last-child td{border-bottom:none}
  tr:hover td{background:rgba(0,200,255,.025)}
  .kv-table{width:100%}
  .kv-table th{width:42%;color:var(--text-muted);font-size:.72rem;font-family:var(--font-mono);font-weight:600;text-transform:none;letter-spacing:0;background:transparent;border-bottom:1px solid var(--border);padding:.38rem .7rem}
  .kv-table td{font-size:.77rem;border-bottom:1px solid var(--border);padding:.38rem .7rem}
  .kv-table tr:hover th,.kv-table tr:hover td{background:rgba(0,200,255,.025)}
  .kv-table tr.section-divider th{color:var(--accent);font-family:var(--font-head);font-size:.68rem;text-transform:uppercase;letter-spacing:.08em;padding-top:.8rem;background:rgba(0,200,255,.04);border-top:1px solid var(--border);font-weight:600}
  .kv-table tr.section-divider td{background:rgba(0,200,255,.04);border-top:1px solid var(--border)}
  .badge{display:inline-flex;align-items:center;padding:.17em .55em;border-radius:3px;font-size:.69rem;font-weight:600;letter-spacing:.04em;white-space:nowrap}
  .badge-ok{background:rgba(34,211,165,.12);color:var(--ok);border:1px solid rgba(34,211,165,.3)}
  .badge-warn{background:rgba(245,158,11,.12);color:var(--warn);border:1px solid rgba(245,158,11,.3)}
  .badge-crit{background:rgba(244,63,94,.12);color:var(--crit);border:1px solid rgba(244,63,94,.3)}
  .badge-info{background:rgba(96,165,250,.12);color:var(--info);border:1px solid rgba(96,165,250,.3)}
  .progress-bar-wrap{display:flex;align-items:center;gap:.5rem;min-width:100px}
  .progress-bar-wrap > div{flex:1;height:6px;background:var(--accent);border-radius:3px;max-width:80px;opacity:.8}
  .progress-bar-wrap span{font-size:.72rem;color:var(--text-muted);white-space:nowrap}
  .empty{color:var(--text-muted);font-style:italic;padding:.5rem 0}
  .search-row{display:flex;align-items:center;gap:.75rem;margin-bottom:.9rem}
  .search-row input{background:var(--bg);border:1px solid var(--border);border-radius:var(--radius);color:var(--text);font-family:var(--font-mono);font-size:.77rem;padding:.38rem .75rem;width:260px;outline:none;transition:border-color .2s}
  .search-row input:focus{border-color:var(--accent)}
  .search-row label{font-size:.72rem;color:var(--text-muted)}
  footer{text-align:center;padding:1.5rem;color:var(--text-muted);font-size:.72rem;border-top:1px solid var(--border);margin-top:2rem}
  @media(max-width:768px){nav{display:none}.cards{grid-template-columns:1fr 1fr}}
</style>
</head>
<body>
<div class="topbar">
  <div class="topbar-brand"><span class="dot"></span>Windows Cluster Report</div>
  <div class="topbar-meta">Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') &nbsp;|&nbsp; Cluster: $clusterName</div>
</div>
<div class="wrapper">
<nav>
  <div class="nav-group">Overview</div>
  <ul><li><a href="#summary">[STATS] Summary</a></li></ul>
  <div class="nav-group">Cluster Settings</div>
  <ul>
    <li><a href="#cluster-basic">[CFG] Basic Properties</a></li>
    <li><a href="#cluster-adv">[CFG] Advanced Settings</a></li>
  </ul>
  <div class="nav-group">Infrastructure</div>
  <ul>
    <li><a href="#nodes">[NODE] Nodes ($nodeCount)</a></li>
    <li><a href="#node-details">[NODE] Node Details</a></li>
    <li><a href="#networks">[NET] Networks</a></li>
    <li><a href="#csv">[DISK] Shared Volumes ($csvCount)</a></li>
  </ul>
  <div class="nav-group">Resources</div>
  <ul>
    <li><a href="#roles">[PKG] Roles / Groups</a></li>
    <li><a href="#resources">[TOOL] Resources</a></li>
  </ul>
  <div class="nav-group">Hyper-V</div>
  <ul>
    <li><a href="#vms">[VM] Virtual Machines ($vmCount)</a></li>
    <li><a href="#vm-details">[VM] VM Detailed Settings</a></li>
    <li><a href="#vm-disks">[VHD] VM Disks</a></li>
    <li><a href="#vm-nics">[NIC] VM NICs</a></li>
    <li><a href="#snapshots">[SNAP] Snapshots ($snapCount)</a></li>
  </ul>
  <div class="nav-group">Diagnostics</div>
  <ul><li><a href="#events">[EVNT] Events</a></li></ul>
</nav>
<main>
<div class="hero">
  <h1>Cluster <span>$clusterName</span></h1>
  <div class="hero-sub">Windows Server 2025 Failover Cluster + Hyper-V &nbsp;|&nbsp; $($clusterBasicProps['Domain'])</div>
</div>
<section id="summary">
<div class="cards">
  <div class="card"><div class="card-label">Nodes</div><div class="card-value">$nodeCount</div><div class="card-sub">$nodeUpCount up / $nodeDownCount down</div><div class="card-accent-bar"></div></div>
  <div class="card"><div class="card-label">Virtual Machines</div><div class="card-value">$vmCount</div><div class="card-sub">$vmRunCount running / $vmOtherCount other</div><div class="card-accent-bar"></div></div>
  <div class="card"><div class="card-label">Cluster Roles</div><div class="card-value">$(@($roleRows).Count)</div><div class="card-sub">Resource groups</div><div class="card-accent-bar"></div></div>
  <div class="card"><div class="card-label">Shared Volumes</div><div class="card-value">$csvCount</div><div class="card-sub">CSVs</div><div class="card-accent-bar"></div></div>
  <div class="card"><div class="card-label">Networks</div><div class="card-value">$(@($netRows).Count)</div><div class="card-sub">Cluster networks</div><div class="card-accent-bar"></div></div>
  <div class="card"><div class="card-label">Snapshots</div><div class="card-value">$snapCount</div><div class="card-sub">VM checkpoints</div><div class="card-accent-bar"></div></div>
  <div class="card"><div class="card-label">VM Disks</div><div class="card-value">$(@($vmDiskRows).Count)</div><div class="card-sub">VHD/VHDX files</div><div class="card-accent-bar"></div></div>
  <div class="card"><div class="card-label">Events (${EventHours}h)</div><div class="card-value">$(@($eventRows).Count)</div><div class="card-sub">Warnings &amp; errors</div><div class="card-accent-bar"></div></div>
</div>
</section>
$(New-Section -Id "cluster-basic" -Icon "[CFG]" -Title "Cluster -- Basic Properties" -Content $clusterBasicTable)
$(New-Section -Id "cluster-adv"   -Icon "[CFG]" -Title "Cluster -- Advanced Settings ($(($clusterAdvProps.Keys | Where-Object { $clusterAdvProps[$_] -ne '' }).Count) settings)" -Content $clusterAdvTable)
$(New-Section -Id "nodes" -Icon "[NODE]" -Title "Cluster Nodes ($nodeCount)" -Content $nodeTable)
<section id="node-details" class="section">
  <div class="section-header"><span class="section-icon">[NODE]</span><h2>Node Detailed Settings (expand each node)</h2></div>
  <div class="section-body">$nodeDetailHtml</div>
</section>
$(New-Section -Id "networks" -Icon "[NET]" -Title "Cluster Networks" -Content "$netTable<br><br>$nicTable")
$(New-Section -Id "csv" -Icon "[DISK]" -Title "Cluster Shared Volumes ($csvCount)" -Content $csvTable)
$(New-Section -Id "roles" -Icon "[PKG]" -Title "Cluster Roles / Resource Groups" -Content $roleTable)
$(New-Section -Id "resources" -Icon "[TOOL]" -Title "Cluster Resources" -Content "$(New-SearchBar 'res-s' 'tbl-res' 'Filter resources...')$resTable")
$(New-Section -Id "vms" -Icon "[VM]" -Title "Hyper-V Virtual Machines ($vmCount)" -Content "$(New-SearchBar 'vm-s' 'tbl-vms' 'VM name, host, state...')$vmTable")
<section id="vm-details" class="section">
  <div class="section-header"><span class="section-icon">[VM]</span><h2>VM Detailed Settings (expand each VM)</h2></div>
  <div class="section-body">$vmDetailHtml</div>
</section>
$(New-Section -Id "vm-disks"  -Icon "[VHD]"  -Title "VM Storage (VHD/VHDX)" -Content "$(New-SearchBar 'disk-s' 'tbl-vmdisks' 'VM name or path...')$vmDiskTable")
$(New-Section -Id "vm-nics"   -Icon "[NIC]"  -Title "VM Network Adapters" -Content "$(New-SearchBar 'nic-s' 'tbl-vmnics' 'VM name or switch...')$vmNicTable")
$(New-Section -Id "snapshots" -Icon "[SNAP]" -Title "VM Snapshots / Checkpoints ($snapCount)" -Content $vmSnapTable)
$(New-Section -Id "events" -Icon "[EVNT]" -Title "Cluster Events (last ${EventHours}h)" -Content "$(New-SearchBar 'evt-s' 'tbl-events' 'Node, source, message...')$eventTable")
<footer>
  Windows Server 2025 Cluster Report &nbsp;|&nbsp; $clusterName &nbsp;|&nbsp;
  $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') &nbsp;|&nbsp; Get-ClusterHyperVReport.ps1
</footer>
</main>
</div>
<script>
document.querySelectorAll('.section-header').forEach(h => {
  h.addEventListener('click', () => {
    const b = h.nextElementSibling;
    if (b && b.classList.contains('section-body')) {
      b.classList.toggle('hidden');
      h.classList.toggle('collapsed');
    }
  });
});
document.querySelectorAll('nav a').forEach(a => {
  const allSec = document.querySelectorAll('section[id]');
  window.addEventListener('scroll', () => {
    let cur = '';
    allSec.forEach(s => { if (window.scrollY >= s.offsetTop - 80) cur = s.id; });
    document.querySelectorAll('nav a').forEach(l => {
      l.classList.toggle('active', l.getAttribute('href') === '#' + cur);
    });
  }, {passive:true});
});
function filterTable(input, tid) {
  const f = input.value.toLowerCase();
  (document.getElementById(tid)?.querySelectorAll('tbody tr') || []).forEach(r => {
    r.style.display = r.innerText.toLowerCase().includes(f) ? '' : 'none';
  });
}
</script>
</body>
</html>
"@

#endregion

#region -- Save report --------------------------------------------------------

# Strip any stray non-ASCII before writing
$cleanHtml = [System.Text.RegularExpressions.Regex]::Replace($html, '[^\x00-\x7F]', '')
$cleanHtml | Out-File -FilePath $ReportPath -Encoding ASCII -Force

Write-Host "[OK] Report saved to: $ReportPath" -ForegroundColor Green
Write-Host "     Nodes: $nodeCount | VMs: $vmCount | CSVs: $csvCount | Events: $(@($eventRows).Count)" -ForegroundColor Cyan

#endregion
