#requires -Version 5.1
<#
.SYNOPSIS
    AdaptiveDisk GOOD-first raw disk mapper and MFT/extent-aware copier for failing HDDs on Windows.

.DESCRIPTION
    Read-only scanner. Copy and recovery may update only the map JSON when a source read failure is raw-confirmed and locally refined. It samples the physical disk in progressive hierarchical binary
    passes, treats successful probes as GOOD anchors, and refines only around
    GOOD/BAD transitions. The goal is to maximize accepted GOOD ranges while
    avoiding repeated reads inside damaged regions.

    Scan never writes to the selected disk.
#>

[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateSet('Wizard', 'SelfTest', 'List', 'Scan', 'Report', 'Copy', 'Lost', 'RecoverBad', 'RetryBad', 'RecoverUnmapped', 'Refine', 'Verify', 'HtmlReport', 'Final')]
    [string]$Command = 'Wizard',

    [int]$Disk = -1,
    [string]$Map,
    [string]$Source,
    [string]$Destination,

    [ValidateRange(1, 64)]
    [int]$SampleMiB = 1,

    [ValidateRange(3, 14)]
    [int]$StartDepth = 7,

    [ValidateRange(3, 20)]
    [int]$DiscoveryDepth = 14,

    [ValidateRange(1, 4096)]
    [int]$BoundaryMiB = 8,

    [ValidateRange(1, 600000)]
    [int]$TimeoutMs = 750,

    [ValidateRange(100, 600000)]
    [int]$CancelWaitMs = 750,

    [ValidateSet('VeryFast','Fast','Normal','Slow','VerySlow','Auto','Custom')]
    [string]$TimeoutProfile = 'Normal',

    [ValidateRange(0, 6)]
    [int]$Accuracy = 0,

    [ValidateRange(40, 200)]
    [int]$VisualWidth = 100,

    [ValidateRange(1, 1024)]
    [int]$CheckpointEvery = 512,

    [switch]$Restart,
    [switch]$Details,

    [ValidateSet('Fast','Edge','Deep','Exact')]
    [string]$RecoveryMode = 'Fast',

    [ValidateSet('Fast','Full','Destination')]
    [string]$VerifyMode = 'Fast',

    [ValidateRange(1,64)]
    [int]$RefineMiB = 1
)

# AdaptiveDisk requires Administrator privileges for raw disk and NTFS control operations.
# If started normally (including Explorer -> Run with PowerShell), relaunch once through UAC.
function Test-AdaptiveDiskAdministrator {
    try {
        $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch {
        return $false
    }
}

function Invoke-AdaptiveDiskElevation {
    param(
        [Parameter(Mandatory=$true)][hashtable]$BoundParameters
    )

    if (Test-AdaptiveDiskAdministrator) { return $false }
    if ([string]::IsNullOrWhiteSpace($PSCommandPath)) {
        throw 'AdaptiveDisk requires Administrator privileges, but the script path could not be determined for elevation.'
    }

    $bpCopy = @{}
    foreach ($entry in $BoundParameters.GetEnumerator()) {
        if ($entry.Value -is [Management.Automation.SwitchParameter]) {
            $bpCopy[[string]$entry.Key] = [bool]$entry.Value.IsPresent
        }
        else {
            $bpCopy[[string]$entry.Key] = $entry.Value
        }
    }

    # JSON -> Base64 keeps paths/strings intact without relying on fragile native command-line quoting.
    $json = $bpCopy | ConvertTo-Json -Compress -Depth 6
    $jsonB64 = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json))
    $scriptPathEscaped = $PSCommandPath.Replace("'", "''")
    $workingDirectory = (Get-Location).Path.Replace("'", "''")

    $launcher = @"
`$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath '$workingDirectory'
`$json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('$jsonB64'))
`$bound = @{}
if (-not [string]::IsNullOrWhiteSpace(`$json) -and `$json -ne '{}') {
    `$obj = ConvertFrom-Json -InputObject `$json
    foreach (`$prop in `$obj.PSObject.Properties) { `$bound[`$prop.Name] = `$prop.Value }
}
& '$scriptPathEscaped' @bound
exit `$LASTEXITCODE
"@

    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($launcher))
    $powershellExe = Join-Path $PSHOME 'powershell.exe'

    try {
        Start-Process -FilePath $powershellExe -Verb RunAs -ArgumentList @(
            '-NoProfile',
            '-ExecutionPolicy', 'Bypass',
            '-EncodedCommand', $encoded
        ) | Out-Null
    }
    catch {
        if ($_.Exception.Message -match 'canceled|cancelled|1223') {
            throw 'Administrator privileges are required. The UAC elevation request was cancelled.'
        }
        throw
    }

    return $true
}

$script:OriginalBoundParameters = @{}
foreach ($entry in $PSBoundParameters.GetEnumerator()) {
    $script:OriginalBoundParameters[[string]$entry.Key] = $entry.Value
}

if (Invoke-AdaptiveDiskElevation -BoundParameters $script:OriginalBoundParameters) {
    exit
}

function Confirm-AdaptiveDiskDisclaimer {
    Clear-Host
    Write-Host 'AdaptiveDisk - IMPORTANT NOTICE' -ForegroundColor Yellow
    Write-Host ''
    Write-Host 'This software is provided "AS IS", in good faith, without warranty of any kind.'
    Write-Host 'Data recovery and raw-disk operations carry inherent risk.'
    Write-Host ''
    Write-Host 'To the maximum extent permitted by applicable law, the author(s) and contributors'
    Write-Host 'shall not be liable for damage to or loss of files, source disks, destination disks,'
    Write-Host 'other storage devices, the operating system, hardware, or for failed/incomplete'
    Write-Host 'recovery resulting from use of this software.'
    Write-Host ''
    Write-Host 'USE THIS SOFTWARE ENTIRELY AT YOUR OWN RISK.' -ForegroundColor Yellow
    Write-Host ''
    $answer = Read-Host 'Type Y to acknowledge and continue'
    if ($answer -notmatch '^(?i:y)$') {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        exit 2
    }
}

Confirm-AdaptiveDiskDisclaimer

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$script:ToolVersion = '0.9.23'
$script:ExplicitTimeoutThresholds = ($PSBoundParameters.ContainsKey('TimeoutMs') -or $PSBoundParameters.ContainsKey('CancelWaitMs'))
$script:AutoTimeoutCalibration = $null
$script:AutoTimeoutTimer = $null
$script:AutoTimeoutRuntime = $null
$script:ActiveMapPath = $null
$script:MiB = [int64]1048576
$script:GiB = [int64]1073741824
$script:NeedsRecovery = $false
$script:LastFatalOffset = [int64]-1
$script:EtaRunWatch = $null
$script:EtaTotalUnits = [int64]0
$script:EtaDoneUnits = [int64]0
$script:EtaRecent = $null
$script:EtaPending = $null
$script:EtaDepth = 0
$script:EtaMaxDepth = 0
$script:EtaLastOutputSeconds = [double]-9999
$script:CopyEtaRunWatch = $null
$script:CopyEtaTotalBytes = [int64]0
$script:CopyEtaDoneBytes = [int64]0
$script:CopyEtaRecent = $null
$script:CopyEtaLastOutputSeconds = [double]-9999
$script:SurgicalEtaRunWatch = $null
$script:SurgicalEtaTotalFiles = [int64]0
$script:SurgicalEtaDoneFiles = [int64]0
$script:SurgicalEtaRecent = $null

function Format-ScanDuration {
    param([double]$Seconds)
    if([double]::IsNaN($Seconds) -or [double]::IsInfinity($Seconds) -or $Seconds -lt 0){ return '--:--:--' }
    $ts=[TimeSpan]::FromSeconds([Math]::Ceiling($Seconds))
    if($ts.TotalDays -ge 1){
        # PowerShell numeric casts round rather than truncate, so floor cumulative units explicitly.
        [int]$days=[int][Math]::Floor($ts.TotalDays)
        return ('{0}.{1:00}:{2:00}:{3:00}' -f $days,$ts.Hours,$ts.Minutes,$ts.Seconds)
    }
    [int]$hours=[int][Math]::Floor($ts.TotalHours)
    return ('{0:00}:{1:00}:{2:00}' -f $hours,$ts.Minutes,$ts.Seconds)
}

function Initialize-ScanEta {
    param([Parameter(Mandatory=$true)]$Passes,[Parameter(Mandatory=$true)]$Cache,[Parameter(Mandatory=$true)]$BadRanges,[int]$MaxDepth)
    $script:EtaRunWatch=[Diagnostics.Stopwatch]::StartNew()
    $script:EtaDoneUnits=[int64]0
    $script:EtaRecent=[System.Collections.Generic.Queue[object]]::new()
    $script:EtaPending=[System.Collections.Generic.HashSet[Int64]]::new()
    foreach($pass in $Passes){
        foreach($raw in @($pass.Offsets)){
            [int64]$o=[int64]$raw
            if($Cache.ContainsKey([string]$o)){continue}
            if(Test-InRanges -Offset $o -Ranges $BadRanges){continue}
            [void]$script:EtaPending.Add($o)
        }
    }
    $script:EtaTotalUnits=[int64]$script:EtaPending.Count
    $script:EtaDepth=0
    $script:EtaMaxDepth=$MaxDepth
    $script:EtaLastOutputSeconds=[double]-9999
}

function Set-ScanEtaDepth {
    param([int]$Depth)
    $script:EtaDepth=$Depth
}

function Skip-ScanEtaUnit {
    param([int64]$Offset)
    if($null -ne $script:EtaPending -and $script:EtaPending.Remove($Offset)){
        $script:EtaTotalUnits=[Math]::Max([int64]$script:EtaDoneUnits,[int64]($script:EtaTotalUnits-1))
    }
}

function Complete-ScanEtaUnit {
    param([int64]$Offset)
    if($null -eq $script:EtaPending -or -not $script:EtaPending.Remove($Offset)){return}
    $script:EtaDoneUnits=[int64]($script:EtaDoneUnits+1)
    [double]$now=if($null -eq $script:EtaRunWatch){0}else{$script:EtaRunWatch.Elapsed.TotalSeconds}
    $script:EtaRecent.Enqueue([pscustomobject]@{T=$now;D=[int64]$script:EtaDoneUnits})
    while($script:EtaRecent.Count -gt 512){[void]$script:EtaRecent.Dequeue()}
}

function Get-ScanTimingText {
    [double]$elapsed=if($null -eq $script:EtaRunWatch){0}else{$script:EtaRunWatch.Elapsed.TotalSeconds}
    [int64]$remaining=[Math]::Max([int64]0,[int64]($script:EtaTotalUnits-$script:EtaDoneUnits))
    [string]$etaOverall='calculating'
    [string]$etaCurrent='calculating'
    if($remaining -eq 0){$etaOverall='00:00:00';$etaCurrent='00:00:00'}
    elseif($script:EtaDoneUnits -gt 0 -and $elapsed -gt 0){
        [double]$overallRate=$script:EtaDoneUnits/$elapsed
        if($overallRate -gt 0){$etaOverall=Format-ScanDuration ($remaining/$overallRate)}
        if($null -ne $script:EtaRecent -and $script:EtaRecent.Count -ge 2){
            $arr=$script:EtaRecent.ToArray()
            $old=$arr[0]
            $new=$arr[$arr.Length-1]
            [double]$windowTime=[Math]::Max([double]0.001,[double]($elapsed-[double]$old.T))
            [int64]$windowDone=[Math]::Max([int64]1,[int64]($script:EtaDoneUnits-[int64]$old.D+1))
            [double]$currentRate=$windowDone/$windowTime
            if($currentRate -gt 0){$etaCurrent=Format-ScanDuration ($remaining/$currentRate)}
        }
    }
    return ("Elapsed {0} | ETA current {1} | ETA overall {2}" -f (Format-ScanDuration $elapsed),$etaCurrent,$etaOverall)
}

function Get-ScanProgressText {
    [string]$prefix=if($script:EtaDepth -gt 0 -and $script:EtaMaxDepth -gt 0){"Depth $($script:EtaDepth)/$($script:EtaMaxDepth) | "}else{''}
    return ($prefix + (Get-ScanTimingText))
}

function Write-ScanEtaPulse {
    param([double]$IntervalSeconds=2.0)
    if($null -eq $script:EtaRunWatch){return}
    [double]$now=$script:EtaRunWatch.Elapsed.TotalSeconds
    if(($now-$script:EtaLastOutputSeconds) -lt $IntervalSeconds){return}
    $script:EtaLastOutputSeconds=$now
    Write-Host (Get-ScanProgressText) -ForegroundColor DarkCyan
}


function Initialize-CopyEta {
    param([Parameter(Mandatory=$true)][Diagnostics.Stopwatch]$Watch,[Parameter(Mandatory=$true)][int64]$TotalBytes)
    $script:CopyEtaRunWatch=$Watch
    $script:CopyEtaTotalBytes=[Math]::Max([int64]0,[int64]$TotalBytes)
    $script:CopyEtaDoneBytes=[int64]0
    $script:CopyEtaRecent=[System.Collections.Generic.Queue[object]]::new()
    [double]$now=$Watch.Elapsed.TotalSeconds
    $script:CopyEtaRecent.Enqueue([pscustomobject]@{T=$now;D=[int64]0})
    $script:CopyEtaLastOutputSeconds=$now
}

function Complete-CopyEtaWork {
    param([int64]$Bytes)
    if($null -eq $script:CopyEtaRunWatch){return}
    [int64]$add=[Math]::Max([int64]0,[int64]$Bytes)
    $script:CopyEtaDoneBytes=[Math]::Min([int64]$script:CopyEtaTotalBytes,[int64]($script:CopyEtaDoneBytes+$add))
    [double]$now=$script:CopyEtaRunWatch.Elapsed.TotalSeconds
    $script:CopyEtaRecent.Enqueue([pscustomobject]@{T=$now;D=[int64]$script:CopyEtaDoneBytes})
    while($script:CopyEtaRecent.Count -gt 2){
        $old=$script:CopyEtaRecent.Peek()
        if(($now-[double]$old.T) -le 60.0 -and $script:CopyEtaRecent.Count -le 512){break}
        [void]$script:CopyEtaRecent.Dequeue()
    }
}

function Get-CopyTimingText {
    if($null -eq $script:CopyEtaRunWatch){return 'Elapsed 00:00:00 | ETA current calculating | ETA overall calculating'}
    [double]$elapsed=$script:CopyEtaRunWatch.Elapsed.TotalSeconds
    [int64]$remaining=[Math]::Max([int64]0,[int64]($script:CopyEtaTotalBytes-$script:CopyEtaDoneBytes))
    [string]$etaOverall='calculating'
    [string]$etaCurrent='calculating'
    if($remaining -eq 0){
        $etaOverall='00:00:00';$etaCurrent='00:00:00'
    }elseif($script:CopyEtaDoneBytes -gt 0 -and $elapsed -gt 0){
        [double]$overallRate=$script:CopyEtaDoneBytes/$elapsed
        if($overallRate -gt 0){$etaOverall=Format-ScanDuration ($remaining/$overallRate)}
        if($null -ne $script:CopyEtaRecent -and $script:CopyEtaRecent.Count -ge 2){
            $arr=$script:CopyEtaRecent.ToArray()
            $old=$arr[0]
            [double]$windowTime=[Math]::Max([double]0.001,[double]($elapsed-[double]$old.T))
            [int64]$windowDone=[Math]::Max([int64]0,[int64]($script:CopyEtaDoneBytes-[int64]$old.D))
            if($windowDone -gt 0){
                [double]$currentRate=$windowDone/$windowTime
                if($currentRate -gt 0){$etaCurrent=Format-ScanDuration ($remaining/$currentRate)}
            }
        }
    }
    return ("Elapsed {0} | ETA current {1} | ETA overall {2}" -f (Format-ScanDuration $elapsed),$etaCurrent,$etaOverall)
}

function Get-CopyTimingSuffix {
    if($null -eq $script:CopyEtaRunWatch){return ''}
    return (' | '+(Get-CopyTimingText))
}

function Assert-Administrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw 'Run PowerShell as Administrator.'
    }
}

function Get-SelectedDisk {
    param([Parameter(Mandatory = $true)][int]$Number)
    # Source scanning is read-only. Boot/system disks are valid scan sources.
    return (Get-Disk -Number $Number -ErrorAction Stop)
}

function Get-DiskIdentityInfo {
    param([Parameter(Mandatory=$true)]$DiskObject)
    [string]$model=([string]$DiskObject.FriendlyName).Trim()
    [string]$serial=([string]$DiskObject.SerialNumber).Trim()
    [string]$uniqueId=''
    if($null -ne $DiskObject.PSObject.Properties['UniqueId']){$uniqueId=([string]$DiskObject.UniqueId).Trim()}
    [bool]$serialUsable=(-not [string]::IsNullOrWhiteSpace($serial) -and $serial -notmatch '^(?i:0+|F+|UNKNOWN|NONE|N/A)$')
    [string]$pnp=''
    # Serial is the preferred stable identity. UniqueId is used when serial is absent/generic.
    # PNPDeviceID is only a last-resort persistent discriminator.
    if(-not $serialUsable -and [string]::IsNullOrWhiteSpace($uniqueId)){
        if($null -ne $DiskObject.PSObject.Properties['PnpDeviceId']){$pnp=([string]$DiskObject.PnpDeviceId).Trim()}
        if([string]::IsNullOrWhiteSpace($pnp)){
            try{
                $dd=Get-CimInstance Win32_DiskDrive -Filter ("Index={0}" -f [int]$DiskObject.Number) -ErrorAction Stop | Select-Object -First 1
                if($null -ne $dd){$pnp=([string]$dd.PNPDeviceID).Trim()}
            }catch{}
        }
    }
    [int64]$size=[int64]$DiskObject.Size
    [bool]$stable=$true
    [string]$source=''
    [string]$key=''
    if($serialUsable){$source='Serial';$key=$serial}
    elseif(-not [string]::IsNullOrWhiteSpace($uniqueId)){$source='UniqueId';$key=$uniqueId}
    elseif(-not [string]::IsNullOrWhiteSpace($pnp)){$source='PNP';$key=$pnp}
    else{
        # Last resort: keep simultaneous identical disks separate. This identity may change after renumbering.
        $source='DiskNumberFallback';$key=[string][int]$DiskObject.Number;$stable=$false
    }
    # Model+size protect against a reused identifier being attached to a materially different device.
    [string]$material=if($source -eq 'DiskNumberFallback'){("SOURCE={0}|KEY={1}|MODEL={2}|SIZE={3}" -f $source,$key,$model,$size)}else{("SOURCE={0}|KEY={1}|SIZE={2}" -f $source,$key,$size)}
    $sha=[Security.Cryptography.SHA256]::Create()
    try{$hashBytes=$sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($material))}finally{$sha.Dispose()}
    [string]$hash=([BitConverter]::ToString($hashBytes)).Replace('-','')
    return [pscustomobject]@{
        Identity=('DISK-'+$hash)
        ShortIdentity=$hash.Substring(0,12)
        IdentitySource=$source
        Model=$model
        Serial=$serial
        UniqueId=$uniqueId
        PnpDeviceId=$pnp
        SizeBytes=$size
        Stable=$stable
    }
}

function Test-MapDiskIdentity {
    param([Parameter(Mandatory=$true)]$State,[Parameter(Mandatory=$true)]$DiskObject)
    $current=Get-DiskIdentityInfo -DiskObject $DiskObject
    if($null -eq $State.PSObject.Properties['Disk'] -or $null -eq $State.Disk){return $false}
    if([int64]$State.Disk.SizeBytes -ne [int64]$current.SizeBytes){return $false}
    if($null -ne $State.Disk.PSObject.Properties['DiskIdentity'] -and -not [string]::IsNullOrWhiteSpace([string]$State.Disk.DiskIdentity)){
        return ([string]$State.Disk.DiskIdentity -eq [string]$current.Identity)
    }
    # Legacy v4 maps: only adopt automatically when a real serial is present and matches.
    [string]$legacySerial=''
    if($null -ne $State.Disk.PSObject.Properties['SerialNumber']){$legacySerial=([string]$State.Disk.SerialNumber).Trim()}
    if([string]$current.IdentitySource -ne 'Serial' -or [string]::IsNullOrWhiteSpace($legacySerial) -or [string]::IsNullOrWhiteSpace([string]$current.Serial)){return $false}
    return ($legacySerial -eq [string]$current.Serial)
}

function Set-MapDiskIdentity {
    param([Parameter(Mandatory=$true)]$State,[Parameter(Mandatory=$true)]$DiskObject)
    $id=Get-DiskIdentityInfo -DiskObject $DiskObject
    if($null -eq $State.PSObject.Properties['DiskIdentity']){$State|Add-Member -NotePropertyName DiskIdentity -NotePropertyValue ([string]$id.Identity)}else{$State.DiskIdentity=[string]$id.Identity}
    if($null -eq $State.PSObject.Properties['DiskIdentitySource']){$State|Add-Member -NotePropertyName DiskIdentitySource -NotePropertyValue ([string]$id.IdentitySource)}else{$State.DiskIdentitySource=[string]$id.IdentitySource}
    if($null -eq $State.Disk.PSObject.Properties['DiskIdentity']){$State.Disk|Add-Member -NotePropertyName DiskIdentity -NotePropertyValue ([string]$id.Identity)}else{$State.Disk.DiskIdentity=[string]$id.Identity}
    if($null -eq $State.Disk.PSObject.Properties['DiskIdentitySource']){$State.Disk|Add-Member -NotePropertyName DiskIdentitySource -NotePropertyValue ([string]$id.IdentitySource)}else{$State.Disk.DiskIdentitySource=[string]$id.IdentitySource}
    if($null -eq $State.Disk.PSObject.Properties['UniqueId']){$State.Disk|Add-Member -NotePropertyName UniqueId -NotePropertyValue ([string]$id.UniqueId)}else{$State.Disk.UniqueId=[string]$id.UniqueId}
    if($null -eq $State.Disk.PSObject.Properties['PnpDeviceId']){$State.Disk|Add-Member -NotePropertyName PnpDeviceId -NotePropertyValue ([string]$id.PnpDeviceId)}else{$State.Disk.PnpDeviceId=[string]$id.PnpDeviceId}
    $State.Disk.Number=[int]$DiskObject.Number
    $State.Disk.FriendlyName=[string]$DiskObject.FriendlyName
    $State.Disk.SerialNumber=[string]$DiskObject.SerialNumber
    if($null -ne $State.Disk.PSObject.Properties['BusType']){$State.Disk.BusType=[string]$DiskObject.BusType}
    return $id
}

function Get-DiskDriveLetters {
    param([Parameter(Mandatory=$true)][int]$Number)
    try{
        $letters=@(Get-Partition -DiskNumber $Number -ErrorAction SilentlyContinue |
            Where-Object {$null -ne $_.DriveLetter -and [string]$_.DriveLetter -ne ''} |
            Sort-Object PartitionNumber |
            ForEach-Object {('{0}:' -f [char]$_.DriveLetter)})
        if($letters.Count -gt 0){return ($letters -join ',')}
    }catch{}
    return '-'
}

function Get-DiskMediaProfile {
    param([Parameter(Mandatory=$true)]$DiskObject)
    [string]$bus=[string]$DiskObject.BusType
    if($bus -eq 'NVMe'){
        return [pscustomobject]@{Kind='NVMe/M.2';SpeedMBps=[double]3000;Detected='BusType NVMe'}
    }
    [string]$serial=([string]$DiskObject.SerialNumber).Trim()
    [string]$friendly=([string]$DiskObject.FriendlyName).Trim()
    [string]$media=''
    try{
        $physical=@(Get-PhysicalDisk -ErrorAction Stop)
        $match=@($physical | Where-Object {
            ([string]$_.DeviceId -eq [string]$DiskObject.Number) -or
            (-not [string]::IsNullOrWhiteSpace($serial) -and ([string]$_.SerialNumber).Trim() -eq $serial) -or
            (-not [string]::IsNullOrWhiteSpace($friendly) -and ([string]$_.FriendlyName).Trim() -eq $friendly)
        } | Select-Object -First 1)
        if($match.Count -gt 0){$media=[string]$match[0].MediaType}
    }catch{}
    if($media -eq 'SSD'){
        return [pscustomobject]@{Kind='SSD';SpeedMBps=[double]300;Detected='MediaType SSD'}
    }
    if($media -eq 'HDD'){
        return [pscustomobject]@{Kind='HDD';SpeedMBps=[double]30;Detected='MediaType HDD'}
    }
    return [pscustomobject]@{Kind='HDD/unknown';SpeedMBps=[double]30;Detected=('fallback for '+$bus)}
}

function Get-DiskDisplayRows {
    $rows=[System.Collections.Generic.List[object]]::new()
    foreach($d in @(Get-Disk | Sort-Object Number)){
        $profile=Get-DiskMediaProfile -DiskObject $d
        $rows.Add([pscustomobject]@{
            Number=[int]$d.Number
            Letters=Get-DiskDriveLetters -Number ([int]$d.Number)
            FriendlyName=[string]$d.FriendlyName
            Size=Format-Bytes ([int64]$d.Size)
            Media=[string]$profile.Kind
            Bus=[string]$d.BusType
            Serial=([string]$d.SerialNumber).Trim()
            Boot=[bool]$d.IsBoot
            System=[bool]$d.IsSystem
        })
    }
    return $rows.ToArray()
}

function Show-DiskList {
    Get-DiskDisplayRows | Format-Table Number,Letters,FriendlyName,Size,Media,Bus,Serial,Boot,System -AutoSize | Out-Host
}

$nativeSource = @'
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace AdaptiveDiskNativeV041
{
    public sealed class GeometryInfo
    {
        public long DiskSizeBytes { get; set; }
        public int BytesPerSector { get; set; }
    }

    public sealed class ProbeResult
    {
        public string Status { get; set; }
        public long OffsetBytes { get; set; }
        public int RequestedBytes { get; set; }
        public int BytesRead { get; set; }
        public long DurationMs { get; set; }
        public int Win32Error { get; set; }
        public string Message { get; set; }
        public bool SessionRecovered { get; set; }
    }

    public sealed class RawDiskSession : IDisposable
    {
        private const uint GENERIC_READ = 0x80000000;
        private const uint FILE_SHARE_READ = 0x00000001;
        private const uint FILE_SHARE_WRITE = 0x00000002;
        private const uint OPEN_EXISTING = 3;
        private const uint FILE_FLAG_NO_BUFFERING = 0x20000000;
        private const uint FILE_FLAG_OVERLAPPED = 0x40000000;
        private const uint IOCTL_DISK_GET_DRIVE_GEOMETRY_EX = 0x000700A0;
        private const int ERROR_IO_PENDING = 997;
        private const int ERROR_OPERATION_ABORTED = 995;
        private const uint WAIT_OBJECT_0 = 0x00000000;
        private const uint WAIT_TIMEOUT = 0x00000102;
        private const uint INFINITE = 0xFFFFFFFF;
        private const uint MEM_COMMIT = 0x1000;
        private const uint MEM_RESERVE = 0x2000;
        private const uint MEM_RELEASE = 0x8000;
        private const uint PAGE_READWRITE = 0x04;

        private readonly string _path;
        private IntPtr _handle;
        private IntPtr _controlHandle;
        private bool _disposed;

        [StructLayout(LayoutKind.Sequential)]
        private struct OVERLAPPED
        {
            public IntPtr Internal;
            public IntPtr InternalHigh;
            public uint Offset;
            public uint OffsetHigh;
            public IntPtr hEvent;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr CreateFileW(
            string lpFileName,
            uint dwDesiredAccess,
            uint dwShareMode,
            IntPtr lpSecurityAttributes,
            uint dwCreationDisposition,
            uint dwFlagsAndAttributes,
            IntPtr hTemplateFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ReadFile(
            IntPtr hFile,
            IntPtr lpBuffer,
            uint nNumberOfBytesToRead,
            IntPtr lpNumberOfBytesRead,
            IntPtr lpOverlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeviceIoControl(
            IntPtr hDevice,
            uint dwIoControlCode,
            IntPtr lpInBuffer,
            uint nInBufferSize,
            IntPtr lpOutBuffer,
            uint nOutBufferSize,
            out uint lpBytesReturned,
            IntPtr lpOverlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetOverlappedResult(
            IntPtr hFile,
            IntPtr lpOverlapped,
            out uint lpNumberOfBytesTransferred,
            [MarshalAs(UnmanagedType.Bool)] bool bWait);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CancelIoEx(IntPtr hFile, IntPtr lpOverlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr CreateEventW(
            IntPtr lpEventAttributes,
            [MarshalAs(UnmanagedType.Bool)] bool bManualReset,
            [MarshalAs(UnmanagedType.Bool)] bool bInitialState,
            string lpName);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint WaitForSingleObject(IntPtr hHandle, uint dwMilliseconds);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CloseHandle(IntPtr hObject);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr VirtualAlloc(
            IntPtr lpAddress,
            UIntPtr dwSize,
            uint flAllocationType,
            uint flProtect);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool VirtualFree(IntPtr lpAddress, UIntPtr dwSize, uint dwFreeType);

        private IntPtr OpenReadHandle()
        {
            IntPtr handle = CreateFileW(
                _path,
                GENERIC_READ,
                FILE_SHARE_READ | FILE_SHARE_WRITE,
                IntPtr.Zero,
                OPEN_EXISTING,
                FILE_FLAG_NO_BUFFERING | FILE_FLAG_OVERLAPPED,
                IntPtr.Zero);

            if (handle == new IntPtr(-1))
            {
                int error = Marshal.GetLastWin32Error();
                throw new Win32Exception(error, "Unable to open " + _path + ". Run elevated and verify the disk number.");
            }

            return handle;
        }

        private bool ReopenReadHandle(out string errorMessage)
        {
            IntPtr oldHandle = _handle;
            _handle = IntPtr.Zero;
            if (oldHandle != IntPtr.Zero && oldHandle != new IntPtr(-1))
                CloseHandle(oldHandle);

            try
            {
                _handle = OpenReadHandle();
                errorMessage = String.Empty;
                return true;
            }
            catch (Exception ex)
            {
                errorMessage = ex.Message;
                return false;
            }
        }

        public RawDiskSession(int diskNumber)
        {
            _path = @"\\.\PhysicalDrive" + diskNumber;
            _handle = OpenReadHandle();

            _controlHandle = CreateFileW(
                _path,
                GENERIC_READ,
                FILE_SHARE_READ | FILE_SHARE_WRITE,
                IntPtr.Zero,
                OPEN_EXISTING,
                0,
                IntPtr.Zero);

            if (_controlHandle == new IntPtr(-1))
            {
                int error = Marshal.GetLastWin32Error();
                CloseHandle(_handle);
                _handle = IntPtr.Zero;
                throw new Win32Exception(error, "Unable to open the disk control handle for " + _path + ".");
            }
        }

        public GeometryInfo GetGeometry()
        {
            EnsureNotDisposed();
            IntPtr buffer = Marshal.AllocHGlobal(1024);
            try
            {
                uint returned;
                if (!DeviceIoControl(
                    _controlHandle,
                    IOCTL_DISK_GET_DRIVE_GEOMETRY_EX,
                    IntPtr.Zero,
                    0,
                    buffer,
                    1024,
                    out returned,
                    IntPtr.Zero))
                {
                    int error = Marshal.GetLastWin32Error();
                    throw new Win32Exception(error, "IOCTL_DISK_GET_DRIVE_GEOMETRY_EX failed.");
                }

                if (returned < 32)
                    throw new InvalidOperationException("Disk geometry response was unexpectedly short.");

                int bytesPerSector = Marshal.ReadInt32(buffer, 20);
                long diskSize = Marshal.ReadInt64(buffer, 24);
                if (bytesPerSector <= 0 || diskSize <= 0)
                    throw new InvalidOperationException("Disk geometry returned invalid values.");

                return new GeometryInfo
                {
                    BytesPerSector = bytesPerSector,
                    DiskSizeBytes = diskSize
                };
            }
            finally
            {
                Marshal.FreeHGlobal(buffer);
            }
        }

        public ProbeResult ReadAt(long offsetBytes, int requestedBytes, int timeoutMs, int cancelWaitMs)
        {
            EnsureNotDisposed();
            ProbeResult result = new ProbeResult
            {
                OffsetBytes = offsetBytes,
                RequestedBytes = requestedBytes,
                Status = "Error",
                Message = String.Empty,
                SessionRecovered = true
            };

            if (offsetBytes < 0 || requestedBytes <= 0)
            {
                result.Win32Error = 87;
                result.Message = "Invalid offset or length.";
                return result;
            }

            IntPtr buffer = IntPtr.Zero;
            IntPtr eventHandle = IntPtr.Zero;
            IntPtr overlappedPtr = IntPtr.Zero;
            bool operationPending = false;
            Stopwatch stopwatch = Stopwatch.StartNew();

            try
            {
                buffer = VirtualAlloc(
                    IntPtr.Zero,
                    new UIntPtr((uint)requestedBytes),
                    MEM_COMMIT | MEM_RESERVE,
                    PAGE_READWRITE);
                if (buffer == IntPtr.Zero)
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "VirtualAlloc failed.");

                eventHandle = CreateEventW(IntPtr.Zero, true, false, null);
                if (eventHandle == IntPtr.Zero)
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "CreateEvent failed.");

                OVERLAPPED overlapped = new OVERLAPPED();
                overlapped.Offset = unchecked((uint)(offsetBytes & 0xFFFFFFFF));
                overlapped.OffsetHigh = unchecked((uint)((ulong)offsetBytes >> 32));
                overlapped.hEvent = eventHandle;

                overlappedPtr = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(OVERLAPPED)));
                Marshal.StructureToPtr(overlapped, overlappedPtr, false);

                bool started = ReadFile(
                    _handle,
                    buffer,
                    unchecked((uint)requestedBytes),
                    IntPtr.Zero,
                    overlappedPtr);

                if (started)
                {
                    uint immediateBytes;
                    bool immediateCompleted = GetOverlappedResult(_handle, overlappedPtr, out immediateBytes, false);
                    stopwatch.Stop();
                    if (!immediateCompleted)
                    {
                        int immediateError = Marshal.GetLastWin32Error();
                        result.Status = "Error";
                        result.Win32Error = immediateError;
                        result.Message = new Win32Exception(immediateError).Message;
                        result.DurationMs = stopwatch.ElapsedMilliseconds;
                        return result;
                    }

                    result.Status = immediateBytes == requestedBytes ? "Good" : "ShortRead";
                    result.BytesRead = unchecked((int)immediateBytes);
                    result.DurationMs = stopwatch.ElapsedMilliseconds;
                    return result;
                }

                int startError = Marshal.GetLastWin32Error();
                if (startError != ERROR_IO_PENDING)
                {
                    stopwatch.Stop();
                    result.Status = "Error";
                    result.Win32Error = startError;
                    result.Message = new Win32Exception(startError).Message;
                    result.DurationMs = stopwatch.ElapsedMilliseconds;
                    return result;
                }

                operationPending = true;
                uint wait = WaitForSingleObject(eventHandle, unchecked((uint)timeoutMs));
                if (wait == WAIT_OBJECT_0)
                {
                    uint transferred;
                    bool completed = GetOverlappedResult(_handle, overlappedPtr, out transferred, false);
                    stopwatch.Stop();
                    operationPending = false;

                    if (!completed)
                    {
                        int completionError = Marshal.GetLastWin32Error();
                        result.Status = completionError == ERROR_OPERATION_ABORTED ? "Timeout" : "Error";
                        result.Win32Error = completionError;
                        result.Message = new Win32Exception(completionError).Message;
                        result.DurationMs = stopwatch.ElapsedMilliseconds;
                        return result;
                    }

                    result.Status = transferred == requestedBytes ? "Good" : "ShortRead";
                    result.BytesRead = unchecked((int)transferred);
                    result.DurationMs = stopwatch.ElapsedMilliseconds;
                    return result;
                }

                if (wait != WAIT_TIMEOUT)
                {
                    int waitError = Marshal.GetLastWin32Error();
                    stopwatch.Stop();
                    string reopenError;
                    bool reopened = ReopenReadHandle(out reopenError);
                    result.Status = "FatalTimeout";
                    result.Win32Error = waitError;
                    result.SessionRecovered = reopened;
                    result.Message = "WaitForSingleObject failed while raw I/O may still be pending: " +
                        new Win32Exception(waitError).Message +
                        (reopened ? " The raw read handle was replaced; scanning may continue at another offset." :
                        " The raw read handle could not be reopened: " + reopenError);
                    result.DurationMs = stopwatch.ElapsedMilliseconds;
                    buffer = IntPtr.Zero;
                    eventHandle = IntPtr.Zero;
                    overlappedPtr = IntPtr.Zero;
                    return result;
                }

                // Request cancellation. Cancellation is driver-dependent, so wait for completion
                // before releasing the OVERLAPPED structure and I/O buffer.
                CancelIoEx(_handle, overlappedPtr);
                uint cancelWait = WaitForSingleObject(eventHandle, unchecked((uint)cancelWaitMs));
                if (cancelWait != WAIT_OBJECT_0)
                {
                    stopwatch.Stop();
                    string reopenError;
                    bool reopened = ReopenReadHandle(out reopenError);
                    result.Status = "FatalTimeout";
                    result.Win32Error = 1460;
                    result.SessionRecovered = reopened;
                    result.Message = "The storage driver did not complete or cancel the timed-out read within " + cancelWaitMs + " ms." +
                        (reopened ? " The old request memory was retained and the raw read handle was replaced; scanning may continue at another offset." :
                        " The old request memory was retained, but the raw read handle could not be reopened: " + reopenError);
                    result.DurationMs = stopwatch.ElapsedMilliseconds;

                    // The old kernel request may still reference these allocations. Intentionally
                    // retain them for the lifetime of this process rather than risking reuse/free.
                    buffer = IntPtr.Zero;
                    eventHandle = IntPtr.Zero;
                    overlappedPtr = IntPtr.Zero;
                    return result;
                }

                uint cancelledBytes;
                GetOverlappedResult(_handle, overlappedPtr, out cancelledBytes, false);
                operationPending = false;
                stopwatch.Stop();
                result.Status = "Timeout";
                result.Win32Error = 1460;
                result.Message = "Read exceeded the configured timeout and was cancelled.";
                result.DurationMs = stopwatch.ElapsedMilliseconds;
                return result;
            }
            finally
            {
                stopwatch.Stop();
                if (!operationPending)
                {
                    if (overlappedPtr != IntPtr.Zero)
                        Marshal.FreeHGlobal(overlappedPtr);
                    if (eventHandle != IntPtr.Zero)
                        CloseHandle(eventHandle);
                    if (buffer != IntPtr.Zero)
                        VirtualFree(buffer, UIntPtr.Zero, MEM_RELEASE);
                }
            }
        }

        private void EnsureNotDisposed()
        {
            if (_disposed)
                throw new ObjectDisposedException("RawDiskSession");
        }

        public void Dispose()
        {
            if (_disposed)
                return;
            _disposed = true;
            if (_handle != IntPtr.Zero && _handle != new IntPtr(-1))
            {
                CloseHandle(_handle);
                _handle = IntPtr.Zero;
            }
            if (_controlHandle != IntPtr.Zero && _controlHandle != new IntPtr(-1))
            {
                CloseHandle(_controlHandle);
                _controlHandle = IntPtr.Zero;
            }
            GC.SuppressFinalize(this);
        }

        ~RawDiskSession()
        {
            Dispose();
        }
    }
}
'@

if (-not ('AdaptiveDiskNativeV041.RawDiskSession' -as [type])) {
    Add-Type -TypeDefinition $nativeSource -Language CSharp
}


$copyNativeSource = @'
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace AdaptiveDiskCopyNativeV065
{
    public sealed class FileExtentInfo
    {
        public long StartVcn { get; set; }
        public long NextVcn { get; set; }
        public long Lcn { get; set; }
        public bool IsSparse { get { return Lcn < 0; } }
    }

    public sealed class TimedCopyResult
    {
        public string Status { get; set; }
        public long BytesCopied { get; set; }
        public long FailedFileOffset { get; set; }
        public int FailedReadLength { get; set; }
        public long DurationMs { get; set; }
        public int Win32Error { get; set; }
        public string Message { get; set; }
    }

    public sealed class MftEntryInfo
    {
        public ulong FileReferenceNumber { get; set; }
        public ulong ParentFileReferenceNumber { get; set; }
        public long Usn { get; set; }
        public ulong RecordNumber { get { return FileReferenceNumber & 0x0000FFFFFFFFFFFFUL; } }
        public string Name { get; set; }
        public string RelativePath { get; set; }
        public uint FileAttributes { get; set; }
        public bool IsDirectory { get { return (FileAttributes & 0x10U) != 0; } }
        public bool IsReparsePoint { get { return (FileAttributes & 0x400U) != 0; } }
    }

    public sealed class MftEnumerationResult
    {
        public MftEntryInfo[] Entries { get; set; }
        public int RawRecordCount { get; set; }
        public int UnsupportedRecordCount { get; set; }
        public int UnresolvedPathCount { get; set; }
        public ulong RootFileReferenceNumber { get; set; }
    }

    public static class NtfsFileTools
    {
        private const uint GENERIC_READ = 0x80000000;
        private const uint GENERIC_WRITE = 0x40000000;
        private const uint FILE_SHARE_READ = 0x00000001;
        private const uint FILE_SHARE_WRITE = 0x00000002;
        private const uint FILE_SHARE_DELETE = 0x00000004;
        private const uint OPEN_EXISTING = 3;
        private const uint CREATE_ALWAYS = 2;
        private const uint FILE_ATTRIBUTE_NORMAL = 0x00000080;
        private const uint FILE_FLAG_BACKUP_SEMANTICS = 0x02000000;
        private const uint FILE_FLAG_SEQUENTIAL_SCAN = 0x08000000;
        private const uint FILE_FLAG_OVERLAPPED = 0x40000000;
        private const uint FSCTL_GET_RETRIEVAL_POINTERS = 0x00090073;
        private const uint FSCTL_ENUM_USN_DATA = 0x000900B3;
        private const int ERROR_MORE_DATA = 234;
        private const int ERROR_HANDLE_EOF = 38;
        private const int ERROR_IO_PENDING = 997;
        private const uint WAIT_OBJECT_0 = 0;
        private const uint WAIT_TIMEOUT = 258;
        private const uint PAGE_READWRITE = 0x04;
        private const uint MEM_COMMIT = 0x1000;
        private const uint MEM_RESERVE = 0x2000;
        private const uint MEM_RELEASE = 0x8000;

        [StructLayout(LayoutKind.Sequential)]
        private struct StartingVcnInput { public long StartingVcn; }

        [StructLayout(LayoutKind.Sequential)]
        private struct RetrievalHeader { public uint ExtentCount; public long StartingVcn; }

        [StructLayout(LayoutKind.Sequential)]
        private struct RetrievalExtent { public long NextVcn; public long Lcn; }

        [StructLayout(LayoutKind.Sequential)]
        private struct MftEnumData
        {
            public ulong StartFileReferenceNumber;
            public long LowUsn;
            public long HighUsn;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeOverlapped
        {
            public IntPtr Internal;
            public IntPtr InternalHigh;
            public uint Offset;
            public uint OffsetHigh;
            public IntPtr EventHandle;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool DeviceIoControl(SafeFileHandle device, uint code, ref StartingVcnInput input, int inputSize, IntPtr output, int outputSize, out int returned, IntPtr overlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool DeviceIoControl(SafeFileHandle device, uint code, ref MftEnumData input, int inputSize, [Out] byte[] output, int outputSize, out int returned, IntPtr overlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool ReadFile(SafeFileHandle file, IntPtr buffer, int bytesToRead, out int bytesRead, IntPtr overlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool WriteFile(SafeFileHandle file, IntPtr buffer, int bytesToWrite, out int bytesWritten, IntPtr overlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetFileSizeEx(SafeFileHandle file, out long size);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr CreateEvent(IntPtr attrs, bool manualReset, bool initialState, string name);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool ResetEvent(IntPtr handle);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetOverlappedResult(SafeFileHandle file, IntPtr overlapped, out int transferred, bool wait);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CancelIoEx(SafeFileHandle file, IntPtr overlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr handle);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr VirtualAlloc(IntPtr address, UIntPtr size, uint allocationType, uint protect);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool VirtualFree(IntPtr address, UIntPtr size, uint freeType);

        private static string NativePath(string path)
        {
            if (path.StartsWith(@"\\?\")) return path;
            if (path.StartsWith(@"\\")) return @"\\?\UNC\" + path.Substring(2);
            return @"\\?\" + Path.GetFullPath(path);
        }

        private static string ResolveRelativePath(ulong frn, Dictionary<ulong, MftEntryInfo> byId, ulong rootFrn, Dictionary<ulong, string> cache)
        {
            string cached;
            if (cache.TryGetValue(frn, out cached)) return cached;
            var chain = new List<MftEntryInfo>();
            var seen = new HashSet<ulong>();
            ulong current = frn;
            string basePath = null;
            while (true)
            {
                if (cache.TryGetValue(current, out basePath)) break;
                if (!seen.Add(current)) return null;
                MftEntryInfo item;
                if (!byId.TryGetValue(current, out item)) return null;
                if (current == rootFrn)
                {
                    basePath = "";
                    cache[current] = basePath;
                    break;
                }
                chain.Add(item);
                if (item.ParentFileReferenceNumber == current) return null;
                current = item.ParentFileReferenceNumber;
            }
            for (int i = chain.Count - 1; i >= 0; i--)
            {
                var item = chain[i];
                basePath = String.IsNullOrEmpty(basePath) ? item.Name : basePath + "\\" + item.Name;
                cache[item.FileReferenceNumber] = basePath;
            }
            return cache.ContainsKey(frn) ? cache[frn] : basePath;
        }

        public static MftEnumerationResult EnumerateMft(string driveLetter)
        {
            if (String.IsNullOrWhiteSpace(driveLetter)) throw new ArgumentException("Drive letter is required.");
            char letter = Char.ToUpperInvariant(driveLetter.Trim()[0]);
            string volumePath = @"\\.\" + letter + ":";
            var byId = new Dictionary<ulong, MftEntryInfo>();
            int rawCount = 0;
            int unsupported = 0;
            using (var handle = CreateFile(volumePath, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                IntPtr.Zero, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, IntPtr.Zero))
            {
                if (handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot open NTFS volume for MFT enumeration: " + volumePath);
                var input = new MftEnumData { StartFileReferenceNumber = 0UL, LowUsn = 0L, HighUsn = long.MaxValue };
                byte[] buffer = new byte[1024 * 1024];
                while (true)
                {
                    int returned;
                    bool ok = DeviceIoControl(handle, FSCTL_ENUM_USN_DATA, ref input, Marshal.SizeOf(typeof(MftEnumData)), buffer, buffer.Length, out returned, IntPtr.Zero);
                    int err = ok ? 0 : Marshal.GetLastWin32Error();
                    if (!ok)
                    {
                        if (err == ERROR_HANDLE_EOF) break;
                        throw new Win32Exception(err, "FSCTL_ENUM_USN_DATA failed on " + volumePath);
                    }
                    if (returned < 8) break;
                    ulong nextFrn = BitConverter.ToUInt64(buffer, 0);
                    int pos = 8;
                    while (pos + 60 <= returned)
                    {
                        uint recordLength = BitConverter.ToUInt32(buffer, pos);
                        if (recordLength < 60 || pos + recordLength > returned) break;
                        ushort major = BitConverter.ToUInt16(buffer, pos + 4);
                        rawCount++;
                        if (major == 2)
                        {
                            ulong frn = BitConverter.ToUInt64(buffer, pos + 8);
                            ulong parent = BitConverter.ToUInt64(buffer, pos + 16);
                            long usn = BitConverter.ToInt64(buffer, pos + 24);
                            uint attrs = BitConverter.ToUInt32(buffer, pos + 52);
                            ushort nameLength = BitConverter.ToUInt16(buffer, pos + 56);
                            ushort nameOffset = BitConverter.ToUInt16(buffer, pos + 58);
                            string name = "";
                            if (nameLength > 0 && nameOffset >= 60 && pos + nameOffset + nameLength <= pos + recordLength)
                                name = System.Text.Encoding.Unicode.GetString(buffer, pos + nameOffset, nameLength);
                            byId[frn] = new MftEntryInfo {
                                FileReferenceNumber = frn,
                                ParentFileReferenceNumber = parent,
                                Usn = usn,
                                Name = name,
                                FileAttributes = attrs
                            };
                        }
                        else unsupported++;
                        pos += (int)recordLength;
                    }
                    if (nextFrn <= input.StartFileReferenceNumber) break;
                    input.StartFileReferenceNumber = nextFrn;
                }
            }

            ulong rootFrn = 0UL;
            // NTFS root is MFT record 5. FSCTL_ENUM_USN_DATA does not have to
            // return the root record itself, so first prefer a direct record-5
            // entry and otherwise infer the exact root FRN (including sequence
            // bits) from the ParentFileReferenceNumber of top-level entries.
            foreach (var kv in byId)
            {
                var e = kv.Value;
                if (e.IsDirectory && e.RecordNumber == 5UL)
                {
                    rootFrn = e.FileReferenceNumber;
                    break;
                }
            }
            if (rootFrn == 0UL)
            {
                var rootCandidates = new Dictionary<ulong, int>();
                foreach (var kv in byId)
                {
                    var e = kv.Value;
                    ulong parentRecord = e.ParentFileReferenceNumber & 0x0000FFFFFFFFFFFFUL;
                    if (parentRecord != 5UL) continue;
                    int count;
                    rootCandidates.TryGetValue(e.ParentFileReferenceNumber, out count);
                    rootCandidates[e.ParentFileReferenceNumber] = count + 1;
                }
                int bestCount = -1;
                foreach (var candidate in rootCandidates)
                {
                    if (candidate.Value > bestCount)
                    {
                        bestCount = candidate.Value;
                        rootFrn = candidate.Key;
                    }
                }
            }
            if (rootFrn == 0UL) throw new InvalidOperationException("Could not infer NTFS root directory reference from MFT enumeration.");

            var cache = new Dictionary<ulong, string>();
            cache[rootFrn] = "";
            var entries = new List<MftEntryInfo>(byId.Count);
            int unresolved = 0;
            foreach (var kv in byId)
            {
                var e = kv.Value;
                string relative = ResolveRelativePath(e.FileReferenceNumber, byId, rootFrn, cache);
                if (relative == null) { unresolved++; continue; }
                e.RelativePath = relative;
                entries.Add(e);
            }
            return new MftEnumerationResult {
                Entries = entries.ToArray(),
                RawRecordCount = rawCount,
                UnsupportedRecordCount = unsupported,
                UnresolvedPathCount = unresolved,
                RootFileReferenceNumber = rootFrn
            };
        }

        public static FileExtentInfo[] GetExtents(string path)
        {
            var all = new List<FileExtentInfo>();
            using (var handle = CreateFile(NativePath(path), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                IntPtr.Zero, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL | FILE_FLAG_BACKUP_SEMANTICS, IntPtr.Zero))
            {
                if (handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot open file for extent lookup: " + path);
                long startVcn = 0;
                const int outSize = 1024 * 1024;
                IntPtr outBuf = Marshal.AllocHGlobal(outSize);
                try
                {
                    while (true)
                    {
                        var input = new StartingVcnInput { StartingVcn = startVcn };
                        int returned;
                        bool ok = DeviceIoControl(handle, FSCTL_GET_RETRIEVAL_POINTERS, ref input, Marshal.SizeOf(typeof(StartingVcnInput)), outBuf, outSize, out returned, IntPtr.Zero);
                        int err = ok ? 0 : Marshal.GetLastWin32Error();
                        if (!ok && err == ERROR_HANDLE_EOF) break;
                        if (!ok && err != ERROR_MORE_DATA) throw new Win32Exception(err, "FSCTL_GET_RETRIEVAL_POINTERS failed: " + path);
                        if (returned < Marshal.SizeOf(typeof(RetrievalHeader))) break;
                        var header = (RetrievalHeader)Marshal.PtrToStructure(outBuf, typeof(RetrievalHeader));
                        long currentVcn = header.StartingVcn;
                        int extentOffset = Marshal.SizeOf(typeof(RetrievalHeader));
                        int extentSize = Marshal.SizeOf(typeof(RetrievalExtent));
                        long lastNext = currentVcn;
                        for (uint i = 0; i < header.ExtentCount; i++)
                        {
                            IntPtr p = new IntPtr(outBuf.ToInt64() + extentOffset + ((long)i * extentSize));
                            var e = (RetrievalExtent)Marshal.PtrToStructure(p, typeof(RetrievalExtent));
                            all.Add(new FileExtentInfo { StartVcn = currentVcn, NextVcn = e.NextVcn, Lcn = e.Lcn });
                            currentVcn = e.NextVcn;
                            lastNext = e.NextVcn;
                        }
                        if (ok || header.ExtentCount == 0 || lastNext <= startVcn) break;
                        startVcn = lastNext;
                    }
                }
                finally { Marshal.FreeHGlobal(outBuf); }
            }
            return all.ToArray();
        }

        public static TimedCopyResult CopyFileTimed(string source, string destination, int chunkBytes, int timeoutMs, int cancelWaitMs)
        {
            var result = new TimedCopyResult { Status = "Error", FailedFileOffset = -1, Message = "" };
            var sw = Stopwatch.StartNew();
            SafeFileHandle src = null;
            SafeFileHandle dst = null;
            IntPtr buffer = IntPtr.Zero;
            IntPtr evt = IntPtr.Zero;
            IntPtr ovPtr = IntPtr.Zero;
            bool pending = false;
            try
            {
                src = CreateFile(NativePath(source), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                    IntPtr.Zero, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN | FILE_FLAG_OVERLAPPED, IntPtr.Zero);
                if (src.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot open source: " + source);
                dst = CreateFile(NativePath(destination), GENERIC_WRITE, FILE_SHARE_READ, IntPtr.Zero, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero);
                if (dst.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot create destination: " + destination);
                long fileSize;
                if (!GetFileSizeEx(src, out fileSize)) throw new Win32Exception(Marshal.GetLastWin32Error(), "GetFileSizeEx failed.");
                if (chunkBytes < 65536) chunkBytes = 65536;
                buffer = VirtualAlloc(IntPtr.Zero, (UIntPtr)(ulong)chunkBytes, MEM_COMMIT | MEM_RESERVE, PAGE_READWRITE);
                if (buffer == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "VirtualAlloc failed.");
                evt = CreateEvent(IntPtr.Zero, true, false, null);
                if (evt == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "CreateEvent failed.");
                ovPtr = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(NativeOverlapped)));

                long offset = 0;
                while (offset < fileSize)
                {
                    int want = (int)Math.Min((long)chunkBytes, fileSize - offset);
                    result.FailedReadLength = want;
                    ResetEvent(evt);
                    var ov = new NativeOverlapped {
                        Offset = (uint)(offset & 0xffffffffL),
                        OffsetHigh = (uint)((offset >> 32) & 0xffffffffL),
                        EventHandle = evt
                    };
                    Marshal.StructureToPtr(ov, ovPtr, false);
                    int got;
                    bool immediate = ReadFile(src, buffer, want, out got, ovPtr);
                    if (!immediate)
                    {
                        int err = Marshal.GetLastWin32Error();
                        if (err != ERROR_IO_PENDING)
                        {
                            result.Win32Error = err; result.Message = new Win32Exception(err).Message; result.FailedFileOffset = offset; result.Status = "ReadError"; return result;
                        }
                        pending = true;
                        uint wait = WaitForSingleObject(evt, (uint)timeoutMs);
                        if (wait == WAIT_TIMEOUT)
                        {
                            CancelIoEx(src, ovPtr);
                            uint cancelWait = WaitForSingleObject(evt, (uint)cancelWaitMs);
                            if (cancelWait == WAIT_TIMEOUT)
                            {
                                // Kernel may still reference buffer/OVERLAPPED/event. Leak these three allocations
                                // intentionally for process lifetime rather than risking use-after-free.
                                result.Status = "FatalTimeout"; result.Win32Error = 1460; result.Message = "Source read did not complete or cancel within timeout."; result.FailedFileOffset = offset; result.DurationMs = sw.ElapsedMilliseconds;
                                buffer = IntPtr.Zero; evt = IntPtr.Zero; ovPtr = IntPtr.Zero; pending = false;
                                return result;
                            }
                            int cancelled;
                            GetOverlappedResult(src, ovPtr, out cancelled, false);
                            pending = false;
                            result.Status = "Timeout"; result.Win32Error = 1460; result.Message = "Source read exceeded timeout and was cancelled."; result.FailedFileOffset = offset; result.DurationMs = sw.ElapsedMilliseconds;
                            return result;
                        }
                        if (wait != WAIT_OBJECT_0)
                        {
                            int err2 = Marshal.GetLastWin32Error(); result.Status = "ReadError"; result.Win32Error = err2; result.Message = new Win32Exception(err2).Message; result.FailedFileOffset = offset; return result;
                        }
                        if (!GetOverlappedResult(src, ovPtr, out got, false))
                        {
                            int err3 = Marshal.GetLastWin32Error(); pending = false; result.Status = "ReadError"; result.Win32Error = err3; result.Message = new Win32Exception(err3).Message; result.FailedFileOffset = offset; return result;
                        }
                        pending = false;
                    }
                    if (got <= 0) break;
                    int written;
                    if (!WriteFile(dst, buffer, got, out written, IntPtr.Zero) || written != got)
                    {
                        int ew = Marshal.GetLastWin32Error(); result.Status = "WriteError"; result.Win32Error = ew; result.Message = new Win32Exception(ew).Message; result.FailedFileOffset = offset; return result;
                    }
                    offset += got;
                    result.BytesCopied = offset;
                }
                result.Status = "Good"; result.DurationMs = sw.ElapsedMilliseconds; return result;
            }
            catch (Exception ex)
            {
                result.Status = "Error"; result.Message = ex.Message; result.DurationMs = sw.ElapsedMilliseconds; return result;
            }
            finally
            {
                sw.Stop();
                if (src != null) src.Dispose();
                if (dst != null) dst.Dispose();
                if (!pending)
                {
                    if (ovPtr != IntPtr.Zero) Marshal.FreeHGlobal(ovPtr);
                    if (evt != IntPtr.Zero) CloseHandle(evt);
                    if (buffer != IntPtr.Zero) VirtualFree(buffer, UIntPtr.Zero, MEM_RELEASE);
                }
            }
        }
    }
}
'@

if (-not ('AdaptiveDiskCopyNativeV065.NtfsFileTools' -as [type])) {
    Add-Type -TypeDefinition $copyNativeSource -Language CSharp
}

$recoveryNativeSource = @'
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace AdaptiveDiskRecoveryNativeV080
{
    public sealed class TimedRangeReadResult
    {
        public string Status { get; set; }
        public byte[] Data { get; set; }
        public int BytesRead { get; set; }
        public long FileOffset { get; set; }
        public int RequestedLength { get; set; }
        public long DurationMs { get; set; }
        public int Win32Error { get; set; }
        public string Message { get; set; }
    }

    public static class FileRangeReader
    {
        private const uint GENERIC_READ = 0x80000000;
        private const uint FILE_SHARE_READ = 0x00000001;
        private const uint FILE_SHARE_WRITE = 0x00000002;
        private const uint FILE_SHARE_DELETE = 0x00000004;
        private const uint OPEN_EXISTING = 3;
        private const uint FILE_ATTRIBUTE_NORMAL = 0x00000080;
        private const uint FILE_FLAG_OVERLAPPED = 0x40000000;
        private const int ERROR_IO_PENDING = 997;
        private const uint WAIT_OBJECT_0 = 0;
        private const uint WAIT_TIMEOUT = 258;
        private const uint PAGE_READWRITE = 0x04;
        private const uint MEM_COMMIT = 0x1000;
        private const uint MEM_RESERVE = 0x2000;
        private const uint MEM_RELEASE = 0x8000;

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeOverlapped
        {
            public IntPtr Internal;
            public IntPtr InternalHigh;
            public uint Offset;
            public uint OffsetHigh;
            public IntPtr EventHandle;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool ReadFile(SafeFileHandle file, IntPtr buffer, int bytesToRead, out int bytesRead, IntPtr overlapped);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr CreateEvent(IntPtr attrs, bool manualReset, bool initialState, string name);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool ResetEvent(IntPtr handle);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetOverlappedResult(SafeFileHandle file, IntPtr overlapped, out int transferred, bool wait);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CancelIoEx(SafeFileHandle file, IntPtr overlapped);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr handle);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr VirtualAlloc(IntPtr address, UIntPtr size, uint allocationType, uint protect);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool VirtualFree(IntPtr address, UIntPtr size, uint freeType);

        private static string NativePath(string path)
        {
            if (path.StartsWith(@"\\?\")) return path;
            if (path.StartsWith(@"\\")) return @"\\?\UNC\" + path.Substring(2);
            return @"\\?\" + Path.GetFullPath(path);
        }

        public static TimedRangeReadResult ReadRangeTimed(string source, long offset, int length, int timeoutMs, int cancelWaitMs)
        {
            var result = new TimedRangeReadResult {
                Status = "Error", Data = new byte[0], FileOffset = offset,
                RequestedLength = length, Message = ""
            };
            var sw = Stopwatch.StartNew();
            SafeFileHandle src = null;
            IntPtr buffer = IntPtr.Zero;
            IntPtr evt = IntPtr.Zero;
            IntPtr ovPtr = IntPtr.Zero;
            bool pending = false;
            try
            {
                if (offset < 0) throw new ArgumentOutOfRangeException("offset");
                if (length <= 0) { result.Status = "Good"; return result; }
                src = CreateFile(NativePath(source), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                    IntPtr.Zero, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OVERLAPPED, IntPtr.Zero);
                if (src.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot open source: " + source);
                buffer = VirtualAlloc(IntPtr.Zero, (UIntPtr)(ulong)length, MEM_COMMIT | MEM_RESERVE, PAGE_READWRITE);
                if (buffer == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "VirtualAlloc failed.");
                evt = CreateEvent(IntPtr.Zero, true, false, null);
                if (evt == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "CreateEvent failed.");
                ovPtr = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(NativeOverlapped)));
                ResetEvent(evt);
                var ov = new NativeOverlapped {
                    Offset = (uint)(offset & 0xffffffffL),
                    OffsetHigh = (uint)((offset >> 32) & 0xffffffffL),
                    EventHandle = evt
                };
                Marshal.StructureToPtr(ov, ovPtr, false);
                int got;
                bool immediate = ReadFile(src, buffer, length, out got, ovPtr);
                if (!immediate)
                {
                    int err = Marshal.GetLastWin32Error();
                    if (err != ERROR_IO_PENDING)
                    {
                        result.Status = "ReadError"; result.Win32Error = err; result.Message = new Win32Exception(err).Message; return result;
                    }
                    pending = true;
                    uint wait = WaitForSingleObject(evt, (uint)timeoutMs);
                    if (wait == WAIT_TIMEOUT)
                    {
                        CancelIoEx(src, ovPtr);
                        uint cancelWait = WaitForSingleObject(evt, (uint)cancelWaitMs);
                        if (cancelWait == WAIT_TIMEOUT)
                        {
                            // The kernel may still reference these allocations. Leak them intentionally for
                            // process lifetime rather than freeing memory still owned by an outstanding I/O.
                            result.Status = "FatalTimeout"; result.Win32Error = 1460;
                            result.Message = "Source read did not complete or cancel within timeout.";
                            buffer = IntPtr.Zero; evt = IntPtr.Zero; ovPtr = IntPtr.Zero; pending = false;
                            return result;
                        }
                        int cancelled;
                        GetOverlappedResult(src, ovPtr, out cancelled, false);
                        pending = false;
                        result.Status = "Timeout"; result.Win32Error = 1460;
                        result.Message = "Source read exceeded timeout and was cancelled.";
                        return result;
                    }
                    if (wait != WAIT_OBJECT_0)
                    {
                        int ew = Marshal.GetLastWin32Error(); result.Status = "ReadError"; result.Win32Error = ew; result.Message = new Win32Exception(ew).Message; return result;
                    }
                    if (!GetOverlappedResult(src, ovPtr, out got, false))
                    {
                        int er = Marshal.GetLastWin32Error(); pending = false; result.Status = "ReadError"; result.Win32Error = er; result.Message = new Win32Exception(er).Message; return result;
                    }
                    pending = false;
                }
                if (got > 0)
                {
                    var data = new byte[got];
                    Marshal.Copy(buffer, data, 0, got);
                    result.Data = data; result.BytesRead = got;
                    result.Status = got == length ? "Good" : "Partial";
                }
                else { result.Status = "Eof"; }
                return result;
            }
            catch (Exception ex)
            {
                result.Status = "Error"; result.Message = ex.Message; return result;
            }
            finally
            {
                sw.Stop(); result.DurationMs = sw.ElapsedMilliseconds;
                if (src != null) src.Dispose();
                if (!pending)
                {
                    if (ovPtr != IntPtr.Zero) Marshal.FreeHGlobal(ovPtr);
                    if (evt != IntPtr.Zero) CloseHandle(evt);
                    if (buffer != IntPtr.Zero) VirtualFree(buffer, UIntPtr.Zero, MEM_RELEASE);
                }
            }
        }
    }
}
'@

if (-not ('AdaptiveDiskRecoveryNativeV080.FileRangeReader' -as [type])) {
    Add-Type -TypeDefinition $recoveryNativeSource -Language CSharp
}

$fileIdNativeSource = @'
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace AdaptiveDiskFileIdNativeV090
{
    public sealed class FileExtentInfo
    {
        public long StartVcn { get; set; }
        public long NextVcn { get; set; }
        public long Lcn { get; set; }
        public bool IsSparse { get { return Lcn < 0; } }
    }

    public sealed class TimedRangeReadResult
    {
        public string Status { get; set; }
        public byte[] Data { get; set; }
        public int BytesRead { get; set; }
        public long FileOffset { get; set; }
        public int RequestedLength { get; set; }
        public long DurationMs { get; set; }
        public int Win32Error { get; set; }
        public string Message { get; set; }
    }

    public static class NtfsFileIdTools
    {
        private const uint GENERIC_READ = 0x80000000;
        private const uint FILE_SHARE_READ = 0x00000001;
        private const uint FILE_SHARE_WRITE = 0x00000002;
        private const uint FILE_SHARE_DELETE = 0x00000004;
        private const uint OPEN_EXISTING = 3;
        private const uint FILE_ATTRIBUTE_NORMAL = 0x00000080;
        private const uint FILE_FLAG_BACKUP_SEMANTICS = 0x02000000;
        private const uint FILE_FLAG_OVERLAPPED = 0x40000000;
        private const uint FSCTL_GET_RETRIEVAL_POINTERS = 0x00090073;
        private const int ERROR_MORE_DATA = 234;
        private const int ERROR_HANDLE_EOF = 38;
        private const int ERROR_IO_PENDING = 997;
        private const uint WAIT_OBJECT_0 = 0;
        private const uint WAIT_TIMEOUT = 258;
        private const uint PAGE_READWRITE = 0x04;
        private const uint MEM_COMMIT = 0x1000;
        private const uint MEM_RESERVE = 0x2000;
        private const uint MEM_RELEASE = 0x8000;

        [StructLayout(LayoutKind.Explicit, Size = 24)]
        private struct FileIdDescriptor
        {
            [FieldOffset(0)] public uint Size;
            [FieldOffset(4)] public int Type;
            [FieldOffset(8)] public long FileId;
            [FieldOffset(16)] public long Padding;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct StartingVcnInput { public long StartingVcn; }
        [StructLayout(LayoutKind.Sequential)]
        private struct RetrievalHeader { public uint ExtentCount; public long StartingVcn; }
        [StructLayout(LayoutKind.Sequential)]
        private struct RetrievalExtent { public long NextVcn; public long Lcn; }
        [StructLayout(LayoutKind.Sequential)]
        private struct NativeOverlapped
        {
            public IntPtr Internal;
            public IntPtr InternalHigh;
            public uint Offset;
            public uint OffsetHigh;
            public IntPtr EventHandle;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern SafeFileHandle OpenFileById(SafeFileHandle volume, ref FileIdDescriptor fileId, uint access, uint share, IntPtr security, uint flags);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool DeviceIoControl(SafeFileHandle device, uint code, ref StartingVcnInput input, int inputSize, IntPtr output, int outputSize, out int returned, IntPtr overlapped);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetFileSizeEx(SafeFileHandle file, out long size);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool ReadFile(SafeFileHandle file, IntPtr buffer, int bytesToRead, out int bytesRead, IntPtr overlapped);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr CreateEvent(IntPtr attrs, bool manualReset, bool initialState, string name);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool ResetEvent(IntPtr handle);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetOverlappedResult(SafeFileHandle file, IntPtr overlapped, out int transferred, bool wait);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CancelIoEx(SafeFileHandle file, IntPtr overlapped);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr handle);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr VirtualAlloc(IntPtr address, UIntPtr size, uint allocationType, uint protect);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool VirtualFree(IntPtr address, UIntPtr size, uint freeType);

        private static SafeFileHandle OpenVolume(string driveLetter)
        {
            if (String.IsNullOrWhiteSpace(driveLetter)) throw new ArgumentException("Drive letter is required.");
            char letter = Char.ToUpperInvariant(driveLetter.Trim()[0]);
            string volumePath = @"\\.\" + letter + ":";
            var volume = CreateFile(volumePath, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                IntPtr.Zero, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, IntPtr.Zero);
            if (volume.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot open NTFS volume: " + volumePath);
            return volume;
        }

        private static SafeFileHandle OpenById(SafeFileHandle volume, ulong frn, uint flags)
        {
            var id = new FileIdDescriptor { Size = 24U, Type = 0, FileId = unchecked((long)frn), Padding = 0L };
            var file = OpenFileById(volume, ref id, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, IntPtr.Zero, flags);
            if (file.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "OpenFileById failed for FRN " + frn.ToString());
            return file;
        }

        public static long GetFileSizeById(string driveLetter, ulong frn)
        {
            using (var volume = OpenVolume(driveLetter))
            using (var file = OpenById(volume, frn, FILE_FLAG_BACKUP_SEMANTICS))
            {
                long size;
                if (!GetFileSizeEx(file, out size)) throw new Win32Exception(Marshal.GetLastWin32Error(), "GetFileSizeEx failed for FRN " + frn.ToString());
                return size;
            }
        }

        public static FileExtentInfo[] GetExtentsById(string driveLetter, ulong frn)
        {
            var all = new List<FileExtentInfo>();
            using (var volume = OpenVolume(driveLetter))
            using (var file = OpenById(volume, frn, FILE_FLAG_BACKUP_SEMANTICS))
            {
                long startVcn = 0;
                const int outSize = 1024 * 1024;
                IntPtr outBuf = Marshal.AllocHGlobal(outSize);
                try
                {
                    while (true)
                    {
                        var input = new StartingVcnInput { StartingVcn = startVcn };
                        int returned;
                        bool ok = DeviceIoControl(file, FSCTL_GET_RETRIEVAL_POINTERS, ref input, Marshal.SizeOf(typeof(StartingVcnInput)), outBuf, outSize, out returned, IntPtr.Zero);
                        int err = ok ? 0 : Marshal.GetLastWin32Error();
                        if (!ok && err == ERROR_HANDLE_EOF) break;
                        if (!ok && err != ERROR_MORE_DATA) throw new Win32Exception(err, "FSCTL_GET_RETRIEVAL_POINTERS failed for FRN " + frn.ToString());
                        if (returned < Marshal.SizeOf(typeof(RetrievalHeader))) break;
                        var header = (RetrievalHeader)Marshal.PtrToStructure(outBuf, typeof(RetrievalHeader));
                        long currentVcn = header.StartingVcn;
                        int extentOffset = Marshal.SizeOf(typeof(RetrievalHeader));
                        int extentSize = Marshal.SizeOf(typeof(RetrievalExtent));
                        long lastNext = currentVcn;
                        for (uint i = 0; i < header.ExtentCount; i++)
                        {
                            IntPtr ptr = new IntPtr(outBuf.ToInt64() + extentOffset + ((long)i * extentSize));
                            var e = (RetrievalExtent)Marshal.PtrToStructure(ptr, typeof(RetrievalExtent));
                            all.Add(new FileExtentInfo { StartVcn = currentVcn, NextVcn = e.NextVcn, Lcn = e.Lcn });
                            currentVcn = e.NextVcn;
                            lastNext = e.NextVcn;
                        }
                        if (ok || header.ExtentCount == 0 || lastNext <= startVcn) break;
                        startVcn = lastNext;
                    }
                }
                finally { Marshal.FreeHGlobal(outBuf); }
            }
            return all.ToArray();
        }

        public static TimedRangeReadResult ReadRangeByIdTimed(string driveLetter, ulong frn, long offset, int length, int timeoutMs, int cancelWaitMs)
        {
            var result = new TimedRangeReadResult { Status = "Error", Data = new byte[0], FileOffset = offset, RequestedLength = length, Message = "" };
            var sw = Stopwatch.StartNew();
            SafeFileHandle volume = null;
            SafeFileHandle file = null;
            IntPtr buffer = IntPtr.Zero;
            IntPtr evt = IntPtr.Zero;
            IntPtr ovPtr = IntPtr.Zero;
            bool pending = false;
            try
            {
                if (offset < 0) throw new ArgumentOutOfRangeException("offset");
                if (length <= 0) { result.Status = "Good"; return result; }
                volume = OpenVolume(driveLetter);
                file = OpenById(volume, frn, FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OVERLAPPED);
                buffer = VirtualAlloc(IntPtr.Zero, (UIntPtr)(ulong)length, MEM_COMMIT | MEM_RESERVE, PAGE_READWRITE);
                if (buffer == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "VirtualAlloc failed.");
                evt = CreateEvent(IntPtr.Zero, true, false, null);
                if (evt == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "CreateEvent failed.");
                ovPtr = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(NativeOverlapped)));
                ResetEvent(evt);
                var ov = new NativeOverlapped { Offset = (uint)(offset & 0xffffffffL), OffsetHigh = (uint)((offset >> 32) & 0xffffffffL), EventHandle = evt };
                Marshal.StructureToPtr(ov, ovPtr, false);
                int got;
                bool immediate = ReadFile(file, buffer, length, out got, ovPtr);
                if (!immediate)
                {
                    int err = Marshal.GetLastWin32Error();
                    if (err != ERROR_IO_PENDING) { result.Status = "ReadError"; result.Win32Error = err; result.Message = new Win32Exception(err).Message; return result; }
                    pending = true;
                    uint wait = WaitForSingleObject(evt, (uint)timeoutMs);
                    if (wait == WAIT_TIMEOUT)
                    {
                        CancelIoEx(file, ovPtr);
                        uint cancelWait = WaitForSingleObject(evt, (uint)cancelWaitMs);
                        if (cancelWait == WAIT_TIMEOUT)
                        {
                            result.Status = "FatalTimeout"; result.Win32Error = 1460; result.Message = "Source read did not complete or cancel within timeout.";
                            buffer = IntPtr.Zero; evt = IntPtr.Zero; ovPtr = IntPtr.Zero; pending = false; return result;
                        }
                        int cancelled; GetOverlappedResult(file, ovPtr, out cancelled, false); pending = false;
                        result.Status = "Timeout"; result.Win32Error = 1460; result.Message = "Source read exceeded timeout and was cancelled."; return result;
                    }
                    if (wait != WAIT_OBJECT_0) { int ew = Marshal.GetLastWin32Error(); result.Status = "ReadError"; result.Win32Error = ew; result.Message = new Win32Exception(ew).Message; return result; }
                    if (!GetOverlappedResult(file, ovPtr, out got, false)) { int er = Marshal.GetLastWin32Error(); pending = false; result.Status = "ReadError"; result.Win32Error = er; result.Message = new Win32Exception(er).Message; return result; }
                    pending = false;
                }
                if (got > 0)
                {
                    var data = new byte[got]; Marshal.Copy(buffer, data, 0, got); result.Data = data; result.BytesRead = got; result.Status = got == length ? "Good" : "Partial";
                }
                else result.Status = "Eof";
                return result;
            }
            catch (Exception ex) { result.Status = "Error"; result.Message = ex.Message; return result; }
            finally
            {
                sw.Stop(); result.DurationMs = sw.ElapsedMilliseconds;
                if (file != null) file.Dispose(); if (volume != null) volume.Dispose();
                if (!pending)
                {
                    if (ovPtr != IntPtr.Zero) Marshal.FreeHGlobal(ovPtr);
                    if (evt != IntPtr.Zero) CloseHandle(evt);
                    if (buffer != IntPtr.Zero) VirtualFree(buffer, UIntPtr.Zero, MEM_RELEASE);
                }
            }
        }
    }
}
'@

if (-not ('AdaptiveDiskFileIdNativeV090.NtfsFileIdTools' -as [type])) {
    Add-Type -TypeDefinition $fileIdNativeSource -Language CSharp
}


function Align-Down {
    param([int64]$Value, [int64]$Alignment)
    if ($Alignment -le 0) { throw 'Alignment must be positive.' }
    return $Value - ($Value % $Alignment)
}

function Align-Up {
    param([int64]$Value, [int64]$Alignment)
    if ($Alignment -le 0) { throw 'Alignment must be positive.' }
    $r = $Value % $Alignment
    if ($r -eq 0) { return $Value }
    return $Value + ($Alignment - $r)
}

function Format-Bytes {
    param([int64]$Bytes)
    if ($Bytes -ge 1TB) { return ('{0:N2} TiB' -f ($Bytes / 1TB)) }
    if ($Bytes -ge 1GB) { return ('{0:N2} GiB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N2} MiB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N2} KiB' -f ($Bytes / 1KB)) }
    return "$Bytes bytes"
}

function Resolve-LocalFilePath {
    param([Parameter(Mandatory = $true)][string]$Path)
    try { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path) }
    catch { throw "Path must resolve to the local file system: $Path. $($_.Exception.Message)" }
}

function Get-MapCheckpointPaths {
    param([Parameter(Mandatory = $true)][string]$FullPath)
    $result=[System.Collections.Generic.List[string]]::new()
    if([IO.File]::Exists($FullPath)){$result.Add($FullPath)}
    [string]$fixed=$FullPath+'.checkpoint'
    if([IO.File]::Exists($fixed)){$result.Add($fixed)}
    try{
        $dir=[IO.Path]::GetDirectoryName($FullPath)
        $name=[IO.Path]::GetFileName($FullPath)+'.checkpoint.*'
        foreach($f in [IO.Directory]::GetFiles($dir,$name)){if(-not $result.Contains($f)){$result.Add($f)}}
    }catch{}
    return $result.ToArray()
}

function Save-MapFile {
    param([Parameter(Mandatory = $true)]$State,[Parameter(Mandatory = $true)][string]$Path)
    $fullPath = Resolve-LocalFilePath -Path $Path
    $directory = [IO.Path]::GetDirectoryName($fullPath)
    if (-not [IO.Directory]::Exists($directory)) { [void][IO.Directory]::CreateDirectory($directory) }
    $State.UpdatedUtc = [DateTime]::UtcNow.ToString('o')
    $json = $State | ConvertTo-Json -Depth 16
    $temporary = "$fullPath.tmp.$PID.$([Guid]::NewGuid().ToString('N'))"
    $encoding = [System.Text.UTF8Encoding]::new($false)
    [bool]$mainSaved=$false
    try {
        [IO.File]::WriteAllText($temporary, $json, $encoding)
        if ([IO.File]::Exists($fullPath)) {
            for([int]$attempt=0;$attempt -lt 5 -and -not $mainSaved;$attempt++){
                try {
                    [IO.File]::Replace($temporary, $fullPath, $null)
                    $mainSaved=$true
                }
                catch {
                    try {
                        [IO.File]::Copy($temporary, $fullPath, $true)
                        [IO.File]::Delete($temporary)
                        $mainSaved=$true
                    }
                    catch {
                        if($attempt -lt 4){Start-Sleep -Milliseconds (75*($attempt+1))}
                    }
                }
            }
        }
        else {
            try{[IO.File]::Move($temporary, $fullPath);$mainSaved=$true}catch{}
        }

        if(-not $mainSaved){
            # A mapped/open primary map must never abort a disk scan. Preserve the newest
            # checkpoint beside it and let Load-MapFile choose the newest valid state.
            [string]$checkpoint=$fullPath+'.checkpoint'
            [bool]$checkpointSaved=$false
            if([IO.File]::Exists($checkpoint)){
                try{[IO.File]::Replace($temporary,$checkpoint,$null);$checkpointSaved=$true}catch{
                    try{[IO.File]::Copy($temporary,$checkpoint,$true);[IO.File]::Delete($temporary);$checkpointSaved=$true}catch{}
                }
            }else{
                try{[IO.File]::Move($temporary,$checkpoint);$checkpointSaved=$true}catch{}
            }
            if(-not $checkpointSaved){
                [string]$unique=$fullPath+'.checkpoint.'+[DateTime]::UtcNow.Ticks.ToString()
                [IO.File]::Move($temporary,$unique)
                $checkpointSaved=$true
            }
            if(-not $script:MapCheckpointWarningShown){
                Write-Warning "Primary map file is temporarily locked/mapped. Recovery state is being preserved in a checkpoint sidecar and scanning will continue: $fullPath"
                $script:MapCheckpointWarningShown=$true
            }
        }else{
            # Once the primary is writable again it is authoritative; stale sidecars can go.
            foreach($cp in @(Get-MapCheckpointPaths -FullPath $fullPath | Where-Object {$_ -ne $fullPath})){
                try{[IO.File]::Delete($cp)}catch{}
            }
            $script:MapCheckpointWarningShown=$false
        }
    }
    finally { if ([IO.File]::Exists($temporary)) { try{[IO.File]::Delete($temporary)}catch{} } }
}

function Load-MapFile {
    param([Parameter(Mandatory = $true)][string]$Path)
    $fullPath = Resolve-LocalFilePath -Path $Path
    $best=$null
    [DateTime]$bestTime=[DateTime]::MinValue
    foreach($candidate in @(Get-MapCheckpointPaths -FullPath $fullPath)){
        try{
            $text=[IO.File]::ReadAllText($candidate,[Text.Encoding]::UTF8)
            $obj=$text|ConvertFrom-Json
            [DateTime]$stamp=[IO.File]::GetLastWriteTimeUtc($candidate)
            if($null -ne $obj.PSObject.Properties['UpdatedUtc'] -and -not [string]::IsNullOrWhiteSpace([string]$obj.UpdatedUtc)){
                [DateTime]$parsed=[DateTime]::MinValue
                if([DateTime]::TryParse([string]$obj.UpdatedUtc,[ref]$parsed)){$stamp=$parsed.ToUniversalTime()}
            }
            if($null -eq $best -or $stamp -gt $bestTime){$best=$obj;$bestTime=$stamp}
        }catch{}
    }
    if($null -eq $best){throw "Map file not found or no valid map/checkpoint could be read: $Path"}
    return $best
}

function Get-RawReadClassification {
    param([Parameter(Mandatory=$true)][string]$NativeStatus)
    return [pscustomobject]@{Status=$NativeStatus;IsBad=($NativeStatus -ne 'Good')}
}

function Test-RawBlock {
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][int64]$Offset,
        [Parameter(Mandatory = $true)][int]$Length,
        [Parameter(Mandatory = $true)][int]$Timeout,
        [Parameter(Mandatory = $true)][int]$CancelWait,
        [Parameter(Mandatory = $true)][int64]$DiskSize,
        [Parameter(Mandatory = $true)][int]$SectorSize
    )
    $alignedOffset = Align-Down -Value $Offset -Alignment $SectorSize
    if ($alignedOffset -ge $DiskSize) { return $null }
    $remaining = $DiskSize - $alignedOffset
    $actualLength = [int64][Math]::Min([int64]$Length, $remaining)
    $actualLength = Align-Down -Value $actualLength -Alignment $SectorSize
    if ($actualLength -lt $SectorSize) { return $null }
    $native = $Session.ReadAt($alignedOffset, [int]$actualLength, $Timeout, $CancelWait)
    $classification=Get-RawReadClassification -NativeStatus ([string]$native.Status)
    [string]$status=[string]$classification.Status
    [bool]$isBad=[bool]$classification.IsBad
    return [pscustomobject]@{
        OffsetBytes=[int64]$native.OffsetBytes; LengthBytes=[int64]$actualLength; Status=$status;
        DurationMs=[int64]$native.DurationMs; Win32Error=[int]$native.Win32Error;
        Message=[string]$native.Message; IsBad=[bool]$isBad; SessionRecovered=[bool]$native.SessionRecovered
    }
}

function Add-Evidence {
    param([Parameter(Mandatory = $true)]$State,[Parameter(Mandatory = $true)]$Probe)
    $State.Evidence = @($State.Evidence) + [pscustomobject]@{
        OffsetBytes=[int64]$Probe.OffsetBytes; LengthBytes=[int64]$Probe.LengthBytes;
        Status=[string]$Probe.Status; DurationMs=[int64]$Probe.DurationMs;
        Win32Error=[int]$Probe.Win32Error; Message=[string]$Probe.Message;
        SessionRecovered=[bool]$Probe.SessionRecovered; TimestampUtc=[DateTime]::UtcNow.ToString('o')
    }
}

function New-ProbeCache {
    param([Parameter(Mandatory = $true)]$State)
    $cache = @{}
    foreach ($p in @($State.Probes)) { $cache[[string][int64]$p.OffsetBytes] = $p }
    return $cache
}

function Get-RecoveryAnchorOffsets {
    param([Parameter(Mandatory = $true)]$State,[int64]$AvoidOffset)
    $goods=@($State.Probes | Where-Object { [string]$_.Class -eq 'GOOD' })
    if($goods.Count -eq 0){ return @() }
    # Prefer anchors far from the failing LBA so the readiness check cannot accidentally
    # sit on the edge of the same damaged island. These are already verified GOOD probes.
    $ordered=@($goods | Sort-Object @{Expression={ [Math]::Abs([double][int64]$_.OffsetBytes-[double]$AvoidOffset) };Descending=$true})
    $out=[System.Collections.Generic.List[Int64]]::new()
    foreach($g in $ordered){
        [int64]$o=[int64]$g.OffsetBytes
        if(-not $out.Contains($o)){$out.Add($o)}
        if($out.Count -ge 3){break}
    }
    return $out.ToArray()
}

function Wait-DiskReadyAfterFatal {
    param(
        [Parameter(Mandatory = $true)]$Session,[Parameter(Mandatory = $true)]$State,
        [Parameter(Mandatory = $true)][int64]$AvoidOffset,[Parameter(Mandatory = $true)][int]$Length,
        [Parameter(Mandatory = $true)][int]$Timeout,[Parameter(Mandatory = $true)][int]$CancelWait,[Parameter(Mandatory = $true)][int64]$DiskSize,
        [Parameter(Mandatory = $true)][int]$SectorSize
    )
    if(-not $script:NeedsRecovery){ return }
    $anchors=@(Get-RecoveryAnchorOffsets -State $State -AvoidOffset $AvoidOffset)
    if($anchors.Count -eq 0){
        # No verified GOOD anchor exists yet. Do not manufacture BAD evidence while the
        # device may still be busy; give the drive a quiet second before the next probe.
        Start-Sleep -Milliseconds 1000
        $script:NeedsRecovery=$false
        return
    }
    [int]$attempt=0
    [int]$readyTimeout=[Math]::Min([int]$Timeout,[int]300)
    [int]$readyCancel=[Math]::Min([int]$CancelWait,[int]300)
    while($true){
        $attempt++
        # Quiet time is intentional: issuing more I/O immediately after an uncancelled
        # HDD command can make every following LBA look bad merely because the device is busy.
        [int]$quiet=[Math]::Min([int]4000,[int](500*[Math]::Pow(2,[Math]::Min(3,$attempt-1))))
        Start-Sleep -Milliseconds $quiet
        [int64]$anchor=[int64]$anchors[($attempt-1)%$anchors.Count]
        $ready=Test-RawBlock -Session $Session -Offset $anchor -Length $Length -Timeout $readyTimeout -CancelWait $readyCancel -DiskSize $DiskSize -SectorSize $SectorSize
        if($null -ne $ready -and -not $ready.IsBad){
            if($null -ne $script:EtaRunWatch){$script:EtaLastOutputSeconds=$script:EtaRunWatch.Elapsed.TotalSeconds}
            Write-Host (("O  {0}  recovery anchor ready after fatal | {1}" -f (Format-Bytes $anchor),(Get-ScanProgressText))) -ForegroundColor DarkGreen
            $script:NeedsRecovery=$false
            $script:LastFatalOffset=[int64]-1
            return
        }
        $status=if($null -eq $ready){'NoResult'}else{[string]$ready.Status}
        $ms=if($null -eq $ready){0}else{[int64]$ready.DurationMs}
        if($null -ne $script:EtaRunWatch){$script:EtaLastOutputSeconds=$script:EtaRunWatch.Elapsed.TotalSeconds}
        Write-Host ((".  storage still busy; known-GOOD anchor {0} -> {1} {2} ms; no LBA classified | {3}" -f (Format-Bytes $anchor),$status,$ms,(Get-ScanProgressText))) -ForegroundColor DarkYellow
    }
}

function Invoke-GoodProbe {
    param(
        [Parameter(Mandatory = $true)]$Session,[Parameter(Mandatory = $true)]$State,
        [Parameter(Mandatory = $true)]$Cache,[Parameter(Mandatory = $true)][int64]$Offset,
        [Parameter(Mandatory = $true)][int]$Length,[Parameter(Mandatory = $true)][int]$Timeout,
        [Parameter(Mandatory = $true)][int]$CancelWait,[Parameter(Mandatory = $true)][int64]$DiskSize,
        [Parameter(Mandatory = $true)][int]$SectorSize,[string]$Reason='Discovery'
    )
    $offset = Align-Down -Value $Offset -Alignment $SectorSize
    $key = [string]$offset
    if ($Cache.ContainsKey($key)) {
        $r = $Cache[$key]
        [int]$cachedWin32 = 0
        [string]$cachedMessage = ''
        [bool]$cachedRecovered = $true
        [string]$cachedReason = ''
        [int64]$cachedCycleMs = if($null -ne $r.PSObject.Properties['CycleMs']){[int64]$r.CycleMs}else{[int64]$r.DurationMs}
        if ($null -ne $r.PSObject.Properties['Win32Error']) { $cachedWin32 = [int]$r.Win32Error }
        if ($null -ne $r.PSObject.Properties['Message']) { $cachedMessage = [string]$r.Message }
        if ($null -ne $r.PSObject.Properties['SessionRecovered']) { $cachedRecovered = [bool]$r.SessionRecovered }
        if ($null -ne $r.PSObject.Properties['Reason']) { $cachedReason = [string]$r.Reason }
        return [pscustomobject]@{OffsetBytes=[int64]$r.OffsetBytes;LengthBytes=[int64]$r.LengthBytes;Status=[string]$r.Status;DurationMs=[int64]$r.DurationMs;CycleMs=$cachedCycleMs;Win32Error=$cachedWin32;Message=$cachedMessage;IsBad=([string]$r.Class -eq 'BAD');SessionRecovered=$cachedRecovered;Reason=$cachedReason}
    }
    if($script:TimeoutProfile -eq 'Auto' -and $null -ne $script:AutoTimeoutRuntime){
        $Timeout=[int]$script:TimeoutMs
        $CancelWait=[int]$script:CancelWaitMs
    }
    if($script:NeedsRecovery){
        Wait-DiskReadyAfterFatal -Session $Session -State $State -AvoidOffset $offset -Length $Length -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    }

    # CycleMs is the user-visible wait for one AdaptiveDisk probe cycle: start the read,
    # process its result, and record it so the next point can begin.
    $cycleWatch=[Diagnostics.Stopwatch]::StartNew()
    $probe = Test-RawBlock -Session $Session -Offset $offset -Length $Length -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    if ($null -eq $probe) { $cycleWatch.Stop(); return $null }
    if($probe.Status -eq 'FatalTimeout'){
        $script:NeedsRecovery=$true
        $script:LastFatalOffset=[int64]$probe.OffsetBytes
    }
    $State.Statistics.SamplesTested = [int64]$State.Statistics.SamplesTested + 1
    if ($probe.IsBad) {
        $State.Statistics.BadSamples = [int64]$State.Statistics.BadSamples + 1
        switch ($probe.Status) {
            'Timeout' { $State.Statistics.TimeoutSamples++ }
            'FatalTimeout' { $State.Statistics.TimeoutSamples++; $State.Statistics.FatalTimeoutSamples++ }
            default { $State.Statistics.ErrorSamples++ }
        }
        Add-Evidence -State $State -Probe $probe
    } else {
        $State.Statistics.GoodSamples = [int64]$State.Statistics.GoodSamples + 1
    }
    $rec=[pscustomobject]@{OffsetBytes=[int64]$probe.OffsetBytes;LengthBytes=[int64]$probe.LengthBytes;Class=$(if($probe.IsBad){'BAD'}else{'GOOD'});Status=[string]$probe.Status;DurationMs=[int64]$probe.DurationMs;CycleMs=[int64]0;Win32Error=[int]$probe.Win32Error;Message=[string]$probe.Message;SessionRecovered=[bool]$probe.SessionRecovered;Reason=$Reason}
    $State.Probes=@($State.Probes)+$rec
    $Cache[$key]=$rec
    $cycleWatch.Stop()
    [int64]$cycleMs=[Math]::Max([int64]1,[int64]$cycleWatch.ElapsedMilliseconds)
    $rec.CycleMs=$cycleMs
    $probe | Add-Member -NotePropertyName CycleMs -NotePropertyValue $cycleMs -Force
    if(-not $probe.IsBad){[void](Update-AutoTimeoutBenchmark -State $State -CycleMs $cycleMs -Reason $Reason)}
    if ($probe.Status -eq 'FatalTimeout' -and -not $probe.SessionRecovered) {
        throw "Raw disk handle could not recover after timeout at $offset"
    }
    return $probe
}

function Get-DyadicOffsets {
    param([int64]$Left,[int64]$Right,[int]$Depth,[int64]$Alignment)
    $list = [System.Collections.Generic.List[Int64]]::new()
    function Add-Mids([int64]$L,[int64]$R,[int]$D) {
        if ($D -le 0 -or ($R-$L) -le $Alignment) { return }
        [int64]$m=Align-Down -Value ($L+[int64](($R-$L)/2)) -Alignment $Alignment
        if ($m -le $L -or $m -ge $R) { return }
        $list.Add($m)
        Add-Mids $L $m ($D-1)
        Add-Mids $m $R ($D-1)
    }
    Add-Mids $Left $Right $Depth
    return $list.ToArray()
}

function Get-DyadicLevelOffsets {
    param([int64]$Left,[int64]$Right,[int]$Level,[int64]$Alignment)
    $list = [System.Collections.Generic.List[Int64]]::new()
    function Add-Level([int64]$L,[int64]$R,[int]$D) {
        if ($D -le 0 -or ($R-$L) -le $Alignment) { return }
        [int64]$m=Align-Down -Value ($L+[int64](($R-$L)/2)) -Alignment $Alignment
        if ($m -le $L -or $m -ge $R) { return }
        if ($D -eq 1) { $list.Add($m); return }
        Add-Level $L $m ($D-1)
        Add-Level $m $R ($D-1)
    }
    Add-Level $Left $Right $Level
    return $list.ToArray()
}

function Get-PassOffsets {
    param([int]$Depth,[int]$StartDepth,[int64]$Last,[int64]$Sector)
    if($Depth -eq $StartDepth){
        $first=[System.Collections.Generic.List[Int64]]::new()
        $first.Add([int64]0)
        if($Last -gt 0){$first.Add([int64]$Last)}
        foreach($o in @(Get-DyadicOffsets -Left 0 -Right $Last -Depth $StartDepth -Alignment $Sector)){
            [int64]$v=[int64]$o
            if(-not $first.Contains($v)){$first.Add($v)}
        }
        return $first.ToArray()
    }
    return @(Get-DyadicLevelOffsets -Left 0 -Right $Last -Level $Depth -Alignment $Sector)
}

function Test-PassResolved {
    param($Offsets,[Parameter(Mandatory=$true)]$Cache,$BadRanges)
    foreach($raw in @($Offsets)){
        [int64]$o=[int64]$raw
        if($Cache.ContainsKey([string]$o)){continue}
        if(Test-InRanges -Offset $o -Ranges $BadRanges){continue}
        return $false
    }
    return $true
}

function Get-ResolvedDepthFromMap {
    param(
        [Parameter(Mandatory=$true)]$Cache,$BadRanges,
        [int]$StartDepth,[int]$MaxDepth,[int64]$Last,[int64]$Sector
    )
    [int]$highest=0
    for($d=$StartDepth;$d -le $MaxDepth;$d++){
        $offsets=@(Get-PassOffsets -Depth $d -StartDepth $StartDepth -Last $Last -Sector $Sector)
        if(Test-PassResolved -Offsets $offsets -Cache $Cache -BadRanges $BadRanges){$highest=$d}else{break}
    }
    return $highest
}

function Ensure-ProgressState {
    param([Parameter(Mandatory=$true)]$State)
    if($null -eq $State.PSObject.Properties['Progress']){
        $State | Add-Member -NotePropertyName Progress -NotePropertyValue ([pscustomobject]@{LastCompletedDepth=[int]0;TargetDepth=[int]0})
    }
    if($null -eq $State.Progress.PSObject.Properties['LastCompletedDepth']){
        $State.Progress | Add-Member -NotePropertyName LastCompletedDepth -NotePropertyValue ([int]0)
    }
    if($null -eq $State.Progress.PSObject.Properties['TargetDepth']){
        $State.Progress | Add-Member -NotePropertyName TargetDepth -NotePropertyValue ([int]0)
    }
}

function Test-InRanges {
    param([int64]$Offset,$Ranges)
    foreach($r in @($Ranges)) { if ($Offset -ge [int64]$r.StartBytes -and $Offset -lt [int64]$r.EndBytesExclusive) { return $true } }
    return $false
}

function Merge-Ranges {
    param($Ranges)
    $ordered=@($Ranges|Sort-Object StartBytes)
    if($ordered.Count -eq 0){return @()}
    $out=[System.Collections.Generic.List[object]]::new()
    [int64]$s=[int64]$ordered[0].StartBytes; [int64]$e=[int64]$ordered[0].EndBytesExclusive
    for($i=1;$i -lt $ordered.Count;$i++){
        [int64]$ns=[int64]$ordered[$i].StartBytes; [int64]$ne=[int64]$ordered[$i].EndBytesExclusive
        if($ns -le $e){ if($ne -gt $e){$e=$ne} }
        else { $out.Add([pscustomobject]@{StartBytes=$s;EndBytesExclusive=$e}); $s=$ns;$e=$ne }
    }
    $out.Add([pscustomobject]@{StartBytes=$s;EndBytesExclusive=$e})
    return $out.ToArray()
}

function Get-NearestProbe {
    param($State,[int64]$Offset,[string]$Class,[ValidateSet('Left','Right')]$Direction)
    $q=@($State.Probes|Where-Object { [string]$_.Class -eq $Class })
    if($Direction -eq 'Left') { return $q|Where-Object {[int64]$_.OffsetBytes -lt $Offset}|Sort-Object OffsetBytes -Descending|Select-Object -First 1 }
    return $q|Where-Object {[int64]$_.OffsetBytes -gt $Offset}|Sort-Object OffsetBytes|Select-Object -First 1
}

function Refine-Transition {
    param(
        $Session,$State,$Cache,[int64]$GoodOffset,[int64]$BadOffset,[int64]$BoundaryBytes,
        [int]$SampleBytes,[int]$Timeout,[int]$CancelWait,[int64]$DiskSize,[int]$SectorSize
    )
    [int64]$g=$GoodOffset; [int64]$b=$BadOffset
    while([Math]::Abs($b-$g) -gt $BoundaryBytes){
        [int64]$lo=[Math]::Min([int64]$g,[int64]$b); [int64]$hi=[Math]::Max([int64]$g,[int64]$b)
        [int64]$mid=Align-Down -Value ($lo+[int64](($hi-$lo)/2)) -Alignment $SectorSize
        if($mid -le $lo -or $mid -ge $hi){break}
        if(Test-InRanges -Offset $mid -Ranges $State.BadRanges){
            $b=$mid
            continue
        }
        $p=Invoke-GoodProbe -Session $Session -State $State -Cache $Cache -Offset $mid -Length $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize -Reason 'Boundary'
        if($p.IsBad){
            $b=[int64]$p.OffsetBytes
            $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=[int64]$p.OffsetBytes;EndBytesExclusive=[Math]::Min([int64]$DiskSize,[int64]([int64]$p.OffsetBytes+[int64]$SampleBytes))}))
        }else{$g=[int64]$p.OffsetBytes}
    }
    return [pscustomobject]@{GoodOffset=$g;BadOffset=$b}
}

function Find-GoodOutsideBad {
    param(
        $Session,$State,$Cache,[int64]$OriginBad,[ValidateSet('Left','Right')]$Direction,
        [int64]$BoundaryBytes,[int]$SampleBytes,[int]$Timeout,[int]$CancelWait,
        [int64]$DiskSize,[int]$SectorSize
    )
    [int64]$lastBad=$OriginBad
    [int64]$distance=[Math]::Max([int64](64*$script:MiB),[int64]($BoundaryBytes*2))
    [int64]$lastValid=Align-Down -Value ($DiskSize-$SampleBytes) -Alignment $SectorSize

    while($true){
        # Distances are absolute from the ORIGINAL bad probe: 64,128,256,512 MiB,
        # 1,2,4,8... GiB. They are never cumulative from the previous X.
        if($Direction -eq 'Left'){
            if($OriginBad -le 0){ return [pscustomobject]@{Good=$null;Bad=$lastBad;AtEdge=$true} }
            [int64]$candidate=if($distance -ge $OriginBad){[int64]0}else{[int64]($OriginBad-$distance)}
        } else {
            if($OriginBad -ge $lastValid){ return [pscustomobject]@{Good=$null;Bad=$lastBad;AtEdge=$true} }
            [int64]$remaining=[int64]($lastValid-$OriginBad)
            [int64]$candidate=if($distance -ge $remaining){[int64]$lastValid}else{[int64]($OriginBad+$distance)}
        }
        $candidate=Align-Down -Value $candidate -Alignment $SectorSize
        if($candidate -eq $OriginBad){ return [pscustomobject]@{Good=$null;Bad=$lastBad;AtEdge=$true} }

        if(Test-InRanges -Offset $candidate -Ranges $State.BadRanges){
            $lastBad=$candidate
        } else {
            $p=Invoke-GoodProbe -Session $Session -State $State -Cache $Cache -Offset $candidate -Length $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize -Reason ('BadEscape'+$Direction)
            if(-not $p.IsBad){ return [pscustomobject]@{Good=[int64]$p.OffsetBytes;Bad=$lastBad;AtEdge=$false} }
            [int64]$newBad=[int64]$p.OffsetBytes
            [int64]$s=[Math]::Min([int64]$lastBad,[int64]$newBad)
            [int64]$e=[Math]::Min([int64]$DiskSize,[int64]([Math]::Max([int64]$lastBad,[int64]$newBad)+[int64]$SampleBytes))
            $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=$s;EndBytesExclusive=$e}))
            $lastBad=$newBad
            if($null -ne $script:EtaRunWatch){$script:EtaLastOutputSeconds=$script:EtaRunWatch.Elapsed.TotalSeconds}
            Write-Host (("X  {0}  {1}  {2} ms  escaping {3} | {4}" -f (Format-Bytes $newBad),$p.Status,$(if($null -ne $p.PSObject.Properties['CycleMs']){$p.CycleMs}else{$p.DurationMs}),$Direction,(Get-ScanProgressText))) -ForegroundColor DarkRed
        }

        if(($Direction -eq 'Left' -and $candidate -eq 0) -or ($Direction -eq 'Right' -and $candidate -eq $lastValid)){
            return [pscustomobject]@{Good=$null;Bad=$lastBad;AtEdge=$true}
        }
        if($distance -gt [int64]($DiskSize/2)){$distance=$DiskSize}else{$distance=[int64]($distance*2)}
    }
}

function Resolve-BadIsland {
    param($Session,$State,$Cache,[int64]$BadOffset,[int64]$BoundaryBytes,[int]$SampleBytes,[int]$Timeout,[int]$CancelWait,[int64]$DiskSize,[int]$SectorSize)

    $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=$BadOffset;EndBytesExclusive=[Math]::Min([int64]$DiskSize,[int64]($BadOffset+[int64]$SampleBytes))}))

    # Reuse already verified GOOD checkpoints whenever possible. This is both faster and
    # safer than issuing fresh reads while escaping a damaged island.
    $knownLeft=Get-NearestProbe -State $State -Offset $BadOffset -Class GOOD -Direction Left
    $knownRight=Get-NearestProbe -State $State -Offset $BadOffset -Class GOOD -Direction Right

    if($null -ne $knownLeft){
        $left=[pscustomobject]@{Good=[int64]$knownLeft.OffsetBytes;Bad=$BadOffset;AtEdge=$false}
    } else {
        $left=Find-GoodOutsideBad -Session $Session -State $State -Cache $Cache -OriginBad $BadOffset -Direction Left -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    }
    if($null -ne $knownRight){
        $right=[pscustomobject]@{Good=[int64]$knownRight.OffsetBytes;Bad=$BadOffset;AtEdge=$false}
    } else {
        $right=Find-GoodOutsideBad -Session $Session -State $State -Cache $Cache -OriginBad $BadOffset -Direction Right -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    }

    [int64]$badStart=0
    [int64]$badEnd=$DiskSize
    if($null -ne $left.Good){
        $t=Refine-Transition -Session $Session -State $State -Cache $Cache -GoodOffset ([int64]$left.Good) -BadOffset ([int64]$left.Bad) -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
        $badStart=[Math]::Min([int64]$t.BadOffset,[int64]([int64]$t.GoodOffset+[int64]$SampleBytes))
    }
    if($null -ne $right.Good){
        $t=Refine-Transition -Session $Session -State $State -Cache $Cache -GoodOffset ([int64]$right.Good) -BadOffset ([int64]$right.Bad) -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
        $badEnd=[Math]::Max([int64]([int64]$t.BadOffset+[int64]$SampleBytes),[int64]$t.GoodOffset)
    }
    if($badEnd -le $badStart){$badEnd=[Math]::Min([int64]$DiskSize,[int64]($badStart+[int64]$SampleBytes))}
    $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=$badStart;EndBytesExclusive=$badEnd}))
}

function Bridge-BadRuns {
    param($State,[int64]$SampleBytes)
    $ordered=@($State.Probes | Sort-Object OffsetBytes)
    if($ordered.Count -lt 2){ return }
    $extra=[System.Collections.Generic.List[object]]::new()
    for($i=1;$i -lt $ordered.Count;$i++){
        $a=$ordered[$i-1]; $b=$ordered[$i]
        if([string]$a.Class -eq 'BAD' -and [string]$b.Class -eq 'BAD'){
            [int64]$s=[int64]$a.OffsetBytes
            [int64]$e=[Math]::Min([int64]$State.Disk.SizeBytes,[int64]([int64]$b.OffsetBytes+[int64]$SampleBytes))
            if($e -gt $s){ $extra.Add([pscustomobject]@{StartBytes=$s;EndBytesExclusive=$e}) }
        }
    }
    if($extra.Count -gt 0){
        $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+$extra.ToArray()))
    }
}

function Build-GoodRanges {
    param([int64]$DiskSize,$BadRanges)
    $bad=@(Merge-Ranges -Ranges $BadRanges)
    $good=[System.Collections.Generic.List[object]]::new(); [int64]$cursor=0
    foreach($r in $bad){
        [int64]$s=[Math]::Max([int64]0,[int64]$r.StartBytes); [int64]$e=[Math]::Min([int64]$DiskSize,[int64]$r.EndBytesExclusive)
        if($s -gt $cursor){$good.Add([pscustomobject]@{StartBytes=$cursor;EndBytesExclusive=$s})}
        if($e -gt $cursor){$cursor=$e}
    }
    if($cursor -lt $DiskSize){$good.Add([pscustomobject]@{StartBytes=$cursor;EndBytesExclusive=$DiskSize})}
    return $good.ToArray()
}

function Get-RangeBytes { param($Ranges) [int64]$n=0; foreach($r in @($Ranges)){$n += [int64]$r.EndBytesExclusive-[int64]$r.StartBytes}; return $n }

function Get-AsciiMap {
    param([int64]$DiskSize,$BadRanges,[int]$Width,[bool]$Final=$false,$Probes=@())
    $chars=New-Object char[] $Width
    for($i=0;$i -lt $Width;$i++){
        [int64]$s=[int64](($i/[double]$Width)*$DiskSize); [int64]$e=[int64]((($i+1)/[double]$Width)*$DiskSize)
        $isBad=$false; foreach($r in @($BadRanges)){if([int64]$r.StartBytes -lt $e -and [int64]$r.EndBytesExclusive -gt $s){$isBad=$true;break}}
        if($isBad){$chars[$i]='|';continue}
        if($Final){$chars[$i]='O';continue}
        $hasGood=$false; foreach($p in @($Probes)){if([string]$p.Class -eq 'GOOD' -and [int64]$p.OffsetBytes -ge $s -and [int64]$p.OffsetBytes -lt $e){$hasGood=$true;break}}
        $chars[$i]=$(if($hasGood){'O'}else{'.'})
    }
    return -join $chars
}


function Get-TimeoutSpeedProfile {
    param([ValidateSet('VeryFast','Fast','Normal','Slow','VerySlow')][string]$Name='Normal')
    switch($Name){
        'VeryFast' { return [pscustomobject]@{Name='VeryFast';Label='Very Fast';TimeoutMs=500;CancelWaitMs=500;Description='most aggressive'} }
        'Fast'     { return [pscustomobject]@{Name='Fast';Label='Fast';TimeoutMs=750;CancelWaitMs=750;Description='original quick'} }
        'Normal'   { return [pscustomobject]@{Name='Normal';Label='Normal';TimeoutMs=2000;CancelWaitMs=1500;Description='default'} }
        'Slow'     { return [pscustomobject]@{Name='Slow';Label='Slow';TimeoutMs=5000;CancelWaitMs=3000;Description='tolerant'} }
        'VerySlow' { return [pscustomobject]@{Name='VerySlow';Label='Very Slow';TimeoutMs=10000;CancelWaitMs=5000;Description='most tolerant'} }
    }
}

function Set-TimeoutSpeedProfile {
    param([ValidateSet('VeryFast','Fast','Normal','Slow','VerySlow')][string]$Name)
    $p=Get-TimeoutSpeedProfile -Name $Name
    $script:TimeoutProfile=[string]$p.Name
    $script:TimeoutMs=[int]$p.TimeoutMs
    $script:CancelWaitMs=[int]$p.CancelWaitMs
    $script:AutoTimeoutCalibration=$null
    $script:AutoTimeoutRuntime=$null
    $script:AutoTimeoutTimer=$null
    return $p
}

function Start-AutoTimeoutBenchmark {
    [int]$bootstrapTimeout=10000
    $cal=[pscustomobject]@{
        Mode='Inline3MinuteCycleV1';Locked=$false;BootstrapTimeoutMs=$bootstrapTimeout;
        BenchmarkSeconds=180;SuccessfulSamples=0;MaxGoodCycleMs=[double]0;
        MarginPercent=50;MinimumTimeoutMs=500;TimeoutMs=$bootstrapTimeout;
        LockedUtc=$null
    }
    $script:TimeoutProfile='Auto'
    $script:TimeoutMs=$bootstrapTimeout
    $script:AutoTimeoutCalibration=$cal
    $script:AutoTimeoutRuntime=$cal
    $script:AutoTimeoutTimer=$null
    return $cal
}

function Get-AutoTimeoutDerivedValues {
    param([Parameter(Mandatory=$true)][double]$MaxGoodCycleMs)
    if($MaxGoodCycleMs -le 0){throw 'Auto timeout requires a positive successful GOOD probe-cycle duration.'}
    [int]$derived=[Math]::Max(500,[int][Math]::Ceiling($MaxGoodCycleMs*1.50))
    return [pscustomobject]@{MaxGoodCycleMs=$MaxGoodCycleMs;TimeoutMs=$derived}
}

function Update-AutoTimeoutBenchmark {
    param(
        [Parameter(Mandatory=$true)]$State,
        [Parameter(Mandatory=$true)][int64]$CycleMs,
        [Parameter(Mandatory=$true)][string]$Reason
    )
    if($script:TimeoutProfile -ne 'Auto' -or $null -eq $script:AutoTimeoutRuntime){return $false}
    $cal=$script:AutoTimeoutRuntime
    if($null -eq $cal.PSObject.Properties['Mode'] -or [string]$cal.Mode -ne 'Inline3MinuteCycleV1'){return $false}
    if($null -ne $cal.PSObject.Properties['Locked'] -and [bool]$cal.Locked){return $false}
    if($Reason -notmatch '^DiscoveryDepth\d+$'){return $false}

    if($null -eq $script:AutoTimeoutTimer){
        $script:AutoTimeoutTimer=[Diagnostics.Stopwatch]::StartNew()
    }

    [int]$count=if($null -ne $cal.PSObject.Properties['SuccessfulSamples']){[int]$cal.SuccessfulSamples}else{0}
    [double]$maxGood=if($null -ne $cal.PSObject.Properties['MaxGoodCycleMs']){[double]$cal.MaxGoodCycleMs}else{0}
    $count++
    if([double]$CycleMs -gt $maxGood){$maxGood=[double]$CycleMs}
    $cal.SuccessfulSamples=$count
    $cal.MaxGoodCycleMs=$maxGood
    if($null -ne $State.PSObject.Properties['Parameters'] -and $null -ne $State.Parameters){
        $State.Parameters.AutoCalibration=$cal
    }

    [int]$benchmarkSeconds=if($null -ne $cal.PSObject.Properties['BenchmarkSeconds']){[int]$cal.BenchmarkSeconds}else{180}
    if($script:AutoTimeoutTimer.Elapsed.TotalSeconds -lt $benchmarkSeconds){return $false}

    $derived=Get-AutoTimeoutDerivedValues -MaxGoodCycleMs $maxGood
    $cal.Locked=$true
    $cal.TimeoutMs=[int]$derived.TimeoutMs
    $cal.LockedUtc=[DateTime]::UtcNow.ToString('o')
    $script:TimeoutMs=[int]$derived.TimeoutMs
    $script:AutoTimeoutCalibration=$cal
    $script:AutoTimeoutRuntime=$cal
    if($null -ne $State.PSObject.Properties['Parameters'] -and $null -ne $State.Parameters){
        $State.Parameters.TimeoutProfile='Auto'
        $State.Parameters.TimeoutMs=[int]$derived.TimeoutMs
        $State.Parameters.AutoCalibration=$cal
    }
    Write-Host ("Auto timeout: {0} ms" -f $derived.TimeoutMs) -ForegroundColor Cyan
    return $true
}

function Get-MapTimeoutProfileName {
    param([Parameter(Mandatory=$true)]$State)
    if($null -ne $State.PSObject.Properties['Parameters'] -and $null -ne $State.Parameters){
        if($null -ne $State.Parameters.PSObject.Properties['TimeoutProfile'] -and -not [string]::IsNullOrWhiteSpace([string]$State.Parameters.TimeoutProfile)){
            return [string]$State.Parameters.TimeoutProfile
        }
        [int]$tm=if($null -ne $State.Parameters.PSObject.Properties['TimeoutMs']){[int]$State.Parameters.TimeoutMs}else{0}
        [int]$cm=if($null -ne $State.Parameters.PSObject.Properties['CancelWaitMs']){[int]$State.Parameters.CancelWaitMs}else{0}
        foreach($name in @('VeryFast','Fast','Normal','Slow','VerySlow')){
            $p=Get-TimeoutSpeedProfile -Name $name
            if($tm -eq [int]$p.TimeoutMs -and $cm -eq [int]$p.CancelWaitMs){return $name}
        }
    }
    return 'Custom'
}

function Test-LegacyAutoMap {
    param([Parameter(Mandatory=$true)]$State)
    if($null -eq $State.PSObject.Properties['Parameters'] -or $null -eq $State.Parameters){return $false}
    [string]$name=Get-MapTimeoutProfileName -State $State
    if($name -ne 'Auto'){return $false}
    if($null -eq $State.Parameters.PSObject.Properties['AutoCalibration'] -or $null -eq $State.Parameters.AutoCalibration){return $true}
    $cal=$State.Parameters.AutoCalibration
    if($null -eq $cal.PSObject.Properties['Mode'] -or [string]$cal.Mode -ne 'Inline3MinuteCycleV1'){return $true}
    return $false
}

function Use-MapTimeoutSettings {
    param([Parameter(Mandatory=$true)]$State)
    if($null -eq $State.PSObject.Properties['Parameters'] -or $null -eq $State.Parameters){return 'Custom'}
    if(Test-LegacyAutoMap -State $State){throw 'Legacy Auto map is incompatible with the current timeout model. Rebuild the disk map.'}
    if($null -ne $State.Parameters.PSObject.Properties['TimeoutMs']){$script:TimeoutMs=[int]$State.Parameters.TimeoutMs}
    if($null -ne $State.Parameters.PSObject.Properties['CancelWaitMs']){$script:CancelWaitMs=[int]$State.Parameters.CancelWaitMs}
    $name=Get-MapTimeoutProfileName -State $State
    $script:TimeoutProfile=$name
    $script:AutoTimeoutCalibration=$null
    $script:AutoTimeoutRuntime=$null
    $script:AutoTimeoutTimer=$null
    if($name -eq 'Auto'){
        $script:AutoTimeoutCalibration=$State.Parameters.AutoCalibration
        $script:AutoTimeoutRuntime=$State.Parameters.AutoCalibration
        if($null -ne $State.Parameters.AutoCalibration.PSObject.Properties['Locked'] -and -not [bool]$State.Parameters.AutoCalibration.Locked){
            $script:TimeoutMs=[int]$State.Parameters.AutoCalibration.BootstrapTimeoutMs
            $State.Parameters.TimeoutMs=$script:TimeoutMs
            $script:AutoTimeoutTimer=[Diagnostics.Stopwatch]::StartNew()
        }
    }
    if($null -eq $State.Parameters.PSObject.Properties['TimeoutProfile']){$State.Parameters|Add-Member -NotePropertyName TimeoutProfile -NotePropertyValue $name}else{$State.Parameters.TimeoutProfile=$name}
    return $name
}

function Select-TimeoutSpeed {
    param([ValidateSet('VeryFast','Fast','Normal','Slow','VerySlow')][string]$Default='Normal')
    Write-Host ''
    Write-Host 'Timeout Speed:' -ForegroundColor Cyan
    $manual=@(
        [pscustomobject]@{Number=1;Name='VeryFast'},
        [pscustomobject]@{Number=2;Name='Fast'},
        [pscustomobject]@{Number=3;Name='Normal'},
        [pscustomobject]@{Number=4;Name='Slow'},
        [pscustomobject]@{Number=5;Name='VerySlow'}
    )
    foreach($row in $manual){
        $p=Get-TimeoutSpeedProfile -Name $row.Name
        Write-Host ("[{0}] {1,-9} | {2} ms" -f $row.Number,$p.Label,$p.TimeoutMs)
    }
    Write-Host '[A] Auto' -ForegroundColor Green
    $defNum=switch($Default){'VeryFast'{1};'Fast'{2};'Normal'{3};'Slow'{4};'VerySlow'{5}}
    $defLabel=(Get-TimeoutSpeedProfile -Name $Default).Label
    $answer=Read-Host ("Choice [default {0} = {1}]" -f $defNum,$defLabel)
    if([string]::IsNullOrWhiteSpace($answer)){return (Get-TimeoutSpeedProfile -Name $Default)}
    if($answer -match '^(?i:a|auto)$'){
        return [pscustomobject]@{Name='Auto';Label='Auto';IsAuto=$true}
    }
    switch($answer){
        '1'{return (Get-TimeoutSpeedProfile -Name 'VeryFast')}
        '2'{return (Get-TimeoutSpeedProfile -Name 'Fast')}
        '3'{return (Get-TimeoutSpeedProfile -Name 'Normal')}
        '4'{return (Get-TimeoutSpeedProfile -Name 'Slow')}
        '5'{return (Get-TimeoutSpeedProfile -Name 'VerySlow')}
        default{throw 'Invalid timeout speed choice.'}
    }
}

function Get-ScanEstimateSeconds {
    param(
        [Parameter(Mandatory=$true)][int64]$DiskSize,
        [Parameter(Mandatory=$true)][int64]$SampleBytes,
        [Parameter(Mandatory=$true)][int]$TargetDepth,
        [int]$CompletedDepth=0,
        [Parameter(Mandatory=$true)][double]$SpeedMBps
    )
    [int64]$targetPoints=[int64]([Math]::Pow(2,$TargetDepth))+1
    [int64]$donePoints=[int64]0
    if($CompletedDepth -gt 0){
        [int]$effective=[Math]::Min($CompletedDepth,$TargetDepth)
        $donePoints=[int64]([Math]::Pow(2,$effective))+1
    }
    [int64]$remainingPoints=[Math]::Max([int64]0,[int64]($targetPoints-$donePoints))
    if($CompletedDepth -le 0){$remainingPoints=$targetPoints}
    [double]$bytes=[double]$remainingPoints*[double]$SampleBytes
    [double]$bytesPerSecond=[Math]::Max([double]1.0,$SpeedMBps*1000000.0)
    return ($bytes/$bytesPerSecond)
}

function Get-ScanAccuracyRows {
    param([int64]$DiskSize,[int64]$SampleBytes,$DiskObject=$null,[int]$CompletedDepth=0)
    # Choices 1-5 are stable recovery presets. Choice 6 is intentionally coarse and exists only
    # to exercise the workflow quickly during development/testing; it is not a recovery-quality map.
    $targets=@(128,64,32,16,8,4096)
    $names=@('Fast','Balanced','Thorough','Deep','Very Deep','Super Fast')
    $profile=if($null -ne $DiskObject){Get-DiskMediaProfile -DiskObject $DiskObject}else{[pscustomobject]@{Kind='HDD/unknown';SpeedMBps=[double]30;Detected='default'}}
    $rows=[System.Collections.Generic.List[object]]::new()
    for($i=0;$i -lt $targets.Count;$i++){
        [int64]$target=[int64]$targets[$i]*$script:MiB
        [double]$ratio=$DiskSize/[double]$target
        [int]$depth=[Math]::Max(3,[int][Math]::Ceiling([Math]::Log($ratio)/[Math]::Log(2.0)))
        [int64]$points=[int64]([Math]::Pow(2,$depth))+1
        [int64]$actual=[int64]($DiskSize/[Math]::Pow(2,$depth))
        [double]$pct=[Math]::Min(100.0,100.0*$SampleBytes/[double]$actual)
        [double]$eta=Get-ScanEstimateSeconds -DiskSize $DiskSize -SampleBytes $SampleBytes -TargetDepth $depth -CompletedDepth $CompletedDepth -SpeedMBps ([double]$profile.SpeedMBps)
        $rows.Add([pscustomobject]@{
            Choice=$i+1;Name=$names[$i];TargetMiB=$targets[$i];Depth=$depth;ActualGap=$actual;
            SamplePct=$pct;MaxPoints=$points;EstimatedSeconds=$eta;MediaKind=[string]$profile.Kind;SpeedMBps=[double]$profile.SpeedMBps;
            TestingOnly=($i -eq 5)
        })
    }
    return $rows.ToArray()
}

function Select-ScanAccuracy {
    param([int64]$DiskSize,[int64]$SampleBytes,[int]$RequestedChoice=0,$DiskObject=$null,[int]$CompletedDepth=0)
    $rows=@(Get-ScanAccuracyRows -DiskSize $DiskSize -SampleBytes $SampleBytes -DiskObject $DiskObject -CompletedDepth $CompletedDepth)
    if($RequestedChoice -eq 0){
        Write-Host ''
        Write-Host 'Select scan accuracy:' -ForegroundColor Cyan
        if($rows.Count -gt 0){
            Write-Host ("Clean-disk estimate basis: {0} ~{1:N0} MB/s. BAD/recovery delays add extra time." -f $rows[0].MediaKind,$rows[0].SpeedMBps) -ForegroundColor DarkYellow
        }
        foreach($r in @($rows | Where-Object {-not $_.TestingOnly})){
            Write-Host ("[{0}] {1,-10} <= {2,3} MiB | gap {3,10} | ~{4,6:N2}% sampled | clean ETA ~{5}" -f $r.Choice,$r.Name,$r.TargetMiB,(Format-Bytes $r.ActualGap),$r.SamplePct,(Format-ScanDuration $r.EstimatedSeconds))
        }
        $testRow=@($rows | Where-Object {$_.TestingOnly})[0]
        Write-Host ("[T] Super Fast (TESTING ONLY) | depth {0} | gap {1} | ~{2:N2}% sampled | clean ETA ~{3}" -f $testRow.Depth,(Format-Bytes $testRow.ActualGap),$testRow.SamplePct,(Format-ScanDuration $testRow.EstimatedSeconds)) -ForegroundColor Yellow
        $answer=Read-Host 'Choice [1-5, T testing, default 2]'
        if([string]::IsNullOrWhiteSpace($answer)){$RequestedChoice=2}
        elseif($answer -match '^(?i:t)$'){$RequestedChoice=6}
        else{
            [int]$parsed=0
            if(-not [int]::TryParse($answer,[ref]$parsed) -or $parsed -lt 1 -or $parsed -gt 5){throw 'Invalid accuracy choice.'}
            $RequestedChoice=$parsed
        }
    }
    return $rows[$RequestedChoice-1]
}

function New-GoodMapState {
    param($DiskObject,$Geometry,[int64]$SampleBytes,[int64]$BoundaryBytes)
    $diskId=Get-DiskIdentityInfo -DiskObject $DiskObject
    return [pscustomobject]@{
        FormatVersion=4; ToolVersion=$script:ToolVersion; Algorithm='GoodFirstRecoveryGated'; MapPurpose='Recovery'; CreatedUtc=[DateTime]::UtcNow.ToString('o'); UpdatedUtc=$null; MapRevision=[int64]1; MapRevisionReason='ScanCreated'; RecoveryGeneration=[int64]1; DiskIdentity=[string]$diskId.Identity; DiskIdentitySource=[string]$diskId.IdentitySource;
        Completed=$false; CompletedUtc=$null; Disk=[pscustomobject]@{Number=[int]$DiskObject.Number;FriendlyName=[string]$DiskObject.FriendlyName;SerialNumber=[string]$DiskObject.SerialNumber;UniqueId=[string]$diskId.UniqueId;PnpDeviceId=[string]$diskId.PnpDeviceId;DiskIdentity=[string]$diskId.Identity;DiskIdentitySource=[string]$diskId.IdentitySource;BusType=[string]$DiskObject.BusType;SizeBytes=[int64]$Geometry.DiskSizeBytes;BytesPerSector=[int]$Geometry.BytesPerSector};
        Parameters=[pscustomobject]@{SampleBytes=$SampleBytes;StartDepth=$StartDepth;DiscoveryDepth=$DiscoveryDepth;BoundaryBytes=$BoundaryBytes;TimeoutProfile=$TimeoutProfile;TimeoutMs=$TimeoutMs;CancelWaitMs=$CancelWaitMs;AutoCalibration=$script:AutoTimeoutCalibration};
        Statistics=[pscustomobject]@{SamplesTested=[int64]0;GoodSamples=[int64]0;BadSamples=[int64]0;TimeoutSamples=[int64]0;FatalTimeoutSamples=[int64]0;ErrorSamples=[int64]0};
        Progress=[pscustomobject]@{LastCompletedDepth=[int]0;TargetDepth=[int]$DiscoveryDepth};
        Probes=@(); BadRanges=@(); GoodRanges=@(); Evidence=@()
    }
}

function Invoke-GoodFirstScan {
    Assert-Administrator
    if($Disk -lt 0){
        Show-DiskList
        $answer=Read-Host 'Disk to scan (number)'
        [int]$selected=-1
        if(-not [int]::TryParse($answer,[ref]$selected)){throw 'Invalid disk number.'}
        $Disk=$selected
    }
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify a NEW -Map path, for example .\\WD40EFRX-good-map.json'}
    $diskObject=Get-SelectedDisk -Number $Disk
    Assert-MapPathOffSourceDisk -MapPath $Map -SourceDiskNumber $Disk
    $mapAlreadyExists=(Test-Path -LiteralPath $Map)
    if($Restart -or -not $mapAlreadyExists){
        if($script:ExplicitTimeoutThresholds){$script:TimeoutProfile='Custom';$script:AutoTimeoutCalibration=$null}
        elseif($TimeoutProfile -eq 'Auto'){[void](Start-AutoTimeoutBenchmark)}
        elseif($TimeoutProfile -ne 'Custom'){[void](Set-TimeoutSpeedProfile -Name $TimeoutProfile)}
    }
    if($Restart -and (Test-Path -LiteralPath $Map)){
        try{
            $existingMap=Load-MapFile -Path $Map
            if($null -ne $existingMap.PSObject.Properties['Disk'] -and -not (Test-MapDiskIdentity -State $existingMap -DiskObject $diskObject)){
                throw 'Refusing -Restart because the existing map belongs to a different physical disk. Use a new map filename.'
            }
        }catch{
            if($_.Exception.Message -like 'Refusing -Restart*'){throw}
        }
    }
    $session=$null
    $state=$null
    try{
        $session=[AdaptiveDiskNativeV041.RawDiskSession]::new($Disk)
        $geometry=$session.GetGeometry(); [int64]$diskSize=$geometry.DiskSizeBytes; [int]$sector=$geometry.BytesPerSector
        [int64]$sample64=Align-Up -Value ([int64]$SampleMiB*$script:MiB) -Alignment $sector; [int]$sample=[int]$sample64
        [int64]$boundary=Align-Up -Value ([int64]$BoundaryMiB*$script:MiB) -Alignment $sector
        $accuracySelection=$null
        if(-not $PSBoundParameters.ContainsKey('DiscoveryDepth')){
            $accuracySelection=Select-ScanAccuracy -DiskSize $diskSize -SampleBytes $sample64 -RequestedChoice $Accuracy -DiskObject $diskObject
            $DiscoveryDepth=[int]$accuracySelection.Depth
            if($accuracySelection.TestingOnly){
                Write-Host 'WARNING: Super Fast is TESTING ONLY. Its extremely sparse map is not suitable for real recovery decisions.' -ForegroundColor Yellow
            }
        }
        [int64]$last=Align-Down -Value ($diskSize-$sample64) -Alignment $sector
        [int]$completedDepth=0
        if((Test-Path -LiteralPath $Map) -and -not $Restart){
            $state=Load-MapFile -Path $Map
            Ensure-MapWorkflowMetadata -State $state
            if([int]$state.FormatVersion -ne 4 -or [string]$state.Algorithm -ne 'GoodFirstRecoveryGated'){throw 'This map was created by an older scan algorithm. Use a new filename or -Restart.'}
            if(-not (Test-MapDiskIdentity -State $state -DiskObject $diskObject)){throw "Map belongs to a different physical disk (disk identity/serial mismatch). Use that disk's own map or create a new map."}
            [void](Set-MapDiskIdentity -State $state -DiskObject $diskObject)
            if(Test-LegacyAutoMap -State $state){
                [void](Start-AutoTimeoutBenchmark)
                $state=New-GoodMapState -DiskObject $diskObject -Geometry $geometry -SampleBytes $sample64 -BoundaryBytes $boundary
                Ensure-ProgressState -State $state
                if($null -ne $accuracySelection -and [bool]$accuracySelection.TestingOnly){$state.MapPurpose='TestingOnly'}else{$state.MapPurpose='Recovery'}
                $state.Progress.TargetDepth=$DiscoveryDepth
                $cache=New-ProbeCache -State $state
                $completedDepth=0
                Save-MapFile -State $state -Path $Map
                Write-Host 'Old Auto map discarded. Starting a new map.' -ForegroundColor Yellow
            }else{
                [void](Use-MapTimeoutSettings -State $state)
                $state.ToolVersion=$script:ToolVersion
                Ensure-ProgressState -State $state
                if($null -ne $accuracySelection){
                    if(-not [bool]$accuracySelection.TestingOnly){$state.MapPurpose='Recovery'}
                    elseif((Get-MapPurpose -State $state) -ne 'Recovery'){$state.MapPurpose='TestingOnly'}
                }
                $cache=New-ProbeCache -State $state
                [int]$storedCompleted=[int]$state.Progress.LastCompletedDepth
                if($storedCompleted -gt 0){
                    $completedDepth=$storedCompleted
                } else {
                    [int]$inferMax=[Math]::Max([int]$DiscoveryDepth,[int]20)
                    $completedDepth=Get-ResolvedDepthFromMap -Cache $cache -BadRanges $state.BadRanges -StartDepth $StartDepth -MaxDepth $inferMax -Last $last -Sector $sector
                    $state.Progress.LastCompletedDepth=$completedDepth
                }
                if($DiscoveryDepth -le $completedDepth){
                    $state.Completed=$true
                    if($null -eq $state.CompletedUtc){$state.CompletedUtc=[DateTime]::UtcNow.ToString('o')}
                    $state.Progress.TargetDepth=$completedDepth
                    Save-MapFile -State $state -Path $Map
                    Write-Host ("Map already complete through depth {0} (nominal gap {1}). Choose a deeper accuracy to continue." -f $completedDepth,(Format-Bytes ([int64]($diskSize/[Math]::Pow(2,$completedDepth)))) ) -ForegroundColor Green
                    Show-GoodReport
                    return
                }
                Write-Host ("Resuming map: completed depth {0}; target depth {1}. Starting directly at depth {2}/{1}." -f $completedDepth,$DiscoveryDepth,([int]($completedDepth+1))) -ForegroundColor Cyan
                $state.Completed=$false
                $state.CompletedUtc=$null
                $state.GoodRanges=@()
                $state.Progress.TargetDepth=$DiscoveryDepth
                if($null -ne $state.Parameters -and $null -ne $state.Parameters.PSObject.Properties['DiscoveryDepth']){$state.Parameters.DiscoveryDepth=$DiscoveryDepth}
                Save-MapFile -State $state -Path $Map
            }
        } else {
            $state=New-GoodMapState -DiskObject $diskObject -Geometry $geometry -SampleBytes $sample64 -BoundaryBytes $boundary
            Ensure-ProgressState -State $state
            if($null -ne $accuracySelection -and [bool]$accuracySelection.TestingOnly){$state.MapPurpose='TestingOnly'}else{$state.MapPurpose='Recovery'}
            $state.Progress.TargetDepth=$DiscoveryDepth
            $cache=New-ProbeCache -State $state
            Save-MapFile -State $state -Path $Map
        }
        if($StartDepth -gt $DiscoveryDepth){throw '-StartDepth cannot be greater than -DiscoveryDepth.'}
        $script:NeedsRecovery=$false; $script:LastFatalOffset=[int64]-1; $script:ActiveMapPath=$Map
        Write-Host ''
        Write-Host ("Disk: Disk {0} | {1} | {2}" -f $Disk,(Get-DiskDriveLetters -Number $Disk),$diskObject.FriendlyName)
        Write-Host "Size: $(Format-Bytes $diskSize)"
        Write-Host "Timeout: $TimeoutProfile | $TimeoutMs ms"
        Write-Host "Map: $Map"
        Write-Host ''

        # Resume starts at the first unresolved depth. Completed depths are not traversed again.
        [int]$runStartDepth=if($completedDepth -ge $StartDepth){[int]($completedDepth+1)}else{$StartDepth}
        $passes=[System.Collections.Generic.List[object]]::new()
        for($depth=$runStartDepth;$depth -le $DiscoveryDepth;$depth++){
            $rawOffsets=@(Get-PassOffsets -Depth $depth -StartDepth $StartDepth -Last $last -Sector $sector)
            $remaining=[System.Collections.Generic.List[Int64]]::new()
            foreach($raw in $rawOffsets){
                [int64]$o=[int64]$raw
                if($cache.ContainsKey([string]$o)){continue}
                if(Test-InRanges -Offset $o -Ranges $state.BadRanges){continue}
                $remaining.Add($o)
            }
            # Deepening levels are executed in physical ascending order. The planner already
            # naturally emits these levels left-to-right; Sort() makes that guarantee explicit
            # without changing which offsets are probed.
            if($depth -gt $StartDepth){ $remaining.Sort() }
            $passes.Add([pscustomobject]@{Depth=$depth;Offsets=$remaining.ToArray()})
        }
        Initialize-ScanEta -Passes $passes -Cache $cache -BadRanges $state.BadRanges -MaxDepth $DiscoveryDepth

        foreach($pass in $passes){
            [int]$depth=[int]$pass.Depth
            Set-ScanEtaDepth -Depth $depth
            $offsets=@($pass.Offsets)
            Write-Host ("Depth {0}/{1} | nominal gap {2} | {3}" -f $depth,$DiscoveryDepth,(Format-Bytes ([int64]($diskSize/[Math]::Pow(2,$depth)))),(Get-ScanTimingText)) -ForegroundColor Cyan
            $n=0
            foreach($offset in $offsets){
                $n++
                if(Test-InRanges -Offset ([int64]$offset) -Ranges $state.BadRanges){ Skip-ScanEtaUnit -Offset ([int64]$offset); Write-ScanEtaPulse; continue }
                $p=Invoke-GoodProbe -Session $session -State $state -Cache $cache -Offset ([int64]$offset) -Length $sample -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $diskSize -SectorSize $sector -Reason ("DiscoveryDepth$depth")
                if($null -eq $p){ Complete-ScanEtaUnit -Offset ([int64]$offset); Write-ScanEtaPulse; continue }
                if($p.IsBad){
                    if($null -ne $script:EtaRunWatch){$script:EtaLastOutputSeconds=$script:EtaRunWatch.Elapsed.TotalSeconds}
                    Write-Host (("X  {0}  {1}  {2} ms | {3}" -f (Format-Bytes ([int64]$p.OffsetBytes)),$p.Status,$(if($null -ne $p.PSObject.Properties['CycleMs']){$p.CycleMs}else{$p.DurationMs}),(Get-ScanProgressText))) -ForegroundColor Red
                    Resolve-BadIsland -Session $session -State $state -Cache $cache -BadOffset ([int64]$p.OffsetBytes) -BoundaryBytes $boundary -SampleBytes $sample -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $diskSize -SectorSize $sector
                    Bridge-BadRuns -State $state -SampleBytes $sample64
                    # BAD discoveries are valuable recovery state: persist them immediately.
                    Save-MapFile -State $state -Path $Map
                }
                Complete-ScanEtaUnit -Offset ([int64]$offset)
                Write-ScanEtaPulse
                if(($n % $CheckpointEvery) -eq 0){ Save-MapFile -State $state -Path $Map }
            }
            Bridge-BadRuns -State $state -SampleBytes $sample64
            Ensure-ProgressState -State $state
            $state.Progress.LastCompletedDepth=$depth
            $state.Progress.TargetDepth=$DiscoveryDepth
            Save-MapFile -State $state -Path $Map
            $bar=Get-AsciiMap -DiskSize $diskSize -BadRanges $state.BadRanges -Width $VisualWidth -Final $false -Probes $state.Probes
            Write-Host ("Depth {0}/{1} complete | {2}" -f $depth,$DiscoveryDepth,(Get-ScanTimingText))
            Write-Host $bar
        }
        # Resolve any BAD samples that were seen before a GOOD neighbor existed.
        foreach($bp in @($state.Probes|Where-Object {[string]$_.Class -eq 'BAD'})){
            if(-not (Test-InRanges -Offset ([int64]$bp.OffsetBytes) -Ranges $state.BadRanges)){
                Resolve-BadIsland -Session $session -State $state -Cache $cache -BadOffset ([int64]$bp.OffsetBytes) -BoundaryBytes $boundary -SampleBytes $sample -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $diskSize -SectorSize $sector
            }
        }
        Bridge-BadRuns -State $state -SampleBytes $sample64
        if([int64]$state.Statistics.GoodSamples -eq 0 -and [int64]$state.Statistics.BadSamples -gt 0){
            $state.BadRanges=@([pscustomobject]@{StartBytes=[int64]0;EndBytesExclusive=$diskSize})
        }
        $state.BadRanges=@(Merge-Ranges -Ranges $state.BadRanges)
        $state.GoodRanges=@(Build-GoodRanges -DiskSize $diskSize -BadRanges $state.BadRanges)
        $state.Completed=$true; $state.CompletedUtc=[DateTime]::UtcNow.ToString('o'); Ensure-ProgressState -State $state; $state.Progress.LastCompletedDepth=$DiscoveryDepth; $state.Progress.TargetDepth=$DiscoveryDepth
        [void](Bump-MapRevision -State $state -Reason 'ScanCompleted' -RecoveryGenerationChange:$true)
        Save-MapFile -State $state -Path $Map
        Write-Host ''; Write-Host (('Scan complete. | {0}' -f (Get-ScanTimingText))) -ForegroundColor Green
        Show-GoodReport
    } finally {
        # Best-effort persistence on normal completion, exceptions, and Ctrl+C before closing the handle.
        if($null -ne $state -and -not [string]::IsNullOrWhiteSpace($Map)){
            try { Save-MapFile -State $state -Path $Map } catch { }
        }
        $script:ActiveMapPath=$null
        if($null -ne $session){$session.Dispose()}
    }
}

function Show-GoodReport {
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'}
    $state=Load-MapFile -Path $Map
    [void](Use-MapTimeoutSettings -State $state)
    if([int]$state.FormatVersion -ne 4){throw 'Report expects a recovery-gated GoodFirst FormatVersion 4 map.'}
    Ensure-MapWorkflowMetadata -State $state
    if((Get-MapPurpose -State $state) -eq 'TestingOnly'){Write-Host 'MAP PURPOSE: TESTING ONLY - use Fast or better before real recovery decisions.' -ForegroundColor Yellow}
    [int64]$size=[int64]$state.Disk.SizeBytes; $bad=@($state.BadRanges); $good=@($state.GoodRanges)
    if($state.Completed -and $good.Count -eq 0){$good=@(Build-GoodRanges -DiskSize $size -BadRanges $bad)}
    [int64]$gb=Get-RangeBytes -Ranges $good; [int64]$bb=Get-RangeBytes -Ranges $bad; [int64]$sector=[int64]$state.Disk.BytesPerSector
    Write-Host ''
    Write-Host ("Disk {0} | {1} | PhysicalDrive{0} | {2}" -f $state.Disk.Number,(Get-DiskDriveLetters -Number ([int]$state.Disk.Number)),$state.Disk.FriendlyName)
    Write-Host "Serial: $($state.Disk.SerialNumber)"
    Write-Host "Completed: $($state.Completed) | Probes: $($state.Statistics.SamplesTested)"
    if($null -ne $state.PSObject.Properties['Progress'] -and [int]$state.Progress.LastCompletedDepth -gt 0){ Write-Host ("Completed depth: {0}" -f [int]$state.Progress.LastCompletedDepth) }
    Write-Host ("Timeout: {0} | {1} ms" -f $TimeoutProfile,$TimeoutMs)
    Write-Host ''
    Write-Host (Get-AsciiMap -DiskSize $size -BadRanges $bad -Width $VisualWidth -Final ([bool]$state.Completed) -Probes $state.Probes)
    Write-Host ('O = accepted GOOD   | = excluded BAD')
    Write-Host ''
    if($state.Completed){
        Write-Host ("GOOD: {0} | {1:N0} sectors | {2:N3}%" -f (Format-Bytes $gb),[int64]($gb/$sector),(100*$gb/[double]$size)) -ForegroundColor Green
        Write-Host ("BAD : {0} | {1:N0} sectors | {2:N3}%" -f (Format-Bytes $bb),[int64]($bb/$sector),(100*$bb/[double]$size)) -ForegroundColor Red
    }
    Write-Host ("Samples: GOOD {0:N0} | BAD {1:N0} | timeout {2:N0} | fatal {3:N0} | error {4:N0}" -f $state.Statistics.GoodSamples,$state.Statistics.BadSamples,$state.Statistics.TimeoutSamples,$state.Statistics.FatalTimeoutSamples,$state.Statistics.ErrorSamples)
    if($bad.Count -gt 0){
        Write-Host ''; $i=0; @($bad|ForEach-Object{$i++;[pscustomobject]@{Band=$i;Start=Format-Bytes ([int64]$_.StartBytes);End=Format-Bytes ([int64]$_.EndBytesExclusive);Length=Format-Bytes ([int64]$_.EndBytesExclusive-[int64]$_.StartBytes)}})|Format-Table -AutoSize
    }
    Write-Host "Map: $Map"
}


function Get-VolumeContextForCopy {
    param([Parameter(Mandatory=$true)][string]$Path)
    $full=[IO.Path]::GetFullPath($Path)
    $root=[IO.Path]::GetPathRoot($full)
    if([string]::IsNullOrWhiteSpace($root) -or $root.Length -lt 2 -or $root[1] -ne ':'){ throw "Copy currently requires a local drive-letter path: $Path" }
    [char]$letter=[char]::ToUpperInvariant($root[0])
    $part=Get-Partition -DriveLetter $letter -ErrorAction Stop
    $vol=Get-Volume -DriveLetter $letter -ErrorAction Stop
    $diskObj=Get-Disk -Number ([int]$part.DiskNumber) -ErrorAction Stop
    [string]$diskSerial=''; if($null -ne $diskObj.PSObject.Properties['SerialNumber']){$diskSerial=([string]$diskObj.SerialNumber).Trim()}
    [string]$volumeSerial=''
    try{
        $logical=Get-CimInstance -ClassName Win32_LogicalDisk -Filter ("DeviceID='{0}:'" -f $letter) -ErrorAction Stop
        if($null -ne $logical){$volumeSerial=([string]$logical.VolumeSerialNumber).Trim()}
    }catch{}
    return [pscustomobject]@{
        FullPath=$full;Root=$root;DriveLetter=[string]$letter;Partition=$part;Volume=$vol;
        DiskNumber=[int]$part.DiskNumber;DiskSerialNumber=$diskSerial;VolumeSerialNumber=$volumeSerial;
        PartitionOffset=[int64]$part.Offset;PartitionSize=[int64]$part.Size;
        ClusterBytes=[int64]$vol.AllocationUnitSize;FileSystem=[string]$vol.FileSystem
    }
}

function Test-PhysicalExtentAgainstBadRanges {
    param([int64]$PhysicalStart,[int64]$PhysicalEnd,$BadRanges)
    foreach($r in @($BadRanges)){
        [int64]$rs=[int64]$r.StartBytes; [int64]$re=[int64]$r.EndBytesExclusive
        if($PhysicalStart -lt $re -and $PhysicalEnd -gt $rs){
            return [pscustomobject]@{Intersects=$true;BadStart=$rs;BadEnd=$re}
        }
    }
    return [pscustomobject]@{Intersects=$false;BadStart=[int64]-1;BadEnd=[int64]-1}
}

function Get-FileMapClassification {
    param([Parameter(Mandatory=$true)][string]$Path,[int64]$PartitionOffset,[int64]$ClusterBytes,$BadRanges)
    $extents=@([AdaptiveDiskCopyNativeV065.NtfsFileTools]::GetExtents($Path))
    [int64]$first=[int64]::MaxValue
    [int]$allocatedExtents=0
    [bool]$intersects=$false;[int64]$badStart=[int64]-1;[int64]$badEnd=[int64]-1
    $physicalExtents=[System.Collections.Generic.List[object]]::new()
    foreach($e in $extents){
        [int64]$fileStart=[int64]([int64]$e.StartVcn*$ClusterBytes)
        [int64]$fileEnd=[int64]([int64]$e.NextVcn*$ClusterBytes)
        if([int64]$e.Lcn -lt 0){continue}
        [int64]$clusters=[int64]$e.NextVcn-[int64]$e.StartVcn
        if($clusters -le 0){continue}
        $allocatedExtents++
        [int64]$ps=[int64]($PartitionOffset+([int64]$e.Lcn*$ClusterBytes))
        [int64]$pe=[int64]($ps+($clusters*$ClusterBytes))
        $physicalExtents.Add([pscustomobject]@{FileStartBytes=$fileStart;FileEndBytes=$fileEnd;PhysicalStart=$ps;PhysicalEnd=$pe})
        if($ps -lt $first){$first=$ps}
        if(-not $intersects){
            $hit=Test-PhysicalExtentAgainstBadRanges -PhysicalStart $ps -PhysicalEnd $pe -BadRanges $BadRanges
            if($hit.Intersects){$intersects=$true;$badStart=[int64]$hit.BadStart;$badEnd=[int64]$hit.BadEnd}
        }
    }
    return [pscustomobject]@{
        Intersects=$intersects;FirstPhysicalStart=$first;BadStart=$badStart;BadEnd=$badEnd;
        ExtentCount=$extents.Count;AllocatedExtentCount=$allocatedExtents;Resident=($allocatedExtents -eq 0);
        PhysicalExtents=$physicalExtents.ToArray()
    }
}


function Convert-NativeExtentsToClassification {
    param([Parameter(Mandatory=$true)]$Extents,[int64]$PartitionOffset,[int64]$ClusterBytes,$BadRanges)
    [int64]$first=[int64]::MaxValue;[int]$allocated=0;[bool]$intersects=$false;[int64]$badStart=-1;[int64]$badEnd=-1
    $physical=[System.Collections.Generic.List[object]]::new()
    foreach($e in @($Extents)){
        [int64]$fileStart=[int64]([int64]$e.StartVcn*$ClusterBytes);[int64]$fileEnd=[int64]([int64]$e.NextVcn*$ClusterBytes)
        if([int64]$e.Lcn -lt 0){continue}
        [int64]$clusters=[int64]$e.NextVcn-[int64]$e.StartVcn;if($clusters -le 0){continue}
        $allocated++;[int64]$ps=[int64]($PartitionOffset+([int64]$e.Lcn*$ClusterBytes));[int64]$pe=[int64]($ps+($clusters*$ClusterBytes))
        $physical.Add([pscustomobject]@{FileStartBytes=$fileStart;FileEndBytes=$fileEnd;PhysicalStart=$ps;PhysicalEnd=$pe})
        if($ps -lt $first){$first=$ps}
        if(-not $intersects){$h=Test-PhysicalExtentAgainstBadRanges -PhysicalStart $ps -PhysicalEnd $pe -BadRanges $BadRanges;if($h.Intersects){$intersects=$true;$badStart=[int64]$h.BadStart;$badEnd=[int64]$h.BadEnd}}
    }
    return [pscustomobject]@{Intersects=$intersects;FirstPhysicalStart=$first;BadStart=$badStart;BadEnd=$badEnd;ExtentCount=@($Extents).Count;AllocatedExtentCount=$allocated;Resident=($allocated -eq 0);PhysicalExtents=$physical.ToArray()}
}

function Get-PhysicalSegmentsForFileRange {
    param([Parameter(Mandatory=$true)]$Item,[int64]$FileOffset,[int64]$Length)
    $out=[System.Collections.Generic.List[object]]::new()
    if($Length -le 0){return $out.ToArray()}
    [int64]$rangeStart=[Math]::Max([int64]0,$FileOffset)
    [int64]$rangeEnd=[Math]::Min([int64]$Item.Length,[int64]($rangeStart+$Length))
    foreach($e in @($Item.PhysicalExtents)){
        [int64]$fs=[int64]$e.FileStartBytes;[int64]$fe=[int64]$e.FileEndBytes
        [int64]$os=[Math]::Max($rangeStart,$fs);[int64]$oe=[Math]::Min($rangeEnd,$fe)
        if($oe -le $os){continue}
        [int64]$ps=[int64]([int64]$e.PhysicalStart+($os-$fs))
        [int64]$pe=[int64]($ps+($oe-$os))
        $out.Add([pscustomobject]@{FileStartBytes=$os;FileEndBytes=$oe;PhysicalStart=$ps;PhysicalEnd=$pe})
    }
    return $out.ToArray()
}

function Test-CopyItemAgainstBadRanges {
    param([Parameter(Mandatory=$true)]$Item,$BadRanges)
    foreach($e in @($Item.PhysicalExtents)){
        $hit=Test-PhysicalExtentAgainstBadRanges -PhysicalStart ([int64]$e.PhysicalStart) -PhysicalEnd ([int64]$e.PhysicalEnd) -BadRanges $BadRanges
        if($hit.Intersects){return [pscustomobject]@{Intersects=$true;BadStart=[int64]$hit.BadStart;BadEnd=[int64]$hit.BadEnd}}
    }
    return [pscustomobject]@{Intersects=$false;BadStart=[int64]-1;BadEnd=[int64]-1}
}

function Ensure-RuntimeDiscoveryState {
    param([Parameter(Mandatory=$true)]$State)
    if($null -eq $State.PSObject.Properties['RuntimeDiscoveries']){
        $State | Add-Member -NotePropertyName RuntimeDiscoveries -NotePropertyValue @()
    }
}

function Add-CopyRuntimeDiscovery {
    param(
        [Parameter(Mandatory=$true)]$State,[string]$RelativePath,[string]$TriggerStatus,
        [int64]$FileOffset,[int64]$FailedReadLength,[int64]$PhysicalTriggerOffset,
        [int64]$RangeStart,[int64]$RangeEnd
    )
    Ensure-RuntimeDiscoveryState -State $State
    $State.RuntimeDiscoveries=@($State.RuntimeDiscoveries)+[pscustomobject]@{
        Source='CopyRuntime';DetectedUtc=[DateTime]::UtcNow.ToString('o');Trigger=$TriggerStatus;
        RelativePath=$RelativePath;FileOffsetBytes=$FileOffset;FailedReadLengthBytes=$FailedReadLength;
        PhysicalTriggerOffsetBytes=$PhysicalTriggerOffset;RangeStartBytes=$RangeStart;RangeEndBytesExclusive=$RangeEnd
    }
}

function Add-FreshRuntimeProbe {
    param(
        [Parameter(Mandatory=$true)]$Session,[Parameter(Mandatory=$true)]$State,[Parameter(Mandatory=$true)]$Cache,
        [int64]$Offset,[int]$Length,[int]$Timeout,[int]$CancelWait,[int64]$DiskSize,[int]$SectorSize,
        [string]$Reason='CopyRuntime'
    )
    if($script:NeedsRecovery){
        Wait-DiskReadyAfterFatal -Session $Session -State $State -AvoidOffset $Offset -Length $Length -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    }
    $probe=Test-RawBlock -Session $Session -Offset $Offset -Length $Length -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    if($null -eq $probe){return $null}
    if($probe.Status -eq 'FatalTimeout'){$script:NeedsRecovery=$true;$script:LastFatalOffset=[int64]$probe.OffsetBytes}
    $State.Statistics.SamplesTested=[int64]$State.Statistics.SamplesTested+1
    if($probe.IsBad){
        $State.Statistics.BadSamples=[int64]$State.Statistics.BadSamples+1
        switch($probe.Status){
            'Timeout'{$State.Statistics.TimeoutSamples++}
            'FatalTimeout'{$State.Statistics.TimeoutSamples++;$State.Statistics.FatalTimeoutSamples++}
            default{$State.Statistics.ErrorSamples++}
        }
        Add-Evidence -State $State -Probe $probe
    }else{
        $State.Statistics.GoodSamples=[int64]$State.Statistics.GoodSamples+1
    }
    $rec=[pscustomobject]@{OffsetBytes=[int64]$probe.OffsetBytes;LengthBytes=[int64]$probe.LengthBytes;Class=$(if($probe.IsBad){'BAD'}else{'GOOD'});Status=[string]$probe.Status;DurationMs=[int64]$probe.DurationMs;Win32Error=[int]$probe.Win32Error;Message=[string]$probe.Message;SessionRecovered=[bool]$probe.SessionRecovered;Reason=$Reason}
    $State.Probes=@($State.Probes)+$rec
    $Cache[[string][int64]$probe.OffsetBytes]=$rec
    if($probe.Status -eq 'FatalTimeout' -and -not $probe.SessionRecovered){throw "Raw disk handle could not recover after runtime timeout at $($probe.OffsetBytes)"}
    return $probe
}

function Find-FreshRuntimeGood {
    param(
        $Session,$State,$Cache,[int64]$OriginBad,[ValidateSet('Left','Right')]$Direction,
        [int64]$BoundaryBytes,[int]$SampleBytes,[int]$Timeout,[int]$CancelWait,[int64]$DiskSize,[int]$SectorSize
    )
    [int64]$lastBad=$OriginBad
    [int64]$distance=[Math]::Max([int64](64*$script:MiB),[int64]($BoundaryBytes*2))
    [int64]$lastValid=Align-Down -Value ($DiskSize-$SampleBytes) -Alignment $SectorSize
    while($true){
        if($Direction -eq 'Left'){
            [int64]$candidate=if($distance -ge $OriginBad){[int64]0}else{[int64]($OriginBad-$distance)}
        }else{
            [int64]$remaining=[Math]::Max([int64]0,[int64]($lastValid-$OriginBad))
            [int64]$candidate=if($distance -ge $remaining){[int64]$lastValid}else{[int64]($OriginBad+$distance)}
        }
        $candidate=Align-Down -Value $candidate -Alignment $SectorSize
        if($candidate -eq $OriginBad){return [pscustomobject]@{Good=$null;Bad=$lastBad;AtEdge=$true}}
        if(Test-InRanges -Offset $candidate -Ranges $State.BadRanges){
            $lastBad=$candidate
        }else{
            $p=Add-FreshRuntimeProbe -Session $Session -State $State -Cache $Cache -Offset $candidate -Length $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize -Reason ('CopyRuntimeEscape'+$Direction)
            if($null -ne $p -and -not $p.IsBad){return [pscustomobject]@{Good=[int64]$p.OffsetBytes;Bad=$lastBad;AtEdge=$false}}
            if($null -ne $p){
                [int64]$newBad=[int64]$p.OffsetBytes
                [int64]$s=[Math]::Min($lastBad,$newBad);[int64]$e=[Math]::Min($DiskSize,[int64]([Math]::Max($lastBad,$newBad)+$SampleBytes))
                $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=$s;EndBytesExclusive=$e}))
                $lastBad=$newBad
                Write-Host (("X  runtime {0} {1} {2} ms escaping {3}" -f (Format-Bytes $newBad),$p.Status,$p.DurationMs,$Direction)+(Get-CopyTimingSuffix)) -ForegroundColor DarkRed
            }
        }
        if(($Direction -eq 'Left' -and $candidate -eq 0) -or ($Direction -eq 'Right' -and $candidate -eq $lastValid)){return [pscustomobject]@{Good=$null;Bad=$lastBad;AtEdge=$true}}
        if($distance -gt [int64]($DiskSize/2)){$distance=$DiskSize}else{$distance=[int64]($distance*2)}
    }
}

function Refine-FreshRuntimeTransition {
    param(
        $Session,$State,$Cache,[int64]$GoodOffset,[int64]$BadOffset,[int64]$BoundaryBytes,
        [int]$SampleBytes,[int]$Timeout,[int]$CancelWait,[int64]$DiskSize,[int]$SectorSize
    )
    [int64]$g=$GoodOffset;[int64]$b=$BadOffset
    while([Math]::Abs($b-$g) -gt $BoundaryBytes){
        [int64]$lo=[Math]::Min($g,$b);[int64]$hi=[Math]::Max($g,$b)
        [int64]$mid=Align-Down -Value ($lo+[int64](($hi-$lo)/2)) -Alignment $SectorSize
        if($mid -le $lo -or $mid -ge $hi){break}
        if(Test-InRanges -Offset $mid -Ranges $State.BadRanges){$b=$mid;continue}
        $p=Add-FreshRuntimeProbe -Session $Session -State $State -Cache $Cache -Offset $mid -Length $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize -Reason 'CopyRuntimeBoundary'
        if($null -eq $p){break}
        if($p.IsBad){
            $b=[int64]$p.OffsetBytes
            $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=[int64]$p.OffsetBytes;EndBytesExclusive=[Math]::Min($DiskSize,[int64]([int64]$p.OffsetBytes+$SampleBytes))}))
        }else{$g=[int64]$p.OffsetBytes}
    }
    return [pscustomobject]@{GoodOffset=$g;BadOffset=$b}
}

function Resolve-FreshRuntimeBadIsland {
    param($Session,$State,$Cache,[int64]$BadOffset,[int64]$BoundaryBytes,[int]$SampleBytes,[int]$Timeout,[int]$CancelWait,[int64]$DiskSize,[int]$SectorSize)
    $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=$BadOffset;EndBytesExclusive=[Math]::Min($DiskSize,[int64]($BadOffset+$SampleBytes))}))
    $left=Find-FreshRuntimeGood -Session $Session -State $State -Cache $Cache -OriginBad $BadOffset -Direction Left -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    $right=Find-FreshRuntimeGood -Session $Session -State $State -Cache $Cache -OriginBad $BadOffset -Direction Right -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
    [int64]$badStart=0;[int64]$badEnd=$DiskSize
    if($null -ne $left.Good){
        $t=Refine-FreshRuntimeTransition -Session $Session -State $State -Cache $Cache -GoodOffset ([int64]$left.Good) -BadOffset ([int64]$left.Bad) -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
        $badStart=[Math]::Min([int64]$t.BadOffset,[int64]([int64]$t.GoodOffset+$SampleBytes))
    }
    if($null -ne $right.Good){
        $t=Refine-FreshRuntimeTransition -Session $Session -State $State -Cache $Cache -GoodOffset ([int64]$right.Good) -BadOffset ([int64]$right.Bad) -BoundaryBytes $BoundaryBytes -SampleBytes $SampleBytes -Timeout $Timeout -CancelWait $CancelWait -DiskSize $DiskSize -SectorSize $SectorSize
        $badEnd=[Math]::Max([int64]([int64]$t.BadOffset+$SampleBytes),[int64]$t.GoodOffset)
    }
    if($badEnd -le $badStart){$badEnd=[Math]::Min($DiskSize,[int64]($badStart+$SampleBytes))}
    $State.BadRanges=@(Merge-Ranges -Ranges (@($State.BadRanges)+[pscustomobject]@{StartBytes=$badStart;EndBytesExclusive=$badEnd}))
}

function Invoke-CopyRuntimeMapUpdate {
    param(
        [Parameter(Mandatory=$true)]$State,[Parameter(Mandatory=$true)]$Item,[Parameter(Mandatory=$true)]$CopyResult,
        [Parameter(Mandatory=$true)]$SourceContext,[Parameter(Mandatory=$true)][string]$MapPath,[Parameter(Mandatory=$true)][string]$ReportPath
    )
    [string]$status=[string]$CopyResult.Status
    if($status -notin @('FatalTimeout','Timeout','ReadError')){return [pscustomobject]@{Updated=$false;Reason='NotSourceReadFailure'}}
    [int64]$fileOffset=[int64]$CopyResult.FailedFileOffset
    if($fileOffset -lt 0){return [pscustomobject]@{Updated=$false;Reason='NoFailedFileOffset'}}
    [int64]$failedLength=[int64][Math]::Max([int64]1,[int64]$CopyResult.FailedReadLength)
    $segments=@(Get-PhysicalSegmentsForFileRange -Item $Item -FileOffset $fileOffset -Length $failedLength)
    if($segments.Count -eq 0){return [pscustomobject]@{Updated=$false;Reason='FailedChunkHasNoAllocatedPhysicalExtent'}}

    [int]$sampleBytes=if($null -ne $State.PSObject.Properties['Parameters'] -and $null -ne $State.Parameters -and $null -ne $State.Parameters.PSObject.Properties['SampleBytes']){[int][int64]$State.Parameters.SampleBytes}else{[int](1MB)}
    [int64]$boundaryBytes=if($null -ne $State.PSObject.Properties['Parameters'] -and $null -ne $State.Parameters -and $null -ne $State.Parameters.PSObject.Properties['BoundaryBytes']){[int64]$State.Parameters.BoundaryBytes}else{[int64](8MB)}
    [int64]$diskSize=[int64]$State.Disk.SizeBytes
    [int]$sectorSize=if($null -ne $State.Disk.PSObject.Properties['BytesPerSector']){[int]$State.Disk.BytesPerSector}else{512}
    $cache=New-ProbeCache -State $State
    $raw=$null
    try{
        $raw=[AdaptiveDiskNativeV041.RawDiskSession]::new([int]$SourceContext.DiskNumber)
        $geo=$raw.GetGeometry();$diskSize=[int64]$geo.DiskSizeBytes;$sectorSize=[int]$geo.BytesPerSector
        # Copy-file failures can leave the device busy even though they did not pass through RawDiskSession.
        # Gate all confirmation probes behind a known-GOOD readiness check to avoid poisoning the map.
        Wait-CopyStorageReady -Session $raw -State $State -Length $sampleBytes -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $diskSize -SectorSize $sectorSize -AvoidOffset ([int64]$segments[0].PhysicalStart)
        $confirmed=$null
        foreach($seg in $segments){
            [int64]$cursor=[int64]$seg.PhysicalStart
            [int64]$end=[int64]$seg.PhysicalEnd
            while($cursor -lt $end){
                $p=Add-FreshRuntimeProbe -Session $raw -State $State -Cache $cache -Offset $cursor -Length $sampleBytes -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $diskSize -SectorSize $sectorSize -Reason 'CopyRuntimeConfirm'
                if($null -ne $p -and $p.IsBad){$confirmed=$p;break}
                [int64]$next=[int64]($cursor+$sampleBytes)
                if($next -le $cursor){break}
                $cursor=$next
            }
            if($null -ne $confirmed){break}
        }
        if($null -eq $confirmed){
            Write-Host (("MAP CHECK  {0} | failed chunk did not reproduce as raw BAD; JSON unchanged" -f $Item.RelativePath)+(Get-CopyTimingSuffix)) -ForegroundColor DarkYellow
            Write-CopyReportLine -Path $ReportPath -Line ("MAP CHECK`t{0}`t{1}`tNO_RAW_BAD" -f $Item.RelativePath,$status)
            return [pscustomobject]@{Updated=$false;Reason='NoRawBadConfirmed'}
        }
        [int64]$trigger=[int64]$confirmed.OffsetBytes
        Write-Host (("MAP REFINE {0} | confirmed raw BAD at {1}" -f $Item.RelativePath,(Format-Bytes $trigger))+(Get-CopyTimingSuffix)) -ForegroundColor Magenta
        Resolve-FreshRuntimeBadIsland -Session $raw -State $State -Cache $cache -BadOffset $trigger -BoundaryBytes $boundaryBytes -SampleBytes $sampleBytes -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $diskSize -SectorSize $sectorSize
        Bridge-BadRuns -State $State -SampleBytes $sampleBytes
        $State.BadRanges=@(Merge-Ranges -Ranges $State.BadRanges)
        $State.GoodRanges=@(Build-GoodRanges -DiskSize $diskSize -BadRanges $State.BadRanges)
        $range=@($State.BadRanges | Where-Object {$trigger -ge [int64]$_.StartBytes -and $trigger -lt [int64]$_.EndBytesExclusive} | Select-Object -First 1)
        if($range.Count -eq 0){throw 'Runtime BAD refinement completed but no containing BAD range was found.'}
        [int64]$rs=[int64]$range[0].StartBytes;[int64]$re=[int64]$range[0].EndBytesExclusive
        Add-CopyRuntimeDiscovery -State $State -RelativePath ([string]$Item.RelativePath) -TriggerStatus $status -FileOffset $fileOffset -FailedReadLength $failedLength -PhysicalTriggerOffset $trigger -RangeStart $rs -RangeEnd $re
        $State.ToolVersion=$script:ToolVersion
        [void](Bump-MapRevision -State $State -Reason 'RuntimeBadAdded' -RecoveryGenerationChange:$false)
        Save-MapFile -State $State -Path $MapPath
        Write-Host (("MAP UPDATED {0}-{1} | {2}" -f (Format-Bytes $rs),(Format-Bytes $re),(Resolve-LocalFilePath -Path $MapPath))+(Get-CopyTimingSuffix)) -ForegroundColor Magenta
        Write-CopyReportLine -Path $ReportPath -Line ("MAP UPDATED`t{0}`t{1}`t{2}`t{3}`t{4}`t{5}" -f $Item.RelativePath,$status,$fileOffset,$trigger,$rs,$re)
        return [pscustomobject]@{Updated=$true;RangeStart=$rs;RangeEnd=$re;PhysicalTriggerOffset=$trigger}
    }finally{if($null -ne $raw){$raw.Dispose()}}
}

function Test-MftSystemRelativePath {
    param([Parameter(Mandatory=$true)]$Entry)
    if([uint64]$Entry.RecordNumber -lt [uint64]16){return $true}
    [string]$rel=[string]$Entry.RelativePath
    if([string]::IsNullOrEmpty($rel)){return $false}
    [string]$first=($rel -split '\\',2)[0]
    if($first -ieq 'System Volume Information'){return $true}
    if($first -ieq '$RECYCLE.BIN'){return $true}
    if($first -ieq '$Extend'){return $true}
    return $false
}

function Get-InventoryTimingText {
    param([Diagnostics.Stopwatch]$Watch,[int64]$Done,[int64]$Total)
    [double]$elapsed=$Watch.Elapsed.TotalSeconds
    [string]$eta='calculating'
    if($Done -gt 0 -and $Total -gt 0 -and $elapsed -gt 0){
        [double]$rate=$Done/$elapsed
        if($rate -gt 0){$eta=Format-ScanDuration (([Math]::Max([int64]0,$Total-$Done))/$rate)}
    }
    return ('Elapsed {0} | ETA {1}' -f (Format-ScanDuration $elapsed),$eta)
}


function Get-CopyReportPath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath
    $dir=[IO.Path]::GetDirectoryName($full)
    $name=[IO.Path]::GetFileNameWithoutExtension($full)
    return [IO.Path]::Combine($dir,($name+'.copy-report.txt'))
}

function Write-CopyReportLine {
    param([string]$Path,[string]$Line)
    [IO.File]::AppendAllText($Path,$Line+[Environment]::NewLine,[Text.UTF8Encoding]::new($false))
}


function Get-LostOutputPath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath
    $dir=[IO.Path]::GetDirectoryName($full)
    $name=[IO.Path]::GetFileNameWithoutExtension($full)
    $stamp=[DateTime]::Now.ToString('yyyy-MM-dd_HH-mm-ss')
    return [IO.Path]::Combine($dir,($name+'.lost-files-'+$stamp+'.txt'))
}

function Convert-ReportByteValue {
    param([AllowNull()][object]$Value,[bool]$AllowUnknown=$true)
    if($null -eq $Value){if($AllowUnknown){return $null}else{throw 'Missing report byte value.'}}
    [string]$text=([string]$Value).Trim()
    if([string]::IsNullOrWhiteSpace($text)){if($AllowUnknown){return $null}else{throw 'Empty report byte value.'}}

    [int64]$raw=0
    if([int64]::TryParse($text,[Globalization.NumberStyles]::Integer,[Globalization.CultureInfo]::InvariantCulture,[ref]$raw)){
        return $raw
    }

    # Backward compatibility for reports written with human-formatted localized sizes,
    # e.g. "720,52 GiB", "720.52 GiB", or "1,07 TiB".
    $m=[regex]::Match($text,'^\s*([0-9]+(?:[\.,][0-9]+)?)\s*(bytes?|KiB|MiB|GiB|TiB)\s*$',[Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if($m.Success){
        [string]$numText=$m.Groups[1].Value.Replace(',','.')
        [double]$number=0
        if([double]::TryParse($numText,[Globalization.NumberStyles]::Float,[Globalization.CultureInfo]::InvariantCulture,[ref]$number)){
            [double]$multiplier=switch($m.Groups[2].Value.ToUpperInvariant()){
                'KIB' {1024.0}
                'MIB' {1048576.0}
                'GIB' {1073741824.0}
                'TIB' {1099511627776.0}
                default {1.0}
            }
            [double]$bytes=$number*$multiplier
            if($bytes -ge 0 -and $bytes -le [int64]::MaxValue){return [int64][Math]::Round($bytes)}
        }
    }

    if($AllowUnknown){return $null}
    throw "Cannot parse report byte value '$text'."
}

function Format-ReportOffsetValue {
    param([AllowNull()][object]$Value)
    if($null -eq $Value){return ''}
    [string]$text=([string]$Value).Trim()
    if([string]::IsNullOrWhiteSpace($text)){return ''}
    $parsed=Convert-ReportByteValue -Value $Value -AllowUnknown $true
    if($null -ne $parsed){return (Format-Bytes ([int64]$parsed))}
    return $text
}

function Get-LostEntriesFromReport {
    param([Parameter(Mandatory=$true)][string]$ReportPath)
    $full=Resolve-LocalFilePath -Path $ReportPath
    if(-not [IO.File]::Exists($full)){throw "Copy report not found: $full"}

    $states=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($line in [IO.File]::ReadLines($full)){
        if([string]::IsNullOrWhiteSpace($line)){continue}
        $parts=$line.Split([char]9)
        if($parts.Length -lt 2){continue}
        [string]$kind=$parts[0]
        [string]$path=$parts[1]
        if([string]::IsNullOrWhiteSpace($path)){continue}

        switch($kind){
            'SKIP BAD' {
                [int64]$bytes=0;if($parts.Length -ge 3){$parsedBytes=Convert-ReportByteValue -Value $parts[2] -AllowUnknown $true;if($null -ne $parsedBytes){$bytes=[int64]$parsedBytes}}
                [string]$detail=if($parts.Length -ge 4){'known BAD at '+(Format-ReportOffsetValue $parts[3])}else{'known BAD range'}
                $states[$path]=[pscustomobject]@{Category='BAD';Path=$path;Bytes=$bytes;SizeKnown=$true;Detail=$detail}
            }
            'SKIP BAD RUNTIME' {
                [int64]$bytes=0;if($parts.Length -ge 3){$parsedBytes=Convert-ReportByteValue -Value $parts[2] -AllowUnknown $true;if($null -ne $parsedBytes){$bytes=[int64]$parsedBytes}}
                [string]$detail='runtime BAD range'
                if($parts.Length -ge 5){$detail=('runtime BAD {0}-{1}' -f (Format-ReportOffsetValue $parts[3]),(Format-ReportOffsetValue $parts[4]))}
                $states[$path]=[pscustomobject]@{Category='BAD';Path=$path;Bytes=$bytes;SizeKnown=$true;Detail=$detail}
            }
            'RECOVERY SKIP BAD' {
                [int64]$bytes=0;if($parts.Length -ge 3){$parsedBytes=Convert-ReportByteValue -Value $parts[2] -AllowUnknown $true;if($null -ne $parsedBytes){$bytes=[int64]$parsedBytes}}
                [string]$detail='recovery BAD range'
                if($parts.Length -ge 5){$detail=('recovery BAD {0}-{1}' -f (Format-ReportOffsetValue $parts[3]),(Format-ReportOffsetValue $parts[4]))}
                $states[$path]=[pscustomobject]@{Category='BAD';Path=$path;Bytes=$bytes;SizeKnown=$true;Detail=$detail}
            }
            'RECOVERY FINAL BAD' {
                [int64]$bytes=0;if($parts.Length -ge 3){$parsedBytes=Convert-ReportByteValue -Value $parts[2] -AllowUnknown $true;if($null -ne $parsedBytes){$bytes=[int64]$parsedBytes}}
                [string]$detail='final recovery BAD range'
                if($parts.Length -ge 5){$detail=('final BAD {0}-{1}' -f (Format-ReportOffsetValue $parts[3]),(Format-ReportOffsetValue $parts[4]))}
                $states[$path]=[pscustomobject]@{Category='BAD';Path=$path;Bytes=$bytes;SizeKnown=$true;Detail=$detail}
            }
            'MAP UPDATED' {
                [string]$detail='runtime-confirmed BAD range'
                if($parts.Length -ge 7){$detail=('runtime-confirmed BAD {0}-{1}' -f (Format-ReportOffsetValue $parts[5]),(Format-ReportOffsetValue $parts[6]))}
                $states[$path]=[pscustomobject]@{Category='BAD';Path=$path;Bytes=[int64]0;SizeKnown=$false;Detail=$detail}
            }
            'SKIP MAP' {
                [string]$detail=if($parts.Length -ge 3){$parts[2]}else{'extent mapping unavailable'}
                $states[$path]=[pscustomobject]@{Category='UNMAPPED';Path=$path;Bytes=[int64]0;SizeKnown=$false;Detail=$detail}
            }
            'SKIP READ' {
                [string]$detail=if($parts.Length -ge 5){('{0} at file offset {1}: {2}' -f $parts[2],$parts[3],$parts[4])}elseif($parts.Length -ge 3){$parts[2]}else{'source read failed'}
                $states[$path]=[pscustomobject]@{Category='UNRESOLVED';Path=$path;Bytes=[int64]0;SizeKnown=$false;Detail=$detail}
            }
            'ERROR COPY' {
                [string]$detail=if($parts.Length -ge 3){$parts[2]}else{'copy error'}
                $states[$path]=[pscustomobject]@{Category='UNRESOLVED';Path=$path;Bytes=[int64]0;SizeKnown=$false;Detail=$detail}
            }
            'RECOVERY FAIL' {
                [string]$detail=if($parts.Length -ge 5){('{0} at file offset {1}: {2}' -f $parts[2],$parts[3],$parts[4])}elseif($parts.Length -ge 3){$parts[2]}else{'recovery failed'}
                $states[$path]=[pscustomobject]@{Category='UNRESOLVED';Path=$path;Bytes=[int64]0;SizeKnown=$false;Detail=$detail}
            }
            'RECOVERY ERROR' {
                [string]$detail=if($parts.Length -ge 3){$parts[2]}else{'recovery error'}
                $states[$path]=[pscustomobject]@{Category='UNRESOLVED';Path=$path;Bytes=[int64]0;SizeKnown=$false;Detail=$detail}
            }
            'FILEID RECOVERY FULL' { [void]$states.Remove($path) }
            'FILEID RECOVERY PARTIAL' {
                [string]$detail=if($parts.Length -ge 5){('File-ID partial recovery: recovered {0}, unreadable {1}' -f (Format-ReportOffsetValue $parts[3]),(Format-ReportOffsetValue $parts[4]))}else{'File-ID partial recovery exists'}
                $states[$path]=[pscustomobject]@{Category='UNMAPPED';Path=$path;Bytes=[int64]0;SizeKnown=$false;Detail=$detail}
            }
            'RECOVERY COPY' { [void]$states.Remove($path) }
            'RECOVERY EXISTING' { [void]$states.Remove($path) }
        }
    }
    return @($states.Values | Sort-Object Category,Path)
}

function Show-LostFiles {
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'}
    $report=Get-CopyReportPath -MapPath $Map
    $entries=@(Get-LostEntriesFromReport -ReportPath $report)
    $bad=@($entries|Where-Object {$_.Category -eq 'BAD'})
    $unmapped=@($entries|Where-Object {$_.Category -eq 'UNMAPPED'})
    $unresolved=@($entries|Where-Object {$_.Category -eq 'UNRESOLVED'})
    [int64]$badBytes=0;foreach($x in $bad){if($x.SizeKnown){$badBytes+=[int64]$x.Bytes}}
    [int64]$knownBytes=0;foreach($x in $entries){if($x.SizeKnown){$knownBytes+=[int64]$x.Bytes}}
    [int64]$unknownCount=@($entries|Where-Object {-not $_.SizeKnown}).Count

    $out=Get-LostOutputPath -MapPath $Map
    $sb=[Text.StringBuilder]::new()
    [void]$sb.AppendLine('AdaptiveDisk unrecovered files')
    [void]$sb.AppendLine(('Generated: {0:o}' -f [DateTime]::Now))
    [void]$sb.AppendLine(('Copy report: {0}' -f (Resolve-LocalFilePath -Path $report)))
    [void]$sb.AppendLine(('BAD: {0:N0} files / {1}' -f $bad.Count,(Format-Bytes $badBytes)))
    [void]$sb.AppendLine(('UNMAPPED: {0:N0} files / size unknown' -f $unmapped.Count))
    [void]$sb.AppendLine(('UNRESOLVED: {0:N0} files / size unknown' -f $unresolved.Count))
    [void]$sb.AppendLine(('TOTAL: {0:N0} files | known bytes {1} | unknown-size files {2:N0}' -f $entries.Count,(Format-Bytes $knownBytes),$unknownCount))
    foreach($cat in @('BAD','UNMAPPED','UNRESOLVED')){
        $group=@($entries|Where-Object {$_.Category -eq $cat})
        if($group.Count -eq 0){continue}
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine(('=== {0} ({1:N0}) ===' -f $cat,$group.Count))
        foreach($x in $group){
            [string]$size=if($x.SizeKnown){Format-Bytes ([int64]$x.Bytes)}else{'UNKNOWN'}
            [void]$sb.AppendLine(("{0}`t{1}`t{2}" -f $x.Path,$size,$x.Detail))
        }
    }
    [IO.File]::WriteAllText($out,$sb.ToString(),[Text.UTF8Encoding]::new($false))

    Write-Host ''
    Write-Host 'AdaptiveDisk Lost' -ForegroundColor Cyan
    Write-Host ("BAD:        {0:N0} files / {1}" -f $bad.Count,(Format-Bytes $badBytes)) -ForegroundColor Red
    Write-Host ("UNMAPPED:   {0:N0} files / size unknown" -f $unmapped.Count) -ForegroundColor Yellow
    Write-Host ("UNRESOLVED: {0:N0} files / size unknown" -f $unresolved.Count) -ForegroundColor Yellow
    Write-Host ("TOTAL:      {0:N0} files | known bytes {1} | unknown-size files {2:N0}" -f $entries.Count,(Format-Bytes $knownBytes),$unknownCount) -ForegroundColor Cyan
    Write-Host "List:       $out"

    if($Details -and $entries.Count -gt 0){
        foreach($cat in @('BAD','UNMAPPED','UNRESOLVED')){
            $group=@($entries|Where-Object {$_.Category -eq $cat})
            if($group.Count -eq 0){continue}
            Write-Host '';Write-Host ("[$cat] $($group.Count) files") -ForegroundColor Cyan
            foreach($x in $group){
                [string]$size=if($x.SizeKnown){Format-Bytes ([int64]$x.Bytes)}else{'size unknown'}
                Write-Host ("{0} | {1} | {2}" -f $x.Path,$size,$x.Detail)
            }
        }
    }
}

function Wait-CopyStorageReady {
    param([Parameter(Mandatory=$true)]$Session,[Parameter(Mandatory=$true)]$State,[int]$Length,[int]$Timeout,[int]$CancelWait,[int64]$DiskSize,[int]$SectorSize,[int64]$AvoidOffset=0)
    $anchors=@(Get-RecoveryAnchorOffsets -State $State -AvoidOffset $AvoidOffset)
    if($anchors.Count -eq 0){Start-Sleep -Milliseconds 1000;return}
    [int]$attempt=0
    [int]$readyTimeout=[Math]::Min([int]$Timeout,[int]300)
    [int]$readyCancel=[Math]::Min([int]$CancelWait,[int]300)
    while($true){
        $attempt++
        [int]$quiet=[Math]::Min([int]4000,[int](500*[Math]::Pow(2,[Math]::Min(3,$attempt-1))))
        Start-Sleep -Milliseconds $quiet
        [int64]$anchor=[int64]$anchors[($attempt-1)%$anchors.Count]
        $ready=Test-RawBlock -Session $Session -Offset $anchor -Length $Length -Timeout $readyTimeout -CancelWait $readyCancel -DiskSize $DiskSize -SectorSize $SectorSize
        if($null -ne $ready -and -not $ready.IsBad){Write-Host (("O  storage ready at known-GOOD anchor {0}" -f (Format-Bytes $anchor))+(Get-CopyTimingSuffix)) -ForegroundColor DarkGreen;return}
        $status=if($null -eq $ready){'NoResult'}else{[string]$ready.Status}
        Write-Host ((".  storage still busy at known-GOOD anchor {0} -> {1}; no file classified" -f (Format-Bytes $anchor),$status)+(Get-CopyTimingSuffix)) -ForegroundColor DarkYellow
    }
}

function Get-ExtentCachePath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath
    $dir=[IO.Path]::GetDirectoryName($full)
    $name=[IO.Path]::GetFileNameWithoutExtension($full)
    return [IO.Path]::Combine($dir,$name+'.extents.dat')
}

function New-ExtentCacheDictionary {
    $d=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    return ,$d
}

function Test-ExtentCacheIdentity {
    param([Parameter(Mandatory=$true)]$Header,[Parameter(Mandatory=$true)]$SourceContext)
    if([int]$Header.Version -ne 1){return $false}
    if([int64]$Header.PartitionOffset -ne [int64]$SourceContext.PartitionOffset){return $false}
    if([int64]$Header.PartitionSize -ne [int64]$SourceContext.PartitionSize){return $false}
    if([int64]$Header.ClusterBytes -ne [int64]$SourceContext.ClusterBytes){return $false}
    [string]$a=([string]$Header.DiskSerial).Trim();[string]$b=([string]$SourceContext.DiskSerialNumber).Trim()
    if(-not [string]::IsNullOrEmpty($a) -and -not [string]::IsNullOrEmpty($b) -and -not $a.Equals($b,[StringComparison]::OrdinalIgnoreCase)){return $false}
    [string]$va=([string]$Header.VolumeSerial).Trim();[string]$vb=([string]$SourceContext.VolumeSerialNumber).Trim()
    if(-not [string]::IsNullOrEmpty($va) -and -not [string]::IsNullOrEmpty($vb) -and -not $va.Equals($vb,[StringComparison]::OrdinalIgnoreCase)){return $false}
    return $true
}

function Read-ExtentCache {
    param([Parameter(Mandatory=$true)][string]$Path,[Parameter(Mandatory=$true)]$SourceContext)
    $full=Resolve-LocalFilePath -Path $Path
    if(-not [IO.File]::Exists($full)){return $null}
    $fs=$null;$br=$null
    try{
        $fs=[IO.File]::Open($full,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)
        $br=[IO.BinaryReader]::new($fs,[Text.UTF8Encoding]::new($false),$false)
        [string]$magic=$br.ReadString(); if($magic -ne 'AdaptiveDiskExtentCache'){throw 'invalid cache signature'}
        $header=[pscustomobject]@{
            Version=$br.ReadInt32();ToolVersion=$br.ReadString();DiskSerial=$br.ReadString();VolumeSerial=$br.ReadString();
            PartitionOffset=$br.ReadInt64();PartitionSize=$br.ReadInt64();ClusterBytes=$br.ReadInt64();CreatedUtcFileTime=$br.ReadInt64()
        }
        if(-not (Test-ExtentCacheIdentity -Header $header -SourceContext $SourceContext)){return [pscustomobject]@{Valid=$false;Reason='source volume identity changed';Header=$header;ByFrn=(New-ExtentCacheDictionary)}}
        [int]$count=$br.ReadInt32(); if($count -lt 0 -or $count -gt 10000000){throw "invalid cache item count $count"}
        $dict=New-ExtentCacheDictionary
        for([int]$i=0;$i -lt $count;$i++){
            [UInt64]$frn=$br.ReadUInt64();[int64]$usn=$br.ReadInt64();[int64]$length=$br.ReadInt64();[int64]$first=$br.ReadInt64();[bool]$resident=$br.ReadBoolean();[int]$attrs=$br.ReadInt32()
            [int64]$ct=$br.ReadInt64();[int64]$wt=$br.ReadInt64();[int64]$at=$br.ReadInt64()
            [int]$ec=$br.ReadInt32();if($ec -lt 0 -or $ec -gt 1000000){throw "invalid extent count $ec"}
            $ext=[System.Collections.Generic.List[object]]::new()
            for([int]$j=0;$j -lt $ec;$j++){$ext.Add([pscustomobject]@{FileStartBytes=$br.ReadInt64();FileEndBytes=$br.ReadInt64();PhysicalStart=$br.ReadInt64();PhysicalEnd=$br.ReadInt64()})}
            $dict[[string]$frn]=[pscustomobject]@{
                FileReferenceNumber=$frn;Usn=$usn;Length=$length;FirstPhysicalStart=$first;Resident=$resident;Attributes=[IO.FileAttributes]$attrs;
                CreationTimeUtc=[DateTime]::FromFileTimeUtc($ct);LastWriteTimeUtc=[DateTime]::FromFileTimeUtc($wt);LastAccessTimeUtc=[DateTime]::FromFileTimeUtc($at);
                PhysicalExtents=$ext.ToArray()
            }
        }
        return [pscustomobject]@{Valid=$true;Reason='';Header=$header;ByFrn=$dict}
    }catch{
        return [pscustomobject]@{Valid=$false;Reason=$_.Exception.Message;Header=$null;ByFrn=(New-ExtentCacheDictionary)}
    }finally{if($null -ne $br){$br.Dispose()}elseif($null -ne $fs){$fs.Dispose()}}
}

function Write-ExtentCache {
    param([Parameter(Mandatory=$true)][string]$Path,[Parameter(Mandatory=$true)]$SourceContext,[Parameter(Mandatory=$true)]$ByFrn)
    $full=Resolve-LocalFilePath -Path $Path;$dir=[IO.Path]::GetDirectoryName($full);if(-not [IO.Directory]::Exists($dir)){[void][IO.Directory]::CreateDirectory($dir)}
    $tmp=$full+'.tmp';$fs=$null;$bw=$null
    try{
        $fs=[IO.File]::Open($tmp,[IO.FileMode]::Create,[IO.FileAccess]::Write,[IO.FileShare]::None)
        $bw=[IO.BinaryWriter]::new($fs,[Text.UTF8Encoding]::new($false),$false)
        $bw.Write([string]'AdaptiveDiskExtentCache');$bw.Write([int]1);$bw.Write([string]$script:ToolVersion)
        $bw.Write([string]([string]$SourceContext.DiskSerialNumber));$bw.Write([string]([string]$SourceContext.VolumeSerialNumber))
        $bw.Write([int64]$SourceContext.PartitionOffset);$bw.Write([int64]$SourceContext.PartitionSize);$bw.Write([int64]$SourceContext.ClusterBytes);$bw.Write([int64]([DateTime]::UtcNow.ToFileTimeUtc()))
        $bw.Write([int]$ByFrn.Count)
        foreach($item in $ByFrn.Values){
            $bw.Write([UInt64]$item.FileReferenceNumber);$bw.Write([int64]$item.Usn);$bw.Write([int64]$item.Length);$bw.Write([int64]$item.FirstPhysicalStart);$bw.Write([bool]$item.Resident);$bw.Write([int]$item.Attributes)
            $bw.Write([int64]($item.CreationTimeUtc.ToFileTimeUtc()));$bw.Write([int64]($item.LastWriteTimeUtc.ToFileTimeUtc()));$bw.Write([int64]($item.LastAccessTimeUtc.ToFileTimeUtc()))
            $ext=@($item.PhysicalExtents);$bw.Write([int]$ext.Count)
            foreach($e in $ext){$bw.Write([int64]$e.FileStartBytes);$bw.Write([int64]$e.FileEndBytes);$bw.Write([int64]$e.PhysicalStart);$bw.Write([int64]$e.PhysicalEnd)}
        }
        $bw.Flush();$bw.Dispose();$bw=$null;$fs=$null
        if([IO.File]::Exists($full)){try{[IO.File]::Replace($tmp,$full,$null)}catch{[IO.File]::Copy($tmp,$full,$true);[IO.File]::Delete($tmp)}}else{[IO.File]::Move($tmp,$full)}
    }finally{if($null -ne $bw){$bw.Dispose()}elseif($null -ne $fs){$fs.Dispose()};if([IO.File]::Exists($tmp)){[IO.File]::Delete($tmp)}}
}

function Test-CachedExtentMetadata {
    param([Parameter(Mandatory=$true)]$Cached,[Parameter(Mandatory=$true)][IO.FileInfo]$FileInfo)
    if([int64]$Cached.Length -ne [int64]$FileInfo.Length){return $false}
    if([int64]$Cached.LastWriteTimeUtc.ToFileTimeUtc() -ne [int64]$FileInfo.LastWriteTimeUtc.ToFileTimeUtc()){return $false}
    if([int64]$Cached.CreationTimeUtc.ToFileTimeUtc() -ne [int64]$FileInfo.CreationTimeUtc.ToFileTimeUtc()){return $false}
    [int]$allocationMask=([int][IO.FileAttributes]::Compressed -bor [int][IO.FileAttributes]::SparseFile -bor [int][IO.FileAttributes]::ReparsePoint)
    [int]$cachedAlloc=(([int]$Cached.Attributes) -band $allocationMask)
    [int]$currentAlloc=(([int]$FileInfo.Attributes) -band $allocationMask)
    if($cachedAlloc -ne $currentAlloc){return $false}
    return $true
}

function New-CopyItemFromCachedExtent {
    param([Parameter(Mandatory=$true)]$Cached,[Parameter(Mandatory=$true)]$MftEntry,[Parameter(Mandatory=$true)][string]$FullName,[Parameter(Mandatory=$true)][string]$RelativePath)
    return [pscustomobject]@{
        FullName=$FullName;RelativePath=$RelativePath;VolumeRelativePath=[string]$MftEntry.RelativePath;
        FileReferenceNumber=[UInt64]$MftEntry.FileReferenceNumber;Usn=[int64]$MftEntry.Usn;
        Length=[int64]$Cached.Length;FirstPhysicalStart=[int64]$Cached.FirstPhysicalStart;Resident=[bool]$Cached.Resident;Attributes=[IO.FileAttributes]$Cached.Attributes;
        CreationTimeUtc=$Cached.CreationTimeUtc;LastWriteTimeUtc=$Cached.LastWriteTimeUtc;LastAccessTimeUtc=$Cached.LastAccessTimeUtc;
        BadStart=[int64]-1;BadEnd=[int64]-1;PhysicalExtents=@($Cached.PhysicalExtents)
    }
}

function Invoke-GoodCopy {
    Assert-Administrator
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'}
    if([string]::IsNullOrWhiteSpace($Source)){$Source=Read-Host 'Source drive/path (for example E:\)'}
    if([string]::IsNullOrWhiteSpace($Destination)){$Destination=Read-Host 'Destination drive/path (for example F:\)'}
    if([string]::IsNullOrWhiteSpace($Source) -or [string]::IsNullOrWhiteSpace($Destination)){throw 'Source and destination are required.'}
    $state=Load-MapFile -Path $Map
    [void](Use-MapTimeoutSettings -State $state)
    if([int]$state.FormatVersion -ne 4 -or [string]$state.Algorithm -ne 'GoodFirstRecoveryGated'){throw 'Copy expects a recovery-gated GoodFirst FormatVersion 4 map.'}
    Ensure-ProgressState -State $state
    $src=Get-VolumeContextForCopy -Path $Source
    $resolvedDestination=Resolve-BootSystemDestinationRoot -Path $Destination
    if($resolvedDestination -ine [IO.Path]::GetFullPath($Destination)){Write-Host ("Boot/system root protected; destination set to: {0}" -f $resolvedDestination) -ForegroundColor Yellow}
    $Destination=$resolvedDestination
    $dst=Get-VolumeContextForCopy -Path $Destination
    if([string]$src.FileSystem -ne 'NTFS'){throw "Source $($src.DriveLetter): must be NTFS for MFT/extent mapping."}
    if([int]$src.DiskNumber -ne [int]$state.Disk.Number){throw "Source $($src.DriveLetter): is on PhysicalDrive$($src.DiskNumber), but map belongs to PhysicalDrive$($state.Disk.Number)."}
    $volumeRoot=([string]$src.DriveLetter)+':\'
    $sourceRoot=$src.FullPath.TrimEnd('\')+'\'
    $destRoot=$dst.FullPath.TrimEnd('\')+'\'
    if($sourceRoot -ieq $destRoot){throw 'Source and destination cannot be the same path.'}
    if(-not [IO.Directory]::Exists($destRoot)){[void][IO.Directory]::CreateDirectory($destRoot)}
    [string]$sourcePrefix=''
    if($sourceRoot.Length -gt $volumeRoot.Length){$sourcePrefix=$sourceRoot.Substring($volumeRoot.Length).Trim('\')}
    [int64]$cluster=$src.ClusterBytes
    if($cluster -le 0){throw 'Could not determine NTFS allocation unit size.'}
    $bad=@($state.BadRanges)
    $report=Get-CopyReportPath -MapPath $Map
    $extentCachePath=Get-ExtentCachePath -MapPath $Map
    $runId=New-AdaptiveRunId;[int64]$copyStartRevision=Get-MapRevision -State $state;[int64]$copyGeneration=Get-RecoveryGeneration -State $state
    [IO.File]::WriteAllText($report,("AdaptiveDisk Copy Report`r`nRunId: {0}`r`nStarted: {1:o}`r`nSource: {2}`r`nDestination: {3}`r`nMap: {4}`r`nMapRevision: {5}`r`nRecoveryGeneration: {6}`r`nExtent cache: {7}`r`nInventory: NTFS MFT / persistent physical extents`r`n" -f $runId,[DateTime]::Now,$sourceRoot,$destRoot,(Resolve-LocalFilePath -Path $Map),$copyStartRevision,$copyGeneration,$extentCachePath),[Text.UTF8Encoding]::new($false))

    Write-Host ''
    Write-Host 'AdaptiveDisk Copy' -ForegroundColor Cyan
    Write-Host "Source:      $sourceRoot  (PhysicalDrive$($src.DiskNumber), $($src.FileSystem), cluster $(Format-Bytes $cluster))"
    Write-Host "Destination: $destRoot"
    Write-Host "Map depth:   $([int]$state.Progress.LastCompletedDepth) | BAD bands: $($bad.Count)"
    Write-Host "Inventory:   NTFS MFT -> persistent extents -> BAD intersection"
    Write-Host "Copy order:  physical disk order"
    Write-Host "Runtime map: raw-confirm + local refine + immediate JSON update"
    Write-Host "Extent cache: $extentCachePath"
    Write-Host "Report:      $report"
    Write-Host ''

    [int64]$copiedFiles=0;[int64]$copiedBytes=0;[int64]$existing=0;[int64]$errors=0
    [int64]$skippedBad=0;[int64]$skippedBadBytes=0;[int64]$skippedMap=0;[int64]$skippedMapBytes=0
    [int64]$runtimeBadDiscoveries=0;[int64]$runtimeBadSkippedFiles=0;[int64]$runtimeBadSkippedBytes=0
    [int64]$systemExcluded=0;[int64]$reparseExcluded=0;[int64]$dirsCreated=0
    [int64]$cacheHits=0;[int64]$cacheRefresh=0;[int64]$cacheMetadataFallback=0;[int64]$existingExtentBypass=0
    [int64]$recoveryRecovered=0;[int64]$recoveryReclassifiedBad=0;[int64]$recoveryUnresolved=0
    $retryQueue=[System.Collections.Generic.List[object]]::new()
    $watch=[Diagnostics.Stopwatch]::StartNew()

    Write-Host 'Enumerating NTFS MFT...' -ForegroundColor DarkCyan
    $mft=[AdaptiveDiskCopyNativeV065.NtfsFileTools]::EnumerateMft([string]$src.DriveLetter)
    $entries=@($mft.Entries)
    Write-Host ("MFT ready: {0:N0} records | {1:N0} resolved entries | {2:N0} unresolved | {3}" -f [int]$mft.RawRecordCount,$entries.Count,[int]$mft.UnresolvedPathCount,(Format-ScanDuration $watch.Elapsed.TotalSeconds)) -ForegroundColor Cyan
    if([int]$mft.UnsupportedRecordCount -gt 0){Write-Host ("MFT note: {0:N0} unsupported non-v2 USN records were ignored." -f [int]$mft.UnsupportedRecordCount) -ForegroundColor DarkYellow}

    $cacheResult=Read-ExtentCache -Path $extentCachePath -SourceContext $src
    if($null -eq $cacheResult){
        $cacheByFrn=New-ExtentCacheDictionary
        Write-Host 'Extent cache: no cache yet; this run will build it once.' -ForegroundColor DarkYellow
    }elseif(-not [bool]$cacheResult.Valid){
        $cacheByFrn=New-ExtentCacheDictionary
        Write-Host ("Extent cache: ignored ({0}); rebuilding." -f $cacheResult.Reason) -ForegroundColor DarkYellow
    }else{
        $cacheByFrn=$cacheResult.ByFrn
        Write-Host ("Extent cache: loaded {0:N0} physical mappings." -f $cacheByFrn.Count) -ForegroundColor Green
    }
    [bool]$cacheDirty=$false

    # Filter current MFT state to the requested source subtree. MFT enumeration is the cheap freshness check;
    # expensive physical extent IOCTLs are reused by full FRN identity; USN match is the fast path, while stable source metadata permits reuse across read/LastAccess-only USN changes.
    $userEntries=[System.Collections.Generic.List[object]]::new()
    foreach($e in $entries){
        if(Test-MftSystemRelativePath -Entry $e){$systemExcluded++;continue}
        if([bool]$e.IsReparsePoint){$reparseExcluded++;continue}
        [string]$rel=[string]$e.RelativePath
        if([string]::IsNullOrEmpty($rel)){continue}
        if(-not [string]::IsNullOrEmpty($sourcePrefix)){
            if($rel -ieq $sourcePrefix){$rel=''}
            elseif($rel.StartsWith($sourcePrefix+'\',[StringComparison]::OrdinalIgnoreCase)){$rel=$rel.Substring($sourcePrefix.Length+1)}
            else{continue}
        }
        if([string]::IsNullOrEmpty($rel)){continue}
        $userEntries.Add([pscustomobject]@{Entry=$e;RelativePath=$rel})
    }

    $dirEntries=@($userEntries | Where-Object {[bool]$_.Entry.IsDirectory} | Sort-Object RelativePath)
    foreach($d in $dirEntries){
        try{
            $destDir=Join-Path $destRoot $d.RelativePath
            if(-not [IO.Directory]::Exists($destDir)){[void][IO.Directory]::CreateDirectory($destDir)}
            $dirsCreated++
        }catch{
            $errors++;Write-Host ("ERROR DIR {0}: {1}" -f $d.RelativePath,$_.Exception.Message) -ForegroundColor Red
            Write-CopyReportLine -Path $report -Line ("ERROR DIR`t{0}`t{1}" -f $d.RelativePath,$_.Exception.Message)
        }
    }

    $fileEntries=@($userEntries | Where-Object {-not [bool]$_.Entry.IsDirectory})
    $mapped=[System.Collections.Generic.List[object]]::new()
    $badFiles=[System.Collections.Generic.List[object]]::new()
    $unknownFiles=[System.Collections.Generic.List[object]]::new()
    [int64]$goodBytes=0;[int64]$badBytes=0;[int64]$unknownBytes=0;[int64]$residentFiles=0;[int64]$existingPre=0;[int64]$existingPreBytes=0
    $mapWatch=[Diagnostics.Stopwatch]::StartNew();[double]$lastMapOutput=-999
    Write-Host ("Resolving physical extents for {0:N0} files (persistent cache enabled)..." -f $fileEntries.Count) -ForegroundColor DarkCyan
    [int64]$mappedDone=0
    foreach($x in $fileEntries){
        $mappedDone++
        [string]$relative=[string]$x.RelativePath
        [string]$volumeRelative=[string]$x.Entry.RelativePath
        [string]$full=Join-Path $volumeRoot $volumeRelative
        [UInt64]$frn=[UInt64]$x.Entry.FileReferenceNumber
        [int64]$usn=[int64]$x.Entry.Usn
        [string]$cacheKey=[string]$frn
        $cached=$null;$canReuse=$false
        [int64]$length=0
        try{
            # Cheap metadata comes first. Existing destination files never need an extent IOCTL.
            $fi=[IO.FileInfo]::new($full);$length=[int64]$fi.Length
            $preTarget=Join-Path $destRoot $relative
            $preExisting=$false
            try{
                if([IO.File]::Exists($preTarget)){
                    $preDi=[IO.FileInfo]::new($preTarget)
                    if([int64]$preDi.Length -eq $length -and [Math]::Abs([double]($preDi.LastWriteTimeUtc.Ticks-$fi.LastWriteTimeUtc.Ticks)) -le [TimeSpan]::FromSeconds(2).Ticks){$preExisting=$true}
                }
            }catch{}
            if($preExisting){$existingPre++;$existingPreBytes+=$length;$existingExtentBypass++;continue}

            if($cacheByFrn.ContainsKey($cacheKey)){
                $cached=$cacheByFrn[$cacheKey]
                if([int64]$cached.Usn -eq $usn){
                    $canReuse=$true
                }elseif(Test-CachedExtentMetadata -Cached $cached -FileInfo $fi){
                    # USN may advance from read/LastAccess metadata without changing allocation.
                    # Full FRN (record+sequence) plus stable allocation-relevant metadata is sufficient to reuse extents.
                    $canReuse=$true;$cacheMetadataFallback++
                    $cached.Usn=$usn;$cached.LastAccessTimeUtc=$fi.LastAccessTimeUtc;$cached.Attributes=$fi.Attributes
                    $cacheDirty=$true
                }
            }

            if($canReuse){
                $obj=New-CopyItemFromCachedExtent -Cached $cached -MftEntry $x.Entry -FullName $full -RelativePath $relative
                $cacheHits++
            }else{
                $layout=Get-FileMapClassification -Path $full -PartitionOffset ([int64]$src.PartitionOffset) -ClusterBytes $cluster -BadRanges $bad
                $obj=[pscustomobject]@{
                    FullName=$full;RelativePath=$relative;VolumeRelativePath=$volumeRelative;FileReferenceNumber=$frn;Usn=$usn;Length=$length;
                    FirstPhysicalStart=[int64]$layout.FirstPhysicalStart;Resident=[bool]$layout.Resident;Attributes=$fi.Attributes;
                    CreationTimeUtc=$fi.CreationTimeUtc;LastWriteTimeUtc=$fi.LastWriteTimeUtc;LastAccessTimeUtc=$fi.LastAccessTimeUtc;
                    BadStart=[int64]-1;BadEnd=[int64]-1;PhysicalExtents=@($layout.PhysicalExtents)
                }
                $cacheByFrn[$cacheKey]=[pscustomobject]@{
                    FileReferenceNumber=$frn;Usn=$usn;Length=$length;FirstPhysicalStart=[int64]$layout.FirstPhysicalStart;Resident=[bool]$layout.Resident;Attributes=$fi.Attributes;
                    CreationTimeUtc=$fi.CreationTimeUtc;LastWriteTimeUtc=$fi.LastWriteTimeUtc;LastAccessTimeUtc=$fi.LastAccessTimeUtc;PhysicalExtents=@($layout.PhysicalExtents)
                }
                $cacheRefresh++;$cacheDirty=$true
            }

            $liveClass=Test-CopyItemAgainstBadRanges -Item $obj -BadRanges $bad
            if($liveClass.Intersects){
                $obj.BadStart=[int64]$liveClass.BadStart;$obj.BadEnd=[int64]$liveClass.BadEnd
                $badFiles.Add($obj);$badBytes+=$length
            }else{
                $mapped.Add($obj);$goodBytes+=$length;if([bool]$obj.Resident){$residentFiles++}
            }
        }catch{
            $unknownFiles.Add([pscustomobject]@{FullName=$full;RelativePath=$relative;Length=$length;Message=$_.Exception.Message})
            $unknownBytes+=$length
        }
        [double]$now=$mapWatch.Elapsed.TotalSeconds
        if(($now-$lastMapOutput) -ge 2.0){
            $lastMapOutput=$now
            [double]$pct=if($fileEntries.Count -gt 0){100.0*$mappedDone/$fileEntries.Count}else{100.0}
            Write-Host ("Extent resolve {0:N1}% | existing {1:N0} | cache {2:N0} | fresh {3:N0} | {4}" -f $pct,$existingExtentBypass,$cacheHits,$cacheRefresh,(Get-InventoryTimingText -Watch $mapWatch -Done $mappedDone -Total $fileEntries.Count)) -ForegroundColor DarkCyan
        }
    }
    $mapWatch.Stop()

    if($cacheDirty -or $null -eq $cacheResult -or -not [bool]$cacheResult.Valid){
        Write-Host ("Saving extent cache: {0:N0} mappings..." -f $cacheByFrn.Count) -ForegroundColor DarkCyan
        Write-ExtentCache -Path $extentCachePath -SourceContext $src -ByFrn $cacheByFrn
        Write-Host ("Extent cache saved: {0}" -f $extentCachePath) -ForegroundColor Green
    }
    Write-Host ("Extent cache result: existing bypass {0:N0} | reused {1:N0} (metadata fallback {2:N0}) | freshly mapped {3:N0}" -f $existingExtentBypass,$cacheHits,$cacheMetadataFallback,$cacheRefresh) -ForegroundColor Cyan
    Write-CopyReportLine -Path $report -Line ("EXTENT CACHE`tEXISTING_BYPASS=$existingExtentBypass`tREUSED=$cacheHits`tMETADATA_FALLBACK=$cacheMetadataFallback`tFRESH=$cacheRefresh`tCACHE_RECORDS=$($cacheByFrn.Count)`tPATH=$extentCachePath")

    $existing=$existingPre
    $skippedBad=[int64]$badFiles.Count;$skippedBadBytes=$badBytes
    $skippedMap=[int64]$unknownFiles.Count;$skippedMapBytes=$unknownBytes
    foreach($b in $badFiles){
        Write-Host ("SKIP BAD  {0} | intersects {1}-{2}" -f $b.RelativePath,(Format-Bytes ([int64]$b.BadStart)),(Format-Bytes ([int64]$b.BadEnd))) -ForegroundColor DarkRed
        Write-CopyReportLine -Path $report -Line ("SKIP BAD`t{0}`t{1}`t{2}" -f $b.RelativePath,$b.Length,[int64]$b.BadStart)
    }
    foreach($u in $unknownFiles){
        Write-Host ("SKIP MAP  {0} | {1}" -f $u.RelativePath,$u.Message) -ForegroundColor Red
        Write-CopyReportLine -Path $report -Line ("SKIP MAP`t{0}`t{1}" -f $u.RelativePath,$u.Message)
    }

    $copyItems=@($mapped | Sort-Object @{Expression={if([int64]$_.FirstPhysicalStart -eq [int64]::MaxValue){[int64]::MaxValue}else{[int64]$_.FirstPhysicalStart}}},RelativePath)
    [int64]$totalWorkBytes=$goodBytes
    Write-Host ''
    Write-Host 'Pre-copy report' -ForegroundColor Cyan
    Write-Host ("Files fully GOOD:   {0:N0} | {1}" -f $mapped.Count,(Format-Bytes $goodBytes)) -ForegroundColor Green
    Write-Host ("Already complete:   {0:N0} | {1}" -f $existingPre,(Format-Bytes $existingPreBytes)) -ForegroundColor DarkGreen
    Write-Host ("Files touching BAD: {0:N0} | {1}" -f $badFiles.Count,(Format-Bytes $badBytes)) -ForegroundColor Red
    Write-Host ("Files unmapped:     {0:N0} | {1}" -f $unknownFiles.Count,(Format-Bytes $unknownBytes)) -ForegroundColor DarkYellow
    Write-Host ("Resident files:     {0:N0}" -f $residentFiles)
    Write-Host ("Extent cache:       existing bypass {0:N0} | reused {1:N0} | fresh {2:N0}" -f $existingExtentBypass,$cacheHits,$cacheRefresh)
    Write-Host ("Directories:        {0:N0} | system entries excluded {1:N0} | reparse excluded {2:N0}" -f $dirEntries.Count,$systemExcluded,$reparseExcluded)
    Write-CopyReportLine -Path $report -Line ("PRECOPY`tGOOD_FILES={0}`tGOOD_BYTES={1}`tEXISTING_FILES=$existingPre`tEXISTING_BYTES=$existingPreBytes`tBAD_FILES={2}`tBAD_BYTES={3}`tUNMAPPED_FILES={4}`tUNMAPPED_BYTES={5}`tRESIDENT={6}`tCACHE_EXISTING_BYPASS=$existingExtentBypass`tCACHE_REUSED=$cacheHits`tCACHE_METADATA_FALLBACK=$cacheMetadataFallback`tCACHE_FRESH=$cacheRefresh" -f $mapped.Count,$goodBytes,$badFiles.Count,$badBytes,$unknownFiles.Count,$unknownBytes,$residentFiles)
    Write-Host ''

    Initialize-CopyEta -Watch $watch -TotalBytes $totalWorkBytes
    foreach($item in $copyItems){
        [int64]$length=[int64]$item.Length
        [string]$relative=[string]$item.RelativePath
        $target=Join-Path $destRoot $relative
        $parent=[IO.Path]::GetDirectoryName($target);if(-not [IO.Directory]::Exists($parent)){[void][IO.Directory]::CreateDirectory($parent)}
        $liveHit=Test-CopyItemAgainstBadRanges -Item $item -BadRanges $state.BadRanges
        if($liveHit.Intersects){
            $skippedBad++;$skippedBadBytes+=$length;$runtimeBadSkippedFiles++;$runtimeBadSkippedBytes+=$length;Complete-CopyEtaWork -Bytes $length
            Write-Host (("SKIP BAD  {0} | runtime map intersects {1}-{2}" -f $relative,(Format-Bytes ([int64]$liveHit.BadStart)),(Format-Bytes ([int64]$liveHit.BadEnd)))+(Get-CopyTimingSuffix)) -ForegroundColor DarkRed
            Write-CopyReportLine -Path $report -Line ("SKIP BAD RUNTIME`t{0}`t{1}`t{2}`t{3}" -f $relative,$length,$liveHit.BadStart,$liveHit.BadEnd)
            continue
        }
        $already=$false
        try{
            if([IO.File]::Exists($target)){
                $di=[IO.FileInfo]::new($target)
                if([int64]$di.Length -eq $length -and [Math]::Abs([double]($di.LastWriteTimeUtc.Ticks-$item.LastWriteTimeUtc.Ticks)) -le [TimeSpan]::FromSeconds(2).Ticks){$already=$true}
            }
        }catch{}
        if($already){$existing++;Complete-CopyEtaWork -Bytes $length;continue}
        $tempTarget=$target+'.adaptive-part'
        try{
            if([IO.File]::Exists($tempTarget)){try{[IO.File]::SetAttributes($tempTarget,[IO.FileAttributes]::Normal)}catch{};try{[IO.File]::Delete($tempTarget)}catch{}}
            $r=[AdaptiveDiskCopyNativeV065.NtfsFileTools]::CopyFileTimed($item.FullName,$tempTarget,4MB,$TimeoutMs,$CancelWaitMs)
            if([string]$r.Status -eq 'Good'){
                try{[IO.File]::SetCreationTimeUtc($tempTarget,$item.CreationTimeUtc);[IO.File]::SetLastWriteTimeUtc($tempTarget,$item.LastWriteTimeUtc);[IO.File]::SetLastAccessTimeUtc($tempTarget,$item.LastAccessTimeUtc);[IO.File]::SetAttributes($tempTarget,$item.Attributes)}catch{}
                if([IO.File]::Exists($target)){
                    try{[IO.File]::SetAttributes($target,[IO.FileAttributes]::Normal)}catch{}
                    try{[IO.File]::Replace($tempTarget,$target,$null)}catch{[IO.File]::Delete($target);[IO.File]::Move($tempTarget,$target)}
                }else{[IO.File]::Move($tempTarget,$target)}
                $copiedFiles++;$copiedBytes+=$length;Complete-CopyEtaWork -Bytes $length
                Write-Host (("COPY      {0} | {1}" -f $relative,(Format-Bytes $length))+(Get-CopyTimingSuffix)) -ForegroundColor Green
            }else{
                $errors++;try{if([IO.File]::Exists($tempTarget)){[IO.File]::Delete($tempTarget)}}catch{}
                Complete-CopyEtaWork -Bytes $length
                $failedDisplay=Format-Bytes ([int64][Math]::Max([int64]0,[int64]$r.FailedFileOffset))
                Write-Host (("SKIP READ {0} | {1} at file offset {2} | {3}" -f $relative,$r.Status,$failedDisplay,$r.Message)+(Get-CopyTimingSuffix)) -ForegroundColor Red
                Write-CopyReportLine -Path $report -Line ("SKIP READ`t{0}`t{1}`t{2}`t{3}" -f $relative,$r.Status,$r.FailedFileOffset,$r.Message)
                if([string]$r.Status -in @('FatalTimeout','Timeout','ReadError')){
                    try{
                        $mapUpdate=Invoke-CopyRuntimeMapUpdate -State $state -Item $item -CopyResult $r -SourceContext $src -MapPath $Map -ReportPath $report
                        if($mapUpdate.Updated){$runtimeBadDiscoveries++}
                    }catch{
                        Write-Host (("MAP UPDATE ERROR {0}: {1}" -f $relative,$_.Exception.Message)+(Get-CopyTimingSuffix)) -ForegroundColor Red
                        Write-CopyReportLine -Path $report -Line ("MAP UPDATE ERROR`t{0}`t{1}" -f $relative,$_.Exception.Message)
                    }
                    # Keep only source-read failures for the automatic recovery pass. The physical extents
                    # are already in RAM, so this does not require another MFT/extent inventory.
                    $retryQueue.Add($item)
                }
            }
        }catch{
            $errors++;try{if($null -ne $tempTarget -and [IO.File]::Exists($tempTarget)){[IO.File]::Delete($tempTarget)}}catch{}
            Complete-CopyEtaWork -Bytes $length
            Write-Host (("ERROR COPY {0}: {1}" -f $relative,$_.Exception.Message)+(Get-CopyTimingSuffix)) -ForegroundColor Red
            Write-CopyReportLine -Path $report -Line ("ERROR COPY`t{0}`t{1}" -f $relative,$_.Exception.Message)
        }
    }

    # Automatic recovery pass: retry only source-read failures from pass 1. By this point the JSON
    # already contains every raw-confirmed BAD discovery from the primary pass. Reclassify against that
    # final map first, then retry only files that are still physically outside all known BAD ranges.
    if($retryQueue.Count -gt 0){
        Write-Host ''
        Write-Host ("Recovery pass: {0:N0} source-read failures from primary copy." -f $retryQueue.Count) -ForegroundColor Cyan
        Write-CopyReportLine -Path $report -Line ("RECOVERY START`tCANDIDATES={0}" -f $retryQueue.Count)
        $recoveryWatch=[Diagnostics.Stopwatch]::StartNew()
        [int64]$recoveryBytes=0
        foreach($ri in $retryQueue){$recoveryBytes+=[int64]$ri.Length}
        Initialize-CopyEta -Watch $recoveryWatch -TotalBytes $recoveryBytes
        $retryUnresolved=[System.Collections.Generic.List[object]]::new()

        foreach($item in $retryQueue){
            [int64]$length=[int64]$item.Length
            [string]$relative=[string]$item.RelativePath
            $target=Join-Path $destRoot $relative

            $liveHit=Test-CopyItemAgainstBadRanges -Item $item -BadRanges $state.BadRanges
            if($liveHit.Intersects){
                if($errors -gt 0){$errors--}
                $skippedBad++;$skippedBadBytes+=$length;$runtimeBadSkippedFiles++;$runtimeBadSkippedBytes+=$length;$recoveryReclassifiedBad++
                Complete-CopyEtaWork -Bytes $length
                Write-Host (("RECOV BAD {0} | final map intersects {1}-{2}" -f $relative,(Format-Bytes ([int64]$liveHit.BadStart)),(Format-Bytes ([int64]$liveHit.BadEnd)))+(Get-CopyTimingSuffix)) -ForegroundColor DarkRed
                Write-CopyReportLine -Path $report -Line ("RECOVERY SKIP BAD`t{0}`t{1}`t{2}`t{3}" -f $relative,$length,$liveHit.BadStart,$liveHit.BadEnd)
                continue
            }

            $already=$false
            try{
                if([IO.File]::Exists($target)){
                    $di=[IO.FileInfo]::new($target)
                    if([int64]$di.Length -eq $length -and [Math]::Abs([double]($di.LastWriteTimeUtc.Ticks-$item.LastWriteTimeUtc.Ticks)) -le [TimeSpan]::FromSeconds(2).Ticks){$already=$true}
                }
            }catch{}
            if($already){
                if($errors -gt 0){$errors--}
                $existing++;$recoveryRecovered++;Complete-CopyEtaWork -Bytes $length
                Write-CopyReportLine -Path $report -Line ("RECOVERY EXISTING`t{0}`t{1}" -f $relative,$length)
                continue
            }

            $tempTarget=$target+'.adaptive-part'
            try{
                $parent=[IO.Path]::GetDirectoryName($target);if(-not [IO.Directory]::Exists($parent)){[void][IO.Directory]::CreateDirectory($parent)}
                if([IO.File]::Exists($tempTarget)){try{[IO.File]::SetAttributes($tempTarget,[IO.FileAttributes]::Normal)}catch{};try{[IO.File]::Delete($tempTarget)}catch{}}
                $r=[AdaptiveDiskCopyNativeV065.NtfsFileTools]::CopyFileTimed($item.FullName,$tempTarget,4MB,$TimeoutMs,$CancelWaitMs)
                if([string]$r.Status -eq 'Good'){
                    try{[IO.File]::SetCreationTimeUtc($tempTarget,$item.CreationTimeUtc);[IO.File]::SetLastWriteTimeUtc($tempTarget,$item.LastWriteTimeUtc);[IO.File]::SetLastAccessTimeUtc($tempTarget,$item.LastAccessTimeUtc);[IO.File]::SetAttributes($tempTarget,$item.Attributes)}catch{}
                    if([IO.File]::Exists($target)){
                        try{[IO.File]::SetAttributes($target,[IO.FileAttributes]::Normal)}catch{}
                        try{[IO.File]::Replace($tempTarget,$target,$null)}catch{[IO.File]::Delete($target);[IO.File]::Move($tempTarget,$target)}
                    }else{[IO.File]::Move($tempTarget,$target)}
                    if($errors -gt 0){$errors--}
                    $copiedFiles++;$copiedBytes+=$length;$recoveryRecovered++;Complete-CopyEtaWork -Bytes $length
                    Write-Host (("RECOV COPY {0} | {1}" -f $relative,(Format-Bytes $length))+(Get-CopyTimingSuffix)) -ForegroundColor Green
                    Write-CopyReportLine -Path $report -Line ("RECOVERY COPY`t{0}`t{1}" -f $relative,$length)
                }else{
                    try{if([IO.File]::Exists($tempTarget)){[IO.File]::Delete($tempTarget)}}catch{}
                    Complete-CopyEtaWork -Bytes $length
                    Write-Host (("RECOV FAIL {0} | {1} at file offset {2}" -f $relative,$r.Status,(Format-Bytes ([int64][Math]::Max([int64]0,[int64]$r.FailedFileOffset))) )+(Get-CopyTimingSuffix)) -ForegroundColor Red
                    Write-CopyReportLine -Path $report -Line ("RECOVERY FAIL`t{0}`t{1}`t{2}`t{3}" -f $relative,$r.Status,$r.FailedFileOffset,$r.Message)
                    [bool]$updated=$false
                    if([string]$r.Status -in @('FatalTimeout','Timeout','ReadError')){
                        try{
                            $mapUpdate=Invoke-CopyRuntimeMapUpdate -State $state -Item $item -CopyResult $r -SourceContext $src -MapPath $Map -ReportPath $report
                            if($mapUpdate.Updated){$runtimeBadDiscoveries++;$updated=$true}
                        }catch{
                            Write-Host (("MAP UPDATE ERROR {0}: {1}" -f $relative,$_.Exception.Message)+(Get-CopyTimingSuffix)) -ForegroundColor Red
                            Write-CopyReportLine -Path $report -Line ("MAP UPDATE ERROR`t{0}`t{1}" -f $relative,$_.Exception.Message)
                        }
                    }
                    $afterHit=Test-CopyItemAgainstBadRanges -Item $item -BadRanges $state.BadRanges
                    if($afterHit.Intersects){
                        if($errors -gt 0){$errors--}
                        $skippedBad++;$skippedBadBytes+=$length;$runtimeBadSkippedFiles++;$runtimeBadSkippedBytes+=$length;$recoveryReclassifiedBad++
                        Write-Host (("RECOV BAD {0} | newly learned map intersects {1}-{2}" -f $relative,(Format-Bytes ([int64]$afterHit.BadStart)),(Format-Bytes ([int64]$afterHit.BadEnd)))+(Get-CopyTimingSuffix)) -ForegroundColor DarkRed
                        Write-CopyReportLine -Path $report -Line ("RECOVERY SKIP BAD`t{0}`t{1}`t{2}`t{3}" -f $relative,$length,$afterHit.BadStart,$afterHit.BadEnd)
                    }else{$retryUnresolved.Add($item)}
                }
            }catch{
                try{if($null -ne $tempTarget -and [IO.File]::Exists($tempTarget)){[IO.File]::Delete($tempTarget)}}catch{}
                Complete-CopyEtaWork -Bytes $length
                Write-Host (("RECOV ERROR {0}: {1}" -f $relative,$_.Exception.Message)+(Get-CopyTimingSuffix)) -ForegroundColor Red
                Write-CopyReportLine -Path $report -Line ("RECOVERY ERROR`t{0}`t{1}" -f $relative,$_.Exception.Message)
                $retryUnresolved.Add($item)
            }
        }

        # A BAD range found late in recovery may cover a file that failed earlier in the same recovery pass.
        # Reclassify those once more without another data read.
        $finalUnresolved=[System.Collections.Generic.List[object]]::new()
        foreach($item in $retryUnresolved){
            $hit=Test-CopyItemAgainstBadRanges -Item $item -BadRanges $state.BadRanges
            if($hit.Intersects){
                if($errors -gt 0){$errors--}
                [int64]$length=[int64]$item.Length
                $skippedBad++;$skippedBadBytes+=$length;$runtimeBadSkippedFiles++;$runtimeBadSkippedBytes+=$length;$recoveryReclassifiedBad++
                Write-CopyReportLine -Path $report -Line ("RECOVERY FINAL BAD`t{0}`t{1}`t{2}`t{3}" -f $item.RelativePath,$length,$hit.BadStart,$hit.BadEnd)
            }else{$finalUnresolved.Add($item)}
        }
        $recoveryUnresolved=[int64]$finalUnresolved.Count
        $recoveryWatch.Stop()
        Write-Host ("Recovery complete: recovered {0:N0} | reclassified BAD {1:N0} | unresolved {2:N0} | {3}" -f $recoveryRecovered,$recoveryReclassifiedBad,$recoveryUnresolved,(Format-ScanDuration $recoveryWatch.Elapsed.TotalSeconds)) -ForegroundColor Cyan
        Write-CopyReportLine -Path $report -Line ("RECOVERY END`tRECOVERED=$recoveryRecovered`tRECLASSIFIED_BAD=$recoveryReclassifiedBad`tUNRESOLVED=$recoveryUnresolved")
    }

    $watch.Stop()
    $summary=("Completed in {0}`r`nCopied: {1:N0} files / {2}`r`nExisting: {3:N0}`r`nSkipped BAD: {4:N0} files / {5}`r`nSkipped unmapped: {6:N0} files / {7}`r`nErrors: {8:N0}`r`nRuntime BAD discoveries: {12:N0}`r`nRuntime-map skipped: {13:N0} files / {14}`r`nRecovery retry candidates: {17:N0}`r`nRecovered on retry: {18:N0}`r`nRecovery reclassified BAD: {19:N0}`r`nRecovery unresolved: {20:N0}`r`nDirectories: {9:N0}`r`nSystem entries excluded: {10:N0}`r`nReparse entries excluded: {11:N0}`r`nExisting extent lookups bypassed: {21:N0}`r`nExtent cache reused: {15:N0}`r`nExtent cache metadata fallback: {22:N0}`r`nExtent mappings refreshed: {16:N0}" -f (Format-ScanDuration $watch.Elapsed.TotalSeconds),$copiedFiles,(Format-Bytes $copiedBytes),$existing,$skippedBad,(Format-Bytes $skippedBadBytes),$skippedMap,(Format-Bytes $skippedMapBytes),$errors,$dirsCreated,$systemExcluded,$reparseExcluded,$runtimeBadDiscoveries,$runtimeBadSkippedFiles,(Format-Bytes $runtimeBadSkippedBytes),$cacheHits,$cacheRefresh,$retryQueue.Count,$recoveryRecovered,$recoveryReclassifiedBad,$recoveryUnresolved,$existingExtentBypass,$cacheMetadataFallback)
    Write-CopyReportLine -Path $report -Line ''
    Write-CopyReportLine -Path $report -Line ("FINAL STATE`tRUN_ID=$runId`tMAP_REVISION=$(Get-MapRevision -State $state)`tRECOVERY_GENERATION=$(Get-RecoveryGeneration -State $state)`tERRORS=$errors`tUNRESOLVED=$recoveryUnresolved")
    Write-CopyReportLine -Path $report -Line $summary
    Write-Host '';Write-Host $summary -ForegroundColor Cyan
}



function Get-ArRecoveryRoot {
    param([Parameter(Mandatory=$true)][string]$DestinationPath)
    $full=(Resolve-LocalFilePath -Path $DestinationPath).TrimEnd('\')
    if([IO.Path]::GetFileName($full) -ieq 'ar'){return ($full+'\')}
    return ((Join-Path $full 'ar').TrimEnd('\')+'\')
}

function Get-SurgicalReportPath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath
    $dir=[IO.Path]::GetDirectoryName($full);$name=[IO.Path]::GetFileNameWithoutExtension($full)
    $stamp=[DateTime]::Now.ToString('yyyy-MM-dd_HH-mm-ss')
    return [IO.Path]::Combine($dir,($name+'.ar-recovery-'+$stamp+'.txt'))
}

function Merge-SurgicalRanges {
    param($Ranges)
    $arr=@($Ranges|Sort-Object StartBytes,EndBytesExclusive)
    if($arr.Count -eq 0){return @()}
    $out=[System.Collections.Generic.List[object]]::new()
    [int64]$s=[int64]$arr[0].StartBytes;[int64]$e=[int64]$arr[0].EndBytesExclusive
    for($i=1;$i -lt $arr.Count;$i++){
        [int64]$ns=[int64]$arr[$i].StartBytes;[int64]$ne=[int64]$arr[$i].EndBytesExclusive
        if($ns -le $e){if($ne -gt $e){$e=$ne};continue}
        $out.Add([pscustomobject]@{StartBytes=$s;EndBytesExclusive=$e});$s=$ns;$e=$ne
    }
    $out.Add([pscustomobject]@{StartBytes=$s;EndBytesExclusive=$e})
    return $out.ToArray()
}

function Get-PreviousSurgicalUnreadableBytes {
    param([string]$SidecarPath)
    if([string]::IsNullOrWhiteSpace($SidecarPath) -or -not [IO.File]::Exists($SidecarPath)){return $null}
    try{
        foreach($line in [IO.File]::ReadLines($SidecarPath)){
            if($line -match '^Unreadable bytes:\s*([0-9]+)\s*$'){return [int64]$Matches[1]}
        }
    }catch{}
    return $null
}

function Write-SurgicalSidecar {
    param(
        [Parameter(Mandatory=$true)][string]$Path,[Parameter(Mandatory=$true)][string]$SourcePath,
        [Parameter(Mandatory=$true)][string]$DestinationPath,[int64]$OriginalBytes,[int64]$RecoveredBytes,
        [Parameter(Mandatory=$true)]$UnreadableRanges,$Item=$null
    )
    [int64]$unreadable=[int64]0;foreach($r in @($UnreadableRanges)){$unreadable+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes}
    [double]$pct=if($OriginalBytes -le 0){100.0}else{100.0*([double]$RecoveredBytes/[double]$OriginalBytes)}
    $sb=[Text.StringBuilder]::new()
    [void]$sb.AppendLine('AdaptiveDisk surgical recovery')
    [void]$sb.AppendLine(('Generated: {0:o}' -f [DateTime]::Now))
    [void]$sb.AppendLine(('Source: {0}' -f $SourcePath))
    [void]$sb.AppendLine(('Destination: {0}' -f $DestinationPath))
    [void]$sb.AppendLine(('Original bytes: {0}' -f $OriginalBytes))
    [void]$sb.AppendLine(('Recovered bytes: {0}' -f $RecoveredBytes))
    [void]$sb.AppendLine(('Unreadable bytes: {0}' -f $unreadable))
    [void]$sb.AppendLine(('Recovery percent: {0:F6}' -f $pct))
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('Unreadable logical file ranges:')
    foreach($r in @($UnreadableRanges)){
        [int64]$len=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes
        [void]$sb.AppendLine(('  {0}-{1} ({2})' -f $r.StartBytes,$r.EndBytesExclusive,(Format-Bytes $len)))
        if($null -ne $Item){
            $phys=@(Get-PhysicalSegmentsForFileRange -Item $Item -FileOffset ([int64]$r.StartBytes) -Length $len)
            foreach($p in $phys){[void]$sb.AppendLine(('    physical {0}-{1}' -f $p.PhysicalStart,$p.PhysicalEnd))}
        }
    }
    [IO.File]::WriteAllText($Path,$sb.ToString(),[Text.UTF8Encoding]::new($false))
}


function Get-SurgicalBadLogicalRanges {
    param([Parameter(Mandatory=$true)]$Item,$BadRanges,[int64]$Length)
    $ranges=[System.Collections.Generic.List[object]]::new()
    if($null -eq $Item -or $Length -le 0){return @()}
    foreach($e in @($Item.PhysicalExtents)){
        [int64]$efs=[int64]$e.FileStartBytes;[int64]$efe=[Math]::Min([int64]$Length,[int64]$e.FileEndBytes)
        [int64]$eps=[int64]$e.PhysicalStart;[int64]$epe=[int64]$e.PhysicalEnd
        if($efe -le $efs -or $epe -le $eps){continue}
        foreach($r in @($BadRanges)){
            [int64]$rs=[int64]$r.StartBytes;[int64]$re=[int64]$r.EndBytesExclusive
            [int64]$os=[Math]::Max($eps,$rs);[int64]$oe=[Math]::Min($epe,$re)
            if($oe -le $os){continue}
            [int64]$ls=[int64]($efs+($os-$eps));[int64]$le=[int64]($efs+($oe-$eps))
            $ls=[Math]::Max([int64]0,$ls);$le=[Math]::Min([int64]$Length,$le)
            if($le -gt $ls){$ranges.Add([pscustomobject]@{StartBytes=$ls;EndBytesExclusive=$le})}
        }
    }
    return @(Merge-SurgicalRanges -Ranges $ranges.ToArray())
}

function Get-SurgicalGoodLogicalRanges {
    param($BadLogicalRanges,[int64]$Length)
    $out=[System.Collections.Generic.List[object]]::new();[int64]$cursor=0
    foreach($r in @(Merge-SurgicalRanges -Ranges $BadLogicalRanges)){
        [int64]$s=[Math]::Max([int64]0,[int64]$r.StartBytes);[int64]$e=[Math]::Min([int64]$Length,[int64]$r.EndBytesExclusive)
        if($s -gt $cursor){$out.Add([pscustomobject]@{StartBytes=$cursor;EndBytesExclusive=$s})}
        if($e -gt $cursor){$cursor=$e}
    }
    if($cursor -lt $Length){$out.Add([pscustomobject]@{StartBytes=$cursor;EndBytesExclusive=$Length})}
    return $out.ToArray()
}

function Invoke-SurgicalFastBlock {
    param(
        [Parameter(Mandatory=$true)][string]$SourcePath,[Parameter(Mandatory=$true)][IO.FileStream]$DestinationStream,
        [Parameter(Mandatory=$true)]$Context,[int64]$Offset,[int]$Length,$RawSession,$State,[int64]$DiskSize,[int]$SectorSize,[int64]$AvoidOffset=0,
        [switch]$DeferRecovery
    )
    if($Length -le 0){return [pscustomobject]@{Complete=$true;GoodBytes=[int64]0;FailedStart=$Offset;FailedLength=[int64]0;Status='Good'}}
    $rr=[AdaptiveDiskRecoveryNativeV080.FileRangeReader]::ReadRangeTimed($SourcePath,$Offset,$Length,$TimeoutMs,$CancelWaitMs)
    $Context.Attempts=[int64]$Context.Attempts+1
    [int64]$good=0
    if(([string]$rr.Status -eq 'Good' -or [string]$rr.Status -eq 'Partial') -and [int]$rr.BytesRead -gt 0){
        $DestinationStream.Position=$Offset;$DestinationStream.Write($rr.Data,0,[int]$rr.BytesRead)
        $good=[int64]$rr.BytesRead;$Context.RecoveredBytes=[int64]$Context.RecoveredBytes+$good
    }
    [bool]$complete=($good -eq [int64]$Length)
    [int64]$failed=[Math]::Max([int64]0,[int64]$Length-$good)
    if(-not $complete -and -not $DeferRecovery -and [string]$rr.Status -in @('FatalTimeout','Timeout') -and $null -ne $RawSession){
        Wait-CopyStorageReady -Session $RawSession -State $State -Length ([int](64KB)) -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
    }
    return [pscustomobject]@{Complete=$complete;GoodBytes=$good;FailedStart=[int64]($Offset+$good);FailedLength=$failed;Status=[string]$rr.Status}
}

function Invoke-SurgicalFileReadFast {
    param(
        [Parameter(Mandatory=$true)][string]$SourcePath,[Parameter(Mandatory=$true)][IO.FileStream]$DestinationStream,
        [Parameter(Mandatory=$true)]$Context,[int64]$Length,[Parameter(Mandatory=$true)]$Item,$BadRanges,
        $RawSession,$State,[int64]$DiskSize,[int]$SectorSize,[int64]$AvoidOffset=0,[string]$DisplayName='',
        $SourceContext,[string]$MapPath,[string]$RecoveryReportPath
    )
    if($Length -le 0){return}
    $bad=@(Get-SurgicalBadLogicalRanges -Item $Item -BadRanges $BadRanges -Length $Length)
    $good=@(Get-SurgicalGoodLogicalRanges -BadLogicalRanges $bad -Length $Length)
    [int64]$planned=[int64]0;foreach($r in $good){$planned+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes}
    [int64]$done=0

    # FAST means map-only salvage: never touch a logical span already known to map into BAD media.
    # Those spans stay zero-filled in the pre-sized destination file and are recorded as unreadable.
    foreach($r in $bad){
        [int64]$bs=[int64]$r.StartBytes;[int64]$be=[int64]$r.EndBytesExclusive
        if($be -gt $bs){
            $Context.Unreadable.Add([pscustomobject]@{StartBytes=$bs;EndBytesExclusive=$be})
            $Context.UnreadableBytes=[int64]$Context.UnreadableBytes+[int64]($be-$bs)
        }
    }

    # Read only logical spans that are outside the known BAD map.
    foreach($r in $good){
        [int64]$pos=[int64]$r.StartBytes;[int64]$end=[int64]$r.EndBytesExclusive
        while($pos -lt $end){
            [int]$req=[int][Math]::Min([int64](4MB),[int64]($end-$pos))
            $br=Invoke-SurgicalFastBlock -SourcePath $SourcePath -DestinationStream $DestinationStream -Context $Context -Offset $pos -Length $req -RawSession $RawSession -State $State -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset -DeferRecovery
            [int64]$nextPos=[int64]($pos+$req)
            if(-not $br.Complete -and [int64]$br.FailedLength -gt 0){
                [bool]$escaped=$false
                # A supposedly-GOOD span can still contain a small bad island that the sparse map never sampled.
                # Reuse the Copy runtime mapper: raw-confirm once, then absolute exponential escape + boundary refine.
                # Once the new island is known, jump over the entire logical intersection instead of timing out on
                # every following 4 MiB block in the same physical area.
                if($null -ne $SourceContext -and -not [string]::IsNullOrWhiteSpace($MapPath) -and -not [string]::IsNullOrWhiteSpace($RecoveryReportPath) -and [string]$br.Status -in @('FatalTimeout','Timeout','ReadError')){
                    try{
                        $fakeResult=[pscustomobject]@{Status=[string]$br.Status;FailedFileOffset=[int64]$br.FailedStart;FailedReadLength=[int64]$br.FailedLength}
                        $mapUpdate=Invoke-CopyRuntimeMapUpdate -State $State -Item $Item -CopyResult $fakeResult -SourceContext $SourceContext -MapPath $MapPath -ReportPath $RecoveryReportPath
                        if($mapUpdate.Updated){
                            $dynamicBad=@(Get-SurgicalBadLogicalRanges -Item $Item -BadRanges $State.BadRanges -Length $Length)
                            $hit=@($dynamicBad|Where-Object {[int64]$br.FailedStart -ge [int64]$_.StartBytes -and [int64]$br.FailedStart -lt [int64]$_.EndBytesExclusive}|Select-Object -First 1)
                            if($hit.Count -gt 0){
                                [int64]$zs=[Math]::Max([int64]$br.FailedStart,[int64]$hit[0].StartBytes)
                                [int64]$ze=[Math]::Min([int64]$Length,[int64]$hit[0].EndBytesExclusive)
                                if($ze -gt $zs){
                                    $Context.Unreadable.Add([pscustomobject]@{StartBytes=$zs;EndBytesExclusive=$ze})
                                    $Context.UnreadableBytes=[int64]$Context.UnreadableBytes+[int64]($ze-$zs)
                                    if($ze -gt $nextPos){$nextPos=$ze}
                                    Write-Host ("AR ESCAPE  {0} | new BAD island {1}-{2}; skipping ahead" -f $DisplayName,(Format-Bytes ([int64]$mapUpdate.RangeStart)),(Format-Bytes ([int64]$mapUpdate.RangeEnd))) -ForegroundColor Magenta
                                    $escaped=$true
                                }
                            }
                        }
                    }catch{Write-Host ("AR MAP WARN {0} | {1}" -f $DisplayName,$_.Exception.Message) -ForegroundColor DarkYellow}
                }
                if(-not $escaped){
                    # The runtime raw check already gates storage readiness. If it could not confirm a physical
                    # island, sacrifice only this failed chunk in FAST mode and keep moving.
                    $Context.Unreadable.Add([pscustomobject]@{StartBytes=[int64]$br.FailedStart;EndBytesExclusive=[int64]($br.FailedStart+$br.FailedLength)})
                    $Context.UnreadableBytes=[int64]$Context.UnreadableBytes+[int64]$br.FailedLength
                    if($null -eq $SourceContext -and [string]$br.Status -in @('FatalTimeout','Timeout') -and $null -ne $RawSession){
                        Wait-CopyStorageReady -Session $RawSession -State $State -Length ([int](64KB)) -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
                    }
                }
            }
            $done=[int64]($done+[Math]::Max([int64]0,[int64]($nextPos-$pos)))
            $pos=$nextPos
            if($planned -gt 0){Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("FAST GOOD-only | {0}/{1} | {2}" -f (Format-Bytes $done),(Format-Bytes $planned),$DisplayName) -PercentComplete ([Math]::Min(100,[int](100.0*$done/$planned)))}
        }
    }
    Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("FAST complete | {0}" -f $DisplayName) -PercentComplete 100
}

function Invoke-SurgicalFileReadEdge {
    param(
        [Parameter(Mandatory=$true)][string]$SourcePath,[Parameter(Mandatory=$true)][IO.FileStream]$DestinationStream,
        [Parameter(Mandatory=$true)]$Context,[int64]$Length,[Parameter(Mandatory=$true)]$Item,$BadRanges,
        $RawSession,$State,[int64]$DiskSize,[int]$SectorSize,[int64]$AvoidOffset=0,[string]$DisplayName=''
    )
    if($Length -le 0){return}
    $bad=@(Get-SurgicalBadLogicalRanges -Item $Item -BadRanges $BadRanges -Length $Length)
    $good=@(Get-SurgicalGoodLogicalRanges -BadLogicalRanges $bad -Length $Length)
    [int64]$planned=[int64]0;foreach($r in $good){$planned+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes};foreach($r in $bad){$planned+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes}
    [int64]$done=0
    # Pass A: copy only ranges that do not intersect the known BAD map.
    foreach($r in $good){
        [int64]$pos=[int64]$r.StartBytes;[int64]$end=[int64]$r.EndBytesExclusive
        while($pos -lt $end){
            [int]$req=[int][Math]::Min([int64](4MB),[int64]($end-$pos))
            $br=Invoke-SurgicalFastBlock -SourcePath $SourcePath -DestinationStream $DestinationStream -Context $Context -Offset $pos -Length $req -RawSession $RawSession -State $State -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
            if(-not $br.Complete -and [int64]$br.FailedLength -gt 0){$Context.Unreadable.Add([pscustomobject]@{StartBytes=[int64]$br.FailedStart;EndBytesExclusive=[int64]($br.FailedStart+$br.FailedLength)});$Context.UnreadableBytes=[int64]$Context.UnreadableBytes+[int64]$br.FailedLength}
            $pos=[int64]($pos+$req);$done=[int64]($done+$req)
            if($planned -gt 0){Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("FAST good-pass | {0} | {1}" -f (Format-Bytes $done),$DisplayName) -PercentComplete ([Math]::Min(99,[int](100.0*$done/$planned)))}
        }
    }
    # Pass B: trim each known BAD logical span from both edges. First failure on each side stops that side.
    foreach($r in $bad){
        [int64]$left=[int64]$r.StartBytes;[int64]$right=[int64]$r.EndBytesExclusive
        [int64]$span=[int64]($right-$left)
        [int]$unit=if($span -le 256KB){[int][Math]::Max([int64]$SectorSize,$span)}elseif($span -le 1MB){[int](256KB)}else{[int](1MB)}
        if($unit -le 0){$unit=[Math]::Max(512,$SectorSize)}
        # left edge
        while($left -lt $right){
            [int]$req=[int][Math]::Min([int64]$unit,[int64]($right-$left))
            $br=Invoke-SurgicalFastBlock -SourcePath $SourcePath -DestinationStream $DestinationStream -Context $Context -Offset $left -Length $req -RawSession $RawSession -State $State -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
            if($br.Complete){$left=[int64]($left+$req);$done=[int64]($done+$req);continue}
            if([int64]$br.GoodBytes -gt 0){$left=[int64]($left+[int64]$br.GoodBytes);$done=[int64]($done+[int64]$br.GoodBytes)}
            break
        }
        # right edge - only full successful blocks move inward; one failure ends this side.
        while($right -gt $left){
            [int]$req=[int][Math]::Min([int64]$unit,[int64]($right-$left));[int64]$off=[int64]($right-$req)
            if($off -le $left){break}
            $br=Invoke-SurgicalFastBlock -SourcePath $SourcePath -DestinationStream $DestinationStream -Context $Context -Offset $off -Length $req -RawSession $RawSession -State $State -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
            if($br.Complete){$right=$off;$done=[int64]($done+$req);continue}
            break
        }
        if($right -gt $left){$Context.Unreadable.Add([pscustomobject]@{StartBytes=$left;EndBytesExclusive=$right});$Context.UnreadableBytes=[int64]$Context.UnreadableBytes+[int64]($right-$left)}
    }
    Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("FAST complete | {0}" -f $DisplayName) -PercentComplete 100
}

function Invoke-SurgicalFileReadExact {
    param(
        [Parameter(Mandatory=$true)][string]$SourcePath,[Parameter(Mandatory=$true)][IO.FileStream]$DestinationStream,
        [Parameter(Mandatory=$true)]$Context,[int64]$Length,[Parameter(Mandatory=$true)]$Item,$BadRanges,
        $RawSession,$State,[int64]$DiskSize,[int]$SectorSize,[int64]$AvoidOffset=0,[string]$DisplayName=''
    )
    if($Length -le 0){return}
    if($SectorSize -le 0){$SectorSize=512}

    $bad=@(Get-SurgicalBadLogicalRanges -Item $Item -BadRanges $BadRanges -Length $Length)
    $good=@(Get-SurgicalGoodLogicalRanges -BadLogicalRanges $bad -Length $Length)
    $exactTargets=[System.Collections.Generic.List[object]]::new()
    foreach($r in $bad){$exactTargets.Add([pscustomobject]@{StartBytes=[int64]$r.StartBytes;EndBytesExclusive=[int64]$r.EndBytesExclusive})}

    # Copy known-GOOD spans normally. Any unexpected failed portion is added to the sector-level pass.
    [int64]$goodTotal=0;foreach($r in $good){$goodTotal+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes}
    [int64]$goodDone=0
    foreach($r in $good){
        [int64]$pos=[int64]$r.StartBytes;[int64]$end=[int64]$r.EndBytesExclusive
        while($pos -lt $end){
            [int]$req=[int][Math]::Min([int64](4MB),[int64]($end-$pos))
            $br=Invoke-SurgicalFastBlock -SourcePath $SourcePath -DestinationStream $DestinationStream -Context $Context -Offset $pos -Length $req -RawSession $RawSession -State $State -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
            if(-not $br.Complete -and [int64]$br.FailedLength -gt 0){
                $exactTargets.Add([pscustomobject]@{StartBytes=[int64]$br.FailedStart;EndBytesExclusive=[int64]($br.FailedStart+$br.FailedLength)})
            }
            $pos=[int64]($pos+$req);$goodDone=[int64]($goodDone+$req)
            if($goodTotal -gt 0){Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("EXACT good-pass | {0}/{1} | {2}" -f (Format-Bytes $goodDone),(Format-Bytes $goodTotal),$DisplayName) -PercentComplete ([Math]::Min(100,[int](100.0*$goodDone/$goodTotal)))}
        }
    }

    # Read every byte range that is known/suspected BAD at sector granularity.
    $targets=@(Merge-SurgicalRanges -Ranges $exactTargets.ToArray())
    [int64]$targetTotal=0;foreach($r in $targets){$targetTotal+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes}
    [int64]$targetDone=0
    foreach($r in $targets){
        [int64]$pos=[int64]$r.StartBytes;[int64]$end=[int64]$r.EndBytesExclusive
        while($pos -lt $end){
            [int]$req=[int][Math]::Min([int64]$SectorSize,[int64]($end-$pos))
            $br=Invoke-SurgicalFastBlock -SourcePath $SourcePath -DestinationStream $DestinationStream -Context $Context -Offset $pos -Length $req -RawSession $RawSession -State $State -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
            [bool]$complete=[bool]$br.Complete;[int64]$bestGood=[int64]$br.GoodBytes
            if(-not $complete){
                [int64]$failedStart=[int64]($pos+$bestGood);[int64]$failedEnd=[int64]($pos+$req)
                if($failedEnd -gt $failedStart){
                    $Context.Unreadable.Add([pscustomobject]@{StartBytes=$failedStart;EndBytesExclusive=$failedEnd})
                    $Context.UnreadableBytes=[int64]$Context.UnreadableBytes+[int64]($failedEnd-$failedStart)
                }
            }
            $pos=[int64]($pos+$req);$targetDone=[int64]($targetDone+$req)
            if($targetTotal -gt 0){Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("EXACT sector-pass | {0}/{1} | {2}" -f (Format-Bytes $targetDone),(Format-Bytes $targetTotal),$DisplayName) -PercentComplete ([Math]::Min(100,[int](100.0*$targetDone/$targetTotal)))}
        }
    }
    Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("EXACT complete | {0}" -f $DisplayName) -PercentComplete 100
}

function Initialize-SurgicalEta {
    param([Parameter(Mandatory=$true)][Diagnostics.Stopwatch]$Watch,[int64]$TotalFiles)
    $script:SurgicalEtaRunWatch=$Watch
    $script:SurgicalEtaTotalFiles=[Math]::Max([int64]0,[int64]$TotalFiles)
    $script:SurgicalEtaDoneFiles=[int64]0
    $script:SurgicalEtaRecent=[System.Collections.Generic.Queue[object]]::new()
    $script:SurgicalEtaRecent.Enqueue([pscustomobject]@{T=[double]$Watch.Elapsed.TotalSeconds;D=[int64]0})
}

function Complete-SurgicalEtaFile {
    if($null -eq $script:SurgicalEtaRunWatch){return}
    $script:SurgicalEtaDoneFiles=[Math]::Min([int64]$script:SurgicalEtaTotalFiles,[int64]($script:SurgicalEtaDoneFiles+1))
    [double]$now=$script:SurgicalEtaRunWatch.Elapsed.TotalSeconds
    $script:SurgicalEtaRecent.Enqueue([pscustomobject]@{T=$now;D=[int64]$script:SurgicalEtaDoneFiles})
    while($script:SurgicalEtaRecent.Count -gt 2){
        $old=$script:SurgicalEtaRecent.Peek()
        if(($now-[double]$old.T) -le 120.0 -and $script:SurgicalEtaRecent.Count -le 256){break}
        [void]$script:SurgicalEtaRecent.Dequeue()
    }
    if($script:SurgicalEtaTotalFiles -gt 0){Write-Progress -Id 90 -Activity 'Surgical Recovery workset' -Status ("File {0:N0}/{1:N0}" -f $script:SurgicalEtaDoneFiles,$script:SurgicalEtaTotalFiles) -PercentComplete ([Math]::Min(100,[int](100.0*$script:SurgicalEtaDoneFiles/$script:SurgicalEtaTotalFiles)))}
}

function Get-SurgicalTimingSuffix {
    if($null -eq $script:SurgicalEtaRunWatch){return ''}
    [double]$elapsed=$script:SurgicalEtaRunWatch.Elapsed.TotalSeconds
    [int64]$done=[int64]$script:SurgicalEtaDoneFiles
    [int64]$total=[int64]$script:SurgicalEtaTotalFiles
    [int64]$remaining=[Math]::Max([int64]0,[int64]($total-$done))
    [string]$overall='calculating';[string]$current='calculating'
    [double]$maxUsefulEta=7.0*24.0*3600.0
    if($remaining -eq 0){$overall='00:00:00';$current='00:00:00'}
    elseif($done -ge 20 -and $elapsed -ge 10.0){
        [double]$rate=[double]$done/$elapsed
        if($rate -gt 0){[double]$sec=[double]$remaining/$rate;$overall=if($sec -gt $maxUsefulEta){'unavailable (heavy BAD)'}else{Format-ScanDuration $sec}}
        if($null -ne $script:SurgicalEtaRecent -and $script:SurgicalEtaRecent.Count -ge 2){
            $a=$script:SurgicalEtaRecent.ToArray();$old=$a[0]
            [double]$dt=[Math]::Max(0.001,[double]($elapsed-[double]$old.T))
            [int64]$df=[Math]::Max([int64]0,[int64]($done-[int64]$old.D))
            if($df -ge 5){[double]$rr=[double]$df/$dt;if($rr -gt 0){[double]$sec=[double]$remaining/$rr;$current=if($sec -gt $maxUsefulEta){'unavailable (heavy BAD)'}else{Format-ScanDuration $sec}}}
        }
    }
    return (' | Files '+$done+'/'+$total+' | Elapsed '+(Format-ScanDuration $elapsed)+' | ETA current '+$current+' | ETA overall '+$overall)
}

function Invoke-SurgicalFileRead {
    param(
        [Parameter(Mandatory=$true)][string]$SourcePath,[Parameter(Mandatory=$true)][IO.FileStream]$DestinationStream,
        [Parameter(Mandatory=$true)]$Context,[int64]$Length,[Parameter(Mandatory=$true)]$Levels,
        $RawSession,$State,[int64]$DiskSize,[int]$SectorSize,[int64]$AvoidOffset=0,[string]$DisplayName=''
    )
    if($Length -le 0){return}
    $segments=[System.Collections.Generic.List[object]]::new()
    [int64]$cursor=0
    while($cursor -lt $Length){
        [int64]$part=[Math]::Min([int64]$Levels[0],[int64]($Length-$cursor))
        $segments.Add([pscustomobject]@{StartBytes=$cursor;LengthBytes=$part})
        $cursor=[int64]($cursor+$part)
    }

    for($level=0;$level -lt $Levels.Count -and $segments.Count -gt 0;$level++){
        [int]$unit=[int]$Levels[$level]
        $next=[System.Collections.Generic.List[object]]::new()
        [int64]$passBytes=0;foreach($seg in $segments){$passBytes+=[int64]$seg.LengthBytes}
        [int64]$passDone=0
        foreach($seg in $segments){
            [int64]$offset=[int64]$seg.StartBytes;[int]$request=[int][int64]$seg.LengthBytes
            [int]$tries=if($level -eq ($Levels.Count-1)){3}else{1}
            [bool]$complete=$false;[int64]$goodPrefix=0
            for($attempt=1;$attempt -le $tries;$attempt++){
                [int]$readTimeout=if($level -eq ($Levels.Count-1)){[Math]::Max(1500,$TimeoutMs)}else{$TimeoutMs}
                [int]$readCancel=if($level -eq ($Levels.Count-1)){[Math]::Max(1500,$CancelWaitMs)}else{$CancelWaitMs}
                $rr=[AdaptiveDiskRecoveryNativeV080.FileRangeReader]::ReadRangeTimed($SourcePath,$offset,$request,$readTimeout,$readCancel)
                $Context.Attempts=[int64]$Context.Attempts+1
                if(([string]$rr.Status -eq 'Good' -or [string]$rr.Status -eq 'Partial') -and [int]$rr.BytesRead -gt 0){
                    $DestinationStream.Position=$offset;$DestinationStream.Write($rr.Data,0,[int]$rr.BytesRead)
                    $Context.RecoveredBytes=[int64]$Context.RecoveredBytes+[int64]$rr.BytesRead
                    $goodPrefix=[int64]$rr.BytesRead
                    if([int]$rr.BytesRead -eq $request){$complete=$true}
                    break
                }
                if([string]$rr.Status -in @('FatalTimeout','Timeout') -and $null -ne $RawSession){
                    Wait-CopyStorageReady -Session $RawSession -State $State -Length ([int](64KB)) -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $DiskSize -SectorSize $SectorSize -AvoidOffset $AvoidOffset
                }
                if([string]$rr.Status -eq 'Error'){break}
            }
            if(-not $complete){
                [int64]$failedStart=[int64]($offset+$goodPrefix);[int64]$failedLength=[int64]($request-$goodPrefix)
                if($failedLength -gt 0){
                    if($level -lt ($Levels.Count-1)){
                        [int]$nextUnit=[int]$Levels[$level+1];[int64]$child=$failedStart;[int64]$childEnd=[int64]($failedStart+$failedLength)
                        while($child -lt $childEnd){
                            [int64]$childLen=[Math]::Min([int64]$nextUnit,[int64]($childEnd-$child))
                            $next.Add([pscustomobject]@{StartBytes=$child;LengthBytes=$childLen});$child=[int64]($child+$childLen)
                        }
                    }else{
                        $Context.Unreadable.Add([pscustomobject]@{StartBytes=$failedStart;EndBytesExclusive=[int64]($failedStart+$failedLength)})
                        $Context.UnreadableBytes=[int64]$Context.UnreadableBytes+$failedLength
                    }
                }
            }
            $passDone=[int64]($passDone+$request)
            if($passBytes -gt 0){
                [int]$pct=[Math]::Min(100,[int](100.0*$passDone/$passBytes))
                [string]$label=if([string]::IsNullOrWhiteSpace($DisplayName)){$SourcePath}else{$DisplayName}
                Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Status ("pass {0} | {1:N0} pending chunks | {2}" -f (Format-Bytes $unit),$segments.Count,$label) -PercentComplete $pct
            }
        }
        $segments=$next
    }
}


function Get-ArStatePath {
    param([Parameter(Mandatory=$true)][string]$ArRoot)
    return [IO.Path]::Combine($ArRoot.TrimEnd('\\'),'.adaptive-state.json')
}

function Get-RecoveryModeRank {
    param([string]$Mode)
    switch(([string]$Mode).ToUpperInvariant()){'EXACT'{return 4}'DEEP'{return 3}'EDGE'{return 2}default{return 1}}
}

function Read-ArState {
    param([Parameter(Mandatory=$true)][string]$ArRoot)
    $path=Get-ArStatePath -ArRoot $ArRoot
    if([IO.File]::Exists($path)){
        try{
            $x=Get-Content -LiteralPath $path -Raw|ConvertFrom-Json
            if($null -eq $x.PSObject.Properties['Entries']){$x|Add-Member -NotePropertyName Entries -NotePropertyValue @()}
            return $x
        }catch{}
    }
    return [pscustomobject]@{FormatVersion=3;ToolVersion=$script:ToolVersion;RecoveryLogicVersion=2;MapRevision=[int64]0;RecoveryGeneration=[int64]0;UpdatedUtc=$null;Entries=@()}
}

function Get-ArStateDictionary {
    param([Parameter(Mandatory=$true)]$State)
    $d=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($e in @($State.Entries)){if($null -ne $e -and -not [string]::IsNullOrWhiteSpace([string]$e.Path)){$d[[string]$e.Path]=$e}}
    return $d
}

function Save-ArState {
    param([Parameter(Mandatory=$true)]$State,[Parameter(Mandatory=$true)]$Dictionary,[Parameter(Mandatory=$true)][string]$ArRoot)
    $path=Get-ArStatePath -ArRoot $ArRoot
    $State.FormatVersion=3;$State.ToolVersion=$script:ToolVersion;if($null -eq $State.PSObject.Properties['RecoveryLogicVersion']){$State|Add-Member -NotePropertyName RecoveryLogicVersion -NotePropertyValue 2}else{$State.RecoveryLogicVersion=2};if($null -eq $State.PSObject.Properties['MapRevision']){$State|Add-Member -NotePropertyName MapRevision -NotePropertyValue ([int64]0)};if($null -eq $State.PSObject.Properties['RecoveryGeneration']){$State|Add-Member -NotePropertyName RecoveryGeneration -NotePropertyValue ([int64]0)};$State.UpdatedUtc=[DateTime]::UtcNow.ToString('o');$State.Entries=@($Dictionary.Values|Sort-Object Path)
    $tmp=$path+'.tmp';$json=$State|ConvertTo-Json -Depth 8
    [IO.File]::WriteAllText($tmp,$json,[Text.UTF8Encoding]::new($false))
    if([IO.File]::Exists($path)){try{[IO.File]::Replace($tmp,$path,$null)}catch{[IO.File]::Copy($tmp,$path,$true);[IO.File]::Delete($tmp)}}else{[IO.File]::Move($tmp,$path)}
    if([IO.File]::Exists($tmp)){try{[IO.File]::Delete($tmp)}catch{}}
}

function Set-ArStateEntry {
    param([Parameter(Mandatory=$true)]$ArState,[Parameter(Mandatory=$true)]$Dictionary,[Parameter(Mandatory=$true)][string]$ArRoot,
          [Parameter(Mandatory=$true)][string]$RelativePath,[Parameter(Mandatory=$true)][string]$Mode,[Parameter(Mandatory=$true)][string]$Status,
          [int64]$OriginalBytes=0,[int64]$RecoveredBytes=0,[int64]$UnreadableBytes=0,[string]$Detail='',[int64]$MapRevision=0,[int64]$RecoveryGeneration=0)
    $Dictionary[$RelativePath]=[pscustomobject]@{Path=$RelativePath;Mode=$Mode;Status=$Status;RecoveryLogicVersion=2;MapRevision=$MapRevision;RecoveryGeneration=$RecoveryGeneration;OriginalBytes=$OriginalBytes;RecoveredBytes=$RecoveredBytes;UnreadableBytes=$UnreadableBytes;Detail=$Detail;UpdatedUtc=[DateTime]::UtcNow.ToString('o')}
    if($MapRevision -gt 0){if($null -eq $ArState.PSObject.Properties['MapRevision']){$ArState|Add-Member -NotePropertyName MapRevision -NotePropertyValue $MapRevision}else{$ArState.MapRevision=$MapRevision}};if($RecoveryGeneration -gt 0){if($null -eq $ArState.PSObject.Properties['RecoveryGeneration']){$ArState|Add-Member -NotePropertyName RecoveryGeneration -NotePropertyValue $RecoveryGeneration}else{$ArState.RecoveryGeneration=$RecoveryGeneration}}
    Save-ArState -State $ArState -Dictionary $Dictionary -ArRoot $ArRoot
}

function Assert-SurgicalMapReady {
    param([Parameter(Mandatory=$true)]$State)
    Ensure-ProgressState -State $State
    [int]$completedDepth=0
    if($null -ne $State.PSObject.Properties['Progress'] -and $null -ne $State.Progress){$completedDepth=[int]$State.Progress.LastCompletedDepth}
    if(-not [bool]$State.Completed){
        throw 'Surgical Recovery requires a completed disk map. Run Prepare / Update Disk Map first and complete the selected accuracy pass.'
    }
    if($completedDepth -le 0){
        throw 'Surgical Recovery requires valid completed-depth metadata. Run Prepare / Update Disk Map once to validate/complete this map.'
    }
    return $completedDepth
}

function Invoke-SurgicalBadRecovery {
    Assert-Administrator
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'}
    $state=Load-MapFile -Path $Map;[void](Use-MapTimeoutSettings -State $state);Ensure-ProgressState -State $state
    [void](Assert-SurgicalMapReady -State $state)
    if([string]::IsNullOrWhiteSpace($Source)){$Source=Read-Host 'Source drive/path (for example E:\)'}
    if([string]::IsNullOrWhiteSpace($Destination)){$Destination=Read-Host 'Destination drive/path (for example F:\)'}
    if([string]::IsNullOrWhiteSpace($Source) -or [string]::IsNullOrWhiteSpace($Destination)){throw 'Source and destination are required.'}

    $src=Get-VolumeContextForCopy -Path $Source
    if([int]$src.DiskNumber -ne [int]$state.Disk.Number){throw "Source $($src.DriveLetter): is on PhysicalDrive$($src.DiskNumber), but map belongs to PhysicalDrive$($state.Disk.Number)."}
    $sourceRoot=$src.FullPath.TrimEnd('\')+'\'
    $Destination=Resolve-BootSystemDestinationRoot -Path $Destination
    $arRoot=Get-ArRecoveryRoot -DestinationPath $Destination
    if(-not [IO.Directory]::Exists($arRoot)){[void][IO.Directory]::CreateDirectory($arRoot)}
    $arState=Read-ArState -ArRoot $arRoot;$arStateDict=Get-ArStateDictionary -State $arState
    $copyReport=Get-CopyReportPath -MapPath $Map
    if(-not [IO.File]::Exists($copyReport)){throw "Copy report not found: $copyReport"}
    $allBadEntries=@(Get-LostEntriesFromReport -ReportPath $copyReport | Where-Object {$_.Category -eq 'BAD'})
    [int64]$currentMapRevision=Get-MapRevision -State $state;[int64]$currentRecoveryGeneration=Get-RecoveryGeneration -State $state
    $workset=Get-SurgicalWorkset -BadEntries $allBadEntries -ArStateDictionary $arStateDict -ArRoot $arRoot -Mode $RecoveryMode -RecoveryGeneration $currentRecoveryGeneration
    $badEntries=@($workset.Pending)
    $report=Get-SurgicalReportPath -MapPath $Map;$runId=New-AdaptiveRunId
    [IO.File]::WriteAllText($report,("AdaptiveDisk Surgical Recovery`r`nRunId: {0}`r`nStarted: {1:o}`r`nSource: {2}`r`nRecovery root: {3}`r`nMode: {4}`r`nMapRevision: {5}`r`nRecoveryGeneration: {6}`r`nBAD files total: {7}`r`nPending: {8}`r`n" -f $runId,[DateTime]::Now,$sourceRoot,$arRoot,$RecoveryMode,$currentMapRevision,$currentRecoveryGeneration,$allBadEntries.Count,$badEntries.Count),[Text.UTF8Encoding]::new($false))

    Write-Host '';Write-Host 'AdaptiveDisk Surgical Recovery' -ForegroundColor Cyan
    Write-Host "Source:   $sourceRoot"
    Write-Host "Output:   $arRoot"
    Write-Host ("BAD files: {0:N0} | pending {1:N0} | prior FULL {2:N0} | PARTIAL {3:N0} | FAILED {4:N0}" -f $allBadEntries.Count,$badEntries.Count,$workset.Full,$workset.Partial,$workset.Failed)
    if($RecoveryMode -eq 'Exact'){Write-Host 'Strategy: EXACT: sector-level recovery of BAD file ranges.'}elseif($RecoveryMode -eq 'Deep'){Write-Host 'Strategy: DEEP 4 MiB -> 1 MiB -> 256 KiB -> 64 KiB -> 16 KiB -> 4 KiB -> sector.'}elseif($RecoveryMode -eq 'Edge'){Write-Host 'Strategy: EDGE: copy GOOD spans, then one-pass trim known BAD spans from both edges.'}else{Write-Host 'Strategy: FAST: known BAD is never read; an unexpected GOOD failure triggers one scan-style local escape, map update, and jump over the new BAD island.'}
    Write-Host 'Unreadable bytes are zero-filled.'
    Write-Host "Report:   $report";Write-Host ''
    if($badEntries.Count -eq 0){Write-Host 'Nothing to do: this recovery mode is already complete for the current recovery generation.' -ForegroundColor Green;Write-CopyReportLine -Path $report -Line 'NOOP`tPENDING=0';return}

    [int64]$totalBytes=0
    foreach($e in $badEntries){try{$fi=[IO.FileInfo]::new((Join-Path $sourceRoot $e.Path));if($fi.Exists){$totalBytes+=[int64]$fi.Length}}catch{}}
    $watch=[Diagnostics.Stopwatch]::StartNew();Initialize-SurgicalEta -Watch $watch -TotalFiles $badEntries.Count
    [int64]$fullCount=0;[int64]$partialCount=0;[int64]$failedCount=0;[int64]$existingFull=0;[int64]$resumeSkipped=0
    [int64]$recoveredTotal=0;[int64]$unreadableTotal=0;[int64]$attemptedBytes=0
    [int]$sectorSize=if($null -ne $state.Disk.PSObject.Properties['BytesPerSector']){[int]$state.Disk.BytesPerSector}else{512}
    if($sectorSize -le 0){$sectorSize=512}
    $levels=@([int](4MB),[int](1MB),[int](256KB),[int](64KB),[int](16KB),[int](4KB),[int]$sectorSize) | Select-Object -Unique
    [int64]$diskSize=[int64]$state.Disk.SizeBytes
    $raw=$null
    try{
        $raw=[AdaptiveDiskNativeV041.RawDiskSession]::new([int]$src.DiskNumber)
        try{$geo=$raw.GetGeometry();$diskSize=[int64]$geo.DiskSizeBytes;$sectorSize=[int]$geo.BytesPerSector}catch{}
        foreach($entry in $badEntries){
            [string]$relative=[string]$entry.Path;[string]$sourcePath=Join-Path $sourceRoot $relative
            [string]$target=Join-Path $arRoot $relative;[string]$sidecar=$target+'.adaptive-recovery.txt';[string]$temp=$target+'.adaptive-part'
            if(-not [IO.File]::Exists($sourcePath)){
                $failedCount++;Complete-SurgicalEtaFile;Write-Host (("AR FAIL    {0} | source file unavailable" -f $relative)+(Get-SurgicalTimingSuffix)) -ForegroundColor Red
                Write-CopyReportLine -Path $report -Line ("FAILED`t{0}`tSOURCE_UNAVAILABLE" -f $relative)
                Set-ArStateEntry -ArState $arState -Dictionary $arStateDict -ArRoot $arRoot -RelativePath $relative -Mode $RecoveryMode -Status 'FAILED' -Detail 'SOURCE_UNAVAILABLE' -MapRevision (Get-MapRevision -State $state) -RecoveryGeneration $currentRecoveryGeneration
                continue
            }
            $fi=[IO.FileInfo]::new($sourcePath);[int64]$length=[int64]$fi.Length;$attemptedBytes+=$length
            if([IO.File]::Exists($target) -and -not [IO.File]::Exists($sidecar)){
                try{if([int64]([IO.FileInfo]::new($target).Length) -eq $length){$existingFull++;$fullCount++;$recoveredTotal+=$length;Complete-SurgicalEtaFile;Set-ArStateEntry -ArState $arState -Dictionary $arStateDict -ArRoot $arRoot -RelativePath $relative -Mode $RecoveryMode -Status 'FULL' -OriginalBytes $length -RecoveredBytes $length -MapRevision (Get-MapRevision -State $state) -RecoveryGeneration $currentRecoveryGeneration;Write-Host (("AR EXIST   {0} | {1}" -f $relative,(Format-Bytes $length))+(Get-SurgicalTimingSuffix)) -ForegroundColor DarkGreen;continue}}catch{}
            }
            # Resume: do not re-read a completed result from the same or a stronger recovery mode.
            if($arStateDict.ContainsKey($relative)){
                $prev=$arStateDict[$relative];[int]$prevRank=Get-RecoveryModeRank -Mode ([string]$prev.Mode);[int]$nowRank=Get-RecoveryModeRank -Mode $RecoveryMode
                [int]$prevLogic=if($null -ne $prev.PSObject.Properties['RecoveryLogicVersion']){[int]$prev.RecoveryLogicVersion}else{0};[int64]$prevGeneration=if($null -ne $prev.PSObject.Properties['RecoveryGeneration']){[int64]$prev.RecoveryGeneration}else{0};if($prevGeneration -eq 0 -and $currentRecoveryGeneration -eq 1 -and $prevLogic -ge 2){$prevGeneration=1}
                # FULL is always final. PARTIAL/FAILED from pre-0.9 recovery logic are retried once because
                # scan-style GOOD-failure escape can materially improve them.
                if([string]$prev.Status -eq 'FULL' -and [IO.File]::Exists($target) -and -not [IO.File]::Exists($sidecar)){
                    $resumeSkipped++;$fullCount++;$recoveredTotal+=$length;Complete-SurgicalEtaFile
                    Write-Host (("AR RESUME  {0} | previous FULL kept" -f $relative)+(Get-SurgicalTimingSuffix)) -ForegroundColor DarkGreen;continue
                }
                if($prevRank -ge $nowRank -and $prevLogic -ge 2 -and $prevGeneration -eq $currentRecoveryGeneration){
                    if([string]$prev.Status -eq 'PARTIAL' -and [IO.File]::Exists($target) -and [IO.File]::Exists($sidecar)){
                        $resumeSkipped++;$partialCount++;$recoveredTotal+=[int64]$prev.RecoveredBytes;$unreadableTotal+=[int64]$prev.UnreadableBytes;Complete-SurgicalEtaFile
                        Write-Host (("AR RESUME  {0} | previous {1} partial kept" -f $relative,$prev.Mode)+(Get-SurgicalTimingSuffix)) -ForegroundColor DarkYellow;continue
                    }
                    if([string]$prev.Status -eq 'FAILED'){
                        $resumeSkipped++;$failedCount++;$unreadableTotal+=$length;Complete-SurgicalEtaFile
                        Write-Host (("AR RESUME  {0} | previous {1} failed; skipped" -f $relative,$prev.Mode)+(Get-SurgicalTimingSuffix)) -ForegroundColor DarkYellow;continue
                    }
                }
            }
            $parent=[IO.Path]::GetDirectoryName($target);if(-not [IO.Directory]::Exists($parent)){[void][IO.Directory]::CreateDirectory($parent)}
            try{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}catch{}
            $mapItem=$null;[int64]$avoid=0
            try{
                $fm=Get-FileMapClassification -Path $sourcePath -PartitionOffset ([int64]$src.PartitionOffset) -ClusterBytes ([int64]$src.ClusterBytes) -BadRanges $state.BadRanges
                $mapItem=[pscustomobject]@{Length=$length;RelativePath=$relative;PhysicalExtents=@($fm.PhysicalExtents)}
                if([int64]$fm.FirstPhysicalStart -ne [int64]::MaxValue){$avoid=[int64]$fm.FirstPhysicalStart}
            }catch{}
            if($RecoveryMode -eq 'Fast' -and $null -ne $mapItem -and $length -gt 0){
                $knownBadLogical=@(Get-SurgicalBadLogicalRanges -Item $mapItem -BadRanges $state.BadRanges -Length $length)
                $knownGoodLogical=@(Get-SurgicalGoodLogicalRanges -BadLogicalRanges $knownBadLogical -Length $length)
                if($knownGoodLogical.Count -eq 0){
                    $failedCount++;$unreadableTotal+=$length
                    Write-Host (("AR BAD100  {0} | 100% inside known BAD map; no source data read" -f $relative)+(Get-SurgicalTimingSuffix)) -ForegroundColor DarkYellow
                    Write-CopyReportLine -Path $report -Line ("FAILED`t{0}`t{1}`t100_PERCENT_KNOWN_BAD`tNO_SOURCE_READ" -f $relative,$length)
                    Set-ArStateEntry -ArState $arState -Dictionary $arStateDict -ArRoot $arRoot -RelativePath $relative -Mode $RecoveryMode -Status 'FAILED' -OriginalBytes $length -UnreadableBytes $length -Detail '100_PERCENT_KNOWN_BAD' -MapRevision (Get-MapRevision -State $state) -RecoveryGeneration $currentRecoveryGeneration
                    Complete-SurgicalEtaFile;continue
                }
            }
            $ctx=[pscustomobject]@{RecoveredBytes=[int64]0;UnreadableBytes=[int64]0;Attempts=[int64]0;Unreadable=[System.Collections.Generic.List[object]]::new()}
            $fs=$null
            try{
                $fs=[IO.File]::Open($temp,[IO.FileMode]::Create,[IO.FileAccess]::ReadWrite,[IO.FileShare]::Read)
                $fs.SetLength($length)
                if($RecoveryMode -eq 'Fast' -and $null -ne $mapItem){
                    Invoke-SurgicalFileReadFast -SourcePath $sourcePath -DestinationStream $fs -Context $ctx -Length $length -Item $mapItem -BadRanges $state.BadRanges -RawSession $raw -State $state -DiskSize $diskSize -SectorSize $sectorSize -AvoidOffset $avoid -DisplayName $relative -SourceContext $src -MapPath $Map -RecoveryReportPath $report
                }elseif($RecoveryMode -eq 'Edge' -and $null -ne $mapItem){
                    Invoke-SurgicalFileReadEdge -SourcePath $sourcePath -DestinationStream $fs -Context $ctx -Length $length -Item $mapItem -BadRanges $state.BadRanges -RawSession $raw -State $state -DiskSize $diskSize -SectorSize $sectorSize -AvoidOffset $avoid -DisplayName $relative
                }elseif($RecoveryMode -eq 'Exact' -and $null -ne $mapItem){
                    Invoke-SurgicalFileReadExact -SourcePath $sourcePath -DestinationStream $fs -Context $ctx -Length $length -Item $mapItem -BadRanges $state.BadRanges -RawSession $raw -State $state -DiskSize $diskSize -SectorSize $sectorSize -AvoidOffset $avoid -DisplayName $relative
                }else{
                    Invoke-SurgicalFileRead -SourcePath $sourcePath -DestinationStream $fs -Context $ctx -Length $length -Levels $levels -RawSession $raw -State $state -DiskSize $diskSize -SectorSize $sectorSize -AvoidOffset $avoid -DisplayName $relative
                }
                $fs.Flush();$fs.Dispose();$fs=$null
                $ranges=@(Merge-SurgicalRanges -Ranges $ctx.Unreadable)
                [int64]$unreadable=[int64]0;foreach($r in $ranges){$unreadable+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes}
                [int64]$recovered=[Math]::Max([int64]0,[int64]($length-$unreadable))
                [int64]$previousUnreadable=[int64]::MaxValue;$previous=Get-PreviousSurgicalUnreadableBytes -SidecarPath $sidecar;if($null -ne $previous){$previousUnreadable=[int64]$previous}
                if($unreadable -eq 0){
                    try{[IO.File]::SetCreationTimeUtc($temp,$fi.CreationTimeUtc);[IO.File]::SetLastWriteTimeUtc($temp,$fi.LastWriteTimeUtc);[IO.File]::SetLastAccessTimeUtc($temp,$fi.LastAccessTimeUtc);[IO.File]::SetAttributes($temp,$fi.Attributes)}catch{}
                    if([IO.File]::Exists($target)){try{[IO.File]::SetAttributes($target,[IO.FileAttributes]::Normal)}catch{};try{[IO.File]::Replace($temp,$target,$null)}catch{[IO.File]::Delete($target);[IO.File]::Move($temp,$target)}}else{[IO.File]::Move($temp,$target)}
                    if([IO.File]::Exists($sidecar)){try{[IO.File]::Delete($sidecar)}catch{}}
                    $fullCount++;$recoveredTotal+=$length
                    Write-Host (("AR FULL    {0} | {1} | 100.000000%" -f $relative,(Format-Bytes $length))+(Get-SurgicalTimingSuffix)) -ForegroundColor Green
                    Write-CopyReportLine -Path $report -Line ("FULL`t{0}`t{1}`tATTEMPTS={2}" -f $relative,$length,$ctx.Attempts)
                    Set-ArStateEntry -ArState $arState -Dictionary $arStateDict -ArRoot $arRoot -RelativePath $relative -Mode $RecoveryMode -Status 'FULL' -OriginalBytes $length -RecoveredBytes $length -MapRevision (Get-MapRevision -State $state) -RecoveryGeneration $currentRecoveryGeneration
                }elseif($recovered -gt 0){
                    [bool]$keepNew=(-not [IO.File]::Exists($target)) -or ($unreadable -lt $previousUnreadable)
                    if($keepNew){
                        if([IO.File]::Exists($target)){try{[IO.File]::SetAttributes($target,[IO.FileAttributes]::Normal)}catch{};try{[IO.File]::Replace($temp,$target,$null)}catch{[IO.File]::Delete($target);[IO.File]::Move($temp,$target)}}else{[IO.File]::Move($temp,$target)}
                        Write-SurgicalSidecar -Path $sidecar -SourcePath $sourcePath -DestinationPath $target -OriginalBytes $length -RecoveredBytes $recovered -UnreadableRanges $ranges -Item $mapItem
                    }else{try{[IO.File]::Delete($temp)}catch{}}
                    $partialCount++;$recoveredTotal+=$recovered;$unreadableTotal+=$unreadable
                    [double]$pct=if($length -le 0){100}else{100.0*$recovered/$length}
                    Write-Host (("AR PARTIAL {0} | recovered {1}/{2} | unreadable {3} | {4:F6}%{5}" -f $relative,(Format-Bytes $recovered),(Format-Bytes $length),(Format-Bytes $unreadable),$pct,$(if($keepNew){''}else{' | previous recovery kept'}))+(Get-SurgicalTimingSuffix)) -ForegroundColor Yellow
                    Write-CopyReportLine -Path $report -Line ("PARTIAL`t{0}`t{1}`t{2}`t{3}`tATTEMPTS={4}`tKEPT_NEW={5}" -f $relative,$length,$recovered,$unreadable,$ctx.Attempts,$keepNew)
                    Set-ArStateEntry -ArState $arState -Dictionary $arStateDict -ArRoot $arRoot -RelativePath $relative -Mode $RecoveryMode -Status 'PARTIAL' -OriginalBytes $length -RecoveredBytes $recovered -UnreadableBytes $unreadable -MapRevision (Get-MapRevision -State $state) -RecoveryGeneration $currentRecoveryGeneration
                }else{
                    try{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}catch{}
                    $failedCount++;$unreadableTotal+=$length
                    Write-Host (("AR FAIL    {0} | no readable bytes" -f $relative)+(Get-SurgicalTimingSuffix)) -ForegroundColor Red
                    Write-CopyReportLine -Path $report -Line ("FAILED`t{0}`t{1}`tNO_READABLE_BYTES`tATTEMPTS={2}" -f $relative,$length,$ctx.Attempts)
                    Set-ArStateEntry -ArState $arState -Dictionary $arStateDict -ArRoot $arRoot -RelativePath $relative -Mode $RecoveryMode -Status 'FAILED' -OriginalBytes $length -UnreadableBytes $length -Detail 'NO_READABLE_BYTES' -MapRevision (Get-MapRevision -State $state) -RecoveryGeneration $currentRecoveryGeneration
                }
            }catch{
                if($null -ne $fs){try{$fs.Dispose()}catch{}};try{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}catch{}
                $failedCount++;Write-Host (("AR ERROR   {0} | {1}" -f $relative,$_.Exception.Message)+(Get-SurgicalTimingSuffix)) -ForegroundColor Red
                Write-CopyReportLine -Path $report -Line ("ERROR`t{0}`t{1}" -f $relative,$_.Exception.Message)
            }
            Complete-SurgicalEtaFile
        }
    }finally{try{Save-ArState -State $arState -Dictionary $arStateDict -ArRoot $arRoot}catch{};if($null -ne $raw){$raw.Dispose()};Write-Progress -Activity 'AdaptiveDisk Surgical Recovery' -Completed;Write-Progress -Id 90 -Activity 'Surgical Recovery workset' -Completed}
    $watch.Stop()
    [string]$lossLabel=if($RecoveryMode -eq 'Fast'){'Zero-filled known-BAD/unrecovered bytes'}else{'Unrecovered bytes'}
    $summary=("Completed in {0}`r`nMode: $RecoveryMode`r`nBAD files pending/attempted this run: {1:N0}`r`nFully recovered: {2:N0} (existing full {3:N0})`r`nPartial recovered: {4:N0}`r`nFailed: {5:N0}`r`nResumed/skipped: {11:N0}`r`nRecovered bytes: {6}`r`n{10}: {7}`r`nOutput: {8}`r`nReport: {9}" -f (Format-ScanDuration $watch.Elapsed.TotalSeconds),$badEntries.Count,$fullCount,$existingFull,$partialCount,$failedCount,(Format-Bytes $recoveredTotal),(Format-Bytes $unreadableTotal),$arRoot,$report,$lossLabel,$resumeSkipped)
    Write-CopyReportLine -Path $report -Line '' ; Write-CopyReportLine -Path $report -Line $summary
    Write-Host '';Write-Host $summary -ForegroundColor Cyan
}


function Get-CopyReportHeaderValue {
    param([Parameter(Mandatory=$true)][string]$ReportPath,[Parameter(Mandatory=$true)][string]$Name)
    if(-not [IO.File]::Exists($ReportPath)){return $null}
    $sr=$null
    try{
        $sr=[IO.StreamReader]::new($ReportPath,[Text.Encoding]::UTF8,$true,4096)
        while(-not $sr.EndOfStream){
            [string]$line=$sr.ReadLine()
            if($line -match ('^'+[regex]::Escape($Name)+':\s*(.+)$')){return $Matches[1].Trim()}
            if($line -match '^Inventory:'){break}
        }
        return $null
    }finally{
        if($null -ne $sr){$sr.Dispose()}
    }
}

function Get-VerifyReportPath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath;$dir=[IO.Path]::GetDirectoryName($full);$name=[IO.Path]::GetFileNameWithoutExtension($full)
    return [IO.Path]::Combine($dir,($name+'.verify-report.txt'))
}

function Get-TimedSourceSha256 {
    param([Parameter(Mandatory=$true)][string]$Path,[int64]$Length)
    $sha=[Security.Cryptography.SHA256]::Create();[int64]$offset=0
    try{
        while($offset -lt $Length){
            [int]$req=[int][Math]::Min([int64](4MB),[int64]($Length-$offset))
            $rr=[AdaptiveDiskRecoveryNativeV080.FileRangeReader]::ReadRangeTimed($Path,$offset,$req,$TimeoutMs,$CancelWaitMs)
            if(([string]$rr.Status -notin @('Good','Partial')) -or [int]$rr.BytesRead -le 0){return [pscustomobject]@{Good=$false;Status=[string]$rr.Status;Hash=$null;Offset=$offset;Message=[string]$rr.Message}}
            [void]$sha.TransformBlock($rr.Data,0,[int]$rr.BytesRead,$rr.Data,0);$offset+=[int64]$rr.BytesRead
            if([int]$rr.BytesRead -lt $req){return [pscustomobject]@{Good=$false;Status='Partial';Hash=$null;Offset=$offset;Message='Short timed read while hashing source.'}}
        }
        [void]$sha.TransformFinalBlock([byte[]]@(),0,0)
        return [pscustomobject]@{Good=$true;Status='Good';Hash=([BitConverter]::ToString($sha.Hash).Replace('-',''));Offset=$offset;Message=''}
    }finally{$sha.Dispose()}
}

function Get-DestinationSha256 {
    param([Parameter(Mandatory=$true)][string]$Path)
    $sha=[Security.Cryptography.SHA256]::Create();$fs=$null
    try{$fs=[IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read);return ([BitConverter]::ToString($sha.ComputeHash($fs)).Replace('-',''))}
    finally{if($null -ne $fs){$fs.Dispose()};$sha.Dispose()}
}

function Invoke-AdaptiveVerify {
    Assert-Administrator
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'}
    $state=Load-MapFile -Path $Map
    [void](Use-MapTimeoutSettings -State $state)
    $copyReport=Get-CopyReportPath -MapPath $Map
    if([string]::IsNullOrWhiteSpace($Source)){$Source=Get-CopyReportHeaderValue -ReportPath $copyReport -Name 'Source'}
    if([string]::IsNullOrWhiteSpace($Destination)){$Destination=Get-CopyReportHeaderValue -ReportPath $copyReport -Name 'Destination'}
    if([string]::IsNullOrWhiteSpace($Source) -or [string]::IsNullOrWhiteSpace($Destination)){throw 'Verify needs source and destination; run Copy first or provide -Source and -Destination.'}
    $Destination=Resolve-BootSystemDestinationRoot -Path $Destination
    $src=Get-VolumeContextForCopy -Path $Source;$sourceRoot=$src.FullPath.TrimEnd('\\')+'\\';$destRoot=(Resolve-LocalFilePath -Path $Destination).TrimEnd('\\')+'\\'
    if([int]$src.DiskNumber -ne [int]$state.Disk.Number){throw 'Verify source does not match the selected map disk.'}
    $lostDict=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    if([IO.File]::Exists($copyReport)){foreach($x in @(Get-LostEntriesFromReport -ReportPath $copyReport)){$lostDict[[string]$x.Path]=$x}}
    Write-Host '';Write-Host ("AdaptiveDisk Verify ($VerifyMode)" -f $VerifyMode) -ForegroundColor Cyan
    Write-Host "Source:      $sourceRoot";Write-Host "Destination: $destRoot"
    Write-Host 'Enumerating MFT...'
    $mft=[AdaptiveDiskCopyNativeV065.NtfsFileTools]::EnumerateMft([string]$src.DriveLetter)
    $files=@($mft.Entries|Where-Object {-not $_.IsDirectory -and -not $_.IsReparsePoint -and -not (Test-MftSystemRelativePath -Entry $_)})
    $report=Get-VerifyReportPath -MapPath $Map;$runId=New-AdaptiveRunId;[int64]$verifyRevision=Get-MapRevision -State $state;[int64]$verifyGeneration=Get-RecoveryGeneration -State $state
    [IO.File]::WriteAllText($report,("AdaptiveDisk Verify`r`nRunId: {0}`r`nGenerated: {1:o}`r`nMode: {2}`r`nSource: {3}`r`nDestination: {4}`r`nMapRevision: {5}`r`nRecoveryGeneration: {6}`r`n" -f $runId,[DateTime]::Now,$VerifyMode,$sourceRoot,$destRoot,$verifyRevision,$verifyGeneration),[Text.UTF8Encoding]::new($false))
    [int64]$verified=0;[int64]$mismatch=0;[int64]$missing=0;[int64]$sourceBad=0;[int64]$expected=0;[int64]$manifested=0;[int64]$i=0
    foreach($e in $files){
        $i++;[string]$rel=[string]$e.RelativePath;[string]$sp=Join-Path $sourceRoot $rel;[string]$dp=Join-Path $destRoot $rel
        if(($i%500)-eq 0){Write-Progress -Activity 'AdaptiveDisk Verify' -Status ("{0:N0}/{1:N0} | verified {2:N0} | mismatch {3:N0}" -f $i,$files.Count,$verified,$mismatch) -PercentComplete ([int](100.0*$i/[Math]::Max(1,$files.Count)))}
        if(-not [IO.File]::Exists($dp)){
            if($lostDict.ContainsKey($rel)){$expected++;Write-CopyReportLine -Path $report -Line ("EXPECTED_UNRECOVERED`t{0}`t{1}" -f $rel,$lostDict[$rel].Category)}else{$missing++;Write-CopyReportLine -Path $report -Line ("MISSING`t{0}" -f $rel)}
            continue
        }
        if($VerifyMode -eq 'Destination'){
            try{$h=Get-DestinationSha256 -Path $dp;$manifested++;Write-CopyReportLine -Path $report -Line ("DEST_SHA256`t{0}`t{1}`t{2}" -f $rel,([IO.FileInfo]::new($dp).Length),$h)}catch{$mismatch++;Write-CopyReportLine -Path $report -Line ("DEST_ERROR`t{0}`t{1}" -f $rel,$_.Exception.Message)}
            continue
        }
        $sfi=$null;try{$sfi=[IO.FileInfo]::new($sp);if(-not $sfi.Exists){$sfi=$null}}catch{}
        if($null -eq $sfi){$sourceBad++;Write-CopyReportLine -Path $report -Line ("SOURCE_UNAVAILABLE`t{0}" -f $rel);continue}
        $dfi=[IO.FileInfo]::new($dp)
        if([int64]$dfi.Length -ne [int64]$sfi.Length){$mismatch++;Write-CopyReportLine -Path $report -Line ("SIZE_MISMATCH`t{0}`t{1}`t{2}" -f $rel,$sfi.Length,$dfi.Length);continue}
        if($VerifyMode -eq 'Fast'){$verified++;continue}
        $sh=Get-TimedSourceSha256 -Path $sp -Length ([int64]$sfi.Length)
        if(-not $sh.Good){
            $sourceBad++;Write-CopyReportLine -Path $report -Line ("SOURCE_BAD`t{0}`t{1}`t{2}`t{3}" -f $rel,$sh.Status,$sh.Offset,$sh.Message)
            # A timed source-hash failure can leave the device busy. Gate the next file behind a known-GOOD anchor
            # so Full Verify does not cascade one physical stall into many false SOURCE_BAD results.
            if([string]$sh.Status -in @('FatalTimeout','Timeout')){
                $vr=$null;try{$vr=[AdaptiveDiskNativeV041.RawDiskSession]::new([int]$src.DiskNumber);$vg=$vr.GetGeometry();Wait-CopyStorageReady -Session $vr -State $state -Length ([int](64KB)) -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize ([int64]$vg.DiskSizeBytes) -SectorSize ([int]$vg.BytesPerSector) -AvoidOffset 0}catch{}finally{if($null -ne $vr){$vr.Dispose()}}
            }
            continue
        }
        try{$dh=Get-DestinationSha256 -Path $dp;if($dh -eq $sh.Hash){$verified++}else{$mismatch++;Write-CopyReportLine -Path $report -Line ("HASH_MISMATCH`t{0}`t{1}`t{2}" -f $rel,$sh.Hash,$dh)}}catch{$mismatch++;Write-CopyReportLine -Path $report -Line ("DEST_ERROR`t{0}`t{1}" -f $rel,$_.Exception.Message)}
    }
    Write-Progress -Activity 'AdaptiveDisk Verify' -Completed
    $summary=("Mode: {0}`r`nVerified: {1:N0}`r`nMismatch: {2:N0}`r`nMissing: {3:N0}`r`nSource unavailable/BAD during verify: {4:N0}`r`nExpected unrecovered: {5:N0}`r`nDestination hashes written: {6:N0}`r`nReport: {7}" -f $VerifyMode,$verified,$mismatch,$missing,$sourceBad,$expected,$manifested,$report)
    Write-CopyReportLine -Path $report -Line '';Write-CopyReportLine -Path $report -Line $summary;Write-CopyReportLine -Path $report -Line ("VERIFY COMPLETE`tRUN_ID=$runId`tMAP_REVISION=$verifyRevision`tRECOVERY_GENERATION=$verifyGeneration`tMODE=$VerifyMode`tMISMATCH=$mismatch`tMISSING=$missing");Write-Host '';Write-Host $summary -ForegroundColor Cyan
}

function Get-UnmappedRecoveryReportPath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath;$dir=[IO.Path]::GetDirectoryName($full);$name=[IO.Path]::GetFileNameWithoutExtension($full);$stamp=[DateTime]::Now.ToString('yyyy-MM-dd_HH-mm-ss')
    return [IO.Path]::Combine($dir,($name+'.unmapped-recovery-'+$stamp+'.txt'))
}

function Get-UnmappedRecoveryOutcome {
    param(
        [Parameter(Mandatory=$true)][string]$MapPath,
        [Parameter(Mandatory=$true)][string]$CopyReportPath,
        [int]$CurrentUnmappedCount=0,
        [string]$DestinationPath=''
    )
    try{
        $full=Resolve-LocalFilePath -Path $MapPath
        $dir=[IO.Path]::GetDirectoryName($full);$name=[IO.Path]::GetFileNameWithoutExtension($full)
        $latest=Get-ChildItem -LiteralPath $dir -Filter ($name+'.unmapped-recovery-*.txt') -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
        if($null -eq $latest){return [pscustomobject]@{Found=$false;Exhausted=$false;ReportPath=$null;Candidates=0;FullyRecovered=0;Partial=0;Failed=0;Stale=$true;DestinationMismatch=$false}}
        [int64]$candidates=0;[int64]$fullRecovered=0;[int64]$partial=0;[int64]$failed=0;[int64]$reportGeneration=0;[string]$reportOutput=''
        foreach($line in [IO.File]::ReadLines($latest.FullName)){
            if($line -match '^Output:\s*(.+?)\s*$'){$reportOutput=$Matches[1].Trim();continue}
            if($line -match '^RecoveryGeneration:\s*([0-9]+)\s*$'){$reportGeneration=[int64]$Matches[1];continue}
            if($line -match '^Candidates:\s*(.+?)\s*$'){$v=([string]$Matches[1] -replace '[^0-9]','');if($v){$candidates=[int64]$v};continue}
            if($line -match '^Fully recovered:\s*(.+?)\s*$'){$v=([string]$Matches[1] -replace '[^0-9]','');if($v){$fullRecovered=[int64]$v};continue}
            if($line -match '^Partial:\s*(.+?)\s*$'){$v=([string]$Matches[1] -replace '[^0-9]','');if($v){$partial=[int64]$v};continue}
            if($line -match '^Failed:\s*(.+?)\s*$'){$v=([string]$Matches[1] -replace '[^0-9]','');if($v){$failed=[int64]$v};continue}
        }
        [DateTime]$baseline=[DateTime]::MinValue
        foreach($path in @($full,$CopyReportPath)){
            if(-not [string]::IsNullOrWhiteSpace($path) -and [IO.File]::Exists($path)){
                $t=[IO.File]::GetLastWriteTimeUtc($path);if($t -gt $baseline){$baseline=$t}
            }
        }
        [int64]$currentGeneration=0;try{$currentGeneration=Get-RecoveryGeneration -State (Load-MapFile -Path $full)}catch{}
        [bool]$stale=if($reportGeneration -gt 0 -and $currentGeneration -gt 0){$reportGeneration -lt $currentGeneration}else{$latest.LastWriteTimeUtc -lt $baseline}
        [bool]$destinationMismatch=$false
        if(-not [string]::IsNullOrWhiteSpace($DestinationPath)){
            try{
                $expected=(Join-Path (Get-ArRecoveryRoot -DestinationPath $DestinationPath) 'unmapped')
                $destinationMismatch=([IO.Path]::GetFullPath($reportOutput).TrimEnd('\\') -ine [IO.Path]::GetFullPath($expected).TrimEnd('\\'))
            }catch{$destinationMismatch=$true}
            if($destinationMismatch){$stale=$true}
        }
        [bool]$allAttempted=($candidates -gt 0 -and ($fullRecovered+$partial+$failed) -ge $candidates)
        [bool]$remainingAlreadyFailed=($CurrentUnmappedCount -gt 0 -and $failed -ge $CurrentUnmappedCount)
        [bool]$exhausted=(-not $stale -and $allAttempted -and $remainingAlreadyFailed)
        return [pscustomobject]@{Found=$true;Exhausted=$exhausted;ReportPath=$latest.FullName;Candidates=$candidates;FullyRecovered=$fullRecovered;Partial=$partial;Failed=$failed;Stale=$stale;DestinationMismatch=$destinationMismatch;ReportOutput=$reportOutput}
    }catch{
        return [pscustomobject]@{Found=$false;Exhausted=$false;ReportPath=$null;Candidates=0;FullyRecovered=0;Partial=0;Failed=0;Stale=$true;DestinationMismatch=$false}
    }
}

function Invoke-RecoverUnmapped {
    Assert-Administrator
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'}
    $state=Load-MapFile -Path $Map;[void](Use-MapTimeoutSettings -State $state);[void](Assert-SurgicalMapReady -State $state)
    $copyReport=Get-CopyReportPath -MapPath $Map;if(-not [IO.File]::Exists($copyReport)){throw 'Copy report is required before UNMAPPED recovery.'}
    if([string]::IsNullOrWhiteSpace($Source)){$Source=Get-CopyReportHeaderValue -ReportPath $copyReport -Name 'Source'}
    if([string]::IsNullOrWhiteSpace($Destination)){$Destination=Get-CopyReportHeaderValue -ReportPath $copyReport -Name 'Destination'}
    if([string]::IsNullOrWhiteSpace($Source) -or [string]::IsNullOrWhiteSpace($Destination)){throw 'RecoverUnmapped needs source and destination.'}
    $Destination=Resolve-BootSystemDestinationRoot -Path $Destination
    $src=Get-VolumeContextForCopy -Path $Source;if([int]$src.DiskNumber -ne [int]$state.Disk.Number){throw 'Source does not match map disk.'}
    $sourceRoot=$src.FullPath.TrimEnd('\\')+'\\';$arRoot=Get-ArRecoveryRoot -DestinationPath $Destination;$outRoot=Join-Path $arRoot 'unmapped';if(-not [IO.Directory]::Exists($outRoot)){[void][IO.Directory]::CreateDirectory($outRoot)}
    $lost=@(Get-LostEntriesFromReport -ReportPath $copyReport|Where-Object {$_.Category -eq 'UNMAPPED'})
    $existingOutcome=Get-UnmappedRecoveryOutcome -MapPath $Map -CopyReportPath $copyReport -CurrentUnmappedCount $lost.Count -DestinationPath $Destination
    if($lost.Count -gt 0 -and [bool]$existingOutcome.Exhausted){Write-Host '';Write-Host 'Nothing to do: all current UNMAPPED candidates were already attempted for the current map state.' -ForegroundColor Green;return}
    $report=Get-UnmappedRecoveryReportPath -MapPath $Map;$runId=New-AdaptiveRunId;[int64]$umRevision=Get-MapRevision -State $state;[int64]$umGeneration=Get-RecoveryGeneration -State $state;[IO.File]::WriteAllText($report,("AdaptiveDisk UNMAPPED File-ID Recovery`r`nRunId: {0}`r`nGenerated: {1:o}`r`nSource: {2}`r`nOutput: {3}`r`nMapRevision: {4}`r`nRecoveryGeneration: {5}`r`nCandidates: {6}`r`n" -f $runId,[DateTime]::Now,$sourceRoot,$outRoot,$umRevision,$umGeneration,$lost.Count),[Text.UTF8Encoding]::new($false))
    Write-Host '';Write-Host 'AdaptiveDisk UNMAPPED File-ID Recovery' -ForegroundColor Cyan;Write-Host ("Candidates: {0:N0}" -f $lost.Count);Write-Host "Output: $outRoot"
    if($lost.Count -eq 0){Write-Host 'No UNMAPPED files remain.' -ForegroundColor Green;return}
    $mft=[AdaptiveDiskCopyNativeV065.NtfsFileTools]::EnumerateMft([string]$src.DriveLetter);$byPath=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($e in $mft.Entries){if(-not [string]::IsNullOrWhiteSpace([string]$e.RelativePath)){$byPath[[string]$e.RelativePath]=$e}}
    [int64]$full=0;[int64]$partial=0;[int64]$failed=0;[int64]$recoveredBytes=0;[int64]$unreadableBytes=0;[int]$index=0
    foreach($x in $lost){
        $index++;[string]$rel=[string]$x.Path;Write-Progress -Activity 'UNMAPPED File-ID Recovery' -Status ("{0}/{1} {2}" -f $index,$lost.Count,$rel) -PercentComplete ([int](100.0*$index/[Math]::Max(1,$lost.Count)))
        if(-not $byPath.ContainsKey($rel)){$failed++;Write-CopyReportLine -Path $report -Line ("FAILED`t{0}`tMFT_PATH_NOT_FOUND" -f $rel);continue}
        $entry=$byPath[$rel];[UInt64]$frn=[UInt64]$entry.FileReferenceNumber
        try{
            [int64]$length=[AdaptiveDiskFileIdNativeV090.NtfsFileIdTools]::GetFileSizeById([string]$src.DriveLetter,$frn)
            $native=@([AdaptiveDiskFileIdNativeV090.NtfsFileIdTools]::GetExtentsById([string]$src.DriveLetter,$frn));$layout=Convert-NativeExtentsToClassification -Extents $native -PartitionOffset ([int64]$src.PartitionOffset) -ClusterBytes ([int64]$src.ClusterBytes) -BadRanges $state.BadRanges
            $item=[pscustomobject]@{Length=$length;RelativePath=$rel;PhysicalExtents=@($layout.PhysicalExtents)}
            $bad=@(Get-SurgicalBadLogicalRanges -Item $item -BadRanges $state.BadRanges -Length $length);$good=@(Get-SurgicalGoodLogicalRanges -BadLogicalRanges $bad -Length $length)
            $target=Join-Path $outRoot $rel;$parent=[IO.Path]::GetDirectoryName($target);if(-not [IO.Directory]::Exists($parent)){[void][IO.Directory]::CreateDirectory($parent)};$temp=$target+'.adaptive-part';$sidecar=$target+'.adaptive-recovery.txt'
            if([IO.File]::Exists($temp)){try{[IO.File]::Delete($temp)}catch{}}
            $ctx=[pscustomobject]@{RecoveredBytes=[int64]0;UnreadableBytes=[int64]0;Attempts=[int64]0;Unreadable=[System.Collections.Generic.List[object]]::new()};foreach($r in $bad){$ctx.Unreadable.Add($r)}
            $fs=[IO.File]::Open($temp,[IO.FileMode]::Create,[IO.FileAccess]::ReadWrite,[IO.FileShare]::Read);$fs.SetLength($length)
            try{
                foreach($r in $good){[int64]$pos=[int64]$r.StartBytes;[int64]$end=[int64]$r.EndBytesExclusive;while($pos -lt $end){
                    [int]$req=[int][Math]::Min([int64](4MB),[int64]($end-$pos));$rr=[AdaptiveDiskFileIdNativeV090.NtfsFileIdTools]::ReadRangeByIdTimed([string]$src.DriveLetter,$frn,$pos,$req,$TimeoutMs,$CancelWaitMs);$ctx.Attempts++
                    [int64]$got=[int64][Math]::Max(0,[int]$rr.BytesRead);if($got -gt 0){$fs.Position=$pos;$fs.Write($rr.Data,0,[int]$got);$ctx.RecoveredBytes+=$got}
                    if($got -lt $req){
                        [int64]$failStart=$pos+$got;[int64]$failLen=$req-$got;[bool]$jumped=$false
                        if([string]$rr.Status -in @('FatalTimeout','Timeout','ReadError')){try{$fake=[pscustomobject]@{Status=[string]$rr.Status;FailedFileOffset=$failStart;FailedReadLength=$failLen};$mu=Invoke-CopyRuntimeMapUpdate -State $state -Item $item -CopyResult $fake -SourceContext $src -MapPath $Map -ReportPath $report;if($mu.Updated){$db=@(Get-SurgicalBadLogicalRanges -Item $item -BadRanges $state.BadRanges -Length $length);$hit=@($db|Where-Object {$failStart -ge [int64]$_.StartBytes -and $failStart -lt [int64]$_.EndBytesExclusive}|Select-Object -First 1);if($hit.Count -gt 0){$ctx.Unreadable.Add($hit[0]);$pos=[int64]$hit[0].EndBytesExclusive;$jumped=$true}}}catch{}}
                        if(-not $jumped){$ctx.Unreadable.Add([pscustomobject]@{StartBytes=$failStart;EndBytesExclusive=[int64]($failStart+$failLen)});$pos+=$req}else{continue}
                    }else{$pos+=$req}
                }}
                $fs.Flush()
            }finally{$fs.Dispose()}
            $ranges=@(Merge-SurgicalRanges -Ranges $ctx.Unreadable);[int64]$unreadable=0;foreach($r in $ranges){$unreadable+=[int64]$r.EndBytesExclusive-[int64]$r.StartBytes};[int64]$rec=[Math]::Max([int64]0,$length-$unreadable)
            if($rec -le 0){try{[IO.File]::Delete($temp)}catch{};$failed++;$unreadableBytes+=$length;Write-CopyReportLine -Path $report -Line ("FAILED`t{0}`t{1}`tNO_READABLE_BYTES" -f $rel,$frn);continue}
            if([IO.File]::Exists($target)){try{[IO.File]::Delete($target)}catch{}};[IO.File]::Move($temp,$target)
            if($unreadable -eq 0){if([IO.File]::Exists($sidecar)){try{[IO.File]::Delete($sidecar)}catch{}};$full++;Write-Host ("ID FULL    {0} | {1}" -f $rel,(Format-Bytes $length)) -ForegroundColor Green;Write-CopyReportLine -Path $copyReport -Line ("FILEID RECOVERY FULL`t{0}`t{1}" -f $rel,$length)}else{Write-SurgicalSidecar -Path $sidecar -SourcePath ("FILEID {0}: FRN {1}" -f $src.DriveLetter,$frn) -DestinationPath $target -OriginalBytes $length -RecoveredBytes $rec -UnreadableRanges $ranges -Item $item;$partial++;Write-Host ("ID PARTIAL {0} | recovered {1}/{2}" -f $rel,(Format-Bytes $rec),(Format-Bytes $length)) -ForegroundColor Yellow;Write-CopyReportLine -Path $copyReport -Line ("FILEID RECOVERY PARTIAL`t{0}`t{1}`t{2}`t{3}" -f $rel,$length,$rec,$unreadable)}
            $recoveredBytes+=$rec;$unreadableBytes+=$unreadable;Write-CopyReportLine -Path $report -Line ("RECOVERED`t{0}`t{1}`t{2}`t{3}`tFRN={4}" -f $rel,$length,$rec,$unreadable,$frn)
        }catch{$failed++;Write-Host ("ID FAIL    {0} | {1}" -f $rel,$_.Exception.Message) -ForegroundColor Red;Write-CopyReportLine -Path $report -Line ("FAILED`t{0}`t{1}" -f $rel,$_.Exception.Message)}
    }
    Write-Progress -Activity 'UNMAPPED File-ID Recovery' -Completed
    $summary=("Fully recovered: {0:N0}`r`nPartial: {1:N0}`r`nFailed: {2:N0}`r`nRecovered bytes: {3}`r`nUnreadable/unknown bytes: {4}`r`nOutput: {5}`r`nReport: {6}" -f $full,$partial,$failed,(Format-Bytes $recoveredBytes),(Format-Bytes $unreadableBytes),$outRoot,$report);Write-CopyReportLine -Path $report -Line '';Write-CopyReportLine -Path $report -Line $summary;Write-Host '';Write-Host $summary -ForegroundColor Cyan
}

function Get-ConfirmedBadTriggerForRange {
    param([Parameter(Mandatory=$true)]$State,[Parameter(Mandatory=$true)]$Range)
    [int64]$s=[int64]$Range.StartBytes;[int64]$e=[int64]$Range.EndBytesExclusive
    if($null -ne $State.PSObject.Properties['RuntimeDiscoveries']){foreach($r in @($State.RuntimeDiscoveries)){if($null -ne $r.PSObject.Properties['PhysicalTriggerOffsetBytes']){[int64]$o=[int64]$r.PhysicalTriggerOffsetBytes;if($o -ge $s -and $o -lt $e){return $o}}}}
    foreach($p in @($State.Probes)){if([string]$p.Class -eq 'BAD'){[int64]$o=[int64]$p.OffsetBytes;if($o -ge $s -and $o -lt $e){return $o}}}
    return [int64]-1
}

function Invoke-RefineBadRanges {
    Assert-Administrator
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'}
    $state=Load-MapFile -Path $Map;[void](Use-MapTimeoutSettings -State $state);[void](Assert-SurgicalMapReady -State $state)
    [int64]$diskSize=[int64]$state.Disk.SizeBytes;[int]$sector=if($null -ne $state.Disk.PSObject.Properties['BytesPerSector']){[int]$state.Disk.BytesPerSector}else{512};[int]$sample=if($null -ne $state.PSObject.Properties['Parameters']){[int][int64]$state.Parameters.SampleBytes}else{[int](1MB)};[int64]$boundary=[int64]$RefineMiB*$script:MiB
    $raw=$null;[int64]$before=Get-RangeBytes -Ranges $state.BadRanges;[int64]$shrunk=0;[int64]$skipped=0;$snapshot=@($state.BadRanges)
    Write-Host '';Write-Host 'AdaptiveDisk Refine BAD Boundaries' -ForegroundColor Cyan;Write-Host ("Ranges: {0:N0} | target boundary ~{1}" -f $snapshot.Count,(Format-Bytes $boundary))
    try{
        $raw=[AdaptiveDiskNativeV041.RawDiskSession]::new([int]$state.Disk.Number);try{$g=$raw.GetGeometry();$diskSize=[int64]$g.DiskSizeBytes;$sector=[int]$g.BytesPerSector}catch{}
        for($i=0;$i -lt $snapshot.Count;$i++){
            $old=$snapshot[$i];[int64]$trigger=Get-ConfirmedBadTriggerForRange -State $state -Range $old
            Write-Progress -Activity 'Refine BAD ranges' -Status ("{0}/{1} {2}-{3}" -f ($i+1),$snapshot.Count,(Format-Bytes ([int64]$old.StartBytes)),(Format-Bytes ([int64]$old.EndBytesExclusive))) -PercentComplete ([int](100.0*($i+1)/[Math]::Max(1,$snapshot.Count)))
            if($trigger -lt 0){$skipped++;continue}
            $current=@($state.BadRanges);$target=@($current|Where-Object {$trigger -ge [int64]$_.StartBytes -and $trigger -lt [int64]$_.EndBytesExclusive}|Select-Object -First 1);if($target.Count -eq 0){$skipped++;continue};$t=$target[0]
            $others=@($current|Where-Object {-not ([int64]$_.StartBytes -eq [int64]$t.StartBytes -and [int64]$_.EndBytesExclusive -eq [int64]$t.EndBytesExclusive)})
            [int64]$oldLen=[int64]$t.EndBytesExclusive-[int64]$t.StartBytes;$cache=New-ProbeCache -State $state
            try{
                $state.BadRanges=$others
                Resolve-FreshRuntimeBadIsland -Session $raw -State $state -Cache $cache -BadOffset $trigger -BoundaryBytes $boundary -SampleBytes $sample -Timeout $TimeoutMs -CancelWait $CancelWaitMs -DiskSize $diskSize -SectorSize $sector
                $cand=@($state.BadRanges|Where-Object {$trigger -ge [int64]$_.StartBytes -and $trigger -lt [int64]$_.EndBytesExclusive}|Select-Object -First 1)
                if($cand.Count -gt 0){[int64]$newLen=[int64]$cand[0].EndBytesExclusive-[int64]$cand[0].StartBytes;if($newLen -lt $oldLen){$shrunk+=($oldLen-$newLen);[void](Bump-MapRevision -State $state -Reason 'RefineReclaimed' -RecoveryGenerationChange:$true);Write-Host ("REFINED {0}-{1} -> {2}-{3} | saved {4}" -f (Format-Bytes ([int64]$t.StartBytes)),(Format-Bytes ([int64]$t.EndBytesExclusive)),(Format-Bytes ([int64]$cand[0].StartBytes)),(Format-Bytes ([int64]$cand[0].EndBytesExclusive)),(Format-Bytes ($oldLen-$newLen))) -ForegroundColor Green}else{$state.BadRanges=@(Merge-Ranges -Ranges (@($others)+$t))}}
                else{$state.BadRanges=@(Merge-Ranges -Ranges (@($others)+$t))}
            }catch{$state.BadRanges=@(Merge-Ranges -Ranges (@($others)+$t));Write-Host ("REFINE WARN {0}: {1}" -f ($i+1),$_.Exception.Message) -ForegroundColor DarkYellow}
            $state.GoodRanges=@(Build-GoodRanges -DiskSize $diskSize -BadRanges $state.BadRanges);$state.ToolVersion=$script:ToolVersion;Save-MapFile -State $state -Path $Map
        }
    }finally{if($null -ne $raw){$raw.Dispose()};Write-Progress -Activity 'Refine BAD ranges' -Completed}
    [int64]$after=Get-RangeBytes -Ranges $state.BadRanges
    # A smaller BAD map can improve previous PARTIAL/FAILED Fast recoveries. Keep FULL results,
    # but invalidate non-full resume entries so the next Surgical pass can exploit reclaimed spans.
    if($after -lt $before){
        Save-MapFile -State $state -Path $Map
        try{
            $cr=Get-CopyReportPath -MapPath $Map;$dst=Get-CopyReportHeaderValue -ReportPath $cr -Name 'Destination'
            if(-not [string]::IsNullOrWhiteSpace($dst)){
                $arr=Get-ArRecoveryRoot -DestinationPath $dst;$ars=Read-ArState -ArRoot $arr;$ard=Get-ArStateDictionary -State $ars
                foreach($k in @($ard.Keys)){if([string]$ard[$k].Status -ne 'FULL'){[void]$ard.Remove($k)}}
                Save-ArState -State $ars -Dictionary $ard -ArRoot $arr
            }
        }catch{}
    }
    Save-RefineWorkflowState -MapPath $Map -MapRevision (Get-MapRevision -State $state) -RecoveryGeneration (Get-RecoveryGeneration -State $state) -ReclaimedBytes ([Math]::Max([int64]0,$before-$after)) -RangeCount @($state.BadRanges).Count
    Write-Host '';Write-Host ("Refine complete | BAD before {0} | after {1} | reclaimed {2} | no confirmed trigger {3:N0}" -f (Format-Bytes $before),(Format-Bytes $after),(Format-Bytes ([Math]::Max([int64]0,$before-$after))),$skipped) -ForegroundColor Cyan
}

function Get-RecoverySummaryData {
    param([Parameter(Mandatory=$true)][string]$MapPath,[string]$DestinationPath)
    $state=Load-MapFile -Path $MapPath;$copyReport=Get-CopyReportPath -MapPath $MapPath;$lost=@();if([IO.File]::Exists($copyReport)){$lost=@(Get-LostEntriesFromReport -ReportPath $copyReport)}
    $bad=@($lost|Where-Object {$_.Category -eq 'BAD'});$unmapped=@($lost|Where-Object {$_.Category -eq 'UNMAPPED'});$unresolved=@($lost|Where-Object {$_.Category -eq 'UNRESOLVED'});[int64]$badBytes=0;foreach($x in $bad){if($x.SizeKnown){$badBytes+=[int64]$x.Bytes}}
    if([string]::IsNullOrWhiteSpace($DestinationPath) -and [IO.File]::Exists($copyReport)){$DestinationPath=Get-CopyReportHeaderValue -ReportPath $copyReport -Name 'Destination'}
    [int64]$arFull=0;[int64]$arPartial=0;[int64]$arFailed=0;[int64]$arRecovered=0;[int64]$arUnreadable=0;$arStatePath=$null
    if(-not [string]::IsNullOrWhiteSpace($DestinationPath)){try{$arRoot=Get-ArRecoveryRoot -DestinationPath $DestinationPath;$arStatePath=Get-ArStatePath -ArRoot $arRoot;if([IO.File]::Exists($arStatePath)){$ars=Read-ArState -ArRoot $arRoot;[int64]$curGen=Get-RecoveryGeneration -State $state;foreach($e in @($ars.Entries)){[int64]$eg=if($null -ne $e.PSObject.Properties['RecoveryGeneration']){[int64]$e.RecoveryGeneration}else{0};if($eg -eq 0 -and $curGen -eq 1){$eg=1};if([string]$e.Status -eq 'FULL'){$arFull++;$arRecovered+=[int64]$e.RecoveredBytes;continue};if($eg -ne $curGen){continue};switch([string]$e.Status){'PARTIAL'{$arPartial++;$arRecovered+=[int64]$e.RecoveredBytes;$arUnreadable+=[int64]$e.UnreadableBytes}'FAILED'{$arFailed++;$arUnreadable+=[int64]$e.UnreadableBytes}}}}}catch{}}
    return [pscustomobject]@{State=$state;CopyReport=$copyReport;Lost=$lost;Bad=$bad;Unmapped=$unmapped;Unresolved=$unresolved;BadBytes=$badBytes;Destination=$DestinationPath;ArStatePath=$arStatePath;ArFull=$arFull;ArPartial=$arPartial;ArFailed=$arFailed;ArRecoveredBytes=$arRecovered;ArUnreadableBytes=$arUnreadable;VerifyReport=(Get-VerifyReportPath -MapPath $MapPath)}
}

function Get-FinalRecoveryAccounting {
    param([Parameter(Mandatory=$true)]$Summary)
    [int64]$badCount=@($Summary.Bad).Count
    [int64]$processed=[int64]$Summary.ArFull+[int64]$Summary.ArPartial+[int64]$Summary.ArFailed
    [int64]$pending=[Math]::Max([int64]0,$badCount-$processed)
    [int64]$withoutOutput=[int64]$Summary.ArFailed+$pending+[int64]@($Summary.Unmapped).Count+[int64]@($Summary.Unresolved).Count
    return [pscustomobject]@{
        BadCount=$badCount
        SurgicalProcessed=$processed
        SurgicalPending=$pending
        RecoveredOutputFiles=([int64]$Summary.ArFull+[int64]$Summary.ArPartial)
        FailedFiles=[int64]$Summary.ArFailed
        UnmappedFiles=[int64]@($Summary.Unmapped).Count
        UnresolvedFiles=[int64]@($Summary.Unresolved).Count
        StillWithoutRecoveredOutput=$withoutOutput
    }
}

function Get-HtmlReportPath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath;$dir=[IO.Path]::GetDirectoryName($full);$name=[IO.Path]::GetFileNameWithoutExtension($full);$stamp=[DateTime]::Now.ToString('yyyy-MM-dd_HH-mm-ss');return [IO.Path]::Combine($dir,($name+'.report-'+$stamp+'.html'))
}

function Export-AdaptiveHtmlReport {
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'};$sum=Get-RecoverySummaryData -MapPath $Map -DestinationPath $Destination;$acct=Get-FinalRecoveryAccounting -Summary $sum;$st=$sum.State;$out=Get-HtmlReportPath -MapPath $Map;$enc={param($x)[Net.WebUtility]::HtmlEncode([string]$x)}
    [int64]$badMapBytes=Get-RangeBytes -Ranges $st.BadRanges;$runtime=if($null -ne $st.PSObject.Properties['RuntimeDiscoveries']){@($st.RuntimeDiscoveries).Count}else{0};$grid=@(Get-WizardAsciiGrid -State $st -Width 120 -Rows 8)-join "`n"
    $rows=[Text.StringBuilder]::new();foreach($x in @($sum.Lost|Select-Object -First 5000)){[void]$rows.AppendLine(("<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td></tr>" -f (&$enc $x.Category),(&$enc $(if($x.SizeKnown){Format-Bytes ([int64]$x.Bytes)}else{'unknown'})),(&$enc $x.Path),(&$enc $x.Detail)))}
    $htmlRunId=New-AdaptiveRunId
    $html=@"
<!doctype html><html><head><meta charset="utf-8"><title>AdaptiveDisk Report</title><style>body{font-family:Segoe UI,Arial,sans-serif;max-width:1400px;margin:32px auto;padding:0 24px;background:#111;color:#eee}h1,h2{color:#9ad}code,pre{background:#1b1b1b;padding:12px;border-radius:6px;overflow:auto}.k{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:10px}.c{background:#1b1b1b;padding:14px;border-radius:8px}table{width:100%;border-collapse:collapse;font-size:13px}td,th{border-bottom:1px solid #333;padding:6px;text-align:left}.bad{color:#f88}.good{color:#8f8}</style></head><body>
<h1>AdaptiveDisk $($script:ToolVersion) Recovery Report</h1><p>Generated $([DateTime]::Now.ToString('u')) | RunId: $htmlRunId | MapRevision: $(Get-MapRevision -State $st) | RecoveryGeneration: $(Get-RecoveryGeneration -State $st)</p>
<div class="k"><div class="c"><b>Disk</b><br>$(&$enc $st.Disk.FriendlyName)<br>$(Format-Bytes ([int64]$st.Disk.SizeBytes))</div><div class="c"><b>Map</b><br>Completed: $($st.Completed)<br>BAD: $(Format-Bytes $badMapBytes) / $(@($st.BadRanges).Count) ranges<br>Runtime discoveries: $runtime</div><div class="c"><b>Normal-copy unrecovered</b><br>BAD files: $($sum.Bad.Count) / $(Format-Bytes $sum.BadBytes)<br>UNMAPPED: $($sum.Unmapped.Count)<br>UNRESOLVED: $($sum.Unresolved.Count)</div><div class="c"><b>Surgical state</b><br>FULL: $($sum.ArFull)<br>PARTIAL: $($sum.ArPartial)<br>FAILED: $($sum.ArFailed)<br>Pending: $($acct.SurgicalPending)<br>Recovered: $(Format-Bytes $sum.ArRecoveredBytes)<br>Unreadable: $(Format-Bytes $sum.ArUnreadableBytes)</div><div class="c"><b>Still without recovered output</b><br>Surgical FAILED: $($acct.FailedFiles)<br>Surgical pending: $($acct.SurgicalPending)<br>UNMAPPED: $($acct.UnmappedFiles)<br>UNRESOLVED: $($acct.UnresolvedFiles)<br><b>Total: $($acct.StillWithoutRecoveredOutput)</b></div></div>
<h2>Disk map</h2><pre>$(&$enc $grid)</pre><p>O = accepted GOOD, | = scan BAD, ! = runtime BAD, ? = unknown</p>
<h2>Unrecovered / damaged files</h2><table><thead><tr><th>Category</th><th>Size</th><th>Path</th><th>Detail</th></tr></thead><tbody>$rows</tbody></table>
<p>Copy report: $(&$enc $sum.CopyReport)<br>Verify report: $(&$enc $sum.VerifyReport)</p></body></html>
"@
    [IO.File]::WriteAllText($out,$html,[Text.UTF8Encoding]::new($false));Write-Host ("HTML report: $out") -ForegroundColor Green;return $out
}

function Show-FinalRecoverySummary {
    if([string]::IsNullOrWhiteSpace($Map)){throw 'Specify -Map path.'};$s=Get-RecoverySummaryData -MapPath $Map -DestinationPath $Destination;$a=Get-FinalRecoveryAccounting -Summary $s;[int64]$mapBad=Get-RangeBytes -Ranges $s.State.BadRanges
    Write-Host '';Write-Host 'AdaptiveDisk Recovery Complete / Final State' -ForegroundColor Cyan
    Write-Host ("Map: completed={0} | BAD {1} in {2:N0} ranges" -f $s.State.Completed,(Format-Bytes $mapBad),@($s.State.BadRanges).Count)
    Write-Host ''
    Write-Host 'Normal-copy unrecovered' -ForegroundColor Cyan
    Write-Host ("  BAD:        {0:N0} files / {1}" -f $s.Bad.Count,(Format-Bytes $s.BadBytes))
    Write-Host ("  UNMAPPED:   {0:N0}" -f $s.Unmapped.Count)
    Write-Host ("  UNRESOLVED: {0:N0}" -f $s.Unresolved.Count)
    Write-Host ''
    Write-Host 'Surgical Recovery' -ForegroundColor Cyan
    Write-Host ("  FULL:       {0:N0}" -f $s.ArFull)
    Write-Host ("  PARTIAL:    {0:N0}" -f $s.ArPartial)
    Write-Host ("  FAILED:     {0:N0}" -f $s.ArFailed)
    Write-Host ("  PENDING:    {0:N0}" -f $a.SurgicalPending)
    Write-Host ("  Processed:  {0:N0} / {1:N0} BAD files" -f $a.SurgicalProcessed,$a.BadCount)
    Write-Host ("  Recovered:  {0}" -f (Format-Bytes $s.ArRecoveredBytes))
    Write-Host ("  Unreadable: {0}" -f (Format-Bytes $s.ArUnreadableBytes))
    Write-Host ''
    Write-Host 'Still without recovered output' -ForegroundColor Cyan
    Write-Host ("  Surgical FAILED:  {0:N0}" -f $a.FailedFiles)
    Write-Host ("  Surgical pending: {0:N0}" -f $a.SurgicalPending)
    Write-Host ("  UNMAPPED:          {0:N0}" -f $a.UnmappedFiles)
    Write-Host ("  UNRESOLVED:        {0:N0}" -f $a.UnresolvedFiles)
    Write-Host ("  TOTAL:             {0:N0}" -f $a.StillWithoutRecoveredOutput) -ForegroundColor $(if($a.StillWithoutRecoveredOutput -eq 0){'Green'}else{'Yellow'})
    Write-Host ''
    Write-Host ("Verify: {0}" -f $(if([IO.File]::Exists($s.VerifyReport)){'report present'}else{'not run'}))
}


function Get-ConsoleDimensionsSafe {
    [int]$width=100;[int]$height=30
    try{
        $width=[Math]::Max(40,[int][Console]::WindowWidth)
        $height=[Math]::Max(15,[int][Console]::WindowHeight)
    }catch{}
    return [pscustomobject]@{Width=$width;Height=$height}
}

function Limit-ConsoleText {
    param([string]$Text,[int]$Width)
    if($null -eq $Text){return ''}
    if($Width -lt 4){return $Text}
    if($Text.Length -le $Width){return $Text}
    return ($Text.Substring(0,$Width-3)+'...')
}

function Get-CachedWizardMapState {
    param([Parameter(Mandatory=$true)][string]$Path)
    $full=Resolve-LocalFilePath -Path $Path
    if(-not (Test-Path -LiteralPath $full)){return $null}
    $item=Get-Item -LiteralPath $full -ErrorAction Stop
    if($script:WizardMapCachePath -eq $full -and $script:WizardMapCacheTime -eq $item.LastWriteTimeUtc.Ticks -and $null -ne $script:WizardMapCacheState){
        return $script:WizardMapCacheState
    }
    $st=Load-MapFile -Path $full
    $script:WizardMapCachePath=$full
    $script:WizardMapCacheTime=$item.LastWriteTimeUtc.Ticks
    $script:WizardMapCacheState=$st
    return $st
}

function Get-LocalPathDiskNumber {
    param([Parameter(Mandatory=$true)][string]$Path)
    try{
        $full=Resolve-LocalFilePath -Path $Path
        $root=[IO.Path]::GetPathRoot($full)
        if($root -notmatch '^([A-Za-z]):\\'){return -1}
        $letter=[char]$matches[1]
        $part=Get-Partition -DriveLetter $letter -ErrorAction Stop | Select-Object -First 1
        return [int]$part.DiskNumber
    }catch{return -1}
}

function Get-WizardSafeMapDirectory {
    [string]$base=$env:LOCALAPPDATA
    if([string]::IsNullOrWhiteSpace($base)){$base=[Environment]::GetFolderPath('LocalApplicationData')}
    $dir=Join-Path $base 'AdaptiveDisk\Maps'
    if(-not [IO.Directory]::Exists($dir)){[void][IO.Directory]::CreateDirectory($dir)}
    return $dir
}

function Get-WizardMapFileName {
    param([Parameter(Mandatory=$true)]$DiskObject)
    $id=Get-DiskIdentityInfo -DiskObject $DiskObject
    [string]$model=([regex]::Replace(([string]$DiskObject.FriendlyName).Trim(),'[^A-Za-z0-9]+','-')).Trim('-')
    if([string]::IsNullOrWhiteSpace($model)){$model='Disk'}
    if($model.Length -gt 56){$model=$model.Substring(0,56).Trim('-')}
    [string]$serial=if([string]$id.IdentitySource -eq 'Serial'){([regex]::Replace(([string]$id.Serial).Trim(),'[^A-Za-z0-9]+','-')).Trim('-')}else{''}
    if($serial.Length -gt 32){$serial=$serial.Substring(0,32).Trim('-')}
    [string]$suffix='-id'+[string]$id.ShortIdentity
    [string]$stem=$model
    if(-not [string]::IsNullOrWhiteSpace($serial)){$stem+='-'+$serial}
    $stem+=$suffix
    return $stem+'-good-map-v4.json'
}

function Ensure-WizardMapOffSourceDisk {
    param([Parameter(Mandatory=$true)][string]$MapPath,[Parameter(Mandatory=$true)]$DiskObject)
    if((Get-LocalPathDiskNumber -Path $MapPath) -ne [int]$DiskObject.Number){return $MapPath}
    $safe=Join-Path (Get-WizardSafeMapDirectory) (Get-WizardMapFileName -DiskObject $DiskObject)
    if([IO.File]::Exists($MapPath)){
        try{
            $state=Load-MapFile -Path $MapPath
            if(-not (Test-MapDiskIdentity -State $state -DiskObject $DiskObject)){throw 'Map identity/serial does not match the selected physical disk.'}
            [void](Set-MapDiskIdentity -State $state -DiskObject $DiskObject)
            Save-MapFile -State $state -Path $safe
            Write-Host ("Map metadata moved off the selected source disk: {0}" -f $safe) -ForegroundColor Yellow
        }catch{throw "The map is stored on the selected source disk and could not be migrated off-source. $($_.Exception.Message)"}
    }
    return $safe
}

function Assert-MapPathOffSourceDisk {
    param([Parameter(Mandatory=$true)][string]$MapPath,[Parameter(Mandatory=$true)][int]$SourceDiskNumber)
    if((Get-LocalPathDiskNumber -Path $MapPath) -eq $SourceDiskNumber){
        throw "The map path is on the selected source disk. AdaptiveDisk keeps the source read-only; place -Map on another physical disk."
    }
}

function Find-WizardMapsForDisk {
    param([Parameter(Mandatory=$true)]$DiskObject)
    $id=Get-DiskIdentityInfo -DiskObject $DiskObject
    [string]$serial=if([string]$id.IdentitySource -eq 'Serial'){([string]$id.Serial).Trim()}else{''}
    [string]$identity=[string]$id.Identity
    [string]$canonicalName=Get-WizardMapFileName -DiskObject $DiskObject
    $result=[System.Collections.Generic.List[object]]::new()
    $searchDirs=@((Get-Location).Path,(Get-WizardSafeMapDirectory)) | Select-Object -Unique
    foreach($searchDir in $searchDirs){
      foreach($f in @(Get-ChildItem -LiteralPath $searchDir -Filter '*.json' -File -ErrorAction SilentlyContinue | Where-Object {$_.Name -notmatch '(?i)PRESERVED|\.tmp|\.destination\.json$'})){
        $sr=$null
        try{
            $sr=[IO.StreamReader]::new($f.FullName,[Text.Encoding]::UTF8,$true,131072)
            $buf=New-Object char[] 131072
            [int]$n=$sr.ReadBlock($buf,0,$buf.Length)
            if($n -le 0){continue}
            [string]$head=-join $buf[0..($n-1)]
            if($head -notmatch '"FormatVersion"\s*:\s*4'){continue}
            if($head -notmatch '"Algorithm"\s*:\s*"GoodFirstRecoveryGated"'){continue}
            [bool]$match=$false
            if($head.IndexOf($identity,[StringComparison]::OrdinalIgnoreCase) -ge 0){$match=$true}
            elseif(-not [string]::IsNullOrWhiteSpace($serial) -and $head -match ('"SerialNumber"\s*:\s*"'+[regex]::Escape($serial)+'"')){$match=$true}
            # Never auto-match a legacy map using only Disk Number/model/size: identical disks can swap numbers.
            if($match){$result.Add($f)}
        }catch{}finally{if($null -ne $sr){$sr.Dispose()}}
      }
    }
    $all=@($result.ToArray() | Sort-Object LastWriteTime -Descending)
    $canonical=@($all | Where-Object {$_.Name -eq $canonicalName})
    if($canonical.Count -gt 0){return @($canonical | Select-Object -First 1)}
    return $all
}

function Ensure-WizardCanonicalMapPath {
    param([Parameter(Mandatory=$true)][string]$MapPath,[Parameter(Mandatory=$true)]$DiskObject)
    if(-not [IO.File]::Exists($MapPath)){return $MapPath}
    $current=Resolve-LocalFilePath -Path $MapPath
    $canonical=Join-Path ([IO.Path]::GetDirectoryName($current)) (Get-WizardMapFileName -DiskObject $DiskObject)
    $state=Load-MapFile -Path $current
    if(-not (Test-MapDiskIdentity -State $state -DiskObject $DiskObject)){throw 'Selected map does not belong to this physical disk.'}
    [bool]$needsIdentity=($null -eq $state.Disk.PSObject.Properties['DiskIdentity'] -or [string]::IsNullOrWhiteSpace([string]$state.Disk.DiskIdentity))
    [bool]$numberChanged=([int]$state.Disk.Number -ne [int]$DiskObject.Number)
    [void](Set-MapDiskIdentity -State $state -DiskObject $DiskObject)
    if([string]::Equals($current,$canonical,[StringComparison]::OrdinalIgnoreCase)){
        if($needsIdentity -or $numberChanged){Save-MapFile -State $state -Path $current}
        return $current
    }
    Save-MapFile -State $state -Path $canonical
    Write-Host ("Legacy map adopted into disk-specific file: {0}" -f $canonical) -ForegroundColor Yellow
    return $canonical
}

function Get-DefaultWizardMapPath {
    param([Parameter(Mandatory=$true)]$DiskObject)
    [string]$base=(Get-Location).Path
    if((Get-LocalPathDiskNumber -Path $base) -eq [int]$DiskObject.Number){$base=Get-WizardSafeMapDirectory}
    return Join-Path $base (Get-WizardMapFileName -DiskObject $DiskObject)
}

function Select-WizardDisk {
    Clear-Host
    Write-Host ("AdaptiveDisk {0} - List and Select Disk" -f $script:ToolVersion) -ForegroundColor Cyan
    Write-Host ''
    Show-DiskList
    Write-Host ''
    $answer=Read-Host 'Disk number [Q back]'
    if($answer -match '^(?i:q)$'){return $false}
    [int]$n=-1
    if(-not [int]::TryParse($answer,[ref]$n)){Write-Host 'Invalid disk number.' -ForegroundColor Red;Start-Sleep -Seconds 1;return $false}
    try{$d=Get-Disk -Number $n -ErrorAction Stop}catch{Write-Host $_.Exception.Message -ForegroundColor Red;Start-Sleep -Seconds 1;return $false}
    $diskId=Get-DiskIdentityInfo -DiskObject $d
    if(-not [bool]$diskId.Stable){Write-Warning 'Windows exposed no serial, UniqueId, or PNP identity for this disk. AdaptiveDisk will keep it separate by current Disk Number, but automatic identity across reconnects cannot be guaranteed.'}
    $script:WizardDiskNumber=$n
    $script:WizardMapPath=$null
    $candidates=@(Find-WizardMapsForDisk -DiskObject $d)
    if($candidates.Count -eq 1){
        $script:WizardMapPath=$candidates[0].FullName
    }elseif($candidates.Count -gt 1){
        Write-Host ''
        Write-Host 'Maps found for this disk:' -ForegroundColor Cyan
        for($i=0;$i -lt $candidates.Count;$i++){
            Write-Host ("[{0}] {1} | {2:N1} MiB | {3}" -f ($i+1),$candidates[$i].Name,($candidates[$i].Length/1MB),$candidates[$i].LastWriteTime)
        }
        Write-Host ("[{0}] New map" -f ($candidates.Count+1))
        $m=Read-Host 'Map choice [default 1]'
        if([string]::IsNullOrWhiteSpace($m)){$m='1'}
        [int]$mi=0
        if([int]::TryParse($m,[ref]$mi) -and $mi -ge 1 -and $mi -le $candidates.Count){$script:WizardMapPath=$candidates[$mi-1].FullName}
        elseif($mi -eq $candidates.Count+1){$script:WizardMapPath=Get-DefaultWizardMapPath -DiskObject $d}
        else{$script:WizardMapPath=$candidates[0].FullName}
    }else{
        $script:WizardMapPath=Get-DefaultWizardMapPath -DiskObject $d
    }
    $script:WizardMapPath=Ensure-WizardMapOffSourceDisk -MapPath $script:WizardMapPath -DiskObject $d
    $script:WizardMapPath=Ensure-WizardCanonicalMapPath -MapPath $script:WizardMapPath -DiskObject $d
    Initialize-WizardDestination
    return $true
}

function Ensure-WizardSelection {
    if($script:WizardDiskNumber -ge 0){
        try{[void](Get-Disk -Number $script:WizardDiskNumber -ErrorAction Stop);return $true}catch{}
    }
    return Select-WizardDisk
}

function Get-WizardCompletedDepth {
    if([string]::IsNullOrWhiteSpace($script:WizardMapPath) -or -not (Test-Path -LiteralPath $script:WizardMapPath)){return 0}
    try{
        $st=Get-CachedWizardMapState -Path $script:WizardMapPath
        if($null -ne $st.PSObject.Properties['Progress'] -and $null -ne $st.Progress){return [int]$st.Progress.LastCompletedDepth}
    }catch{}
    return 0
}

function Invoke-WizardPrepareMap {
    if(-not (Ensure-WizardSelection)){return}
    $d=Get-Disk -Number $script:WizardDiskNumber -ErrorAction Stop
    [int]$completed=Get-WizardCompletedDepth
    [int64]$sample=[int64]$SampleMiB*$script:MiB
    $rows=@(Get-ScanAccuracyRows -DiskSize ([int64]$d.Size) -SampleBytes $sample -DiskObject $d -CompletedDepth $completed)
    [string]$storedTimeoutProfile=''
    if($completed -gt 0 -and (Test-Path -LiteralPath $script:WizardMapPath)){
        try{$storedTimeoutProfile=Get-MapTimeoutProfileName -State (Get-CachedWizardMapState -Path $script:WizardMapPath)}catch{}
    }
    Clear-Host
    Write-Host 'Prepare / Update Disk Map' -ForegroundColor Cyan
    Write-Host ("Disk {0} | {1} | {2} | {3} | {4}" -f $d.Number,(Get-DiskDriveLetters -Number $d.Number),$d.FriendlyName,(Format-Bytes ([int64]$d.Size)),(Get-DiskMediaProfile -DiskObject $d).Kind)
    Write-Host ("Map: {0}" -f $script:WizardMapPath)
    if($completed -gt 0){Write-Host ("Completed depth: {0}" -f $completed) -ForegroundColor Green}
    if(-not [string]::IsNullOrWhiteSpace($storedTimeoutProfile)){Write-Host ("Timeout Speed: {0} (stored in map; use R to change)" -f $storedTimeoutProfile) -ForegroundColor DarkCyan}
    Write-Host ''
    if($rows.Count -gt 0){Write-Host ("Clean-disk ETA basis: {0} ~{1:N0} MB/s. BAD/recovery time is additional." -f $rows[0].MediaKind,$rows[0].SpeedMBps) -ForegroundColor DarkYellow}
    $testRow=@($rows | Where-Object {$_.TestingOnly})[0]
    [string]$testState=if($completed -ge [int]$testRow.Depth){'DONE'}else{'    '}
    Write-Host ("[T] Super Fast (TESTING ONLY) depth {0,2} | gap {1,10} | ~{2,6:N2}% sampled | remaining ~{3} {4}" -f $testRow.Depth,(Format-Bytes $testRow.ActualGap),$testRow.SamplePct,(Format-ScanDuration $testRow.EstimatedSeconds),$testState) -ForegroundColor Yellow
    foreach($r in @($rows | Where-Object {-not $_.TestingOnly})){
        [string]$state=if($completed -ge [int]$r.Depth){'DONE'}else{'    '}
        Write-Host ("[{0}] {1,-10} depth {2,2} | gap {3,10} | ~{4,6:N2}% sampled | remaining ~{5} {6}" -f $r.Choice,$r.Name,$r.Depth,(Format-Bytes $r.ActualGap),$r.SamplePct,(Format-ScanDuration $r.EstimatedSeconds),$state)
    }
    Write-Host '[R] Restart map from scratch'
    Write-Host '[0] Back'
    $choice=Read-Host 'Choice [default 2]'
    if($choice -eq '0'){return}
    [bool]$restartNow=$false
    if($choice -match '^(?i:r)$'){
        $restartNow=$true
        $choice=Read-Host 'Accuracy for restarted map [1-5, T testing, default 2]'
    }
    if([string]::IsNullOrWhiteSpace($choice)){$choice='2'}
    [int]$acc=0
    if($choice -match '^(?i:t)$'){$acc=6}
    elseif(-not [int]::TryParse($choice,[ref]$acc) -or $acc -lt 1 -or $acc -gt 5){Write-Host 'Invalid choice.' -ForegroundColor Red;Start-Sleep -Seconds 1;return}
    if($restartNow -or $completed -le 0 -or -not (Test-Path -LiteralPath $script:WizardMapPath)){
        $tp=Select-TimeoutSpeed -Default 'Normal'
        if([string]$tp.Name -eq 'Auto'){
            [void](Start-AutoTimeoutBenchmark)
        }else{
            [void](Set-TimeoutSpeedProfile -Name ([string]$tp.Name))
        }
    }else{
        try{[void](Use-MapTimeoutSettings -State (Get-CachedWizardMapState -Path $script:WizardMapPath))}catch{}
    }
    $script:Disk=[int]$d.Number
    $script:Map=$script:WizardMapPath
    $script:Accuracy=$acc
    $script:Restart=$restartNow
    Invoke-GoodFirstScan
    $script:Restart=$false
    $script:WizardMapCachePath=$null;$script:WizardMapCacheState=$null;$script:WizardMapCacheTime=[int64]-1
    Write-Host '';Write-WizardRecommendation -Prefix 'Recommended next'
    Read-Host 'Press Enter to return to the wizard' | Out-Null
}

function Get-WizardAsciiGrid {
    param([Parameter(Mandatory=$true)]$State,[int]$Width,[int]$Rows)
    [int64]$size=[int64]$State.Disk.SizeBytes
    [int]$total=[Math]::Max(1,$Width*$Rows)
    $cells=New-Object char[] $total
    [char]$base=if([bool]$State.Completed){'O'}else{'?'}
    for($i=0;$i -lt $total;$i++){$cells[$i]=$base}
    if(-not [bool]$State.Completed){
        foreach($p in @($State.Probes)){
            if([string]$p.Class -ne 'GOOD'){continue}
            [int]$idx=[Math]::Min($total-1,[Math]::Max(0,[int][Math]::Floor(([int64]$p.OffsetBytes/[double]$size)*$total)))
            $cells[$idx]='O'
        }
    }
    foreach($r in @($State.BadRanges)){
        [int]$a=[Math]::Min($total-1,[Math]::Max(0,[int][Math]::Floor(([int64]$r.StartBytes/[double]$size)*$total)))
        [int]$b=[Math]::Min($total-1,[Math]::Max($a,[int][Math]::Floor((([int64]$r.EndBytesExclusive-1)/[double]$size)*$total)))
        for($i=$a;$i -le $b;$i++){$cells[$i]='|'}
    }
    if($null -ne $State.PSObject.Properties['RuntimeDiscoveries']){
        foreach($r in @($State.RuntimeDiscoveries)){
            [int64]$rs=[int64]$r.RangeStartBytes;[int64]$re=[int64]$r.RangeEndBytesExclusive
            [int]$a=[Math]::Min($total-1,[Math]::Max(0,[int][Math]::Floor(($rs/[double]$size)*$total)))
            [int]$b=[Math]::Min($total-1,[Math]::Max($a,[int][Math]::Floor((($re-1)/[double]$size)*$total)))
            for($i=$a;$i -le $b;$i++){$cells[$i]='!'}
        }
    }
    $lines=[System.Collections.Generic.List[string]]::new()
    for($row=0;$row -lt $Rows;$row++){$lines.Add((-join $cells[($row*$Width)..(($row+1)*$Width-1)]))}
    return $lines.ToArray()
}

function Show-WizardBadRanges {
    param([Parameter(Mandatory=$true)]$State)
    Clear-Host
    Write-Host 'BAD ranges' -ForegroundColor Cyan
    $bad=@($State.BadRanges)
    if($bad.Count -eq 0){Write-Host 'No BAD ranges recorded.' -ForegroundColor Green}
    else{
        $i=0
        @($bad|ForEach-Object{$i++;[pscustomobject]@{Band=$i;Start=Format-Bytes ([int64]$_.StartBytes);End=Format-Bytes ([int64]$_.EndBytesExclusive);Length=Format-Bytes ([int64]$_.EndBytesExclusive-[int64]$_.StartBytes)}})|Format-Table -AutoSize | Out-Host
    }
    Read-Host 'Press Enter to return' | Out-Null
}

function Show-WizardMap {
    if(-not (Ensure-WizardSelection)){return}
    if([string]::IsNullOrWhiteSpace($script:WizardMapPath) -or -not (Test-Path -LiteralPath $script:WizardMapPath)){Write-Host 'No map exists for the selected disk.' -ForegroundColor Yellow;Start-Sleep -Seconds 1;return}
    while($true){
        $state=Get-CachedWizardMapState -Path $script:WizardMapPath
        $dim=Get-ConsoleDimensionsSafe
        [int]$mapWidth=[Math]::Max(30,$dim.Width-2)
        [int]$mapRows=[Math]::Max(1,$dim.Height-13)
        Clear-Host
        Write-Host ("AdaptiveDisk Map | Disk {0} | {1} | {2}" -f $state.Disk.Number,(Get-DiskDriveLetters -Number ([int]$state.Disk.Number)),$state.Disk.FriendlyName) -ForegroundColor Cyan
        Write-Host ("0 bytes{0}{1}" -f (' ' * [Math]::Max(1,$mapWidth-20)),(Format-Bytes ([int64]$state.Disk.SizeBytes)))
        foreach($line in @(Get-WizardAsciiGrid -State $state -Width $mapWidth -Rows $mapRows)){Write-Host $line}
        [double]$cellBytes=[int64]$state.Disk.SizeBytes/[double]($mapWidth*$mapRows)
        [int64]$badBytes=Get-RangeBytes -Ranges $state.BadRanges
        [int]$runtime=if($null -ne $state.PSObject.Properties['RuntimeDiscoveries']){@($state.RuntimeDiscoveries).Count}else{0}
        Write-Host ("Each character ~{0} | BAD {1} in {2:N0} ranges | runtime discoveries {3:N0}" -f (Format-Bytes ([int64]$cellBytes)),(Format-Bytes $badBytes),@($state.BadRanges).Count,$runtime)
        Write-Host 'O GOOD   | scan BAD   ! runtime BAD   ? not yet accepted' -ForegroundColor DarkGray
        Write-Host '[R] Refresh after resize   [B] BAD ranges   [Q] Back'
        $key=Read-Host 'Choice'
        if($key -match '^(?i:q)$'){return}
        if($key -match '^(?i:b)$'){Show-WizardBadRanges -State $state}
    }
}

function Select-WizardSourceRoot {
    param([Parameter(Mandatory=$true)][int]$DiskNumber)
    $parts=@(Get-Partition -DiskNumber $DiskNumber -ErrorAction Stop | Where-Object {$null -ne $_.DriveLetter -and [string]$_.DriveLetter -ne ''} | Sort-Object PartitionNumber)
    if($parts.Count -eq 0){throw "Disk $DiskNumber has no drive-letter volume to copy."}
    if($parts.Count -eq 1){return ('{0}:\' -f [char]$parts[0].DriveLetter)}
    Write-Host 'Source volumes:' -ForegroundColor Cyan
    for($i=0;$i -lt $parts.Count;$i++){
        $letter=[char]$parts[$i].DriveLetter
        $vol=Get-Volume -DriveLetter $letter -ErrorAction SilentlyContinue
        Write-Host ("[{0}] {1}: | {2} | {3}" -f ($i+1),$letter,$vol.FileSystem,(Format-Bytes ([int64]$vol.Size)))
    }
    $a=Read-Host 'Source volume [default 1]';if([string]::IsNullOrWhiteSpace($a)){$a='1'}
    [int]$n=1;if(-not [int]::TryParse($a,[ref]$n) -or $n -lt 1 -or $n -gt $parts.Count){$n=1}
    return ('{0}:\' -f [char]$parts[$n-1].DriveLetter)
}

function Get-WizardDestinationStatePath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath
    $dir=[IO.Path]::GetDirectoryName($full)
    $name=[IO.Path]::GetFileNameWithoutExtension($full)
    return [IO.Path]::Combine($dir,($name+'.destination.json'))
}

function Save-WizardDestinationState {
    param([Parameter(Mandatory=$true)][string]$MapPath,[Parameter(Mandatory=$true)][string]$DestinationPath)
    $ctx=Get-VolumeContextForCopy -Path $DestinationPath
    $path=Get-WizardDestinationStatePath -MapPath $MapPath
    $x=[pscustomobject]@{
        FormatVersion=1
        ToolVersion=$script:ToolVersion
        UpdatedUtc=[DateTime]::UtcNow.ToString('o')
        DestinationPath=[IO.Path]::GetFullPath($DestinationPath)
        DestinationDiskNumber=[int]$ctx.DiskNumber
        DestinationDiskSerial=[string]$ctx.DiskSerialNumber
        DestinationDrive=([string]$ctx.DriveLetter+':')
    }
    $tmp=$path+'.tmp'
    [IO.File]::WriteAllText($tmp,($x|ConvertTo-Json -Depth 4),[Text.UTF8Encoding]::new($false))
    if([IO.File]::Exists($path)){
        try{[IO.File]::Replace($tmp,$path,$null)}catch{[IO.File]::Copy($tmp,$path,$true);[IO.File]::Delete($tmp)}
    }else{[IO.File]::Move($tmp,$path)}
}

function Load-WizardDestinationState {
    param([Parameter(Mandatory=$true)][string]$MapPath,[Parameter(Mandatory=$true)][int]$SourceDiskNumber)
    $path=Get-WizardDestinationStatePath -MapPath $MapPath
    if(-not [IO.File]::Exists($path)){return $null}
    try{
        $x=Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        [string]$dst=[string]$x.DestinationPath
        if([string]::IsNullOrWhiteSpace($dst)){return $null}
        $ctx=Get-VolumeContextForCopy -Path $dst
        if([int]$ctx.DiskNumber -eq $SourceDiskNumber){return $null}
        return [IO.Path]::GetFullPath($dst)
    }catch{return $null}
}

function Initialize-WizardDestination {
    $script:WizardDestinationPath=$null
    if($script:WizardDiskNumber -lt 0 -or [string]::IsNullOrWhiteSpace($script:WizardMapPath)){return}
    $saved=Load-WizardDestinationState -MapPath $script:WizardMapPath -SourceDiskNumber $script:WizardDiskNumber
    if(-not [string]::IsNullOrWhiteSpace($saved)){$script:WizardDestinationPath=$saved;return}

    # Backward compatibility: adopt the destination from an existing Copy report.
    try{
        $report=Get-CopyReportPath -MapPath $script:WizardMapPath
        if([IO.File]::Exists($report)){
            $legacy=Get-CopyReportHeaderValue -ReportPath $report -Name 'Destination'
            if(-not [string]::IsNullOrWhiteSpace($legacy)){
                $ctx=Get-VolumeContextForCopy -Path $legacy
                if([int]$ctx.DiskNumber -ne $script:WizardDiskNumber){
                    $script:WizardDestinationPath=[IO.Path]::GetFullPath($legacy)
                    Save-WizardDestinationState -MapPath $script:WizardMapPath -DestinationPath $script:WizardDestinationPath
                }
            }
        }
    }catch{}
}

function Resolve-WizardDestinationPath {
    param([Parameter(Mandatory=$true)][string]$Root,[string]$DirectoryInput='')
    $rootFull=[IO.Path]::GetFullPath($Root)
    if([string]::IsNullOrWhiteSpace($DirectoryInput)){return $rootFull}
    [string]$raw=$DirectoryInput.Trim()
    [string]$candidate=''
    if($raw -match '^[A-Za-z]:[\\/]'){$candidate=[IO.Path]::GetFullPath($raw)}
    else{$candidate=[IO.Path]::GetFullPath((Join-Path $rootFull $raw.TrimStart([char[]]@('\','/'))))}
    if(-not ([IO.Path]::GetPathRoot($candidate) -ieq [IO.Path]::GetPathRoot($rootFull))){throw 'Destination directory must stay on the selected destination drive.'}
    return $candidate
}

function Get-StableMachineRecoveryTag {
    [string]$seed=''
    try{$seed=[string](Get-ItemPropertyValue -LiteralPath 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Cryptography' -Name 'MachineGuid' -ErrorAction Stop)}catch{}
    if([string]::IsNullOrWhiteSpace($seed)){
        try{$seed=[string]((Get-CimInstance Win32_ComputerSystemProduct -ErrorAction Stop | Select-Object -First 1).UUID)}catch{}
    }
    if([string]::IsNullOrWhiteSpace($seed)){$seed=[string]$env:COMPUTERNAME}
    if([string]::IsNullOrWhiteSpace($seed)){$seed='AdaptiveDisk-UnknownMachine'}
    $sha=[Security.Cryptography.SHA256]::Create()
    try{
        $bytes=[Text.Encoding]::UTF8.GetBytes($seed)
        $hex=([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-','')
        return $hex.Substring(0,5).ToUpperInvariant()
    }finally{$sha.Dispose()}
}

function Resolve-BootSystemDestinationRoot {
    param([Parameter(Mandatory=$true)][string]$Path)
    $full=[IO.Path]::GetFullPath($Path)
    $root=[IO.Path]::GetPathRoot($full)
    if([string]::IsNullOrWhiteSpace($root)){return $full}
    if($full.TrimEnd('\') -ine $root.TrimEnd('\')){return $full}
    try{
        $ctx=Get-VolumeContextForCopy -Path $root
        $disk=Get-Disk -Number ([int]$ctx.DiskNumber) -ErrorAction Stop
        if([bool]$disk.IsBoot -or [bool]$disk.IsSystem){
            return [IO.Path]::GetFullPath((Join-Path $root ('ar-'+(Get-StableMachineRecoveryTag))))
        }
    }catch{}
    return $full
}

function Confirm-NonEmptyDestination {
    param([Parameter(Mandatory=$true)][string]$Path)
    if(-not [IO.Directory]::Exists($Path)){return $true}
    [bool]$nonEmpty=$false
    try{$nonEmpty=(@(Get-ChildItem -LiteralPath $Path -Force -ErrorAction Stop | Select-Object -First 1).Count -gt 0)}catch{$nonEmpty=$true}
    if(-not $nonEmpty){return $true}
    Write-Host ''
    Write-Host 'WARNING: THE SELECTED DESTINATION DIRECTORY IS NOT EMPTY.' -ForegroundColor Red
    Write-Host 'Recovered files will be written into the same directory tree as files already present there.' -ForegroundColor Red
    Write-Host 'Existing unrelated files are not deleted.' -ForegroundColor Red
    Write-Host 'A same-path file with matching size and timestamp is skipped; a conflicting same-path file may be replaced.' -ForegroundColor Red
    Write-Host 'Recovered and pre-existing files can therefore be mixed, and conflicting files can be overwritten.' -ForegroundColor Red
    $answer=Read-Host 'Type Y to use this non-empty destination'
    return ($answer -match '^(?i:y)$')
}

function Select-WizardDestinationRoot {
    param([Parameter(Mandatory=$true)][int]$SourceDiskNumber)
    $rows=[System.Collections.Generic.List[object]]::new()
    foreach($v in @(Get-Volume -ErrorAction SilentlyContinue | Where-Object {$null -ne $_.DriveLetter -and [string]$_.DriveLetter -ne '' -and [int64]$_.Size -gt 0} | Sort-Object DriveLetter)){
        [char]$letter=[char]$v.DriveLetter
        try{$part=Get-Partition -DriveLetter $letter -ErrorAction Stop;$d=Get-Disk -Number ([int]$part.DiskNumber) -ErrorAction Stop}catch{continue}
        if([int]$d.Number -eq $SourceDiskNumber){continue}
        $rows.Add([pscustomobject]@{Root=('{0}:\' -f $letter);Disk=[int]$d.Number;Model=[string]$d.FriendlyName;Size=[int64]$v.Size;Free=[int64]$v.SizeRemaining;FS=[string]$v.FileSystem;Boot=[bool]$d.IsBoot;System=[bool]$d.IsSystem})
    }
    if($rows.Count -eq 0){throw 'No destination drive-letter volume was found on another physical disk.'}
    Write-Host ''
    Write-Host 'Select destination disk / volume:' -ForegroundColor Cyan
    for($i=0;$i -lt $rows.Count;$i++){
        $x=$rows[$i]
        Write-Host ("[{0}] {1} | Disk {2} | {3} | free {4} / {5} | {6}" -f ($i+1),$x.Root,$x.Disk,$x.Model,(Format-Bytes $x.Free),(Format-Bytes $x.Size),$x.FS)
    }
    $a=Read-Host 'Destination [default 1]';if([string]::IsNullOrWhiteSpace($a)){$a='1'}
    [int]$n=1;if(-not [int]::TryParse($a,[ref]$n) -or $n -lt 1 -or $n -gt $rows.Count){throw 'Invalid destination choice.'}
    [string]$root=[string]$rows[$n-1].Root
    Write-Host ''
    Write-Host ("Selected destination: {0} | Disk {1} | {2}" -f $root,$rows[$n-1].Disk,$rows[$n-1].Model) -ForegroundColor Green
    Write-Host 'You may recover directly to the drive root or into a directory on this drive.' -ForegroundColor DarkGray
    $sub=Read-Host ("Directory on {0} [Enter = root; example Recovery\Disk1]" -f $root)
    $dst=Resolve-WizardDestinationPath -Root $root -DirectoryInput $sub
    if([string]::IsNullOrWhiteSpace($sub) -and ([bool]$rows[$n-1].Boot -or [bool]$rows[$n-1].System)){
        $protected=Resolve-BootSystemDestinationRoot -Path $dst
        if($protected -ine $dst){
            $dst=$protected
            Write-Host ("Boot/system root protected; destination set to: {0}" -f $dst) -ForegroundColor Yellow
        }
    }
    if([IO.Directory]::Exists($dst)){
        if(-not (Confirm-NonEmptyDestination -Path $dst)){Write-Host 'Destination selection cancelled.' -ForegroundColor Yellow;return $null}
    }else{[void][IO.Directory]::CreateDirectory($dst)}
    return $dst
}

function Set-WizardDestination {
    if(-not (Ensure-WizardSelection)){return $false}
    Clear-Host
    Write-Host 'Set Destination Disk / Directory' -ForegroundColor Cyan
    $dst=Select-WizardDestinationRoot -SourceDiskNumber $script:WizardDiskNumber
    if([string]::IsNullOrWhiteSpace([string]$dst)){return $false}
    $ctx=Get-VolumeContextForCopy -Path $dst
    if([int]$ctx.DiskNumber -eq $script:WizardDiskNumber){throw 'Destination cannot be on the selected source physical disk.'}
    $script:WizardDestinationPath=[IO.Path]::GetFullPath($dst)
    if(-not [string]::IsNullOrWhiteSpace($script:WizardMapPath)){Save-WizardDestinationState -MapPath $script:WizardMapPath -DestinationPath $script:WizardDestinationPath}
    Write-Host ''
    Write-Host ("Destination saved: {0}" -f $script:WizardDestinationPath) -ForegroundColor Green
    return $true
}

function Ensure-WizardDestination {
    if(-not [string]::IsNullOrWhiteSpace($script:WizardDestinationPath)){
        try{
            $ctx=Get-VolumeContextForCopy -Path $script:WizardDestinationPath
            if([int]$ctx.DiskNumber -ne $script:WizardDiskNumber){
                if(-not [IO.Directory]::Exists($script:WizardDestinationPath)){[void][IO.Directory]::CreateDirectory($script:WizardDestinationPath)}
                return [string]$script:WizardDestinationPath
            }
        }catch{}
        $script:WizardDestinationPath=$null
    }
    if(-not (Set-WizardDestination)){return $null}
    return [string]$script:WizardDestinationPath
}

function Invoke-WizardCopy {
    if(-not (Ensure-WizardSelection)){return}
    if([string]::IsNullOrWhiteSpace($script:WizardMapPath) -or -not (Test-Path -LiteralPath $script:WizardMapPath)){Write-Host 'Prepare the disk map first.' -ForegroundColor Yellow;Start-Sleep -Seconds 1;return}
    [string]$dst=Ensure-WizardDestination
    if([string]::IsNullOrWhiteSpace($dst)){return}
    $copyState=Get-CopyWorkflowOutcome -MapPath $script:WizardMapPath -State (Get-CachedWizardMapState -Path $script:WizardMapPath) -DestinationPath $dst
    if($copyState.Found -and $copyState.Complete){Write-Host '';Write-Host 'Nothing to do: the normal Copy is already complete for this destination and recovery generation.' -ForegroundColor Green;Write-WizardRecommendation -Prefix 'Recommended next';Read-Host 'Press Enter to return'|Out-Null;return}
    [string]$src=Select-WizardSourceRoot -DiskNumber $script:WizardDiskNumber
    $script:Map=$script:WizardMapPath;$script:Source=$src;$script:Destination=$dst
    Invoke-GoodCopy
    $script:WizardMapCachePath=$null;$script:WizardMapCacheState=$null;$script:WizardMapCacheTime=[int64]-1
    Read-Host 'Press Enter to return to the wizard' | Out-Null
}


function Invoke-WizardSurgicalRecovery {
    if(-not (Ensure-WizardSelection)){return}
    if([string]::IsNullOrWhiteSpace($script:WizardMapPath) -or -not (Test-Path -LiteralPath $script:WizardMapPath)){Write-Host 'Prepare the disk map first.' -ForegroundColor Yellow;Start-Sleep 1;return}
    $readyState=Get-CachedWizardMapState -Path $script:WizardMapPath
    try{[void](Assert-SurgicalMapReady -State $readyState)}catch{
        Clear-Host
        Write-Host 'Surgical Recovery unavailable' -ForegroundColor Yellow
        Write-Host $_.Exception.Message -ForegroundColor Yellow
        Write-Host ''
        Write-Host '[1] Go to Prepare / Update Disk Map'
        Write-Host '[0] Back'
        $guardChoice=Read-Host 'Choice'
        if($guardChoice -eq '1'){Invoke-WizardPrepareMap}
        return
    }
    $src=Select-WizardSourceRoot -DiskNumber $script:WizardDiskNumber
    Write-Host '';Write-Host 'Surgical recovery mode:' -ForegroundColor Cyan
    Write-Host '[1] Fast - recommended: never read known BAD; unexpected GOOD failure -> scan-style local escape'
    Write-Host '[2] Edge - try each known BAD span once from both edges'
    Write-Host '[3] Deep - exhaustive multi-pass down to sector size (very slow on hard BAD areas)'
    Write-Host '[4] Exact — sector-level recovery for archives, databases and disk images. Slowest mode; zero-fills only sectors that remain unreadable.'
    $rm=Read-Host 'Mode [default 1]';if([string]::IsNullOrWhiteSpace($rm)){$rm='1'}
    $script:RecoveryMode=if($rm -eq '4'){'Exact'}elseif($rm -eq '3'){'Deep'}elseif($rm -eq '2'){'Edge'}else{'Fast'}
    [string]$dst=Ensure-WizardDestination
    $script:Map=$script:WizardMapPath;$script:Source=$src;$script:Destination=$dst
    Invoke-SurgicalBadRecovery
    Write-Host '';Write-WizardRecommendation -Prefix 'Recommended next'
    Read-Host 'Press Enter to return to the wizard' | Out-Null
}


function Invoke-WizardRecoverUnmapped {
    if(-not (Ensure-WizardSelection)){return};if([string]::IsNullOrWhiteSpace($script:WizardMapPath) -or -not [IO.File]::Exists($script:WizardMapPath)){Write-Host 'Prepare the disk map first.' -ForegroundColor Yellow;return}
    $report=Get-CopyReportPath -MapPath $script:WizardMapPath;$src=Get-CopyReportHeaderValue -ReportPath $report -Name 'Source';$dst=$script:WizardDestinationPath
    if([string]::IsNullOrWhiteSpace($src)){$src=Select-WizardSourceRoot -DiskNumber $script:WizardDiskNumber};if([string]::IsNullOrWhiteSpace($dst)){$dst=Ensure-WizardDestination}
    $script:Map=$script:WizardMapPath;$script:Source=$src;$script:Destination=$dst;Invoke-RecoverUnmapped
    Write-Host '';Write-WizardRecommendation -Prefix 'Recommended next';Read-Host 'Press Enter to return to the wizard'|Out-Null
}

function Invoke-WizardRefine {
    if(-not (Ensure-WizardSelection)){return};if([string]::IsNullOrWhiteSpace($script:WizardMapPath)){return}
    $ro=Get-RefineWorkflowOutcome -MapPath $script:WizardMapPath -State (Get-CachedWizardMapState -Path $script:WizardMapPath);if($ro.Found -and $ro.NoGain){Write-Host '';Write-Host 'Nothing to do: the last Refine on this exact map revision reclaimed 0 bytes.' -ForegroundColor Green;Read-Host 'Press Enter to return'|Out-Null;return}
    $answer=Read-Host 'Boundary target MiB [default 1]';[int]$v=1;if(-not [string]::IsNullOrWhiteSpace($answer)){if(-not [int]::TryParse($answer,[ref]$v) -or $v -lt 1 -or $v -gt 64){throw 'Boundary target must be 1-64 MiB.'}}
    $script:RefineMiB=$v;$script:Map=$script:WizardMapPath;Invoke-RefineBadRanges;$script:WizardMapCachePath=$null;$script:WizardMapCacheState=$null
    Write-Host '';Write-WizardRecommendation -Prefix 'Recommended next';Read-Host 'Press Enter to return to the wizard'|Out-Null
}

function Invoke-WizardVerify {
    if(-not (Ensure-WizardSelection)){return};if([string]::IsNullOrWhiteSpace($script:WizardMapPath)){return};$report=Get-CopyReportPath -MapPath $script:WizardMapPath
    $src=Get-CopyReportHeaderValue -ReportPath $report -Name 'Source';$dst=$script:WizardDestinationPath;if([string]::IsNullOrWhiteSpace($src)){$src=Select-WizardSourceRoot -DiskNumber $script:WizardDiskNumber};if([string]::IsNullOrWhiteSpace($dst)){$dst=Ensure-WizardDestination}
    Write-Host '';Write-Host 'Verify mode:' -ForegroundColor Cyan;Write-Host '[1] Fast - existence + size (recommended)';Write-Host '[2] Full - timed SHA256 source vs destination';Write-Host '[3] Destination - SHA256 manifest only, no source data reads';$a=Read-Host 'Mode [default 1]';$script:VerifyMode=if($a -eq '2'){'Full'}elseif($a -eq '3'){'Destination'}else{'Fast'}
    $vo=Get-VerifyWorkflowOutcome -MapPath $script:WizardMapPath -State (Get-CachedWizardMapState -Path $script:WizardMapPath) -Mode $script:VerifyMode -DestinationPath $dst;if($vo.Complete){Write-Host '';Write-Host ("Nothing to do: $($script:VerifyMode) Verify is already complete for the current recovery generation.") -ForegroundColor Green;Write-WizardRecommendation -Prefix 'Recommended next';Read-Host 'Press Enter to return'|Out-Null;return}
    $script:Map=$script:WizardMapPath;$script:Source=$src;$script:Destination=$dst;Invoke-AdaptiveVerify;Write-Host '';Write-WizardRecommendation -Prefix 'Recommended next';Read-Host 'Press Enter to return to the wizard'|Out-Null
}

function Invoke-WizardHtmlReport {
    if(-not (Ensure-WizardSelection)){return};if([string]::IsNullOrWhiteSpace($script:WizardMapPath)){return};$script:Map=$script:WizardMapPath;$script:Destination=$script:WizardDestinationPath;[void](Export-AdaptiveHtmlReport);Read-Host 'Press Enter to return to the wizard'|Out-Null
}

function Invoke-WizardFinalSummary {
    if(-not (Ensure-WizardSelection)){return};if([string]::IsNullOrWhiteSpace($script:WizardMapPath)){return};$script:Map=$script:WizardMapPath;$script:Destination=$script:WizardDestinationPath;Show-FinalRecoverySummary;Read-Host 'Press Enter to return to the wizard'|Out-Null
}

function Get-DatedLostOutputPath {
    param([Parameter(Mandatory=$true)][string]$MapPath)
    $full=Resolve-LocalFilePath -Path $MapPath
    $dir=[IO.Path]::GetDirectoryName($full);$name=[IO.Path]::GetFileNameWithoutExtension($full)
    $stamp=[DateTime]::Now.ToString('yyyy-MM-dd_HH-mm-ss')
    return [IO.Path]::Combine($dir,($name+'.lost-files-'+$stamp+'.txt'))
}

function Export-WizardLostEntries {
    param([Parameter(Mandatory=$true)]$Entries,[Parameter(Mandatory=$true)][string]$MapPath)
    $out=Get-DatedLostOutputPath -MapPath $MapPath
    $sb=[Text.StringBuilder]::new();[void]$sb.AppendLine('AdaptiveDisk unrecovered files');[void]$sb.AppendLine(('Generated: {0:o}' -f [DateTime]::Now))
    foreach($cat in @('BAD','UNMAPPED','UNRESOLVED')){
        $group=@($Entries|Where-Object {$_.Category -eq $cat});if($group.Count -eq 0){continue}
        [void]$sb.AppendLine('');[void]$sb.AppendLine(('=== {0} ({1:N0}) ===' -f $cat,$group.Count))
        foreach($x in $group){$size=if($x.SizeKnown){Format-Bytes ([int64]$x.Bytes)}else{'UNKNOWN'};[void]$sb.AppendLine(("{0}`t{1}`t{2}" -f $x.Path,$size,$x.Detail))}
    }
    [IO.File]::WriteAllText($out,$sb.ToString(),[Text.UTF8Encoding]::new($false))
    Write-Host ("Exported: {0}" -f $out) -ForegroundColor Green
    return $out
}

function Show-WizardLostPage {
    param([Parameter(Mandatory=$true)]$Entries,[Parameter(Mandatory=$true)][string]$Title,[Parameter(Mandatory=$true)][string]$MapPath)
    [int]$page=0
    while($true){
        $dim=Get-ConsoleDimensionsSafe;[int]$pageSize=[Math]::Max(5,$dim.Height-8);[int]$pages=[Math]::Max(1,[int][Math]::Ceiling($Entries.Count/[double]$pageSize));if($page -ge $pages){$page=$pages-1}
        Clear-Host;Write-Host ("{0} | Page {1}/{2} | {3:N0} files" -f $Title,($page+1),$pages,$Entries.Count) -ForegroundColor Cyan
        [int]$start=$page*$pageSize;[int]$end=[Math]::Min($Entries.Count,$start+$pageSize)
        for($i=$start;$i -lt $end;$i++){
            $x=$Entries[$i];$size=if($x.SizeKnown){Format-Bytes ([int64]$x.Bytes)}else{'?'}
            $prefix=("{0,6:N0} {1,-10} {2,10} " -f ($i+1),$x.Category,$size)
            Write-Host ($prefix+(Limit-ConsoleText -Text $x.Path -Width ([Math]::Max(10,$dim.Width-$prefix.Length-1))))
        }
        if($page -eq $pages-1){Write-Host '[Enter] Export & Back   [P] Previous   [E] Export   [Q] Back'}else{Write-Host '[Enter/N] Next   [P] Previous   [E] Export   [Q] Back'}
        $a=Read-Host 'Choice'
        if($a -match '^(?i:q)$'){return}
        if($a -match '^(?i:e)$'){[void](Export-WizardLostEntries -Entries $Entries -MapPath $MapPath);Read-Host 'Press Enter'|Out-Null;continue}
        if($a -match '^(?i:p)$'){$page=[Math]::Max(0,$page-1);continue}
        if([string]::IsNullOrWhiteSpace($a) -and $page -eq $pages-1){[void](Export-WizardLostEntries -Entries $Entries -MapPath $MapPath);Read-Host 'Press Enter to return'|Out-Null;return}
        $page=[Math]::Min($pages-1,$page+1)
    }
}

function Show-WizardLost {
    if(-not (Ensure-WizardSelection)){return}
    if([string]::IsNullOrWhiteSpace($script:WizardMapPath)){return}
    $report=Get-CopyReportPath -MapPath $script:WizardMapPath
    if(-not (Test-Path -LiteralPath $report)){Write-Host 'No copy report exists yet.' -ForegroundColor Yellow;Start-Sleep -Seconds 1;return}
    while($true){
        $entries=@(Get-LostEntriesFromReport -ReportPath $report);$bad=@($entries|Where-Object {$_.Category -eq 'BAD'});$unmapped=@($entries|Where-Object {$_.Category -eq 'UNMAPPED'});$unresolved=@($entries|Where-Object {$_.Category -eq 'UNRESOLVED'})
        [int64]$badBytes=0;foreach($x in $bad){if($x.SizeKnown){$badBytes+=[int64]$x.Bytes}}
        Clear-Host;Write-Host 'Lost / Bad Files' -ForegroundColor Cyan
        Write-Host ("BAD:        {0:N0} files / {1}" -f $bad.Count,(Format-Bytes $badBytes)) -ForegroundColor Red
        Write-Host ("UNMAPPED:   {0:N0} files / size unknown" -f $unmapped.Count) -ForegroundColor Yellow
        Write-Host ("UNRESOLVED: {0:N0} files / size unknown" -f $unresolved.Count) -ForegroundColor Yellow
        Write-Host ''
        Write-Host '[1] Show all';Write-Host '[2] BAD only';Write-Host '[3] UNMAPPED only';Write-Host '[4] UNRESOLVED only';Write-Host '[5] Surgical Recovery of BAD files';Write-Host '[6] Export all now';Write-Host '[0] Back'
        $a=Read-Host 'Choice'
        switch($a){
            '1'{Show-WizardLostPage -Entries $entries -Title 'All unrecovered files' -MapPath $script:WizardMapPath}
            '2'{Show-WizardLostPage -Entries $bad -Title 'BAD files' -MapPath $script:WizardMapPath}
            '3'{Show-WizardLostPage -Entries $unmapped -Title 'UNMAPPED files' -MapPath $script:WizardMapPath}
            '4'{Show-WizardLostPage -Entries $unresolved -Title 'UNRESOLVED files' -MapPath $script:WizardMapPath}
            '5'{Invoke-WizardSurgicalRecovery}
            '6'{[void](Export-WizardLostEntries -Entries $entries -MapPath $script:WizardMapPath);Read-Host 'Press Enter'|Out-Null}
            '0'{return}
        }
    }
}

function Show-WizardStatus {
    if(-not (Ensure-WizardSelection)){return}
    Clear-Host;Write-Host 'AdaptiveDisk Status' -ForegroundColor Cyan
    $d=Get-Disk -Number $script:WizardDiskNumber -ErrorAction Stop
    Write-Host ("Disk: Disk {0} | {1} | {2} | {3}" -f $d.Number,(Get-DiskDriveLetters -Number $d.Number),$d.FriendlyName,(Format-Bytes ([int64]$d.Size)))
    Write-Host ("Map:  {0}" -f $script:WizardMapPath)
    Write-Host ("Destination: {0}" -f $(if([string]::IsNullOrWhiteSpace($script:WizardDestinationPath)){'none'}else{$script:WizardDestinationPath}))
    if(-not [string]::IsNullOrWhiteSpace($script:WizardMapPath) -and (Test-Path -LiteralPath $script:WizardMapPath)){
        $st=Get-CachedWizardMapState -Path $script:WizardMapPath;[int64]$bb=Get-RangeBytes -Ranges $st.BadRanges;[int]$depth=if($null -ne $st.PSObject.Properties['Progress']){[int]$st.Progress.LastCompletedDepth}else{0};[int]$runtime=if($null -ne $st.PSObject.Properties['RuntimeDiscoveries']){@($st.RuntimeDiscoveries).Count}else{0}
        Write-Host ("Map state: completed={0} | depth={1} | rev={5} | recovery-gen={6} | BAD {2} in {3:N0} ranges | runtime discoveries {4:N0}" -f $st.Completed,$depth,(Format-Bytes $bb),@($st.BadRanges).Count,$runtime,(Get-MapRevision -State $st),(Get-RecoveryGeneration -State $st))
        $report=Get-CopyReportPath -MapPath $script:WizardMapPath
        if(Test-Path -LiteralPath $report){
            $lost=@(Get-LostEntriesFromReport -ReportPath $report);$bad=@($lost|Where-Object {$_.Category -eq 'BAD'});$um=@($lost|Where-Object {$_.Category -eq 'UNMAPPED'});$ur=@($lost|Where-Object {$_.Category -eq 'UNRESOLVED'});[int64]$badBytes=0;foreach($x in $bad){if($x.SizeKnown){$badBytes+=[int64]$x.Bytes}}
            Write-Host ("Copy final state: BAD {0:N0}/{1} | UNMAPPED {2:N0} | UNRESOLVED {3:N0}" -f $bad.Count,(Format-Bytes $badBytes),$um.Count,$ur.Count)
            $dst=Get-CopyReportHeaderValue -ReportPath $report -Name 'Destination';if(-not [string]::IsNullOrWhiteSpace($dst)){try{$root=Get-ArRecoveryRoot -DestinationPath $dst;$ars=Read-ArState -ArRoot $root;$ard=Get-ArStateDictionary -State $ars;$ws=Get-SurgicalWorkset -BadEntries $bad -ArStateDictionary $ard -ArRoot $root -Mode Fast -RecoveryGeneration (Get-RecoveryGeneration -State $st);Write-Host ("Surgical state: FULL {0:N0} | PARTIAL {1:N0} | FAILED {2:N0} | Fast pending {3:N0}" -f $ws.Full,$ws.Partial,$ws.Failed,(@($ws.Pending).Count))}catch{}}
        }else{Write-Host 'Copy report: none'}
        $cache=Get-ExtentCachePath -MapPath $script:WizardMapPath;Write-Host ("Extent cache: {0}" -f $(if(Test-Path -LiteralPath $cache){'present'}else{'none'}))
        $verify=Get-VerifyReportPath -MapPath $script:WizardMapPath;Write-Host ("Verify report: {0}" -f $(if(Test-Path -LiteralPath $verify){'present'}else{'none'}))
        Write-WizardRecommendation -Prefix 'Recommended next'
    }else{Write-Host 'Map state: not prepared' -ForegroundColor Yellow}
    Read-Host 'Press Enter to return'|Out-Null
}


function New-AdaptiveRunId { return [guid]::NewGuid().ToString('N') }

function Ensure-MapWorkflowMetadata {
    param([Parameter(Mandatory=$true)]$State)
    if($null -eq $State.PSObject.Properties['MapRevision']){$State|Add-Member -NotePropertyName MapRevision -NotePropertyValue ([int64]1)}
    if($null -eq $State.PSObject.Properties['MapRevisionReason']){$State|Add-Member -NotePropertyName MapRevisionReason -NotePropertyValue 'LegacyMap'}
    if($null -eq $State.PSObject.Properties['RecoveryGeneration']){$State|Add-Member -NotePropertyName RecoveryGeneration -NotePropertyValue ([int64]1)}
    if($null -eq $State.PSObject.Properties['MapPurpose']){
        [string]$purpose='Recovery'
        # 0.9.10/0.9.11 introduced Super Fast before MapPurpose was persisted.
        # Infer those completed testing maps from their completed target depth.
        try{
            if(([string]$State.ToolVersion -eq '0.9.10' -or [string]$State.ToolVersion -eq '0.9.11') -and [bool]$State.Completed -and $null -ne $State.Disk -and $null -ne $State.Parameters){
                [int64]$sz=[int64]$State.Disk.SizeBytes;[int64]$sample=[int64]$State.Parameters.SampleBytes
                [int]$done=if($null -ne $State.Progress -and $null -ne $State.Progress.PSObject.Properties['LastCompletedDepth']){[int]$State.Progress.LastCompletedDepth}else{[int]$State.Parameters.DiscoveryDepth}
                $tp=Select-ScanAccuracy -DiskSize $sz -SampleBytes $sample -RequestedChoice 6
                if($done -eq [int]$tp.Depth){$purpose='TestingOnly'}
            }
        }catch{}
        $State|Add-Member -NotePropertyName MapPurpose -NotePropertyValue $purpose
    }
}
function Get-MapPurpose { param([Parameter(Mandatory=$true)]$State) Ensure-MapWorkflowMetadata -State $State;return [string]$State.MapPurpose }
function Get-MapRevision { param([Parameter(Mandatory=$true)]$State) Ensure-MapWorkflowMetadata -State $State;return [int64]$State.MapRevision }
function Get-RecoveryGeneration { param([Parameter(Mandatory=$true)]$State) Ensure-MapWorkflowMetadata -State $State;return [int64]$State.RecoveryGeneration }
function Bump-MapRevision {
    param([Parameter(Mandatory=$true)]$State,[string]$Reason='MapChanged',[switch]$RecoveryGenerationChange)
    Ensure-MapWorkflowMetadata -State $State
    $State.MapRevision=[int64]$State.MapRevision+1;$State.MapRevisionReason=$Reason
    if($RecoveryGenerationChange){$State.RecoveryGeneration=[int64]$State.RecoveryGeneration+1}
    return [int64]$State.MapRevision
}

function Get-SurgicalWorkset {
    param([Parameter(Mandatory=$true)]$BadEntries,[Parameter(Mandatory=$true)]$ArStateDictionary,[Parameter(Mandatory=$true)][string]$ArRoot,[Parameter(Mandatory=$true)][string]$Mode,[int64]$RecoveryGeneration)
    $pending=[System.Collections.Generic.List[object]]::new();[int64]$full=0;[int64]$partial=0;[int64]$failed=0;[int]$nowRank=Get-RecoveryModeRank -Mode $Mode
    foreach($entry in @($BadEntries)){
        [string]$rel=[string]$entry.Path
        if(-not $ArStateDictionary.ContainsKey($rel)){$pending.Add($entry);continue}
        $prev=$ArStateDictionary[$rel];[int]$prevRank=Get-RecoveryModeRank -Mode ([string]$prev.Mode);[int]$logic=if($null -ne $prev.PSObject.Properties['RecoveryLogicVersion']){[int]$prev.RecoveryLogicVersion}else{0};[int64]$gen=if($null -ne $prev.PSObject.Properties['RecoveryGeneration']){[int64]$prev.RecoveryGeneration}else{0};if($gen -eq 0 -and $RecoveryGeneration -eq 1 -and $logic -ge 2){$gen=1}
        [string]$target=Join-Path $ArRoot $rel;[string]$sidecar=$target+'.adaptive-recovery.txt'
        if([string]$prev.Status -eq 'FULL' -and [IO.File]::Exists($target) -and -not [IO.File]::Exists($sidecar)){$full++;continue}
        if($prevRank -ge $nowRank -and $logic -ge 2 -and $gen -eq $RecoveryGeneration){
            if([string]$prev.Status -eq 'PARTIAL' -and [IO.File]::Exists($target) -and [IO.File]::Exists($sidecar)){$partial++;continue}
            if([string]$prev.Status -eq 'FAILED'){$failed++;continue}
        }
        $pending.Add($entry)
    }
    return [pscustomobject]@{Pending=$pending.ToArray();Full=$full;Partial=$partial;Failed=$failed;Total=@($BadEntries).Count}
}

function Get-CopyWorkflowOutcome {
    param([Parameter(Mandatory=$true)][string]$MapPath,$State=$null,[string]$DestinationPath='')
    if($null -eq $State){$State=Load-MapFile -Path $MapPath};$report=Get-CopyReportPath -MapPath $MapPath
    if(-not [IO.File]::Exists($report)){return [pscustomobject]@{Found=$false;Complete=$false;Stale=$true;Errors=-1;Unresolved=-1;ReportPath=$report;DestinationMismatch=$false;ReportDestination=''}}
    [int64]$errors=-1;[int64]$unresolved=-1;[int64]$reportGeneration=0;[bool]$final=$false;[string]$reportDestination=''
    foreach($line in [IO.File]::ReadLines($report)){
        if($line -match '^Destination:\s*(.+)$'){$reportDestination=$Matches[1].Trim()}
        elseif($line -match '^RecoveryGeneration:\s*([0-9]+)'){$reportGeneration=[int64]$Matches[1]}
        elseif($line -match '^Errors:\s*([0-9.,]+)'){$v=([string]$Matches[1]-replace '[^0-9]','');if($v){$errors=[int64]$v}}
        elseif($line -match '^Recovery unresolved:\s*([0-9.,]+)'){$v=([string]$Matches[1]-replace '[^0-9]','');if($v){$unresolved=[int64]$v}}
        elseif($line -match '^FINAL STATE\t'){$final=$true;if($line -match 'RECOVERY_GENERATION=([0-9]+)'){$reportGeneration=[int64]$Matches[1]};if($line -match 'ERRORS=([0-9]+)'){$errors=[int64]$Matches[1]};if($line -match 'UNRESOLVED=([0-9]+)'){$unresolved=[int64]$Matches[1]}}
    }
    [int64]$currentGeneration=Get-RecoveryGeneration -State $State
    [bool]$stale=if($reportGeneration -gt 0){$reportGeneration -lt $currentGeneration}else{[IO.File]::GetLastWriteTimeUtc($report) -lt [IO.File]::GetLastWriteTimeUtc((Resolve-LocalFilePath -Path $MapPath))}
    [bool]$destinationMismatch=$false
    if(-not [string]::IsNullOrWhiteSpace($DestinationPath)){
        try{$destinationMismatch=([IO.Path]::GetFullPath($reportDestination).TrimEnd('\\') -ine [IO.Path]::GetFullPath($DestinationPath).TrimEnd('\\'))}catch{$destinationMismatch=$true}
    }
    if($destinationMismatch){$stale=$true}
    [bool]$complete=(-not $stale -and $errors -eq 0 -and $unresolved -eq 0)
    return [pscustomobject]@{Found=$true;Complete=$complete;Stale=$stale;Errors=$errors;Unresolved=$unresolved;ReportPath=$report;Generation=$reportGeneration;FinalMarker=$final;DestinationMismatch=$destinationMismatch;ReportDestination=$reportDestination}
}

function Get-VerifyWorkflowOutcome {
    param([Parameter(Mandatory=$true)][string]$MapPath,$State=$null,[string]$Mode='',[string]$DestinationPath='')
    if($null -eq $State){$State=Load-MapFile -Path $MapPath};$path=Get-VerifyReportPath -MapPath $MapPath;if(-not [IO.File]::Exists($path)){return [pscustomobject]@{Found=$false;Complete=$false;Mode='';Generation=0;DestinationMismatch=$false}}
    [bool]$complete=$false;[string]$vm='';[int64]$gen=0;[int64]$mismatch=0;[int64]$missing=0;[string]$reportDestination=''
    foreach($line in [IO.File]::ReadLines($path)){if($line -match '^Mode:\s*(.+)$'){$vm=$Matches[1].Trim()};if($line -match '^Destination:\s*(.+)$'){$reportDestination=$Matches[1].Trim()};if($line -match '^RecoveryGeneration:\s*([0-9]+)'){$gen=[int64]$Matches[1]};if($line -match '^VERIFY COMPLETE\t'){$complete=$true;if($line -match 'RECOVERY_GENERATION=([0-9]+)'){$gen=[int64]$Matches[1]};if($line -match 'MODE=([^\t]+)'){$vm=$Matches[1]};if($line -match 'MISMATCH=([0-9]+)'){$mismatch=[int64]$Matches[1]};if($line -match 'MISSING=([0-9]+)'){$missing=[int64]$Matches[1]}}}
    if($gen -lt (Get-RecoveryGeneration -State $State)){$complete=$false}
    if(-not [string]::IsNullOrWhiteSpace($Mode) -and $vm -ne $Mode){$complete=$false}
    [bool]$destinationMismatch=$false
    if(-not [string]::IsNullOrWhiteSpace($DestinationPath)){
        try{$destinationMismatch=([IO.Path]::GetFullPath($reportDestination).TrimEnd('\\') -ine [IO.Path]::GetFullPath($DestinationPath).TrimEnd('\\'))}catch{$destinationMismatch=$true}
        if($destinationMismatch){$complete=$false}
    }
    return [pscustomobject]@{Found=$true;Complete=$complete;Mode=$vm;Generation=$gen;Mismatch=$mismatch;Missing=$missing;Path=$path;DestinationMismatch=$destinationMismatch;ReportDestination=$reportDestination}
}

function Get-RefineStatePath { param([Parameter(Mandatory=$true)][string]$MapPath) $f=Resolve-LocalFilePath -Path $MapPath;return [IO.Path]::Combine([IO.Path]::GetDirectoryName($f),([IO.Path]::GetFileNameWithoutExtension($f)+'.refine-state.json')) }
function Save-RefineWorkflowState {
    param([Parameter(Mandatory=$true)][string]$MapPath,[int64]$MapRevision,[int64]$RecoveryGeneration,[int64]$ReclaimedBytes,[int64]$RangeCount)
    $x=[pscustomobject]@{ToolVersion=$script:ToolVersion;CompletedUtc=[DateTime]::UtcNow.ToString('o');MapRevision=$MapRevision;RecoveryGeneration=$RecoveryGeneration;ReclaimedBytes=$ReclaimedBytes;RangeCount=$RangeCount};$path=Get-RefineStatePath -MapPath $MapPath;$tmp=$path+'.tmp';[IO.File]::WriteAllText($tmp,($x|ConvertTo-Json -Depth 4),[Text.UTF8Encoding]::new($false));if([IO.File]::Exists($path)){try{[IO.File]::Replace($tmp,$path,$null)}catch{[IO.File]::Copy($tmp,$path,$true);[IO.File]::Delete($tmp)}}else{[IO.File]::Move($tmp,$path)}
}
function Get-RefineWorkflowOutcome {
    param([Parameter(Mandatory=$true)][string]$MapPath,$State=$null)
    if($null -eq $State){$State=Load-MapFile -Path $MapPath};$path=Get-RefineStatePath -MapPath $MapPath;if(-not [IO.File]::Exists($path)){return [pscustomobject]@{Found=$false;NoGain=$false;Path=$path}}
    try{$x=Get-Content -LiteralPath $path -Raw|ConvertFrom-Json;[bool]$same=([int64]$x.MapRevision -eq (Get-MapRevision -State $State));return [pscustomobject]@{Found=$true;NoGain=($same -and [int64]$x.ReclaimedBytes -eq 0);ReclaimedBytes=[int64]$x.ReclaimedBytes;Path=$path}}catch{return [pscustomobject]@{Found=$false;NoGain=$false;Path=$path}}
}

function Get-WizardRecommendationInfo {
    if($script:WizardDiskNumber -lt 0){return [pscustomobject]@{Text='Select the source disk.';Reason='No source disk is selected.';Code='SELECT'}}
    if([string]::IsNullOrWhiteSpace($script:WizardMapPath) -or -not (Test-Path -LiteralPath $script:WizardMapPath)){return [pscustomobject]@{Text='Prepare the disk map.';Reason='No map exists for the selected disk.';Code='MAP'}}
    try{
        $st=Get-CachedWizardMapState -Path $script:WizardMapPath;if(-not [bool]$st.Completed){return [pscustomobject]@{Text='Continue / complete the disk map.';Reason='The selected map is not complete.';Code='MAP'}}
        if((Get-MapPurpose -State $st) -eq 'TestingOnly'){return [pscustomobject]@{Text='Upgrade the disk map with Fast or better.';Reason='Super Fast is TESTING ONLY and is intentionally too sparse for real recovery decisions. Manual recovery commands remain available for functional testing.';Code='MAP'}}
        if([string]::IsNullOrWhiteSpace($script:WizardDestinationPath)){return [pscustomobject]@{Text='Set the destination disk / directory.';Reason='No persistent recovery destination is configured for this map.';Code='DEST'}}
        $copy=Get-CopyWorkflowOutcome -MapPath $script:WizardMapPath -State $st -DestinationPath $script:WizardDestinationPath;if(-not $copy.Found -or -not $copy.Complete){return [pscustomobject]@{Text='Copy recoverable files.';Reason=$(if($copy.DestinationMismatch){'The configured destination differs from the destination of the last completed Copy.'}elseif($copy.Stale){'The copy state predates recoverable map-generation changes.'}elseif($copy.Errors -gt 0 -or $copy.Unresolved -gt 0){'The last copy left source-read errors or unresolved files.'}else{'No completed copy state exists.'});Code='COPY'}}
        $lost=@(Get-LostEntriesFromReport -ReportPath $copy.ReportPath);$um=@($lost|Where-Object {$_.Category -eq 'UNMAPPED'})
        if($um.Count -gt 0){$uo=Get-UnmappedRecoveryOutcome -MapPath $script:WizardMapPath -CopyReportPath $copy.ReportPath -CurrentUnmappedCount $um.Count -DestinationPath $script:WizardDestinationPath;if(-not [bool]$uo.Exhausted){return [pscustomobject]@{Text='Recover UNMAPPED files via NTFS File ID.';Reason=("{0:N0} UNMAPPED candidates have not been exhausted for the current state." -f $um.Count);Code='UNMAPPED'}}}
        $bad=@($lost|Where-Object {$_.Category -eq 'BAD'});if($bad.Count -gt 0){$dst=$script:WizardDestinationPath;if([string]::IsNullOrWhiteSpace($dst)){$dst=Get-CopyReportHeaderValue -ReportPath $copy.ReportPath -Name 'Destination'};if(-not [string]::IsNullOrWhiteSpace($dst)){try{$root=Get-ArRecoveryRoot -DestinationPath $dst;$ars=Read-ArState -ArRoot $root;$ard=Get-ArStateDictionary -State $ars;$ws=Get-SurgicalWorkset -BadEntries $bad -ArStateDictionary $ard -ArRoot $root -Mode Fast -RecoveryGeneration (Get-RecoveryGeneration -State $st);if(@($ws.Pending).Count -gt 0){return [pscustomobject]@{Text='Continue Fast Surgical Recovery.';Reason=("{0:N0} BAD files are still pending for the current recovery generation." -f (@($ws.Pending).Count));Code='SURGICAL'}}}catch{return [pscustomobject]@{Text='Run Fast Surgical Recovery.';Reason=("{0:N0} BAD files remain and recovery state could not be resolved." -f $bad.Count);Code='SURGICAL'}}}}
        $verify=Get-VerifyWorkflowOutcome -MapPath $script:WizardMapPath -State $st -DestinationPath $script:WizardDestinationPath;if(-not $verify.Complete){return [pscustomobject]@{Text='Verify copied files.';Reason='No completed verification exists for the current recovery generation.';Code='VERIFY'}}
        if($verify.Mismatch -gt 0 -or $verify.Missing -gt 0){return [pscustomobject]@{Text='Recovery workflow complete - review Verify findings.';Reason=("Verify completed with {0:N0} mismatches and {1:N0} missing destination files. It will not be recommended in a loop." -f $verify.Mismatch,$verify.Missing);Code='DONE_REVIEW'}}
        return [pscustomobject]@{Text='Recovery workflow complete.';Reason='Copy is complete, UNMAPPED recovery is exhausted, Fast Surgical Recovery has no pending files, and Verify is complete. Refine/Edge/Deep/HTML are optional.';Code='DONE'}
    }catch{return [pscustomobject]@{Text='Review disk/map status.';Reason=$_.Exception.Message;Code='STATUS'}}
}
function Get-WizardRecommendation { return [string](Get-WizardRecommendationInfo).Text }
function Write-WizardRecommendation {
    param([string]$Prefix='Recommended')
    $r=Get-WizardRecommendationInfo;Write-Host ("${Prefix}: $($r.Text)") -ForegroundColor DarkYellow;Write-Host ("Reason: $($r.Reason)") -ForegroundColor DarkGray
}

function Get-WizardRecommendationLegacy091 {
    if($script:WizardDiskNumber -lt 0){return 'Select the source disk.'}
    if([string]::IsNullOrWhiteSpace($script:WizardMapPath) -or -not (Test-Path -LiteralPath $script:WizardMapPath)){return 'Prepare the disk map.'}
    try{
        $st=Get-CachedWizardMapState -Path $script:WizardMapPath;if(-not [bool]$st.Completed){return 'Continue / complete the disk map.'}
        $report=Get-CopyReportPath -MapPath $script:WizardMapPath;if(-not [IO.File]::Exists($report)){return 'Copy recoverable files.'}
        $lost=@(Get-LostEntriesFromReport -ReportPath $report);$um=@($lost|Where-Object {$_.Category -eq 'UNMAPPED'})
        if($um.Count -gt 0){
            $uo=Get-UnmappedRecoveryOutcome -MapPath $script:WizardMapPath -CopyReportPath $report -CurrentUnmappedCount $um.Count
            if(-not [bool]$uo.Exhausted){return 'Recover UNMAPPED files via NTFS File ID.'}
        }
        $bad=@($lost|Where-Object {$_.Category -eq 'BAD'});if($bad.Count -gt 0){
            $dst=Get-CopyReportHeaderValue -ReportPath $report -Name 'Destination';if(-not [string]::IsNullOrWhiteSpace($dst)){try{$ars=Read-ArState -ArRoot (Get-ArRecoveryRoot -DestinationPath $dst);if(@($ars.Entries).Count -lt $bad.Count){return 'Continue Fast Surgical Recovery (resume enabled).'}}catch{}}
            return 'Review Surgical Recovery results or run a stronger mode for selected files.'
        }
        $verify=Get-VerifyReportPath -MapPath $script:WizardMapPath;if(-not [IO.File]::Exists($verify)){return 'Verify copied files.'}
        return 'Review Final Recovery Summary / export HTML report.'
    }catch{return 'Review disk/map status.'}
}

function Invoke-AdaptiveDiskWizard {
    $script:WizardDiskNumber=if($Disk -ge 0){[int]$Disk}else{-1}
    $script:WizardMapPath=if(-not [string]::IsNullOrWhiteSpace($Map)){Resolve-LocalFilePath -Path $Map}else{$null}
    $script:WizardMapCachePath=$null;$script:WizardMapCacheState=$null;$script:WizardMapCacheTime=[int64]-1
    $script:WizardDestinationPath=$null
    if($script:WizardDiskNumber -ge 0 -and [string]::IsNullOrWhiteSpace($script:WizardMapPath)){
        try{$d=Get-Disk -Number $script:WizardDiskNumber -ErrorAction Stop;$c=@(Find-WizardMapsForDisk -DiskObject $d);if($c.Count -gt 0){$script:WizardMapPath=$c[0].FullName}else{$script:WizardMapPath=Get-DefaultWizardMapPath -DiskObject $d}}catch{}
    }
    if($script:WizardDiskNumber -ge 0){Initialize-WizardDestination}
    while($true){
        Clear-Host
        Write-Host ("AdaptiveDisk {0}" -f $script:ToolVersion) -ForegroundColor Cyan
        Write-Host 'GOOD-first disk mapping and recovery copy'
        Write-Host ''
        if($script:WizardDiskNumber -ge 0){
            try{$d=Get-Disk -Number $script:WizardDiskNumber -ErrorAction Stop;Write-Host ("Selected: Disk {0} | {1} | {2} | {3}" -f $d.Number,(Get-DiskDriveLetters -Number $d.Number),$d.FriendlyName,(Format-Bytes ([int64]$d.Size)));Write-Host ("Map:      {0}" -f $script:WizardMapPath)}catch{Write-Host 'Selected disk is no longer available.' -ForegroundColor Yellow}
        }else{Write-Host 'Selected: none'}
        Write-Host ("Destination: {0}" -f $(if([string]::IsNullOrWhiteSpace($script:WizardDestinationPath)){'none'}else{$script:WizardDestinationPath}))
        Write-WizardRecommendation -Prefix 'Recommended'
        if($script:WizardDiskNumber -lt 0){Write-Host 'Action: Use [1] List and Select Source Disk.' -ForegroundColor Yellow}
        elseif([string]::IsNullOrWhiteSpace($script:WizardDestinationPath) -and (Get-WizardRecommendationInfo).Code -eq 'DEST'){Write-Host 'Action: Use [2] Set Destination Disk / Directory.' -ForegroundColor Yellow}
        Write-Host ''
        Write-Host '[1] List and Select Source Disk'
        Write-Host '[2] Set Destination Disk / Directory'
        Write-Host '[3] Prepare / Update Disk Map'
        Write-Host '[4] Show Disk Map'
        Write-Host '[5] Copy Recoverable Files'
        Write-Host '[6] Show Lost / Bad Files'
        Write-Host '[7] Surgical Recovery'
        Write-Host '[8] Recover UNMAPPED via NTFS File ID'
        Write-Host '[9] Refine BAD Boundaries'
        Write-Host '[10] Verify Copied Files'
        Write-Host '[11] Status / Report'
        Write-Host '[12] Export HTML Report'
        Write-Host '[13] Final Recovery Summary'
        Write-Host '[14] Self-Test'
        Write-Host '[0] Exit'
        $a=Read-Host 'Choice'
        try{
            switch($a){
                '1'{[void](Select-WizardDisk)}
                '2'{if(Set-WizardDestination){Read-Host 'Press Enter to return to the wizard'|Out-Null}}
                '3'{Invoke-WizardPrepareMap}
                '4'{Show-WizardMap}
                '5'{Invoke-WizardCopy}
                '6'{Show-WizardLost}
                '7'{Invoke-WizardSurgicalRecovery}
                '8'{Invoke-WizardRecoverUnmapped}
                '9'{Invoke-WizardRefine}
                '10'{Invoke-WizardVerify}
                '11'{Show-WizardStatus}
                '12'{Invoke-WizardHtmlReport}
                '13'{Invoke-WizardFinalSummary}
                '14'{Invoke-SelfTestV040;Read-Host 'Press Enter to return'|Out-Null}
                '0'{return}
            }
        }catch{Write-Host '';Write-Host ("ERROR: {0}" -f $_.Exception.Message) -ForegroundColor Red;Read-Host 'Press Enter to continue'|Out-Null}
    }
}


function Invoke-SelfTestV040 {
    $tmp=Join-Path $env:TEMP ("AdaptiveDisk-selftest-"+[guid]::NewGuid().ToString('N')+'.json')
    try{
        $fake=[pscustomobject]@{UpdatedUtc=$null;FormatVersion=4;ToolVersion=$script:ToolVersion;Algorithm='GoodFirstRecoveryGated';Disk=[pscustomobject]@{SizeBytes=[int64]1000;BytesPerSector=1};Completed=$true;Progress=[pscustomobject]@{LastCompletedDepth=[int]16;TargetDepth=[int]16};Statistics=[pscustomobject]@{SamplesTested=0;GoodSamples=0;BadSamples=0;TimeoutSamples=0;FatalTimeoutSamples=0;ErrorSamples=0};Probes=@();Evidence=@();BadRanges=@([pscustomobject]@{StartBytes=[int64]200;EndBytesExclusive=[int64]300},[pscustomobject]@{StartBytes=[int64]280;EndBytesExclusive=[int64]400});GoodRanges=@()}
        if((Assert-SurgicalMapReady -State $fake) -ne 16){throw 'Surgical completed-map prerequisite failed.'}
        $incomplete=[pscustomobject]@{Completed=$false;Progress=[pscustomobject]@{LastCompletedDepth=[int]15;TargetDepth=[int]16}}
        $blocked=$false;try{[void](Assert-SurgicalMapReady -State $incomplete)}catch{$blocked=$true}
        if(-not $blocked){throw 'Surgical incomplete-map guard regression.'}
        $fake.BadRanges=@(Merge-Ranges -Ranges $fake.BadRanges); $fake.GoodRanges=@(Build-GoodRanges -DiskSize 1000 -BadRanges $fake.BadRanges)
        if($fake.BadRanges.Count -ne 1 -or (Get-RangeBytes $fake.BadRanges) -ne 200 -or (Get-RangeBytes $fake.GoodRanges) -ne 800){throw 'Range logic failed.'}
        $dy=@(Get-DyadicOffsets -Left 0 -Right 1024 -Depth 3 -Alignment 1)
        $expected=@(512,256,128,384,768,640,896)
        if($dy.Count -ne $expected.Count){throw "Dyadic count failed: got $($dy.Count), expected $($expected.Count)."}
        foreach($v in $dy){ if($v -isnot [int64]){ throw "Dyadic type failed: expected Int64, got $($v.GetType().FullName)." } }
        if(($dy -join ',') -ne ($expected -join ',')){throw "Dyadic order failed: $($dy -join ',')"}
        $level4=@(Get-DyadicLevelOffsets -Left 0 -Right 1024 -Level 4 -Alignment 1)
        $expected4=@(64,192,320,448,576,704,832,960)
        if(($level4 -join ',') -ne ($expected4 -join ',')){throw "Dyadic level failed: $($level4 -join ',')"}
        $acc=Select-ScanAccuracy -DiskSize ([int64]4000787030016) -SampleBytes ([int64]1048576) -RequestedChoice 2
        if($acc.Depth -lt 15 -or $acc.Depth -gt 17){throw "Accuracy planner failed: depth $($acc.Depth)."}
        $tVeryFast=Get-TimeoutSpeedProfile -Name VeryFast;$tFast=Get-TimeoutSpeedProfile -Name Fast;$tNormal=Get-TimeoutSpeedProfile -Name Normal;$tSlow=Get-TimeoutSpeedProfile -Name Slow;$tVerySlow=Get-TimeoutSpeedProfile -Name VerySlow
        if([int]$tVeryFast.TimeoutMs -ne 500 -or [int]$tVeryFast.CancelWaitMs -ne 500){throw 'Very Fast timeout profile regression.'}
        if([int]$tFast.TimeoutMs -ne 750 -or [int]$tFast.CancelWaitMs -ne 750){throw 'Fast timeout profile regression.'}
        if([int]$tNormal.TimeoutMs -ne 2000 -or [int]$tNormal.CancelWaitMs -ne 1500){throw 'Normal timeout profile regression.'}
        if([int]$tSlow.TimeoutMs -ne 5000 -or [int]$tSlow.CancelWaitMs -ne 3000){throw 'Slow timeout profile regression.'}
        if([int]$tVerySlow.TimeoutMs -ne 10000 -or [int]$tVerySlow.CancelWaitMs -ne 5000){throw 'Very Slow timeout profile regression.'}
        $tpState=[pscustomobject]@{Parameters=[pscustomobject]@{TimeoutProfile='Normal';TimeoutMs=2000;CancelWaitMs=1500}}
        if((Get-MapTimeoutProfileName -State $tpState) -ne 'Normal'){throw 'Stored timeout profile regression.'}
        $bridge=[pscustomobject]@{Disk=[pscustomobject]@{SizeBytes=[int64]1000};Probes=@([pscustomobject]@{OffsetBytes=[int64]100;Class='BAD'},[pscustomobject]@{OffsetBytes=[int64]200;Class='BAD'},[pscustomobject]@{OffsetBytes=[int64]300;Class='GOOD'});BadRanges=@()}
        Bridge-BadRuns -State $bridge -SampleBytes 10
        if($bridge.BadRanges.Count -ne 1 -or [int64]$bridge.BadRanges[0].StartBytes -ne 100 -or [int64]$bridge.BadRanges[0].EndBytesExclusive -ne 210){throw 'BAD-BAD bridge logic failed.'}
        $readAtMethods = @([AdaptiveDiskNativeV041.RawDiskSession].GetMethods() | Where-Object { $_.Name -eq 'ReadAt' })
        $readAt4 = @($readAtMethods | Where-Object { $_.GetParameters().Count -eq 4 })
        if ($readAt4.Count -ne 1) { throw "Native ABI failed: expected exactly one 4-argument ReadAt overload, found $($readAt4.Count)." }
        $readAtParams = @($readAt4[0].GetParameters())
        $expectedTypes = @([Int64],[Int32],[Int32],[Int32])
        for ($i=0; $i -lt 4; $i++) {
            if ($readAtParams[$i].ParameterType -ne $expectedTypes[$i]) {
                throw "Native ABI failed: ReadAt parameter $i is $($readAtParams[$i].ParameterType.FullName), expected $($expectedTypes[$i].FullName)."
            }
        }
        $planner=[System.Collections.Generic.List[Int64]]::new(); $planner.Add([int64]0)
        foreach($o in $dy){ if(-not $planner.Contains([int64]$o)){$planner.Add([int64]$o)} }
        if($planner.Count -ne 8){throw "Planner list build failed: $($planner.Count)."}
        # 0.3.2 maps did not persist Win32Error/Message/SessionRecovered in cached probe records.
        # Verify that 0.3.5 can resume them without touching the disk.
        $legacyState=[pscustomobject]@{Probes=@();Statistics=[pscustomobject]@{SamplesTested=[int64]0;GoodSamples=[int64]0;BadSamples=[int64]0;TimeoutSamples=[int64]0;FatalTimeoutSamples=[int64]0;ErrorSamples=[int64]0};Evidence=@()}
        $legacyCache=@{'123'=[pscustomobject]@{OffsetBytes=[int64]123;LengthBytes=[int64]1048576;Class='GOOD';Status='Good';DurationMs=[int64]1;Reason='Legacy032'}}
        $legacyProbe=Invoke-GoodProbe -Session ([pscustomobject]@{}) -State $legacyState -Cache $legacyCache -Offset 123 -Length 1048576 -Timeout 750 -CancelWait 750 -DiskSize 10000000 -SectorSize 1
        if([int]$legacyProbe.Win32Error -ne 0 -or -not [bool]$legacyProbe.SessionRecovered){throw '0.3.2 cached-probe compatibility failed.'}
        Save-MapFile -State $fake -Path $tmp; $r=Load-MapFile -Path $tmp
        if([int]$r.FormatVersion -ne 4){throw 'Checkpoint I/O failed.'}
        # Regression: replacing an existing map must work in Windows PowerShell 5.1.
        $fake.ToolVersion='0.9.3-overwrite-test'
        Save-MapFile -State $fake -Path $tmp; $r2=Load-MapFile -Path $tmp
        if([string]$r2.ToolVersion -ne '0.9.3-overwrite-test'){throw 'Existing-map replace/overwrite failed.'}
        $fake.ToolVersion=$script:ToolVersion
        # Regression: PowerShell must bind 4 TB-scale range arithmetic to Int64 overloads.
        [int64]$huge = 1173991667200
        [int64]$hugeStep = 67108864
        [int64]$hugeLeft = [Math]::Max([int64]0,[int64]($huge-$hugeStep))
        [int64]$hugeRight = [Math]::Min([int64]4000787030016,[int64]($huge+$hugeStep))
        if($hugeLeft -ne 1173924558336 -or $hugeRight -ne 1174058776064){ throw 'Int64 disk-offset arithmetic regression.' }
        # Escape geometry must be absolute from the original X, never cumulative/4-GiB linear.
        [int64]$origin=[int64](100*$script:GiB)
        $expectedDistances=@([int64](64*$script:MiB),[int64](128*$script:MiB),[int64](256*$script:MiB),[int64](512*$script:MiB),[int64](1*$script:GiB),[int64](2*$script:GiB),[int64](4*$script:GiB),[int64](8*$script:GiB))
        for($j=0;$j -lt $expectedDistances.Count;$j++){
            [int64]$candidate=[int64]($origin-$expectedDistances[$j])
            [int64]$actualDistance=[int64]($origin-$candidate)
            if($actualDistance -ne [int64]$expectedDistances[$j]){throw 'Absolute escape geometry regression.'}
        }


        # Runtime-copy mapping regression: failed logical chunks must map to the correct physical extent,
        # and a newly-added BAD range must immediately classify pending files without reading them.
        $rtItem=[pscustomobject]@{Length=[int64]8192;PhysicalExtents=@(
            [pscustomobject]@{FileStartBytes=[int64]0;FileEndBytes=[int64]4096;PhysicalStart=[int64]100000;PhysicalEnd=[int64]104096},
            [pscustomobject]@{FileStartBytes=[int64]4096;FileEndBytes=[int64]8192;PhysicalStart=[int64]500000;PhysicalEnd=[int64]504096}
        )}
        $rtSeg=@(Get-PhysicalSegmentsForFileRange -Item $rtItem -FileOffset 5000 -Length 1000)
        if($rtSeg.Count -ne 1 -or [int64]$rtSeg[0].PhysicalStart -ne 500904 -or [int64]$rtSeg[0].PhysicalEnd -ne 501904){throw 'Runtime failed-chunk physical mapping regression.'}
        $rtHit=Test-CopyItemAgainstBadRanges -Item $rtItem -BadRanges @([pscustomobject]@{StartBytes=[int64]501000;EndBytesExclusive=[int64]501100})
        if(-not $rtHit.Intersects){throw 'Runtime BAD reclassification regression.'}
        $sBad=@(Get-SurgicalBadLogicalRanges -Item $rtItem -BadRanges @([pscustomobject]@{StartBytes=[int64]101000;EndBytesExclusive=[int64]102000}) -Length 8192)
        $sGood=@(Get-SurgicalGoodLogicalRanges -BadLogicalRanges $sBad -Length 8192)
        if($sBad.Count -ne 1 -or [int64]$sBad[0].StartBytes -ne 1000 -or [int64]$sBad[0].EndBytesExclusive -ne 2000){throw 'FAST surgical BAD logical mapping regression.'}
        if($sGood.Count -ne 2 -or [int64]$sGood[0].EndBytesExclusive -ne 1000 -or [int64]$sGood[1].StartBytes -ne 2000){throw 'FAST surgical GOOD complement regression.'}
        # Automatic recovery-pass planner regression: a previously failed file now covered by the final
        # runtime map must be blocked without another data read, while an unaffected failure remains retryable.
        $rtRetryGood=[pscustomobject]@{Length=[int64]4096;PhysicalExtents=@([pscustomobject]@{FileStartBytes=[int64]0;FileEndBytes=[int64]4096;PhysicalStart=[int64]700000;PhysicalEnd=[int64]704096})}
        $rtFinalBad=@([pscustomobject]@{StartBytes=[int64]501000;EndBytesExclusive=[int64]501100})
        $rtBlocked=@($rtItem,$rtRetryGood | Where-Object {(Test-CopyItemAgainstBadRanges -Item $_ -BadRanges $rtFinalBad).Intersects})
        $rtRetryable=@($rtItem,$rtRetryGood | Where-Object {-not (Test-CopyItemAgainstBadRanges -Item $_ -BadRanges $rtFinalBad).Intersects})
        if($rtBlocked.Count -ne 1 -or $rtRetryable.Count -ne 1){throw 'Automatic recovery-pass planning regression.'}

        $mftMethod=[AdaptiveDiskCopyNativeV065.NtfsFileTools].GetMethod('EnumerateMft')
        if($null -eq $mftMethod){throw 'Native MFT enumeration API is missing.'}
        # Copy/extent regression: exercise the real NTFS extent API and timed file copier on a temporary non-resident file.
        $copySrc=Join-Path $env:TEMP ("AdaptiveDisk-copy-src-"+[guid]::NewGuid().ToString('N')+'.bin')
        $copyDst=Join-Path $env:TEMP ("AdaptiveDisk-copy-dst-"+[guid]::NewGuid().ToString('N')+'.bin')
        try{
            $bytes=New-Object byte[] (1024*1024); for($k=0;$k -lt $bytes.Length;$k+=4096){$bytes[$k]=[byte]($k%251)}
            [IO.File]::WriteAllBytes($copySrc,$bytes)
            $ext=@([AdaptiveDiskCopyNativeV065.NtfsFileTools]::GetExtents($copySrc))
            if($ext.Count -lt 1){throw 'NTFS extent lookup self-test returned no allocated extents.'}
            $cr=[AdaptiveDiskCopyNativeV065.NtfsFileTools]::CopyFileTimed($copySrc,$copyDst,262144,2000,1000)
            if([string]$cr.Status -ne 'Good'){throw "Timed copy self-test failed: $($cr.Status) $($cr.Message)"}
            if((Get-Item -LiteralPath $copySrc).Length -ne (Get-Item -LiteralPath $copyDst).Length){throw 'Timed copy self-test length mismatch.'}
            $rr=[AdaptiveDiskRecoveryNativeV080.FileRangeReader]::ReadRangeTimed($copySrc,4096,65536,2000,1000)
            if([string]$rr.Status -ne 'Good' -or [int]$rr.BytesRead -ne 65536){throw 'Surgical timed range-read self-test failed.'}
        } finally {if(Test-Path $copySrc){Remove-Item $copySrc -Force};if(Test-Path $copyDst){Remove-Item $copyDst -Force}}

        # Persistent extent-cache regression: binary roundtrip must preserve FRN, USN and physical extents.
        $cacheTmp=$tmp+'.extents.dat'
        $fakeCtx=[pscustomobject]@{DiskSerialNumber='TESTDISK';VolumeSerialNumber='ABCD1234';PartitionOffset=[int64]1048576;PartitionSize=[int64]9999999;ClusterBytes=[int64]4096}
        $fakeCache=New-ExtentCacheDictionary
        $fakeCache['123']=[pscustomobject]@{FileReferenceNumber=[UInt64]123;Usn=[int64]456;Length=[int64]8192;FirstPhysicalStart=[int64]200000;Resident=$false;Attributes=[IO.FileAttributes]::Archive;CreationTimeUtc=[DateTime]::UtcNow;LastWriteTimeUtc=[DateTime]::UtcNow;LastAccessTimeUtc=[DateTime]::UtcNow;PhysicalExtents=@([pscustomobject]@{FileStartBytes=[int64]0;FileEndBytes=[int64]8192;PhysicalStart=[int64]200000;PhysicalEnd=[int64]208192})}
        try{
            Write-ExtentCache -Path $cacheTmp -SourceContext $fakeCtx -ByFrn $fakeCache
            $cacheRead=Read-ExtentCache -Path $cacheTmp -SourceContext $fakeCtx
            if($null -eq $cacheRead -or -not [bool]$cacheRead.Valid -or $cacheRead.ByFrn.Count -ne 1){throw 'Persistent extent-cache roundtrip failed.'}
            $ce=$cacheRead.ByFrn['123']
            if([int64]$ce.Usn -ne 456 -or @($ce.PhysicalExtents).Count -ne 1 -or [int64]$ce.PhysicalExtents[0].PhysicalStart -ne 200000){throw 'Persistent extent-cache data mismatch.'}
            $fakeMetaPath=$tmp+'.meta';[IO.File]::WriteAllText($fakeMetaPath,'cache-metadata',[Text.UTF8Encoding]::new($false));$metaFi=[IO.FileInfo]::new($fakeMetaPath)
            $metaCached=[pscustomobject]@{Length=[int64]$metaFi.Length;LastWriteTimeUtc=$metaFi.LastWriteTimeUtc;CreationTimeUtc=$metaFi.CreationTimeUtc;Attributes=$metaFi.Attributes}
            if(-not (Test-CachedExtentMetadata -Cached $metaCached -FileInfo $metaFi)){throw 'Extent-cache stable metadata fallback failed.'}
            [IO.File]::AppendAllText($fakeMetaPath,'x',[Text.UTF8Encoding]::new($false));$metaFi.Refresh();if(Test-CachedExtentMetadata -Cached $metaCached -FileInfo $metaFi){throw 'Extent-cache metadata change was not detected.'}
            Remove-Item -LiteralPath $fakeMetaPath -Force
        }finally{if(Test-Path -LiteralPath $cacheTmp){Remove-Item -LiteralPath $cacheTmp -Force}}

        $lostReport=$tmp+'.lost-report.txt'
        try{
            [IO.File]::WriteAllLines($lostReport,@(
                "SKIP BAD`tbad.bin`t1,25 GiB`t720,52 GiB",
                "SKIP MAP`tmap.bin`tcannot open for extents",
                "SKIP READ`trecovered.bin`tTimeout`t0`tread timeout",
                "RECOVERY COPY`trecovered.bin`t500",
                "SKIP READ`tfinalbad.bin`tFatalTimeout`t0`tread timeout",
                "RECOVERY FINAL BAD`tfinalbad.bin`t700`t3000`t4000",
                "SKIP READ`tlegacybad.bin`tFatalTimeout`t0`tread timeout",
                "MAP UPDATED`tlegacybad.bin`tFatalTimeout`t0`t5000`t4900`t5100",
                "SKIP READ`tunresolved.bin`tTimeout`t123`tread timeout"
            ),[Text.UTF8Encoding]::new($false))
            $legacySize=Convert-ReportByteValue -Value '1,25 GiB' -AllowUnknown $false
            if([int64]$legacySize -ne [int64]1342177280){throw 'Localized report-byte parser regression.'}
            $legacyOffset=Convert-ReportByteValue -Value '720,52 GiB' -AllowUnknown $false
            if([int64]$legacyOffset -le 0){throw 'Localized report-offset parser regression.'}
            $lost=@(Get-LostEntriesFromReport -ReportPath $lostReport)
            if($lost.Count -ne 5){throw "Lost-report final-state parser failed: expected 5, got $($lost.Count)."}
            if(@($lost|Where-Object {$_.Category -eq 'BAD'}).Count -ne 3){throw 'Lost-report BAD classification failed.'}
            if(@($lost|Where-Object {$_.Category -eq 'UNMAPPED'}).Count -ne 1){throw 'Lost-report UNMAPPED classification failed.'}
            if(@($lost|Where-Object {$_.Category -eq 'UNRESOLVED'}).Count -ne 1){throw 'Lost-report UNRESOLVED classification failed.'}
            if(@($lost|Where-Object {$_.Path -eq 'recovered.bin'}).Count -ne 0){throw 'Lost-report recovery resolution failed.'}
        }finally{if(Test-Path -LiteralPath $lostReport){Remove-Item -LiteralPath $lostReport -Force}}

        # 0.9.9 regression: identical model/size disks must never share a map identity or filename.
        $diskA=[pscustomobject]@{Number=0;FriendlyName='WDC WD40EFRX-68WT0N0';SerialNumber='WD-WCC4E1346938';UniqueId='TEST-UNIQUE-A';Size=[int64]4000787030016;BusType='SATA'}
        $diskB=[pscustomobject]@{Number=1;FriendlyName='WDC WD40EFRX-68WT0N0';SerialNumber='WD-WCC4E1341099';UniqueId='TEST-UNIQUE-B';Size=[int64]4000787030016;BusType='SATA'}
        $idA=Get-DiskIdentityInfo -DiskObject $diskA;$idB=Get-DiskIdentityInfo -DiskObject $diskB
        if([string]$idA.Identity -eq [string]$idB.Identity){throw 'Disk identity collision regression.'}
        $nameA=Get-WizardMapFileName -DiskObject $diskA;$nameB=Get-WizardMapFileName -DiskObject $diskB
        if($nameA -eq $nameB){throw 'Identical-model disks received the same map filename.'}
        $legacyA=[pscustomobject]@{Disk=[pscustomobject]@{Number=99;FriendlyName='WDC WD40EFRX-68WT0N0';SerialNumber='WD-WCC4E1346938';SizeBytes=[int64]4000787030016}}
        if(-not (Test-MapDiskIdentity -State $legacyA -DiskObject $diskA)){throw 'Legacy serial map adoption regression.'}
        if(Test-MapDiskIdentity -State $legacyA -DiskObject $diskB){throw 'Legacy map cross-disk rejection regression.'}

        $rough=Get-ScanEstimateSeconds -DiskSize ([int64]4000787030016) -SampleBytes ([int64]1048576) -TargetDepth 16 -CompletedDepth 0 -SpeedMBps 30
        if($rough -lt 2100 -or $rough -gt 2500){throw "Clean scan ETA model failed: $rough seconds."}
        if((Format-ScanDuration 2291) -ne '00:38:11'){throw "ETA formatter regression: expected 00:38:11, got $(Format-ScanDuration 2291)."}
        if((Format-ScanDuration 9163) -ne '02:32:43'){throw "ETA formatter regression: expected 02:32:43, got $(Format-ScanDuration 9163)."}
        $timeoutClass=Get-RawReadClassification -NativeStatus 'Timeout'
        if(-not [bool]$timeoutClass.IsBad){throw 'Timeout BAD classification regression.'}
        $testPreset=Select-ScanAccuracy -DiskSize ([int64]4000787030016) -SampleBytes ([int64]1048576) -RequestedChoice 6
        if(-not $testPreset.TestingOnly -or [int]$testPreset.Depth -gt 10 -or [double]$testPreset.SamplePct -gt 0.05){throw 'Super Fast testing preset regression.'}
        $gridState=[pscustomobject]@{Disk=[pscustomobject]@{SizeBytes=[int64]1000};Completed=$true;Probes=@();BadRanges=@([pscustomobject]@{StartBytes=[int64]400;EndBytesExclusive=[int64]500});RuntimeDiscoveries=@([pscustomobject]@{RangeStartBytes=[int64]700;RangeEndBytesExclusive=[int64]800})}
        $grid=@(Get-WizardAsciiGrid -State $gridState -Width 10 -Rows 2)
        if($grid.Count -ne 2 -or (($grid -join '') -notmatch '\|') -or (($grid -join '') -notmatch '!')){throw 'Adaptive ASCII wizard map failed.'}
        $mr=@(Merge-SurgicalRanges -Ranges @([pscustomobject]@{StartBytes=[int64]0;EndBytesExclusive=[int64]10},[pscustomobject]@{StartBytes=[int64]10;EndBytesExclusive=[int64]20},[pscustomobject]@{StartBytes=[int64]30;EndBytesExclusive=[int64]40}))
        if($mr.Count -ne 2 -or [int64]$mr[0].EndBytesExclusive -ne 20){throw 'Surgical unreadable-range merge regression.'}
        $srItem=[pscustomobject]@{Length=[int64]10485760;PhysicalExtents=@([pscustomobject]@{FileStartBytes=[int64]0;FileEndBytes=[int64]10485760;PhysicalStart=[int64]1000000;PhysicalEnd=[int64]11485760})}
        $srBad=@([pscustomobject]@{StartBytes=[int64]3097152;EndBytesExclusive=[int64]5194304})
        $srLogical=@(Get-SurgicalBadLogicalRanges -Item $srItem -BadRanges $srBad -Length ([int64]10485760))
        if($srLogical.Count -ne 1 -or [int64]$srLogical[0].StartBytes -ne 2097152 -or [int64]$srLogical[0].EndBytesExclusive -ne 4194304){throw 'Surgical physical-to-logical BAD mapping regression.'}
        $srGood=@(Get-SurgicalGoodLogicalRanges -BadLogicalRanges $srLogical -Length ([int64]10485760))
        if($srGood.Count -ne 2 -or [int64]$srGood[0].EndBytesExclusive -ne 2097152 -or [int64]$srGood[1].StartBytes -ne 4194304){throw 'Surgical GOOD complement regression.'}
        if((Get-ArRecoveryRoot -DestinationPath ([IO.Path]::GetPathRoot($env:TEMP))) -notmatch '[\\/]ar[\\/]$'){throw 'Surgical ar-root regression.'}

        # 0.9.0 feature regressions.
        $fidType='AdaptiveDiskFileIdNativeV090.NtfsFileIdTools' -as [type]
        if($null -eq $fidType -or $null -eq $fidType.GetMethod('GetFileSizeById') -or $null -eq $fidType.GetMethod('GetExtentsById') -or $null -eq $fidType.GetMethod('ReadRangeByIdTimed')){throw 'NTFS File-ID recovery API regression.'}
        $fx=@([pscustomobject]@{StartVcn=[int64]0;NextVcn=[int64]2;Lcn=[int64]10})
        $fc=Convert-NativeExtentsToClassification -Extents $fx -PartitionOffset ([int64]1000) -ClusterBytes ([int64]4096) -BadRanges @([pscustomobject]@{StartBytes=[int64]43000;EndBytesExclusive=[int64]44000})
        if(@($fc.PhysicalExtents).Count -ne 1 -or [int64]$fc.PhysicalExtents[0].PhysicalStart -ne 41960 -or -not $fc.Intersects){throw 'File-ID extent conversion regression.'}
        if((Get-RecoveryModeRank -Mode Fast) -ne 1 -or (Get-RecoveryModeRank -Mode Edge) -ne 2 -or (Get-RecoveryModeRank -Mode Deep) -ne 3){throw 'Recovery mode ranking regression.'}
        $arTmp=Join-Path $env:TEMP ('AdaptiveDisk-arstate-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($arTmp)
        try{
            $ars=Read-ArState -ArRoot $arTmp;$ard=Get-ArStateDictionary -State $ars
            Set-ArStateEntry -ArState $ars -Dictionary $ard -ArRoot $arTmp -RelativePath 'x.bin' -Mode Fast -Status PARTIAL -OriginalBytes 100 -RecoveredBytes 90 -UnreadableBytes 10
            $ars2=Read-ArState -ArRoot $arTmp;$ard2=Get-ArStateDictionary -State $ars2
            if(-not $ard2.ContainsKey('x.bin') -or [int64]$ard2['x.bin'].UnreadableBytes -ne 10 -or [int]$ard2['x.bin'].RecoveryLogicVersion -ne 2){throw 'Surgical resume state roundtrip regression.'}
        }finally{try{Remove-Item -LiteralPath $arTmp -Recurse -Force}catch{}}
        $hdrTmp=$tmp+'.header';[IO.File]::WriteAllText($hdrTmp,"AdaptiveDisk Copy Report`r`nSource: E:\`r`nDestination: F:\`r`nInventory: test`r`n",[Text.UTF8Encoding]::new($false))
        try{if((Get-CopyReportHeaderValue -ReportPath $hdrTmp -Name 'Destination') -ne 'F:\'){throw 'Copy-report header parser regression.'}}finally{Remove-Item -LiteralPath $hdrTmp -Force}
        $dstTest=Resolve-WizardDestinationPath -Root 'F:\' -DirectoryInput 'Recovery\Disk1'
        if($dstTest -ne 'F:\Recovery\Disk1'){throw "Destination directory resolver regression: $dstTest"}
        $dstRootTest=Resolve-WizardDestinationPath -Root 'F:\' -DirectoryInput ''
        if($dstRootTest -ne 'F:\'){throw "Destination root resolver regression: $dstRootTest"}
        # 0.9.7 regression: StrictMode must not treat the typed destination candidate as an uninitialized read.
        $dstShortDirTest=Resolve-WizardDestinationPath -Root 'C:\' -DirectoryInput 'artest'
        if($dstShortDirTest -ne 'C:\artest'){throw "Destination short-directory resolver regression: $dstShortDirTest"}
        # 0.9.11 regression: machine recovery tag is stable and exactly 5 uppercase hex characters.
        $machineTag1=Get-StableMachineRecoveryTag;$machineTag2=Get-StableMachineRecoveryTag
        if($machineTag1 -ne $machineTag2 -or $machineTag1 -notmatch '^[0-9A-F]{5}$'){throw "Stable machine recovery tag regression: $machineTag1 / $machineTag2"}

        # 0.9.8 regression: a newer checkpoint sidecar must remain usable when the primary map cannot be replaced.
        $cpMap=$tmp+'.checkpoint-map.json';$cpSide=$cpMap+'.checkpoint'
        try{
            $old=[pscustomobject]@{FormatVersion=4;UpdatedUtc=[DateTime]::UtcNow.AddMinutes(-2).ToString('o');Marker='PRIMARY'}
            $new=[pscustomobject]@{FormatVersion=4;UpdatedUtc=[DateTime]::UtcNow.AddMinutes(-1).ToString('o');Marker='CHECKPOINT'}
            [IO.File]::WriteAllText($cpMap,($old|ConvertTo-Json),[Text.UTF8Encoding]::new($false))
            [IO.File]::WriteAllText($cpSide,($new|ConvertTo-Json),[Text.UTF8Encoding]::new($false))
            $cpLoaded=Load-MapFile -Path $cpMap
            if([string]$cpLoaded.Marker -ne 'CHECKPOINT'){throw 'Map checkpoint precedence regression.'}
        }finally{foreach($x in @($cpMap,$cpSide)){if([IO.File]::Exists($x)){try{[IO.File]::Delete($x)}catch{}}}}
        $mapNameTest=Get-WizardMapFileName -DiskObject ([pscustomobject]@{Number=1;FriendlyName='WDC WD40EFRX-68WT0N0';SerialNumber='WD-TEST123';UniqueId='SELFTEST-UNIQUE';Size=[int64]4000787030016})
        if($mapNameTest -notmatch 'WD-TEST123'){throw 'Default map filename serial-disambiguation regression.'}

        # Recommendation-loop regression: once all currently remaining UNMAPPED candidates have already
        # failed a fresh File-ID recovery attempt, do not recommend the same action again until map/copy state changes.
        $urDir=Join-Path $env:TEMP ('AdaptiveDisk-unmapped-rec-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($urDir)
        try{
            $urMap=Join-Path $urDir 'disk-map.json';$urCopy=Join-Path $urDir 'disk-map.copy-report.txt';$urRep=Join-Path $urDir 'disk-map.unmapped-recovery-2026-08-29_15-04-00.txt'
            [IO.File]::WriteAllText($urMap,'{}',[Text.UTF8Encoding]::new($false));[IO.File]::WriteAllText($urCopy,'copy',[Text.UTF8Encoding]::new($false))
            [IO.File]::SetLastWriteTimeUtc($urMap,[DateTime]::UtcNow.AddMinutes(-2));[IO.File]::SetLastWriteTimeUtc($urCopy,[DateTime]::UtcNow.AddMinutes(-2))
            [IO.File]::WriteAllText($urRep,"Candidates: 5`r`nFully recovered: 0`r`nPartial: 0`r`nFailed: 5`r`n",[Text.UTF8Encoding]::new($false));[IO.File]::SetLastWriteTimeUtc($urRep,[DateTime]::UtcNow.AddMinutes(-1))
            $uo=Get-UnmappedRecoveryOutcome -MapPath $urMap -CopyReportPath $urCopy -CurrentUnmappedCount 5
            if(-not [bool]$uo.Exhausted){throw 'UNMAPPED recommendation-loop suppression regression.'}
            [IO.File]::SetLastWriteTimeUtc($urMap,[DateTime]::UtcNow)
            $uo2=Get-UnmappedRecoveryOutcome -MapPath $urMap -CopyReportPath $urCopy -CurrentUnmappedCount 5
            if([bool]$uo2.Exhausted){throw 'UNMAPPED recommendation eligibility did not reset after map change.'}
        }finally{try{Remove-Item -LiteralPath $urDir -Recurse -Force}catch{}}

        # 0.9.2 workflow/state regressions.
        $wfState=[pscustomobject]@{MapRevision=[int64]7;MapRevisionReason='RuntimeBadAdded';RecoveryGeneration=[int64]3}
        if((Get-MapRevision -State $wfState) -ne 7 -or (Get-RecoveryGeneration -State $wfState) -ne 3){throw 'Workflow revision metadata regression.'}
        [void](Bump-MapRevision -State $wfState -Reason 'RuntimeBadAdded' -RecoveryGenerationChange:$false);if([int64]$wfState.MapRevision -ne 8 -or [int64]$wfState.RecoveryGeneration -ne 3){throw 'Runtime BAD revision/generation separation regression.'}
        [void](Bump-MapRevision -State $wfState -Reason 'RefineReclaimed' -RecoveryGenerationChange:$true);if([int64]$wfState.MapRevision -ne 9 -or [int64]$wfState.RecoveryGeneration -ne 4){throw 'Refine recovery-generation regression.'}
        $wfRoot=Join-Path $env:TEMP ('AdaptiveDisk-wf-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($wfRoot)
        try{
            $wfAr=Join-Path $wfRoot 'ar';[void][IO.Directory]::CreateDirectory($wfAr);$wfDict=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
            $wfDict['done.bin']=[pscustomobject]@{Path='done.bin';Mode='Fast';Status='FAILED';RecoveryLogicVersion=2;RecoveryGeneration=[int64]4;UnreadableBytes=[int64]100}
            $wfBad=@([pscustomobject]@{Path='done.bin'},[pscustomobject]@{Path='todo.bin'})
            $wfWs=Get-SurgicalWorkset -BadEntries $wfBad -ArStateDictionary $wfDict -ArRoot $wfAr -Mode Fast -RecoveryGeneration 4
            if(@($wfWs.Pending).Count -ne 1 -or [int64]$wfWs.Failed -ne 1){throw 'Surgical pending-workset regression.'}
            $wfWs2=Get-SurgicalWorkset -BadEntries $wfBad -ArStateDictionary $wfDict -ArRoot $wfAr -Mode Fast -RecoveryGeneration 5
            if(@($wfWs2.Pending).Count -ne 2){throw 'Surgical generation invalidation regression.'}
        }finally{try{Remove-Item -LiteralPath $wfRoot -Recurse -Force}catch{}}

        $acctTest=Get-FinalRecoveryAccounting -Summary ([pscustomobject]@{Bad=@(1..1887);Unmapped=@(1..5);Unresolved=@();ArFull=[int64]1;ArPartial=[int64]32;ArFailed=[int64]1854})
        if([int64]$acctTest.SurgicalProcessed -ne 1887 -or [int64]$acctTest.SurgicalPending -ne 0 -or [int64]$acctTest.StillWithoutRecoveredOutput -ne 1859){throw 'Final recovery accounting regression.'}

        Write-Host 'AdaptiveDisk self-test passed.' -ForegroundColor Green
        Write-Host 'Parser load, native ReadAt ABI, progressive dyadic levels, accuracy planner, recovery gating, absolute exponential escape, GOOD/BAD bridge logic, ASCII report data, and existing-map replace/overwrite, MFT inventory API, persistent FRN+stable-metadata extent cache, failed-chunk physical mapping, runtime BAD reclassification, automatic recovery-pass planning, final-state Lost reporting, wizard ASCII/paging helpers, clean-scan ETA planning and duration formatting, selectable Very Fast/Fast/Normal/Slow/Very Slow/Auto timeout profiles, Super Fast testing preset, surgical timed-range recovery helpers, scan-style recovery escape, persistent surgical resume state, NTFS File-ID recovery API, UNMAPPED recommendation-loop suppression, workflow revision/generation state, surgical pending-workset/no-op logic, sane file-based surgical ETA, verification/report completion markers, final recovery accounting, strict-mode destination directory resolution, stable boot/system-root destination tagging, boot/system read-only source scanning, completed-map recovery guard, and checkpoint I/O are working.'
    } finally {if(Test-Path -LiteralPath $tmp){Remove-Item -LiteralPath $tmp -Force}}
}

switch($Command){
    'Wizard' { Invoke-AdaptiveDiskWizard }
    'SelfTest' { Invoke-SelfTestV040 }
    'List' { Show-DiskList }
    'Scan' { Invoke-GoodFirstScan }
    'Report' { Show-GoodReport }
    'Copy' { Invoke-GoodCopy }
    'Lost' { Show-LostFiles }
    'RecoverBad' { Invoke-SurgicalBadRecovery }
    'RetryBad' { Invoke-SurgicalBadRecovery }
    'RecoverUnmapped' { Invoke-RecoverUnmapped }
    'Refine' { Invoke-RefineBadRanges }
    'Verify' { Invoke-AdaptiveVerify }
    'HtmlReport' { [void](Export-AdaptiveHtmlReport) }
    'Final' { Show-FinalRecoverySummary }
}
