#Requires -Version 5.1
<#!
.SYNOPSIS
Find selected Windows DACL exposures and exact standard-user rights.
.DESCRIPTION
Read-only, bounded local scan. A null DACL and an absent DACL are distinct from
an empty DACL; only the first two are reported as potential exposure. Findings
need an impact check in the relevant service or application context.
.EXAMPLE
.\WinDefState.Hunt.ps1 -OutputPath .\hunt.json
.EXAMPLE
.\WinDefState.Hunt.ps1 -Category Pipe,Service,Share -OutputPath .\ipc.json
.EXAMPLE
.\WinDefState.Hunt.ps1 -Category File -FileRoot 'C:\ProgramData\Vendor' -MaxDepth 8
#>
[CmdletBinding()]
param(
    [ValidateSet('Pipe', 'Share', 'Service', 'ServiceControl', 'ServiceImageWrite',
        'File', 'Registry', 'TaskObject', 'TaskActionInventory', 'TaskActionWrite')]
    [string[]]$Category = @('Pipe', 'Share', 'Service', 'ServiceControl', 'File', 'Registry'),
    [string[]]$FileRoot = @(),
    [string[]]$RegistryRoot = @(),
    [ValidateRange(0, 64)][int]$MaxDepth = 2,
    [ValidateRange(1, 1000000)][int]$MaxObjectsPerCategory = 20000,
    [ValidateRange(0, 1000)][int]$MaxErrorSamples = 30,
    [switch]$IncludeEmptyDacl,
    [string]$TaskInventoryPath,
    [string]$OutputPath
)

function Initialize-HuntNative {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw 'WinDefState Hunt requires Windows.'
    }
    if (-not [Environment]::Is64BitProcess -and [Environment]::Is64BitOperatingSystem) {
        throw 'Use native 64-bit Windows PowerShell.'
    }
    if (-not ('WinDefState.Hunt.DaclProbe' -as [type])) {
        $nativePath = Join-Path $PSScriptRoot 'WinDefState.Hunt.Native.cs'
        if (-not (Test-Path -LiteralPath $nativePath -PathType Leaf)) {
            throw "The Hunt native helper is missing: $nativePath"
        }
        Add-Type -Path $nativePath -ErrorAction Stop
    }
    if (-not ('WinDefState.Hunt.HuntCallerContext' -as [type]) -or
        -not ('WinDefState.Hunt.HuntServiceRightScanner' -as [type]) -or
        -not ('WinDefState.Hunt.HuntServiceImagePath' -as [type]) -or
        -not ('WinDefState.Hunt.HuntFileRightProbe' -as [type])) {
        throw 'An older Hunt native helper is loaded. Start a fresh PowerShell session for this Hunt version.'
    }
}

function New-HuntSection {
    param([Parameter(Mandatory)][string]$Id)
    [pscustomobject]@{
        Id = $Id
        Status = 'Complete'
        Candidates = 0
        Enumerated = 0
        Inspected = 0
        NullDacl = 0
        AbsentDacl = 0
        EmptyDacl = 0
        PopulatedDacl = 0
        Unknown = 0
        EnumerationErrors = 0
        SkippedReparsePoints = 0
        LimitReached = $false
        RightsAllowed = 0
        RightsDenied = 0
        RightsUnknown = 0
        MetadataUnknown = 0
        OutOfScope = 0
        TaskFoldersVisited = 0
        TaskInventorySha256 = $null
        TaskObjects = [Collections.Generic.List[object]]::new()
        TaskActions = [Collections.Generic.List[object]]::new()
        Findings = [Collections.Generic.List[object]]::new()
        ErrorSamples = [Collections.Generic.List[object]]::new()
        Warnings = [Collections.Generic.List[string]]::new()
    }
}

function Add-HuntError {
    param($Section, [string]$Name, [string]$ErrorText, [int]$Code = 0,
        [switch]$Enumeration, [int]$SampleLimit = 30)
    if ($Enumeration) { $Section.EnumerationErrors++ } else { $Section.Unknown++ }
    $Section.Status = 'Partial'
    if ($Section.ErrorSamples.Count -lt $SampleLimit) {
        $Section.ErrorSamples.Add([pscustomobject]@{
            Name = $Name; ErrorCode = $Code; Error = $ErrorText
        })
    }
}

function Add-HuntResult {
    param($Section, $Result, [int]$SampleLimit = 30, [bool]$IncludeEmpty = $false)
    $Section.Enumerated++
    if ($Result.State -eq 'Unknown') {
        Add-HuntError $Section $Result.Name $Result.Error $Result.ErrorCode -SampleLimit $SampleLimit
        return
    }
    $Section.Inspected++
    switch ($Result.State) {
        'Null' { $Section.NullDacl++ }
        'Absent' { $Section.AbsentDacl++ }
        'Empty' { $Section.EmptyDacl++ }
        'Populated' { $Section.PopulatedDacl++ }
        default {
            Add-HuntError $Section $Result.Name "Unexpected DACL state: $($Result.State)" -SampleLimit $SampleLimit
            $Section.Inspected--
            return
        }
    }
    if ($Result.State -in @('Null', 'Absent') -or ($IncludeEmpty -and $Result.State -eq 'Empty')) {
        $evidence = switch ($Result.State) {
            'Null' { 'DACL present; DACL pointer is NULL.' }
            'Absent' { 'DACL-present flag is false.' }
            'Empty' { 'DACL present; zero ACEs (denies access).' }
        }
        $Section.Findings.Add([pscustomobject]@{
            FindingType = 'DaclState'
            ObjectType = $Section.Id
            Name = [string]$Result.Name
            DaclState = [string]$Result.State
            Classification = if ($Result.State -eq 'Empty') { 'Observation' } else { 'PotentialExposure' }
            AccessRight = $null
            Evidence = $evidence
        })
    }
}

function Set-HuntLimitReached {
    param($Section, [int]$Limit)
    $Section.LimitReached = $true
    $Section.Status = 'Partial'
    if ($Section.Warnings -notcontains "Stopped at MaxObjectsPerCategory=$Limit; additional objects may exist.") {
        $Section.Warnings.Add("Stopped at MaxObjectsPerCategory=$Limit; additional objects may exist.")
    }
}

function Stop-HuntAtLimit {
    param($Section, [int]$Limit)
    if ($Section.Candidates -lt $Limit) { return $false }
    Set-HuntLimitReached $Section $Limit
    return $true
}

function Get-DefaultHuntFileRoots {
    @(
        $env:ProgramData
        $env:PUBLIC
        (Join-Path $env:windir 'Temp')
        (Join-Path $env:windir 'System32\Tasks')
        $env:ProgramFiles
        ${env:ProgramFiles(x86)}
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique
}

function Invoke-HuntFiles {
    param($Section, [string[]]$Roots, [int]$DepthLimit, [int]$Limit,
        [int]$SampleLimit, [bool]$IncludeEmpty)
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $stack = [Collections.Generic.Stack[object]]::new()
    foreach ($root in @($Roots | Sort-Object -Unique -Descending)) {
        $stack.Push([pscustomobject]@{ Path = $root; Depth = 0 })
    }
    while ($stack.Count -gt 0) {
        if (Stop-HuntAtLimit $Section $Limit) { break }
        $entry = $stack.Pop()
        $Section.Candidates++
        try {
            $item = Get-Item -LiteralPath $entry.Path -Force -ErrorAction Stop
            $path = [IO.Path]::GetFullPath($item.FullName)
            if (-not $seen.Add($path)) { continue }
            if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
                $Section.SkippedReparsePoints++
                continue
            }
            Add-HuntResult $Section ([WinDefState.Hunt.DaclProbe]::QueryFile($path)) $SampleLimit $IncludeEmpty
            if ($item -is [IO.DirectoryInfo] -and $entry.Depth -lt $DepthLimit) {
                try {
                    $remaining = [Math]::Max(0, $Limit - $Section.Candidates - $stack.Count)
                    $children = [Collections.Generic.List[object]]::new()
                    foreach ($child in $item.EnumerateFileSystemInfos()) {
                        if ($children.Count -ge $remaining) {
                            Set-HuntLimitReached $Section $Limit
                            break
                        }
                        $children.Add($child)
                    }
                    foreach ($child in @($children.ToArray() | Sort-Object FullName -Descending)) {
                        $stack.Push([pscustomobject]@{ Path = $child.FullName; Depth = $entry.Depth + 1 })
                    }
                } catch {
                    Add-HuntError $Section $path $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
                }
            }
        } catch {
            Add-HuntError $Section $entry.Path $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        }
    }
}

function ConvertTo-HuntRegistryTarget {
    param([string]$Root)
    if ($Root -notmatch '^(HKLM|HKCU|HKCR|HKU|HKCC):?\\(.*)$') {
        throw "Registry root must be HKLM:\\path, HKCU:\\path, HKCR:\\path, HKU:\\path, or HKCC:\\path: $Root"
    }
    [pscustomobject]@{ Hive = $Matches[1].ToUpperInvariant(); Subkey = $Matches[2] }
}

function Invoke-HuntRegistry {
    param($Section, [string[]]$Roots, [int]$DepthLimit, [int]$Limit,
        [int]$SampleLimit, [bool]$IncludeEmpty)
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $stack = [Collections.Generic.Stack[object]]::new()
    foreach ($root in @($Roots | Sort-Object -Unique -Descending)) {
        $target = ConvertTo-HuntRegistryTarget $root
        $stack.Push([pscustomobject]@{ Hive = $target.Hive; Subkey = $target.Subkey; Depth = 0 })
    }
    while ($stack.Count -gt 0) {
        if (Stop-HuntAtLimit $Section $Limit) { break }
        $entry = $stack.Pop()
        $Section.Candidates++
        $name = "$($entry.Hive)\$($entry.Subkey)"
        if (-not $seen.Add($name)) { continue }
        try {
            Add-HuntResult $Section ([WinDefState.Hunt.DaclProbe]::QueryRegistry($entry.Hive, $entry.Subkey)) $SampleLimit $IncludeEmpty
            if ($entry.Depth -lt $DepthLimit) {
                try {
                    $remaining = [Math]::Max(0, $Limit - $Section.Candidates - $stack.Count)
                    $children = @([WinDefState.Hunt.DaclProbe]::EnumerateRegistrySubkeys($entry.Hive, $entry.Subkey, $remaining) | Sort-Object -Descending)
                    if ($children.Count -gt $remaining) {
                        Set-HuntLimitReached $Section $Limit
                        $children = @($children | Select-Object -First $remaining)
                    }
                    foreach ($child in $children) {
                        $subkey = if ($entry.Subkey) { "$($entry.Subkey)\$child" } else { $child }
                        $stack.Push([pscustomobject]@{ Hive = $entry.Hive; Subkey = $subkey; Depth = $entry.Depth + 1 })
                    }
                } catch {
                    Add-HuntError $Section $name $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
                }
            }
        } catch {
            Add-HuntError $Section $name $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        }
    }
}

function Invoke-HuntPipes {
    param($Section, [int]$Limit, [int]$SampleLimit, [bool]$IncludeEmpty)
    $Section.Warnings.Add('Inspecting a pipe opens and closes one READ_CONTROL client handle; a server may observe that connection. No pipe data is sent.')
    try {
        $names = @([WinDefState.Hunt.DaclProbe]::EnumeratePipes($Limit))
    } catch {
        Add-HuntError $Section '\\.\pipe\' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    if ($names.Count -gt $Limit) {
        Set-HuntLimitReached $Section $Limit
        $names = @($names | Select-Object -First $Limit)
    }
    foreach ($name in $names) {
        if (Stop-HuntAtLimit $Section $Limit) { break }
        $Section.Candidates++
        Add-HuntResult $Section ([WinDefState.Hunt.DaclProbe]::QueryPipe($name)) $SampleLimit $IncludeEmpty
    }
}

function Get-HuntServiceNames {
    $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($service in @(Get-Service -ErrorAction Stop)) { $null = $names.Add($service.ServiceName) }
    foreach ($device in @([System.ServiceProcess.ServiceController]::GetDevices())) {
        $null = $names.Add($device.ServiceName)
    }
    @($names | Sort-Object)
}

function Invoke-HuntServices {
    param($Section, [int]$Limit, [int]$SampleLimit, [bool]$IncludeEmpty)
    try { $services = @(Get-HuntServiceNames) }
    catch {
        Add-HuntError $Section 'SCM services and drivers' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    foreach ($name in $services) {
        if (Stop-HuntAtLimit $Section $Limit) { break }
        $Section.Candidates++
        Add-HuntResult $Section ([WinDefState.Hunt.DaclProbe]::QueryService($name)) $SampleLimit $IncludeEmpty
    }
}

function Get-HuntCallerContext {
    try {
        $native = [WinDefState.Hunt.HuntCallerContext]::Current()
        [pscustomobject]@{
            Sid = $native.Sid
            Account = $native.Account
            Integrity = $native.Integrity
            IntegrityRid = $native.IntegrityRid
            ElevationType = $native.ElevationType
            IsAdministrator = $native.IsAdministrator
            IsAppContainer = $native.IsAppContainer
            IsServiceLogon = $native.IsServiceLogon
            IsStandardMediumUser = $native.IsStandardMediumUser
            Error = $null
        }
    } catch {
        [pscustomobject]@{
            Sid = $null; Account = $null; Integrity = 'Unknown'; IntegrityRid = $null
            ElevationType = 'Unknown'; IsAdministrator = $null; IsAppContainer = $null
            IsServiceLogon = $null; IsStandardMediumUser = $false
            Error = $_.Exception.Message
        }
    }
}

function Invoke-HuntServiceControl {
    param($Section, [int]$Limit, [int]$SampleLimit, $Caller)
    if ($Caller.Error) {
        Add-HuntError $Section 'Current token' $Caller.Error -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    if (-not $Caller.IsStandardMediumUser) {
        $Section.Status = 'NotApplicable'
        $Section.Warnings.Add('Run this check from a standard-user Medium token. Elevated, filtered-admin, service, AppContainer, and other token contexts are not scored as low-privilege findings.')
        return
    }
    try { $services = @(Get-HuntServiceNames) }
    catch {
        Add-HuntError $Section 'SCM services and drivers' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    try { $scanner = [WinDefState.Hunt.HuntServiceRightScanner]::new() }
    catch {
        Add-HuntError $Section 'SCM connection' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    try {
        foreach ($name in $services) {
            if (Stop-HuntAtLimit $Section $Limit) { break }
            $Section.Candidates++
            try { $result = $scanner.Probe($name) }
            catch {
                Add-HuntError $Section $name $_.Exception.Message -SampleLimit $SampleLimit
                continue
            }
            $Section.Enumerated++
            $unknown = @($result.Rights | Where-Object State -eq 'Unknown')
            $allowed = @($result.Rights | Where-Object State -eq 'Allowed')
            $denied = @($result.Rights | Where-Object State -eq 'Denied')
            $Section.RightsAllowed += $allowed.Count
            $Section.RightsDenied += $denied.Count
            $Section.RightsUnknown += $unknown.Count
            if ($result.MetadataState -ne 'Available') { $Section.MetadataUnknown++ }
            if ($unknown.Count -gt 0 -or $result.MetadataState -ne 'Available') {
                $Section.Unknown++
                $Section.Status = 'Partial'
                if ($Section.ErrorSamples.Count -lt $SampleLimit) {
                    $Section.ErrorSamples.Add([pscustomobject]@{
                        Name = $name
                        ErrorCode = if ($unknown.Count) { $unknown[0].ErrorCode } else { $result.MetadataErrorCode }
                        Error = if ($unknown.Count) { 'At least one exact service right could not be tested.' } else { 'Service configuration metadata was unavailable.' }
                    })
                }
            } else {
                $Section.Inspected++
            }
            foreach ($right in $allowed) {
                $Section.Findings.Add([pscustomobject]@{
                    FindingType = 'ServiceControlRight'
                    ObjectType = 'ServiceControl'
                    Name = [string]$name
                    DaclState = $null
                    Classification = 'PotentialExposure'
                    AccessRight = [string]$right.Name
                    CallerSid = [string]$Caller.Sid
                    CallerIntegrity = [string]$Caller.Integrity
                    CallerElevationType = [string]$Caller.ElevationType
                    ServiceAccount = $result.StartName
                    BinaryPath = $result.BinaryPath
                    ServiceType = $result.ServiceType
                    StartType = $result.StartType
                    MetadataState = $result.MetadataState
                    Evidence = "OpenServiceW granted exactly $($right.Name) to the recorded Medium standard-user token; no service operation was attempted."
                })
            }
        }
    } finally {
        $scanner.Dispose()
    }
}

function Invoke-HuntServiceImageWrite {
    param($Section, [int]$Limit, [int]$SampleLimit, $Caller)
    if ($Caller.Error) {
        Add-HuntError $Section 'Current token' $Caller.Error -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    if (-not $Caller.IsStandardMediumUser) {
        $Section.Status = 'NotApplicable'
        $Section.Warnings.Add('Run this check from a standard-user Medium token. Elevated, filtered-admin, service, AppContainer, and other token contexts are not scored.')
        return
    }
    $Section.Warnings.Add('The file probe opens and closes exact FILE_WRITE_DATA handles without writing; file-system filters or services may observe an open. Only unambiguous local EXE images of auto/demand LocalSystem Win32 services are evaluated.')
    try { $services = @(Get-HuntServiceNames) }
    catch {
        Add-HuntError $Section 'SCM services and drivers' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    try { $scanner = [WinDefState.Hunt.HuntServiceRightScanner]::new() }
    catch {
        Add-HuntError $Section 'SCM connection' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    try {
        foreach ($name in $services) {
            if (Stop-HuntAtLimit $Section $Limit) { break }
            $Section.Candidates++
            try { $config = $scanner.ReadConfiguration($name) }
            catch {
                Add-HuntError $Section $name $_.Exception.Message -SampleLimit $SampleLimit
                $Section.RightsUnknown++
                $Section.MetadataUnknown++
                continue
            }
            $Section.Enumerated++
            if ($config.MetadataState -ne 'Available' -or
                $null -eq $config.ServiceType -or $null -eq $config.StartType) {
                Add-HuntError $Section $name 'Service configuration was unavailable.' `
                    -Code $config.MetadataErrorCode -SampleLimit $SampleLimit
                $Section.RightsUnknown++
                $Section.MetadataUnknown++
                continue
            }
            $win32Kind = [uint32]$config.ServiceType -band 0x30
            if ($win32Kind -notin @(0x10, 0x20) -or
                [uint32]$config.StartType -notin @(2, 3)) {
                $Section.OutOfScope++
                continue
            }
            if ([string]::IsNullOrWhiteSpace($config.StartName)) {
                Add-HuntError $Section $name 'Service account name was unavailable.' -SampleLimit $SampleLimit
                $Section.RightsUnknown++
                $Section.MetadataUnknown++
                continue
            }
            if ($config.StartName -ine 'LocalSystem') {
                $Section.OutOfScope++
                continue
            }
            $image = [WinDefState.Hunt.HuntServiceImagePath]::Resolve($config.BinaryPath)
            if ($image.State -ne 'Resolved') {
                Add-HuntError $Section $name $image.Reason -SampleLimit $SampleLimit
                $Section.RightsUnknown++
                continue
            }
            $right = [WinDefState.Hunt.HuntFileRightProbe]::ProbeWriteData($image.Path)
            if ($right.State -eq 'Unknown') {
                Add-HuntError $Section $name $right.Reason -Code $right.ErrorCode -SampleLimit $SampleLimit
                $Section.RightsUnknown++
                continue
            }
            try { $current = $scanner.ReadConfiguration($name) }
            catch {
                Add-HuntError $Section $name 'Service configuration could not be rechecked.' -SampleLimit $SampleLimit
                $Section.RightsUnknown++
                $Section.MetadataUnknown++
                continue
            }
            if ($current.MetadataState -ne 'Available' -or
                $current.BinaryPath -cne $config.BinaryPath -or
                $current.StartName -cne $config.StartName -or
                $current.ServiceType -ne $config.ServiceType -or
                $current.StartType -ne $config.StartType) {
                Add-HuntError $Section $name 'Service configuration changed during the image probe.' -SampleLimit $SampleLimit
                $Section.RightsUnknown++
                $Section.MetadataUnknown++
                continue
            }
            $Section.Inspected++
            if ($right.State -eq 'Allowed') {
                $Section.RightsAllowed++
                $Section.Findings.Add([pscustomobject]@{
                    FindingType = 'ServiceImageWrite'
                    ObjectType = 'ServiceImageWrite'
                    Name = [string]$name
                    DaclState = $null
                    Classification = 'PotentialExposure'
                    AccessRight = 'FILE_WRITE_DATA'
                    CallerSid = [string]$Caller.Sid
                    CallerIntegrity = [string]$Caller.Integrity
                    CallerElevationType = [string]$Caller.ElevationType
                    ServiceAccount = [string]$config.StartName
                    BinaryPath = [string]$config.BinaryPath
                    ExecutablePath = [string]$image.Path
                    ServiceType = $config.ServiceType
                    StartType = $config.StartType
                    Evidence = 'CreateFileW granted an exact FILE_WRITE_DATA handle to the configured EXE for the recorded Medium standard-user token; the handle was closed without writing or changing the service.'
                })
            } elseif ($right.State -eq 'Denied') {
                $Section.RightsDenied++
            } else {
                Add-HuntError $Section $name ('Unexpected image right state: ' + $right.State) -SampleLimit $SampleLimit
                $Section.Inspected--
                $Section.RightsUnknown++
            }
        }
    } finally {
        $scanner.Dispose()
    }
}

function Invoke-HuntShares {
    param($Section, [int]$Limit, [int]$SampleLimit, [bool]$IncludeEmpty)
    try { $shares = @([WinDefState.Hunt.DaclProbe]::QueryShares() | Sort-Object Name) }
    catch {
        Add-HuntError $Section 'Local SMB shares' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    foreach ($share in $shares) {
        if (Stop-HuntAtLimit $Section $Limit) { break }
        $Section.Candidates++
        Add-HuntResult $Section $share $SampleLimit $IncludeEmpty
    }
}

function Get-WinDefStateHuntReport {
    [CmdletBinding()]
    param(
        [string[]]$Categories = @('Pipe', 'Share', 'Service', 'ServiceControl', 'File', 'Registry'),
        [string[]]$FileRoots = @(), [string[]]$RegistryRoots = @(),
        [int]$DepthLimit = 2, [int]$ObjectLimit = 20000,
        [int]$ErrorSampleLimit = 30, [bool]$IncludeEmpty = $false,
        [string]$TaskInventoryPath = $null
    )
    Initialize-HuntNative
    if ('TaskObject' -in $Categories) {
        if (-not [WinDefState.Hunt.DaclProbe].GetMethod('ClassifySddl')) {
            throw 'An older Hunt native helper is loaded. Start a fresh PowerShell session for TaskObject.'
        }
        $taskObjectScript = Join-Path $PSScriptRoot 'WinDefState.Hunt.TaskObject.ps1'
        if (-not (Test-Path -LiteralPath $taskObjectScript -PathType Leaf)) {
            throw "The Hunt task-object helper is missing: $taskObjectScript"
        }
        . $taskObjectScript
    }
    if ('TaskActionInventory' -in $Categories -or 'TaskActionWrite' -in $Categories) {
        $taskScript = Join-Path $PSScriptRoot 'WinDefState.Hunt.TaskActions.ps1'
        if (-not (Test-Path -LiteralPath $taskScript -PathType Leaf)) {
            throw "The Hunt task-action helper is missing: $taskScript"
        }
        . $taskScript
        Initialize-HuntTaskNative
    }
    if ($FileRoots.Count -eq 0) { $FileRoots = @(Get-DefaultHuntFileRoots) }
    if ('File' -in $Categories) {
        foreach ($root in $FileRoots) {
            if ($root -notmatch '^[A-Za-z]:\\') {
                throw "File roots must be local drive paths, not UNC or relative paths: $root"
            }
            $drive = [IO.DriveInfo]::new($root.Substring(0, 3))
            if ($drive.DriveType -notin @([IO.DriveType]::Fixed, [IO.DriveType]::Removable, [IO.DriveType]::Ram)) {
                throw "File root drive is not local: $root"
            }
        }
    }
    if ($RegistryRoots.Count -eq 0) {
        $RegistryRoots = @('HKLM:\SOFTWARE', 'HKLM:\SYSTEM\CurrentControlSet\Services', 'HKCU:\SOFTWARE')
    }
    $started = (Get-Date).ToUniversalTime().ToString('o')
    $caller = Get-HuntCallerContext
    $sections = [Collections.Generic.List[object]]::new()
    foreach ($kind in @('Pipe', 'Share', 'Service', 'ServiceControl', 'ServiceImageWrite',
            'File', 'Registry', 'TaskObject', 'TaskActionInventory', 'TaskActionWrite')) {
        if ($kind -notin $Categories) { continue }
        $section = New-HuntSection $kind
        switch ($kind) {
            'Pipe' { Invoke-HuntPipes $section $ObjectLimit $ErrorSampleLimit $IncludeEmpty }
            'Share' { Invoke-HuntShares $section $ObjectLimit $ErrorSampleLimit $IncludeEmpty }
            'Service' { Invoke-HuntServices $section $ObjectLimit $ErrorSampleLimit $IncludeEmpty }
            'ServiceControl' { Invoke-HuntServiceControl $section $ObjectLimit $ErrorSampleLimit $caller }
            'ServiceImageWrite' { Invoke-HuntServiceImageWrite $section $ObjectLimit $ErrorSampleLimit $caller }
            'TaskObject' { Invoke-HuntTaskObjectInventory $section $ObjectLimit $ErrorSampleLimit $IncludeEmpty }
            'TaskActionInventory' { Invoke-HuntTaskActionInventory $section $ObjectLimit $ErrorSampleLimit $caller }
            'TaskActionWrite' { Invoke-HuntTaskActionWrite $section $ObjectLimit $ErrorSampleLimit $caller $TaskInventoryPath }
            'File' { Invoke-HuntFiles $section $FileRoots $DepthLimit $ObjectLimit $ErrorSampleLimit $IncludeEmpty }
            'Registry' { Invoke-HuntRegistry $section $RegistryRoots $DepthLimit $ObjectLimit $ErrorSampleLimit $IncludeEmpty }
        }
        $sections.Add([pscustomobject]@{
            Id = $section.Id; Status = $section.Status; Candidates = $section.Candidates
            Enumerated = $section.Enumerated; Inspected = $section.Inspected
            NullDacl = $section.NullDacl; AbsentDacl = $section.AbsentDacl
            EmptyDacl = $section.EmptyDacl; PopulatedDacl = $section.PopulatedDacl
            Unknown = $section.Unknown; EnumerationErrors = $section.EnumerationErrors
            SkippedReparsePoints = $section.SkippedReparsePoints
            LimitReached = $section.LimitReached
            RightsAllowed = $section.RightsAllowed
            RightsDenied = $section.RightsDenied
            RightsUnknown = $section.RightsUnknown
            MetadataUnknown = $section.MetadataUnknown
            OutOfScope = $section.OutOfScope
            TaskFoldersVisited = $section.TaskFoldersVisited
            TaskInventorySha256 = $section.TaskInventorySha256
            TaskObjects = @($section.TaskObjects.ToArray())
            TaskActions = @($section.TaskActions.ToArray())
            Findings = @($section.Findings.ToArray())
            ErrorSamples = @($section.ErrorSamples.ToArray())
            Warnings = @($section.Warnings.ToArray())
        })
    }
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    [pscustomobject]@{
        SchemaVersion = 3
        ReportType = 'WinDefState.Hunt'
        ComputerName = $env:COMPUTERNAME
        StartedAtUtc = $started
        CompletedAtUtc = (Get-Date).ToUniversalTime().ToString('o')
        Elevated = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
        Caller = $caller
        Scope = [pscustomobject]@{
            Categories = @($Categories)
            FileRoots = if ('File' -in $Categories) { @($FileRoots) } else { @() }
            RegistryRoots = if ('Registry' -in $Categories) { @($RegistryRoots) } else { @() }
            ServiceKinds = if ('Service' -in $Categories -or 'ServiceControl' -in $Categories) { @('Win32Service', 'DeviceDriver') } elseif ('ServiceImageWrite' -in $Categories) { @('Win32Service') } else { @() }
            ServiceControlRights = if ('ServiceControl' -in $Categories) { @('SERVICE_CHANGE_CONFIG', 'WRITE_DAC', 'WRITE_OWNER') } else { @() }
            ServiceImageWriteRights = if ('ServiceImageWrite' -in $Categories) { @('FILE_WRITE_DATA') } else { @() }
            TaskActionWriteRights = if ('TaskActionWrite' -in $Categories) { @('FILE_WRITE_DATA') } else { @() }
            TaskInventoryPath = if ('TaskActionWrite' -in $Categories) { $TaskInventoryPath } else { $null }
            MaxDepth = $DepthLimit
            MaxObjectsPerCategory = $ObjectLimit
            IncludesEmptyDaclObservations = $IncludeEmpty
        }
        Sections = @($sections.ToArray())
        Findings = @($sections.ToArray() | ForEach-Object {
            foreach ($finding in $_.Findings) { $finding }
        } | Sort-Object ObjectType, Name)
        Limitations = @(
            'Null and absent DACLs allow broad access at that object boundary; exploitation and effective access depend on surrounding controls and object semantics.'
            'An empty DACL contains zero ACEs and is not an unrestricted-access finding.'
            'The scan is local, sequential, and non-atomic. Objects can disappear or change between enumeration and inspection.'
            'Only selected file and registry roots and depths are scanned. Reparse points are skipped; inaccessible and capped objects are reported as incomplete coverage.'
            'Pipe DACL inspection opens a READ_CONTROL client handle and may be visible to the pipe server. Busy or inaccessible pipes remain Unknown.'
            'SCM enumeration can omit services hidden from the caller; Service Complete covers returned Win32 and device-driver names, not every possible service object.'
            'ServiceControl only scores exact OpenServiceW rights from a Medium standard-user token. A granted right is a potential exposure, not proof that a service can be changed, started, or exploited.'
            'ServiceControl uses separate exact-right handle opens. A service can change between probes; unavailable configuration or rights remain Unknown.'
            'ServiceImageWrite covers only unambiguous local EXE images configured for auto/demand LocalSystem Win32 services. It does not evaluate service DLLs, drivers, other accounts, disabled services, directory replacement, arguments, or ambiguous paths.'
            'ServiceImageWrite tests an exact FILE_WRITE_DATA open under the caller token and closes it without writing. Sharing violations, unresolved paths, reparse points, unavailable metadata, and changes between probes remain Unknown; a successful open is a potential exposure, not proof of code execution.'
            'TaskActionInventory enumerates returned local Scheduler tasks, hidden included, but caps, per-folder errors, and task DACLs can limit coverage. It records no action arguments.'
            'TaskObject reads caller-visible Scheduler folder and task DACLs and task definition principal fields. A non-SYSTEM caller can silently miss protected objects; returned RunLevel is not proof of runtime identity or privilege.'
            'TaskObject caps candidates and retained records, but Scheduler COM can materialize a whole folder collection or SDDL string before those limits. Malformed, unavailable, or over-limit descriptors remain Unknown. Effective rights are not measured.'
            'TaskActionInventory caps processed items and retained XML hashes; Scheduler COM may materialize a whole folder task collection or task XML before those limits apply.'
            'TaskActionWrite requires a protected SYSTEM-owned inventory and exact Medium-user FILE_WRITE_DATA open/close. Task registration and files can change between passes; recheck candidates before assigning impact.'
            'The scan does not enumerate every Windows securable object type, session, namespace, or remote endpoint.'
        )
    }
}

function Export-WinDefStateHuntReport {
    param([Parameter(Mandatory)]$Report, [Parameter(Mandatory)][string]$Path)
    $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $content = ConvertTo-Json -InputObject $Report -Depth 12
    $bytes = [Text.UTF8Encoding]::new($false).GetBytes($content + "`n")
    $stream = [IO.File]::Open($fullPath, [IO.FileMode]::CreateNew,
        [IO.FileAccess]::Write, [IO.FileShare]::None)
    try { $stream.Write($bytes, 0, $bytes.Length) }
    finally { $stream.Dispose() }
    $fullPath
}

if ($MyInvocation.InvocationName -ne '.') {
    $ErrorActionPreference = 'Stop'
    $huntParameters = @{
        Categories = $Category
        FileRoots = $FileRoot
        RegistryRoots = $RegistryRoot
        DepthLimit = $MaxDepth
        ObjectLimit = $MaxObjectsPerCategory
        ErrorSampleLimit = $MaxErrorSamples
        IncludeEmpty = [bool]$IncludeEmptyDacl
        TaskInventoryPath = $TaskInventoryPath
    }
    $report = Get-WinDefStateHuntReport @huntParameters
    if ($OutputPath) { $null = Export-WinDefStateHuntReport $report $OutputPath }
    $report
}
