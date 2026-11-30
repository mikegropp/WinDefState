# Task Scheduler views for Hunt. Loaded only when a task category is requested.
# Inventory uses read-only local COM; write checks open and close exact handles.

function Initialize-HuntTaskNative {
    if (-not ('WinDefState.Hunt.TaskActionFileProbe' -as [type])) {
        $nativePath = Join-Path $PSScriptRoot 'WinDefState.Hunt.TaskActions.Native.cs'
        if (-not (Test-Path -LiteralPath $nativePath -PathType Leaf)) {
            throw "The Hunt task-action native helper is missing: $nativePath"
        }
        Add-Type -Path $nativePath -ErrorAction Stop
    }
}

function Get-HuntTaskXmlHash {
    param([Parameter(Mandatory)][string]$Xml)
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [Text.Encoding]::UTF8.GetBytes($Xml)
        ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-', '').ToLowerInvariant()
    } finally { $sha.Dispose() }
}

function Resolve-HuntTaskPrincipalSid {
    param([string]$UserId)
    if ([string]::IsNullOrWhiteSpace($UserId)) { return $null }
    try {
        if ($UserId -match '^S-1-') {
            return ([Security.Principal.SecurityIdentifier]::new($UserId)).Value
        }
        $name = [Security.Principal.NTAccount]::new($UserId)
        return $name.Translate([Security.Principal.SecurityIdentifier]).Value
    } catch { return $null }
}

function Invoke-HuntTaskActionInventory {
    param($Section, [int]$Limit, [int]$SampleLimit, $Caller)
    if ($Caller.Error) {
        Add-HuntError $Section 'Current token' $Caller.Error -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    if ($Caller.Sid -ne 'S-1-5-18') {
        $Section.Status = 'NotApplicable'
        $Section.Warnings.Add('Run task inventory from LocalSystem. The protected cross-token handoff accepts only a SYSTEM inventory; a standard-user Scheduler view can omit protected tasks.')
        return
    }
    $Section.Warnings.Add('Task Scheduler enumeration includes hidden tasks and nested folders. Task/folder iteration and retained results are capped, but Scheduler COM can materialize a whole folder collection or task XML before those caps. No task is run or changed; only SHA-256 of registered XML is retained, without action arguments.')
    try {
        $scheduler = New-Object -ComObject 'Schedule.Service' -ErrorAction Stop
        $scheduler.Connect()
        $root = $scheduler.GetFolder('\')
    } catch {
        Add-HuntError $Section 'Local Task Scheduler' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    $stack = [Collections.Generic.Stack[object]]::new()
    $stack.Push($root)
    while ($stack.Count -gt 0) {
        if ($Section.TaskFoldersVisited -ge $Limit) {
            Set-HuntLimitReached $Section $Limit
            break
        }
        $folder = $stack.Pop()
        $Section.TaskFoldersVisited++
        $folderName = try { [string]$folder.Path } catch { '<unreadable folder>' }
        try {
            $tasks = $folder.GetTasks(1) # TASK_ENUM_HIDDEN
            for ($i = 1; $i -le [int]$tasks.Count; $i++) {
                if (Stop-HuntAtLimit $Section $Limit) { break }
                $Section.Candidates++
                $task = $null
                try {
                    $task = $tasks.Item($i)
                    $taskPath = [string]$task.Path
                    if ([string]::IsNullOrWhiteSpace($taskPath)) {
                        Add-HuntError $Section $folderName 'Registered task path was unavailable.' -SampleLimit $SampleLimit
                        continue
                    }
                    $enabled = [bool]$task.Enabled
                    $Section.Enumerated++
                    if (-not $enabled) {
                        $Section.OutOfScope++
                        $Section.Inspected++
                        continue
                    }
                    $definition = $task.Definition
                    $principal = $definition.Principal
                    $principalSid = Resolve-HuntTaskPrincipalSid ([string]$principal.UserId)
                    $logonType = [int]$principal.LogonType
                    if (-not $principalSid) {
                        Add-HuntError $Section $taskPath 'Task principal SID could not be resolved.' -SampleLimit $SampleLimit
                        continue
                    }
                    if ($principalSid -ne 'S-1-5-18' -or $logonType -ne 5) {
                        $Section.OutOfScope++
                        $Section.Inspected++
                        continue
                    }
                    $runLevel = [int]$principal.RunLevel
                    $actions = $definition.Actions
                    if ([int]$actions.Count -gt 64) {
                        Add-HuntError $Section $taskPath 'Task has more than 64 actions.' -SampleLimit $SampleLimit
                        continue
                    }
                    $triggerCount = [int]$definition.Triggers.Count
                    $xml = [string]$task.Xml
                    if ([string]::IsNullOrWhiteSpace($xml)) {
                        Add-HuntError $Section $taskPath 'Registered task XML was unavailable.' -SampleLimit $SampleLimit
                        continue
                    }
                    if ([Text.Encoding]::UTF8.GetByteCount($xml) -gt 1048576) {
                        Add-HuntError $Section $taskPath 'Task XML exceeds the 1 MiB UTF-8 hashing limit.' -SampleLimit $SampleLimit
                        continue
                    }
                    $xmlHash = Get-HuntTaskXmlHash $xml
                    $eligibleActions = [Collections.Generic.List[object]]::new()
                    for ($a = 1; $a -le [int]$actions.Count; $a++) {
                        $action = $actions.Item($a)
                        if ([int]$action.Type -ne 0) {
                            $Section.OutOfScope++
                            continue
                        }
                        $rawPath = [string]$action.Path
                        $resolved = [WinDefState.Hunt.TaskActionFileProbe]::Resolve($rawPath)
                        if ($resolved.State -ne 'Resolved') {
                            $Section.OutOfScope++
                            continue
                        }
                        $eligibleActions.Add([pscustomobject]@{
                            TaskPath = $taskPath
                            ActionIndex = $a
                            ExecutablePath = $resolved.Path
                            PrincipalSid = $principalSid
                            LogonType = $logonType
                            RunLevel = $runLevel
                            TriggerCount = $triggerCount
                            Enabled = $enabled
                            TaskXmlSha256 = $xmlHash
                            InventoryAtUtc = (Get-Date).ToUniversalTime().ToString('o')
                        })
                    }
                    if ($Section.TaskActions.Count + $eligibleActions.Count -gt $Limit) {
                        Set-HuntLimitReached $Section $Limit
                        break
                    }
                    foreach ($entry in $eligibleActions) { $Section.TaskActions.Add($entry) }
                    $Section.Inspected++
                } catch {
                    $name = if ($task) { try { [string]$task.Path } catch { $folderName } } else { $folderName }
                    Add-HuntError $Section $name $_.Exception.Message -SampleLimit $SampleLimit
                }
            }
        } catch {
            Add-HuntError $Section $folderName $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        }
        if ($Section.LimitReached) { break }
        try {
            $folders = $folder.GetFolders(0)
            for ($i = [int]$folders.Count; $i -ge 1; $i--) {
                if ($stack.Count + $Section.TaskFoldersVisited -ge $Limit) {
                    Set-HuntLimitReached $Section $Limit
                    break
                }
                $stack.Push($folders.Item($i))
            }
        } catch {
            Add-HuntError $Section $folderName $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        }
    }
}

function Get-HuntProtectedInventory {
    param([Parameter(Mandatory)][string]$Path)
    $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $protection = [WinDefState.Hunt.TaskActionFileProbe]::CheckProtectedInventory($fullPath)
    if ($protection.State -ne 'ProtectedAtProbe') {
        throw "Task inventory protection is unverified: $($protection.Reason) (Win32 $($protection.ErrorCode))."
    }
    $stream = [IO.File]::Open($fullPath, [IO.FileMode]::Open,
        [IO.FileAccess]::Read, [IO.FileShare]::Read)
    $memory = [IO.MemoryStream]::new()
    try {
        if ($stream.Length -gt 8388608) { throw 'Task inventory exceeds the 8 MiB input limit.' }
        $buffer = New-Object byte[] 65536
        while (($count = $stream.Read($buffer, 0, $buffer.Length)) -gt 0) {
            if ($memory.Length + $count -gt 8388608) {
                throw 'Task inventory exceeds the 8 MiB input limit.'
            }
            $memory.Write($buffer, 0, $count)
        }
        $bytes = $memory.ToArray()
    } finally {
        $memory.Dispose()
        $stream.Dispose()
    }
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hash = ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
    $after = [WinDefState.Hunt.TaskActionFileProbe]::CheckProtectedInventory($fullPath)
    if ($after.State -ne 'ProtectedAtProbe') {
        throw 'Task inventory protection changed during the read.'
    }
    $json = [Text.UTF8Encoding]::new($false, $true).GetString($bytes)
    [pscustomobject]@{ Path = $fullPath; Sha256 = $hash; Report = (ConvertFrom-Json -InputObject $json -ErrorAction Stop) }
}

function Invoke-HuntTaskActionWrite {
    param($Section, [int]$Limit, [int]$SampleLimit, $Caller, [string]$InventoryPath)
    if ($Caller.Error) {
        Add-HuntError $Section 'Current token' $Caller.Error -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    if (-not $Caller.IsStandardMediumUser) {
        $Section.Status = 'NotApplicable'
        $Section.Warnings.Add('Run this check from a genuine standard-user Medium token, not an elevated, filtered-admin, service, or AppContainer token.')
        return
    }
    if ([string]::IsNullOrWhiteSpace($InventoryPath)) {
        Add-HuntError $Section 'Task inventory' 'Provide -TaskInventoryPath to a SYSTEM-owned inventory JSON in a protected local directory.' -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    try { $inventory = Get-HuntProtectedInventory $InventoryPath }
    catch {
        Add-HuntError $Section $InventoryPath $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    $report = $inventory.Report
    $sections = @($report.Sections | Where-Object Id -eq 'TaskActionInventory')
    $allSections = @($report.Sections)
    $allCategories = @($report.Scope.Categories)
    if ($report.ReportType -ne 'WinDefState.Hunt' -or [string]$report.SchemaVersion -cne '3' -or
        $report.ComputerName -ine $env:COMPUTERNAME -or $report.Caller.Sid -ne 'S-1-5-18' -or
        $allCategories.Count -ne 1 -or $allCategories[0] -ne 'TaskActionInventory' -or
        $allSections.Count -ne 1 -or $sections.Count -ne 1 -or
        $sections[0].Status -notin @('Complete', 'Partial')) {
        Add-HuntError $Section $inventory.Path 'The protected JSON is not a same-host SYSTEM TaskActionInventory report.' -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
        return
    }
    $Section.TaskInventorySha256 = $inventory.Sha256
    if ($sections[0].Status -ne 'Complete') {
        $Section.Status = 'Partial'
        $Section.Warnings.Add('The privileged task inventory was incomplete; only its returned eligible actions are tested.')
    }
    $Section.Warnings.Add('The protected SYSTEM inventory and current task registration are non-atomic. Recheck any candidate task definition from a privileged token before assigning impact.')
    foreach ($entry in @($sections[0].TaskActions)) {
        if (Stop-HuntAtLimit $Section $Limit) { break }
        $Section.Candidates++
        $Section.Enumerated++
        try {
            $logonType = [int]$entry.LogonType
            $actionIndex = [int]$entry.ActionIndex
        } catch {
            Add-HuntError $Section ([string]$entry.TaskPath) 'Inventory action has invalid numeric fields.' -SampleLimit $SampleLimit
            $Section.RightsUnknown++
            continue
        }
        if ($entry.PrincipalSid -ne 'S-1-5-18' -or $logonType -ne 5 -or
            $entry.Enabled -isnot [bool] -or -not $entry.Enabled -or
            $actionIndex -lt 1 -or
            [string]::IsNullOrWhiteSpace($entry.TaskPath) -or
            [string]$entry.TaskPath -notmatch '^\\' -or
            [string]$entry.TaskXmlSha256 -notmatch '^[0-9a-f]{64}$') {
            Add-HuntError $Section ([string]$entry.TaskPath) 'Inventory action has invalid identity or configuration fields.' -SampleLimit $SampleLimit
            $Section.RightsUnknown++
            continue
        }
        try {
            $right = [WinDefState.Hunt.TaskActionFileProbe]::ProbeWriteData([string]$entry.ExecutablePath)
        } catch {
            Add-HuntError $Section ([string]$entry.TaskPath) $_.Exception.Message -SampleLimit $SampleLimit
            $Section.RightsUnknown++
            continue
        }
        if ($right.State -eq 'Unknown') {
            Add-HuntError $Section ([string]$entry.TaskPath) $right.Reason -Code $right.ErrorCode -SampleLimit $SampleLimit
            $Section.RightsUnknown++
            continue
        }
        $Section.Inspected++
        if ($right.State -eq 'Denied') {
            $Section.RightsDenied++
            continue
        }
        if ($right.State -ne 'Allowed') {
            $Section.Inspected--
            $Section.RightsUnknown++
            Add-HuntError $Section ([string]$entry.TaskPath) ('Unexpected action file right: ' + $right.State) -SampleLimit $SampleLimit
            continue
        }
        $Section.RightsAllowed++
        $Section.Findings.Add([pscustomobject]@{
            FindingType = 'SystemTaskActionFileWrite'
            ObjectType = 'TaskActionWrite'
            Name = [string]$entry.TaskPath
            ActionIndex = $actionIndex
            DaclState = $null
            Classification = 'PotentialExposure'
            AccessRight = 'FILE_WRITE_DATA'
            ExecutablePath = [string]$right.Path
            PrincipalSid = 'S-1-5-18'
            CallerSid = [string]$Caller.Sid
            CallerIntegrity = [string]$Caller.Integrity
            CallerElevationType = [string]$Caller.ElevationType
            TaskXmlSha256 = [string]$entry.TaskXmlSha256
            TaskInventorySha256 = [string]$inventory.Sha256
            InventoryAtUtc = [string]$entry.InventoryAtUtc
            ProbeAtUtc = (Get-Date).ToUniversalTime().ToString('o')
            Evidence = 'A genuine Medium standard-user token opened the file recorded by the protected earlier SYSTEM task inventory with exactly FILE_WRITE_DATA and closed it without writing. Current task registration was not rechecked in this Medium pass.'
        })
    }
    try {
        $after = Get-HuntProtectedInventory $InventoryPath
        if ($after.Sha256 -ne $inventory.Sha256) {
            throw 'Task inventory content changed during action probes.'
        }
    } catch {
        $rightsBeforeInvalidation = $Section.RightsAllowed + $Section.RightsDenied
        $Section.Findings.Clear()
        $Section.RightsUnknown += $rightsBeforeInvalidation
        $Section.RightsAllowed = 0
        $Section.RightsDenied = 0
        $Section.Inspected = 0
        Add-HuntError $Section $InventoryPath $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        $Section.Status = 'Unavailable'
    }
}
