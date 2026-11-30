# Read-only Task Scheduler folder and registered-task object DACL inventory.
# The returned view belongs to the caller; a non-SYSTEM token can miss tasks.

function Get-HuntTaskObjectDacl {
    param($Object, [Parameter(Mandatory)][string]$Path)
    try {
        $sddl = [string]$Object.GetSecurityDescriptor(4) # DACL_SECURITY_INFORMATION
        return [WinDefState.Hunt.DaclProbe]::ClassifySddl($Path, $sddl)
    } catch {
        return [pscustomobject]@{
            Name = $Path; State = 'Unknown'; AceCount = -1
            ErrorCode = $_.Exception.HResult
            Error = "Task Scheduler DACL read failed: $($_.Exception.Message)"
        }
    }
}

function Resolve-HuntTaskObjectSid {
    param([string]$Identity)
    if ([string]::IsNullOrWhiteSpace($Identity)) { return $null }
    try {
        if ($Identity -match '^S-1-') {
            return ([Security.Principal.SecurityIdentifier]::new($Identity)).Value
        }
        return ([Security.Principal.NTAccount]::new($Identity)).Translate(
            [Security.Principal.SecurityIdentifier]).Value
    } catch { return $null }
}

function Get-HuntTaskObjectPrincipal {
    param($Task)
    $result = [pscustomobject]@{
        State = 'Unknown'
        UserId = $null
        GroupId = $null
        Sid = $null
        SidResolution = 'Unknown'
        LogonType = $null
        RunLevel = $null
        Enabled = $null
        Error = $null
    }
    try {
        $result.Enabled = [bool]$Task.Enabled
        $principal = $Task.Definition.Principal
        if ($null -eq $principal) { throw 'Task definition principal was unavailable.' }
        $userId = [string]$principal.UserId
        $groupId = [string]$principal.GroupId
        if ($userId.Length -gt 4096 -or $groupId.Length -gt 4096) {
            throw 'Task principal identifier exceeds the 4096-character retention limit.'
        }
        $result.UserId = $userId
        $result.GroupId = $groupId
        $result.LogonType = [int]$principal.LogonType
        $result.RunLevel = [int]$principal.RunLevel
        $identity = if (-not [string]::IsNullOrWhiteSpace($result.UserId)) {
            $result.UserId
        } else { $result.GroupId }
        if ([string]::IsNullOrWhiteSpace($identity)) {
            $result.SidResolution = 'NotSpecified'
        } else {
            $result.Sid = Resolve-HuntTaskObjectSid $identity
            $result.SidResolution = if ($result.Sid) { 'Resolved' } else { 'Unresolved' }
        }
        $result.State = 'Returned'
    } catch {
        $result.Error = "Task principal metadata read failed: $($_.Exception.Message)"
    }
    return $result
}

function Add-HuntTaskObjectMetadataError {
    param($Section, [string]$Path, [string]$Message, [int]$SampleLimit)
    $Section.MetadataUnknown++
    $Section.Status = 'Partial'
    if ($Section.ErrorSamples.Count -lt $SampleLimit) {
        $Section.ErrorSamples.Add([pscustomobject]@{
            Name = $Path; ErrorCode = 0; Error = $Message
        })
    }
}

function Add-HuntTaskObject {
    param($Section, $Object, [string]$Path, [string]$Kind,
        [int]$SampleLimit, [bool]$IncludeEmpty)
    $dacl = Get-HuntTaskObjectDacl $Object $Path
    $priorFindings = $Section.Findings.Count
    Add-HuntResult $Section $dacl $SampleLimit $IncludeEmpty
    $principal = if ($Kind -eq 'Task') { Get-HuntTaskObjectPrincipal $Object } else { $null }
    if ($principal -and ($principal.State -eq 'Unknown' -or $principal.SidResolution -eq 'Unresolved')) {
        $reason = if ($principal.Error) { $principal.Error } else { 'Task principal SID could not be resolved.' }
        Add-HuntTaskObjectMetadataError $Section $Path $reason $SampleLimit
    }
    $record = [pscustomobject]@{
        ObjectKind = $Kind
        Path = $Path
        DaclState = [string]$dacl.State
        AceCount = [int]$dacl.AceCount
        PrincipalContextState = if ($principal) { $principal.State } else { 'NotApplicable' }
        DefinitionPrincipalUserId = if ($principal) { $principal.UserId } else { $null }
        DefinitionPrincipalGroupId = if ($principal) { $principal.GroupId } else { $null }
        DefinitionPrincipalSid = if ($principal) { $principal.Sid } else { $null }
        PrincipalSidResolution = if ($principal) { $principal.SidResolution } else { 'NotApplicable' }
        DefinitionLogonType = if ($principal) { $principal.LogonType } else { $null }
        DefinitionRunLevel = if ($principal) { $principal.RunLevel } else { $null }
        Enabled = if ($principal) { $principal.Enabled } else { $null }
        EffectiveRights = 'NotMeasured'
        ExecutionIdentity = 'NotVerified'
    }
    $Section.TaskObjects.Add($record)
    if ($Section.Findings.Count -gt $priorFindings) {
        $base = $Section.Findings[$priorFindings]
        $Section.Findings[$priorFindings] = [pscustomobject]@{
            FindingType = $base.FindingType
            ObjectType = $base.ObjectType
            Name = $base.Name
            DaclState = $base.DaclState
            Classification = $base.Classification
            AccessRight = $base.AccessRight
            Evidence = $base.Evidence
            SchedulerObjectKind = $Kind
            PrincipalContextState = $record.PrincipalContextState
            DefinitionPrincipalUserId = $record.DefinitionPrincipalUserId
            DefinitionPrincipalSid = $record.DefinitionPrincipalSid
            DefinitionLogonType = $record.DefinitionLogonType
            DefinitionRunLevel = $record.DefinitionRunLevel
        }
    }
}

function Invoke-HuntTaskObjectInventory {
    param($Section, [int]$Limit, [int]$SampleLimit, [bool]$IncludeEmpty,
        $RootFolder = $null)
    $Section.Warnings.Add('TaskObject covers the caller-visible local Scheduler tree, including returned hidden tasks and nested folders. A non-SYSTEM view may silently omit protected objects. Exact effective rights and execution identity are not measured.')
    $Section.Warnings.Add('Candidate and retained-record counts are capped, but Scheduler COM can materialize a whole task/folder collection or SDDL string before the cap applies. No task is run, registered, or changed.')
    if ($null -eq $RootFolder) {
        try {
            $scheduler = New-Object -ComObject 'Schedule.Service' -ErrorAction Stop
            $scheduler.Connect()
            $RootFolder = $scheduler.GetFolder('\')
        } catch {
            Add-HuntError $Section 'Local Task Scheduler' $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
            $Section.Status = 'Unavailable'
            return
        }
    }
    $stack = [Collections.Generic.Stack[object]]::new()
    $stack.Push($RootFolder)
    while ($stack.Count -gt 0) {
        if (Stop-HuntAtLimit $Section $Limit) { break }
        $folder = $stack.Pop()
        $Section.Candidates++
        $Section.TaskFoldersVisited++
        $folderPath = try { [string]$folder.Path } catch { $null }
        if ([string]::IsNullOrWhiteSpace($folderPath) -or $folderPath.Length -gt 4096) {
            $folderPath = "<unreadable folder $($Section.TaskFoldersVisited)>"
            Add-HuntTaskObjectMetadataError $Section $folderPath 'Folder path was unavailable or exceeded the 4096-character retention limit.' $SampleLimit
        }
        Add-HuntTaskObject $Section $folder $folderPath 'Folder' $SampleLimit $IncludeEmpty

        try {
            $tasks = $folder.GetTasks(1) # TASK_ENUM_HIDDEN
            $taskCount = [int]$tasks.Count
            for ($i = 1; $i -le $taskCount; $i++) {
                if (Stop-HuntAtLimit $Section $Limit) { break }
                $Section.Candidates++
                $task = $null
                try { $task = $tasks.Item($i) }
                catch {
                    $taskPath = "$folderPath<unreadable task $i>"
                    Add-HuntResult $Section ([pscustomobject]@{
                        Name = $taskPath; State = 'Unknown'; AceCount = -1
                        ErrorCode = $_.Exception.HResult; Error = $_.Exception.Message
                    }) $SampleLimit $IncludeEmpty
                    $Section.TaskObjects.Add([pscustomobject]@{
                        ObjectKind = 'Task'; Path = $taskPath; DaclState = 'Unknown'
                        AceCount = -1; PrincipalContextState = 'Unknown'
                        DefinitionPrincipalUserId = $null; DefinitionPrincipalGroupId = $null
                        DefinitionPrincipalSid = $null; PrincipalSidResolution = 'Unknown'
                        DefinitionLogonType = $null; DefinitionRunLevel = $null
                        Enabled = $null; EffectiveRights = 'NotMeasured'
                        ExecutionIdentity = 'NotVerified'
                    })
                    $Section.MetadataUnknown++
                    continue
                }
                $taskPath = try { [string]$task.Path } catch { $null }
                if ([string]::IsNullOrWhiteSpace($taskPath) -or $taskPath.Length -gt 4096) {
                    $taskPath = "$folderPath<unreadable task $i>"
                    Add-HuntTaskObjectMetadataError $Section $taskPath 'Task path was unavailable or exceeded the 4096-character retention limit.' $SampleLimit
                }
                Add-HuntTaskObject $Section $task $taskPath 'Task' $SampleLimit $IncludeEmpty
            }
        } catch {
            Add-HuntError $Section $folderPath $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        }
        if ($Section.LimitReached -and $Section.Candidates -ge $Limit) { break }
        try {
            $folders = $folder.GetFolders(0)
            for ($i = [int]$folders.Count; $i -ge 1; $i--) {
                if ($Section.Candidates + $stack.Count -ge $Limit) {
                    Set-HuntLimitReached $Section $Limit
                    break
                }
                try { $stack.Push($folders.Item($i)) }
                catch { Add-HuntError $Section $folderPath $_.Exception.Message -Enumeration -SampleLimit $SampleLimit }
            }
        } catch {
            Add-HuntError $Section $folderPath $_.Exception.Message -Enumeration -SampleLimit $SampleLimit
        }
    }
}
