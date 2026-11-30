$isWindowsHost = [Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT

Describe 'WinDefState Hunt DACL detection and scan bounds' -Skip:(-not $isWindowsHost) {
    BeforeAll {
        . (Join-Path (Split-Path -Parent $PSScriptRoot) 'WinDefState.Hunt.ps1')
        Initialize-HuntNative
        . (Join-Path (Split-Path -Parent $PSScriptRoot) 'WinDefState.Hunt.TaskObject.ps1')

        # These descriptors exist only in unmanaged test memory. No object ACL is changed.
        Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

public sealed class WinDefStateHuntTestDescriptor : IDisposable
{
    [DllImport("advapi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool InitializeSecurityDescriptor(IntPtr descriptor, uint revision);

    [DllImport("advapi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetSecurityDescriptorDacl(
        IntPtr descriptor, [MarshalAs(UnmanagedType.Bool)] bool present,
        IntPtr dacl, [MarshalAs(UnmanagedType.Bool)] bool defaulted);

    [DllImport("advapi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool InitializeAcl(IntPtr acl, uint length, uint revision);

    [DllImport("advapi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AddAccessAllowedAce(
        IntPtr acl, uint revision, uint accessMask, IntPtr sid);

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, EntryPoint = "ConvertStringSidToSidW", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool ConvertStringSidToSid(string sid, out IntPtr result);

    [DllImport("kernel32.dll")]
    private static extern IntPtr LocalFree(IntPtr memory);

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, EntryPoint = "SetNamedSecurityInfoW")]
    private static extern uint SetNamedSecurityInfo(
        string name, int objectType, uint securityInfo, IntPtr owner,
        IntPtr group, IntPtr dacl, IntPtr sacl);

    [StructLayout(LayoutKind.Sequential)]
    private struct SecurityAttributes
    {
        public uint Length;
        public IntPtr SecurityDescriptor;
        [MarshalAs(UnmanagedType.Bool)] public bool InheritHandle;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "CreateNamedPipeW", SetLastError = true)]
    private static extern SafeFileHandle CreateNamedPipe(
        string name, uint openMode, uint pipeMode, uint maxInstances,
        uint outBufferSize, uint inBufferSize, uint defaultTimeout,
        ref SecurityAttributes attributes);

    private IntPtr acl;
    private IntPtr sid;
    public IntPtr Descriptor { get; private set; }

    public static void SetFileNullDacl(string path)
    {
        // DACL_SECURITY_INFORMATION | PROTECTED_DACL_SECURITY_INFORMATION.
        uint code = SetNamedSecurityInfo(path, 1, 0x80000004u,
            IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
        if (code != 0) throw new Win32Exception(checked((int)code));
    }

    public static SafeFileHandle CreateNullDaclPipe(string path, IntPtr descriptor)
    {
        var attributes = new SecurityAttributes {
            Length = checked((uint)Marshal.SizeOf(typeof(SecurityAttributes))),
            SecurityDescriptor = descriptor,
            InheritHandle = false
        };
        SafeFileHandle handle = CreateNamedPipe(path, 3, 0, 1, 4096, 4096, 0,
            ref attributes);
        if (handle.IsInvalid) {
            int code = Marshal.GetLastWin32Error();
            handle.Dispose();
            throw new Win32Exception(code);
        }
        return handle;
    }

    public WinDefStateHuntTestDescriptor(string state)
    {
        try {
            Descriptor = Marshal.AllocHGlobal(64); // Larger than the absolute descriptor on x64.
            if (!InitializeSecurityDescriptor(Descriptor, 1)) Fail();
            if (state == "Absent") return;
            if (state == "Null") {
                if (!SetSecurityDescriptorDacl(Descriptor, true, IntPtr.Zero, false)) Fail();
                return;
            }
            if (state != "Empty" && state != "Populated")
                throw new ArgumentException("Unsupported fixture state: " + state);
            acl = Marshal.AllocHGlobal(128);
            if (!InitializeAcl(acl, 128, 2)) Fail();
            if (state == "Populated") {
                if (!ConvertStringSidToSid("S-1-1-0", out sid)) Fail();
                if (!AddAccessAllowedAce(acl, 2, 1, sid)) Fail();
            }
            if (!SetSecurityDescriptorDacl(Descriptor, true, acl, false)) Fail();
        } catch {
            Dispose();
            throw;
        }
    }

    private static void Fail()
    {
        throw new Win32Exception(Marshal.GetLastWin32Error());
    }

    public void Dispose()
    {
        if (sid != IntPtr.Zero) { LocalFree(sid); sid = IntPtr.Zero; }
        if (acl != IntPtr.Zero) { Marshal.FreeHGlobal(acl); acl = IntPtr.Zero; }
        if (Descriptor != IntPtr.Zero) {
            Marshal.FreeHGlobal(Descriptor);
            Descriptor = IntPtr.Zero;
        }
    }
}
'@ -ErrorAction Stop

        function New-HuntFakeCollection {
            param([object[]]$Items)
            $collection = [pscustomobject]@{ Count = @($Items).Count; Items = @($Items) }
            $collection | Add-Member -MemberType ScriptMethod -Name Item -Value {
                param($Index) $this.Items[$Index - 1]
            }
            return $collection
        }

        function New-HuntFakeTask {
            param([string]$Path, [string]$Sddl = 'D:(A;;GA;;;SY)',
                $Principal = $null)
            if ($null -eq $Principal) {
                $Principal = [pscustomobject]@{
                    UserId = 'S-1-5-18'; GroupId = ''; LogonType = 5; RunLevel = 1
                }
            }
            $task = [pscustomobject]@{
                Path = $Path; Sddl = $Sddl; Enabled = $true
                Definition = [pscustomobject]@{ Principal = $Principal }
            }
            $task | Add-Member -MemberType ScriptMethod -Name GetSecurityDescriptor -Value {
                param($SecurityInformation) $this.Sddl
            }
            return $task
        }

        function New-HuntFakeFolder {
            param([string]$Path, [object[]]$Tasks = @(),
                [object[]]$Folders = @(), [string]$Sddl = 'D:(A;;GA;;;SY)')
            $folder = [pscustomobject]@{
                Path = $Path; Sddl = $Sddl
                TaskCollection = (New-HuntFakeCollection $Tasks)
                FolderCollection = (New-HuntFakeCollection $Folders)
                LastTaskFlags = $null
            }
            $folder | Add-Member -MemberType ScriptMethod -Name GetSecurityDescriptor -Value {
                param($SecurityInformation) $this.Sddl
            }
            $folder | Add-Member -MemberType ScriptMethod -Name GetTasks -Value {
                param($Flags)
                $this.LastTaskFlags = $Flags
                $this.TaskCollection
            }
            $folder | Add-Member -MemberType ScriptMethod -Name GetFolders -Value {
                param($Flags) $this.FolderCollection
            }
            return $folder
        }
    }

    It 'distinguishes absent, null, empty, and populated DACLs using Win32 descriptors' {
        $binding = [Reflection.BindingFlags]::NonPublic -bor [Reflection.BindingFlags]::Static
        $classify = [WinDefState.Hunt.DaclProbe].GetMethod('Classify', $binding)
        $classify | Should -Not -BeNullOrEmpty

        foreach ($state in @('Absent', 'Null', 'Empty', 'Populated')) {
            $fixture = [WinDefStateHuntTestDescriptor]::new($state)
            try {
                $result = $classify.Invoke($null, @('fixture', $fixture.Descriptor))
                $result.State | Should -Be $state
                if ($state -eq 'Empty') { $result.AceCount | Should -Be 0 }
                if ($state -eq 'Populated') { $result.AceCount | Should -Be 1 }
            } finally {
                $fixture.Dispose()
            }
        }
    }

    It 'classifies Scheduler SDDL as absent, null, empty, populated, or unknown' -Tag TaskObject {
        foreach ($case in @(
            @{ Sddl = 'O:SY'; State = 'Absent' },
            @{ Sddl = 'D:NO_ACCESS_CONTROL'; State = 'Null' },
            @{ Sddl = 'D:'; State = 'Empty' },
            @{ Sddl = 'D:(A;;GA;;;WD)'; State = 'Populated' },
            @{ Sddl = 'not-sddl'; State = 'Unknown' },
            @{ Sddl = ''; State = 'Unknown' }
        )) {
            $result = [WinDefState.Hunt.DaclProbe]::ClassifySddl('fixture', $case.Sddl)
            $result.State | Should -Be $case.State
        }
        $large = [WinDefState.Hunt.DaclProbe]::ClassifySddl('fixture', ('x' * 1048577))
        $large.State | Should -Be 'Unknown'
        $large.Error | Should -Match 'limit'
    }

    It 'visits returned hidden tasks and nested folders without reading task actions' -Tag TaskObject {
        $nestedTask = New-HuntFakeTask '\Nested\Child' 'D:'
        $nested = New-HuntFakeFolder '\Nested' @($nestedTask)
        $rootTask = New-HuntFakeTask '\Hidden' 'D:NO_ACCESS_CONTROL'
        $root = New-HuntFakeFolder '\' @($rootTask) @($nested)
        $section = New-HuntSection TaskObject
        Invoke-HuntTaskObjectInventory $section 10 5 $false $root

        $section.Status | Should -Be 'Complete'
        $section.Candidates | Should -Be 4
        $section.Enumerated | Should -Be 4
        $section.TaskFoldersVisited | Should -Be 2
        $section.TaskObjects.Count | Should -Be 4
        $section.NullDacl | Should -Be 1
        $section.EmptyDacl | Should -Be 1
        $root.LastTaskFlags | Should -Be 1
        $nested.LastTaskFlags | Should -Be 1
        $task = @($section.TaskObjects | Where-Object Path -eq '\Hidden')[0]
        $task.DefinitionPrincipalSid | Should -Be 'S-1-5-18'
        $task.DefinitionRunLevel | Should -Be 1
        $task.EffectiveRights | Should -Be 'NotMeasured'
        $task.ExecutionIdentity | Should -Be 'NotVerified'
        $task.PSObject.Properties.Name | Should -Not -Contain 'Actions'
        $task.PSObject.Properties.Name | Should -Not -Contain 'Xml'
    }

    It 'caps Scheduler folder and task records and keeps metadata failure distinct from DACL failure' -Tag TaskObject {
        $badPrincipal = New-HuntFakeTask '\BadPrincipal' 'D:(A;;GA;;;SY)'
        $badPrincipal.Definition = $null
        $badSddl = New-HuntFakeTask '\BadSddl' 'not-sddl'
        $root = New-HuntFakeFolder '\' @($badPrincipal, $badSddl)
        $section = New-HuntSection TaskObject
        Invoke-HuntTaskObjectInventory $section 3 5 $false $root

        $section.Candidates | Should -Be 3
        $section.TaskObjects.Count | Should -Be 3
        $section.MetadataUnknown | Should -Be 1
        $section.Unknown | Should -Be 1
        $section.LimitReached | Should -BeFalse

        $more = New-HuntFakeTask '\Extra'
        $bounded = New-HuntFakeFolder '\' @($badPrincipal, $badSddl, $more)
        $limited = New-HuntSection TaskObject
        Invoke-HuntTaskObjectInventory $limited 2 5 $false $bounded
        $limited.Candidates | Should -Be 2
        $limited.TaskObjects.Count | Should -Be 2
        $limited.LimitReached | Should -BeTrue
        $limited.Status | Should -Be 'Partial'

        $children = @(
            (New-HuntFakeFolder '\One'),
            (New-HuntFakeFolder '\Two'),
            (New-HuntFakeFolder '\Three')
        )
        $wide = New-HuntFakeFolder '\' @() $children
        $frontier = New-HuntSection TaskObject
        Invoke-HuntTaskObjectInventory $frontier 3 5 $false $wide
        $frontier.Candidates | Should -Be 3
        $frontier.TaskObjects.Count | Should -Be 3
        $frontier.TaskFoldersVisited | Should -Be 3
        $frontier.LimitReached | Should -BeTrue
    }

    It 'reports a disposable file with a real null DACL as a potential exposure' {
        $root = Join-Path $TestDrive 'hunt-null-file'
        $null = [IO.Directory]::CreateDirectory($root)
        $path = Join-Path $root 'null-dacl.txt'
        [IO.File]::WriteAllText($path, 'fixture')
        [WinDefStateHuntTestDescriptor]::SetFileNullDacl($path)

        $report = Get-WinDefStateHuntReport -Categories @('File') -FileRoots @($root) `
            -DepthLimit 1 -ObjectLimit 10 -ErrorSampleLimit 5

        $section = @($report.Sections | Where-Object Id -eq 'File')[0]
        $section.NullDacl | Should -Be 1
        $section.Unknown | Should -Be 0
        $finding = @($report.Findings | Where-Object Name -eq $path)[0]
        $finding.DaclState | Should -Be 'Null'
        $finding.Classification | Should -Be 'PotentialExposure'
    }

    It 'finds a disposable null-DACL named pipe through the live NPFS scan' {
        $pipePath = '\\.\pipe\WDSHuntNull-' + [Guid]::NewGuid().ToString('N')
        $fixture = [WinDefStateHuntTestDescriptor]::new('Null')
        try {
            $pipe = [WinDefStateHuntTestDescriptor]::CreateNullDaclPipe(
                $pipePath, $fixture.Descriptor)
            try {
                $report = Get-WinDefStateHuntReport -Categories @('Pipe') `
                    -ObjectLimit 1000 -ErrorSampleLimit 5
                $finding = @($report.Findings | Where-Object Name -eq $pipePath)[0]
                $finding.DaclState | Should -Be 'Null'
                $finding.Classification | Should -Be 'PotentialExposure'
            } finally {
                $pipe.Dispose()
            }
        } finally {
            $fixture.Dispose()
        }
    }

    It 'traverses a registry hive root without prefixing child names with a separator' {
        $section = New-HuntSection Registry
        Invoke-HuntRegistry -Section $section -Roots @('HKCU:\') -DepthLimit 1 `
            -Limit 4 -SampleLimit 5 -IncludeEmpty $false

        $section.Candidates | Should -Be 4
        $section.Inspected | Should -BeGreaterThan 1
        @($section.ErrorSamples | Where-Object { $_.Name -match '^HKCU\\\\' }).Count | Should -Be 0
    }

    It 'includes device-driver service objects in the SCM scan' {
        $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($service in @(Get-Service)) { $null = $names.Add($service.ServiceName) }
        $devices = @([System.ServiceProcess.ServiceController]::GetDevices())
        $devices.Count | Should -BeGreaterThan 0
        foreach ($device in $devices) { $null = $names.Add($device.ServiceName) }

        $section = New-HuntSection Service
        Invoke-HuntServices -Section $section -Limit 10000 -SampleLimit 5 -IncludeEmpty $false

        $section.Status | Should -Not -Be 'Unavailable'
        $section.Candidates | Should -Be $names.Count
        $section.Enumerated | Should -Be $names.Count
    }

    It 'reads a real service configuration and tests exact handle rights without changing the service' {
        $caller = [WinDefState.Hunt.HuntCallerContext]::Current()
        $caller.Sid | Should -Be ([Security.Principal.WindowsIdentity]::GetCurrent().User.Value)
        $caller.IntegrityRid | Should -BeGreaterThan 0
        $caller.ElevationType | Should -BeIn @('Default', 'Full', 'Limited')

        $scanner = [WinDefState.Hunt.HuntServiceRightScanner]::new()
        try { $probe = $scanner.Probe('EventLog') }
        finally { $scanner.Dispose() }
        $probe.Name | Should -Be 'EventLog'
        @($probe.Rights).Count | Should -Be 3
        (@($probe.Rights | ForEach-Object Name) -join ',') | Should -Be 'SERVICE_CHANGE_CONFIG,WRITE_DAC,WRITE_OWNER'
        @($probe.Rights | Where-Object { $_.State -notin @('Allowed', 'Denied') }).Count | Should -Be 0
        $probe.MetadataState | Should -Be 'Available'
        $probe.BinaryPath | Should -Not -BeNullOrEmpty
    }

    It 'keeps a disappearing service unknown instead of treating it as denied' {
        $name = 'WDSHuntMissing-' + [Guid]::NewGuid().ToString('N')
        $scanner = [WinDefState.Hunt.HuntServiceRightScanner]::new()
        try { $probe = $scanner.Probe($name) }
        finally { $scanner.Dispose() }

        @($probe.Rights | Where-Object State -ne 'Unknown').Count | Should -Be 0
        @($probe.Rights | Where-Object ErrorCode -ne 1060).Count | Should -Be 0
        $probe.MetadataState | Should -Be 'Unknown'
        $probe.MetadataErrorCode | Should -Be 1060
    }

    It 'resolves exact local EXE images and rejects ambiguous service paths' {
        foreach ($raw in @(
            'C:\Vendor\service.exe',
            'C:\Vendor\service.exe -run',
            '"C:\Program Files\Vendor\service.exe" -run')) {
            $image = [WinDefState.Hunt.HuntServiceImagePath]::Resolve($raw)
            $image.State | Should -Be 'Resolved'
            $image.Path | Should -Match '^[A-Za-z]:\\'
            $image.Path | Should -Match '\.exe$'
        }
        foreach ($raw in @(
            'C:\Program Files\Vendor\service.exe -run',
            '%SystemRoot%\System32\service.exe',
            '\\server\share\service.exe',
            'C:\Vendor\..\service.exe',
            'C:\Vendor\service.sys',
            'C:\Vendor\service.exe:stream')) {
            $image = [WinDefState.Hunt.HuntServiceImagePath]::Resolve($raw)
            $image.State | Should -Be 'Unknown'
            $image.Path | Should -BeNullOrEmpty
        }
    }

    It 'tests exact write-data handle access without changing the image file' {
        $path = Join-Path $TestDrive 'service-image.exe'
        [IO.File]::WriteAllBytes($path, [byte[]](1, 2, 3, 4, 5))
        $before = (Get-FileHash -Algorithm SHA256 -LiteralPath $path).Hash

        $right = [WinDefState.Hunt.HuntFileRightProbe]::ProbeWriteData($path)

        $right.Name | Should -Be 'FILE_WRITE_DATA'
        $right.State | Should -Be 'Allowed'
        (Get-FileHash -Algorithm SHA256 -LiteralPath $path).Hash | Should -Be $before
        [WinDefState.Hunt.HuntFileRightProbe]::ProbeWriteData($TestDrive).State |
            Should -Be 'Unknown'
    }

    It 'reads service configuration without requesting service-control write rights' {
        $scanner = [WinDefState.Hunt.HuntServiceRightScanner]::new()
        try { $config = $scanner.ReadConfiguration('EventLog') }
        finally { $scanner.Dispose() }
        $config.MetadataState | Should -Be 'Available'
        @($config.Rights).Count | Should -Be 0
        $config.BinaryPath | Should -Not -BeNullOrEmpty
    }

    It 'marks the service-right scan not applicable for a nonstandard caller token' {
        $caller = Get-HuntCallerContext
        $section = New-HuntSection ServiceControl
        Invoke-HuntServiceControl -Section $section -Limit 2 -SampleLimit 5 -Caller $caller

        if ($caller.IsStandardMediumUser) {
            $section.Candidates | Should -Be 2
            $section.Enumerated | Should -Be 2
        } else {
            $section.Status | Should -Be 'NotApplicable'
            $section.Candidates | Should -Be 0
            $section.Findings.Count | Should -Be 0
        }
    }

    It 'keeps service-image write checks out of nonstandard caller contexts' {
        $caller = Get-HuntCallerContext
        $section = New-HuntSection ServiceImageWrite
        Invoke-HuntServiceImageWrite -Section $section -Limit 2 -SampleLimit 5 -Caller $caller

        if ($caller.IsStandardMediumUser) {
            $section.Candidates | Should -Be 2
            $section.Enumerated | Should -Be 2
        } else {
            $section.Status | Should -Be 'NotApplicable'
            $section.Candidates | Should -Be 0
            $section.Findings.Count | Should -Be 0
        }
    }

    It 'keeps service-image write access opt-in at both entry points' {
        $scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'WinDefState.Hunt.ps1'
        $tokens = $null
        $parseErrors = $null
        $scriptAst = [Management.Automation.Language.Parser]::ParseFile(
            $scriptPath, [ref]$tokens, [ref]$parseErrors)
        @($parseErrors).Count | Should -Be 0
        $entryDefault = @($scriptAst.ParamBlock.Parameters | Where-Object {
            $_.Name.VariablePath.UserPath -eq 'Category'
        })[0].DefaultValue.SafeGetValue()
        $functionAst = @($scriptAst.FindAll({ param($node)
            $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
            $node.Name -eq 'Get-WinDefStateHuntReport'
        }, $true))[0]
        $functionDefault = @($functionAst.Body.ParamBlock.Parameters | Where-Object {
            $_.Name.VariablePath.UserPath -eq 'Categories'
        })[0].DefaultValue.SafeGetValue()
        @($entryDefault) | Should -Not -Contain 'ServiceImageWrite'
        @($functionDefault) | Should -Not -Contain 'ServiceImageWrite'
        $scriptAst.Extent.Text | Should -Match "'ServiceImageWrite' \{ Invoke-HuntServiceImageWrite"
    }

    It 'stops file traversal at the candidate cap and reports partial coverage' {
        $root = Join-Path $TestDrive 'hunt-budget'
        $null = [IO.Directory]::CreateDirectory($root)
        foreach ($number in 1..5) {
            [IO.File]::WriteAllText((Join-Path $root ("item$number.txt")), 'test')
        }
        $section = New-HuntSection File
        Invoke-HuntFiles -Section $section -Roots @($root) -DepthLimit 1 `
            -Limit 3 -SampleLimit 5 -IncludeEmpty $false

        ($section.Candidates -le 3) | Should -BeTrue
        ($section.Enumerated -le $section.Candidates) | Should -BeTrue
        $section.LimitReached | Should -BeTrue
        $section.Status | Should -Be 'Partial'
    }

    It 'does not claim truncation for an empty directory at the exact cap' {
        $root = Join-Path $TestDrive 'hunt-empty'
        $null = [IO.Directory]::CreateDirectory($root)
        $section = New-HuntSection File
        Invoke-HuntFiles -Section $section -Roots @($root) -DepthLimit 1 `
            -Limit 1 -SampleLimit 5 -IncludeEmpty $false

        $section.Candidates | Should -Be 1
        $section.LimitReached | Should -BeFalse
        $section.Status | Should -Be 'Complete'
    }

    It 'rejects ambiguous task Exec paths before any file-handle probe' {
        $report = Get-WinDefStateHuntReport -Categories @('TaskActionInventory') -ObjectLimit 1
        $report.SchemaVersion | Should -Be 3
        [WinDefState.Hunt.TaskActionFileProbe]::Resolve('C:\Program Files\Tool\runner.exe').State | Should -Be 'Resolved'
        [WinDefState.Hunt.TaskActionFileProbe]::Resolve('C:\Program Files\Tool\runner.com').State | Should -Be 'Resolved'
        foreach ($path in @(
            'runner.exe',
            'C:\Program Files\Tool\..\runner.exe',
            '%ProgramFiles%\Tool\runner.exe',
            'C:\Tool\runner.exe:stream',
            '"C:\Tool\runner.exe"',
            '\\server\share\runner.exe'
        )) {
            [WinDefState.Hunt.TaskActionFileProbe]::Resolve($path).State | Should -Be 'Unknown'
        }
    }

    It 'does not trust an inventory writable by the current caller' {
        $null = Get-WinDefStateHuntReport -Categories @('TaskActionInventory') -ObjectLimit 1
        $path = Join-Path $TestDrive 'untrusted-task-inventory.json'
        [IO.File]::WriteAllText($path, '{}')
        $result = [WinDefState.Hunt.TaskActionFileProbe]::CheckProtectedInventory($path)
        $result.State | Should -Be 'Unknown'
    }

    It 'fails closed when a task-write scan has no protected inventory' {
        $caller = Get-HuntCallerContext
        $report = Get-WinDefStateHuntReport -Categories @('TaskActionWrite') -ObjectLimit 2
        $section = @($report.Sections | Where-Object Id -eq 'TaskActionWrite')[0]
        $section.Findings.Count | Should -Be 0
        if ($caller.IsStandardMediumUser) {
            $section.Status | Should -Be 'Unavailable'
        } else {
            $section.Status | Should -Be 'NotApplicable'
        }
    }

    It 'uses recursive Scheduler COM enumeration with bounded returned task data' {
        $caller = Get-HuntCallerContext
        $report = Get-WinDefStateHuntReport -Categories @('TaskActionInventory') -ObjectLimit 100
        $section = @($report.Sections | Where-Object Id -eq 'TaskActionInventory')[0]
        if ($caller.Sid -eq 'S-1-5-18') {
            $section.Status | Should -Not -Be 'Unavailable'
            $section.TaskFoldersVisited | Should -BeGreaterThan 0
            ($section.Candidates -le 100) | Should -BeTrue
            foreach ($action in @($section.TaskActions)) {
                $action.PrincipalSid | Should -Be 'S-1-5-18'
                $action.ActionIndex | Should -BeGreaterThan 0
                $action.TaskXmlSha256 | Should -Match '^[0-9a-f]{64}$'
                $action.PSObject.Properties.Name | Should -Not -Contain 'Arguments'
            }
        } else {
            $section.Status | Should -Be 'NotApplicable'
            $section.TaskActions.Count | Should -Be 0
        }
    }
}
