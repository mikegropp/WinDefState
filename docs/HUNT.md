# WinDefState Hunt

`WinDefState.Hunt.ps1` is a separate, read-only local security exposure scan.
It produces a versioned JSON report of exact DACL states, selected current-user
service-control and service-image write rights, and coverage. It does
not change the environment baseline or the protection-state restore journal.
Keep `WinDefState.Hunt.Native.cs` beside the script; Windows PowerShell compiles
this source in memory with `Add-Type` when the scan starts.

Run in native 64-bit Windows PowerShell 5.1. Elevation improves DACL coverage,
but the service-control check needs a standard-user Medium token. Use separate
runs for those views. The report records access failures instead of treating
them as safe objects.

```powershell
.\WinDefState.Hunt.ps1 -OutputPath .\hunt.json
```

To focus on IPC objects:

```powershell
.\WinDefState.Hunt.ps1 -Category Pipe,Share,Service -OutputPath .\ipc-hunt.json
```

For service-control rights, run from a standard-user Medium session. An
elevated or UAC-filtered administrator token is not scored as a standard user.
The check only opens and closes service handles; it does not change services:

```powershell
.\WinDefState.Hunt.ps1 -Category ServiceControl -OutputPath .\service-rights.json
```

The image check is opt-in because it opens each scoped service image with
write-data intent, then closes the handle without writing. To check whether
that same standard-user token can open a configured
LocalSystem service executable with the exact `FILE_WRITE_DATA` right:

```powershell
.\WinDefState.Hunt.ps1 -Category ServiceImageWrite -OutputPath .\service-images.json
```

This check only opens and closes file handles. It does not write to a file,
start a service, or change service configuration. The report records the
configured image path, service name and account, caller token, exact right,
and coverage gaps. A successful handle open is a potential exposure that needs
an impact check.

To scan an application directory or registry subtree more deeply:

```powershell
.\WinDefState.Hunt.ps1 -Category File -FileRoot 'C:\ProgramData\Vendor' -MaxDepth 8 -MaxObjectsPerCategory 100000
.\WinDefState.Hunt.ps1 -Category Registry -RegistryRoot 'HKLM:\SOFTWARE\Vendor' -MaxDepth 8
```

The command emits the report object to the pipeline. `-OutputPath` also saves
UTF-8 JSON and refuses to overwrite an existing file. `-IncludeEmptyDacl` adds
empty-DACL observations to `Findings`; by default, only null and absent DACLs
appear there. `-MaxErrorSamples` caps example errors, while counters retain the
full number of failures. `-MaxObjectsPerCategory` and `-MaxDepth` bound the scan.
`ServiceControl` is part of the default category set; `ServiceImageWrite`
requires an explicit `-Category` selection. With another caller context, either
section is `NotApplicable` and records the reason. The Hunt report schema is
version 3.

For a concise console view:

```powershell
$hunt = .\WinDefState.Hunt.ps1
$hunt.Sections | Format-Table Id,Status,Candidates,Inspected,NullDacl,AbsentDacl,RightsAllowed,OutOfScope,Unknown
$hunt.Findings | Format-Table ObjectType,Name,DaclState,AccessRight -Wrap
```

## What it checks

| Category | Enumeration and descriptor read |
| --- | --- |
| Pipe | Current names from NPFS `NtQueryDirectoryFile`; one `READ_CONTROL` client open and `GetSecurityInfo` per name |
| Share | Local SMB shares in the level-502 scope from `NetShareEnum`, including each returned share security descriptor |
| Service | SCM Win32 services from `Get-Service` and device-driver services from `ServiceController.GetDevices()`, deduplicated by service name; `QueryServiceObjectSecurity` |
| ServiceControl | The same service/driver name families; exact `OpenServiceW` probes for `SERVICE_CHANGE_CONFIG`, `WRITE_DAC`, and `WRITE_OWNER`, plus `QueryServiceConfigW` metadata |
| ServiceImageWrite | Returned service/driver names, filtered to auto/demand LocalSystem Win32 services; `QueryServiceConfigW` image and account, then an exact `CreateFileW(FILE_WRITE_DATA)` open/close of an unambiguous local EXE path |
| File | Selected directories and files; `GetNamedSecurityInfo` |
| Registry | Selected local key subtrees; `RegOpenKeyEx` and `GetSecurityInfo` |

Default file roots are ProgramData, Public, Windows Temp, System32 Tasks, and
Program Files (including x86 where present). Default registry roots are
`HKLM:\SOFTWARE`, `HKLM:\SYSTEM\CurrentControlSet\Services`, and
`HKCU:\SOFTWARE`. The default depth is two levels below each root. Reparse
points are skipped to avoid following links into unrelated trees; the skipped
count is reported. A custom root replaces the defaults for its category.

`HKCU` means the current scan process's user hive. A SYSTEM run therefore scans
SYSTEM's hive, not the hives of signed-in users. To inspect another user's
already loaded hive, supply its SID under `HKU` as a custom registry root.

The report's `Scope.ServiceKinds` records the Win32-service and device-driver
families when either service category is selected.

## Interpreting the result

`Null` means the DACL-present flag is true and the DACL pointer is NULL.
`Absent` means the DACL-present flag is false. Both indicate unrestricted access
at that object boundary. `Empty` means an allocated DACL has zero ACEs and
normally denies access. `Populated` means at least one ACE exists; this scanner
does not decide whether those ACEs are weak. `Unknown` means the descriptor
could not be read or was not returned. These distinctions come from
[`GetSecurityDescriptorDacl`](https://learn.microsoft.com/en-us/windows/win32/api/securitybaseapi/nf-securitybaseapi-getsecuritydescriptordacl)
and Microsoft's [null versus empty DACL guidance](https://learn.microsoft.com/en-us/windows/win32/secauthz/null-dacls-and-empty-dacls).

Each section reports `Candidates` (all visited names, including failures and
skips), `Enumerated` (descriptor queries attempted), `Inspected` (known DACL
state), `Unknown`, enumeration errors, skipped reparse points, and whether the
candidate cap was reached. A section with
an access failure or cap is `Partial`; a failed top-level enumeration is
`Unavailable`. A null or absent DACL is a **potential exposure**, not proof of
privilege escalation. Confirm the owner process, service identity, callable
operations, and effective access before reporting impact.

`ServiceControl` records the caller SID, integrity, elevation type, and account
in the report's `Caller` field. It runs only for a Medium nonadministrator
token that is not UAC-filtered, in an AppContainer, or a service logon. A
successful exact `OpenServiceW` handle open produces a `ServiceControlRight`
potential-exposure finding. It includes the right and, when configuration is
readable, the service account, binary path, type, and start mode. `Denied` is
an expected negative result. Other native errors and unreadable configuration
remain `Unknown`; they do not prove safety. A grant does not prove the service
runs with higher privileges or can be started or changed in practice. The
service and token can change between probes.
For this section, `Enumerated` counts services tested and `Inspected` counts
services whose three rights and configuration were all determined.
`RightsAllowed`, `RightsDenied`, and `RightsUnknown` count individual exact
rights; `MetadataUnknown` counts missing configuration reads. `Unknown` counts
service names with at least one unavailable right or configuration result.
The exact service rights and configuration APIs are documented by Microsoft in
[Service Security and Access Rights](https://learn.microsoft.com/en-us/windows/win32/services/service-security-and-access-rights)
and [`QueryServiceConfigW`](https://learn.microsoft.com/en-us/windows/win32/api/winsvc/nf-winsvc-queryserviceconfigw).

`ServiceImageWrite` uses the same caller gate. It evaluates only configured
LocalSystem Win32 service images with auto or demand start and an unambiguous
absolute `.exe` path on a locally fixed volume. Quoted paths with arguments
and unquoted paths without spaces are accepted. Unquoted paths with spaces,
environment variables, network or device paths, other accounts, disabled
services, drivers, service
DLLs, and non-EXE actions are outside this exact file check. A local service
with an unresolved image path remains `Unknown`; unrelated service types and
accounts count as `OutOfScope`. An exact `FILE_WRITE_DATA` open that succeeds
produces a potential-exposure finding. An access denial is `Denied`; sharing
violations, non-fixed drives, a reparse point at the file or any ancestor,
missing files, and other errors are `Unknown`.
The service configuration is read again before a finding is emitted; changes
between reads remain `Unknown`. This scan does not establish that a service can
be started, that a binary replacement would execute, or that a security product
would permit a write. File opens may be visible to file-system filters. The
path is resolved in the caller's drive namespace, which can differ from the
service account's namespace; verify the target image before assigning impact.
An ancestor or file can change after the read-only checks, so path aliases and
time-of-check races can still affect the eventual service target.
The rights and service path semantics are documented by Microsoft in
[`CreateFileW`](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-createfilew),
[file access constants](https://learn.microsoft.com/en-us/windows/win32/fileio/file-access-rights-constants), and
[`QUERY_SERVICE_CONFIGW`](https://learn.microsoft.com/en-us/windows/win32/api/winsvc/ns-winsvc-query_service_configw).

The pipe check connects and immediately closes a client handle without sending
data. Servers may observe that connection. Only one available instance per
pipe name is inspected; other instances can have different descriptors. Busy
and inaccessible pipes remain `Unknown`. It does not scan remote pipe
endpoints. SCM enumeration can omit services hidden from the caller, so
`Service` and `ServiceControl` status `Complete` cover returned Win32 and driver names, not every
possible service object. The service descriptor API has an 8 KiB buffer limit; larger
descriptors remain `Unknown`. Share level 502 omits shares in other scopes.
Some built-in shares return a null *descriptor pointer* from `NetShareEnum`
and `NetShareGetInfo`; this means the API did not supply a descriptor and is
reported `Unknown`, not as a null DACL.
Registry scanning uses the native 64-bit process view and does not separately
inspect redirected 32-bit keys. The scan is sequential and non-atomic, so
transient objects may change or disappear. It also does not cover every
Windows object namespace, token, process, thread, desktop, window station, or
remote system. There is no single Windows API that enumerates all securable
objects and returns their DACLs.

The separate [environment inventory](INSPECTION.md) captures configuration
snapshots. Hunt findings use their own `WinDefState.Hunt` schema and are not
treated as CVEs or as restorable state. Atlas uses versioned collection and
explicit warnings; this scan follows that reporting pattern without using
Atlas as a dependency.
