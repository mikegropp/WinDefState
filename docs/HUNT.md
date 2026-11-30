# WinDefState Hunt

`WinDefState.Hunt.ps1` is a separate, read-only local security exposure scan.
It produces a versioned JSON report of exact DACL states and coverage. It does
not change the environment baseline or the protection-state restore journal.
Keep `WinDefState.Hunt.Native.cs` beside the script; Windows PowerShell compiles
this source in memory with `Add-Type` when the scan starts.

Run in native 64-bit Windows PowerShell 5.1. Elevation improves coverage, but the
report records access failures instead of treating them as safe objects.

```powershell
.\WinDefState.Hunt.ps1 -OutputPath .\hunt.json
```

To focus on IPC objects:

```powershell
.\WinDefState.Hunt.ps1 -Category Pipe,Share,Service -OutputPath .\ipc-hunt.json
```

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

For a concise console view:

```powershell
$hunt = .\WinDefState.Hunt.ps1
$hunt.Sections | Format-Table Id,Status,Candidates,Inspected,NullDacl,AbsentDacl,Unknown
$hunt.Findings | Format-Table ObjectType,Name,DaclState -Wrap
```

## What it checks

| Category | Enumeration and descriptor read |
| --- | --- |
| Pipe | Current names from NPFS `NtQueryDirectoryFile`; one `READ_CONTROL` client open and `GetSecurityInfo` per name |
| Share | Local SMB shares in the level-502 scope from `NetShareEnum`, including each returned share security descriptor |
| Service | SCM Win32 services from `Get-Service` and device-driver services from `ServiceController.GetDevices()`, deduplicated by service name; `QueryServiceObjectSecurity` |
| File | Selected directories and files; `GetNamedSecurityInfo` |
| Registry | Selected local key subtrees; `RegOpenKeyEx` and `GetSecurityInfo` |

Default file roots are ProgramData, Public, Windows Temp, System32 Tasks, and
Program Files (including x86 where present). Default registry roots are
`HKLM:\SOFTWARE`, `HKLM:\SYSTEM\CurrentControlSet\Services`, and
`HKCU:\SOFTWARE`. The default depth is two levels below each root. Reparse
points are skipped to avoid following links into unrelated trees; the skipped
count is reported. A custom root replaces the defaults for its category.
The report's `Scope.ServiceKinds` records the Win32-service and device-driver
families when the Service category is selected.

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

The pipe check connects and immediately closes a client handle without sending
data. Servers may observe that connection. Only one available instance per
pipe name is inspected; other instances can have different descriptors. Busy
and inaccessible pipes remain `Unknown`. It does not scan remote pipe
endpoints. SCM enumeration can omit services hidden from the caller, so
`Service` status `Complete` covers returned Win32 and driver names, not every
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
