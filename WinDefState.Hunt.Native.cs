// WinDefState.Hunt native descriptor reads and exact service handle probes. No setter APIs are imported.
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace WinDefState.Hunt
{
    public sealed class DaclResult
    {
        public string Name { get; set; }
        public string State { get; set; }
        public int AceCount { get; set; }
        public int ErrorCode { get; set; }
        public string Error { get; set; }

        public static DaclResult Failure(string name, int code)
        {
            return new DaclResult {
                Name = name, State = "Unknown", AceCount = -1,
                ErrorCode = code, Error = new Win32Exception(code).Message
            };
        }
    }

    public static class DaclProbe
    {
        private const uint DACL_SECURITY_INFORMATION = 0x00000004;
        private const int SE_FILE_OBJECT = 1;
        private const int SE_REGISTRY_KEY = 4;
        private const uint READ_CONTROL = 0x00020000;
        private const uint SC_MANAGER_CONNECT = 0x0001;
        private const uint FILE_SHARE_READ = 0x0001;
        private const uint FILE_SHARE_WRITE = 0x0002;
        private const uint FILE_SHARE_DELETE = 0x0004;
        private const uint OPEN_EXISTING = 3;
        private const int ERROR_INSUFFICIENT_BUFFER = 122;
        private const int ERROR_MORE_DATA = 234;
        private const int ERROR_NO_MORE_ITEMS = 259;
        private const int ERROR_INVALID_PARAMETER = 87;
        private const int MAX_SDDL_LENGTH = 1048576;
        private const uint MAX_PREFERRED_LENGTH = 0xffffffff;

        [StructLayout(LayoutKind.Sequential)]
        private struct AclSizeInformation
        {
            public uint AceCount;
            public uint AclBytesInUse;
            public uint AclBytesFree;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct UnicodeString
        {
            public ushort Length;
            public ushort MaximumLength;
            public IntPtr Buffer;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ObjectAttributes
        {
            public uint Length;
            public IntPtr RootDirectory;
            public IntPtr ObjectName;
            public uint Attributes;
            public IntPtr SecurityDescriptor;
            public IntPtr SecurityQualityOfService;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct IoStatusBlock
        {
            public IntPtr Status;
            public IntPtr Information;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ShareInfo502
        {
            public IntPtr Name;
            public uint Type;
            public IntPtr Remark;
            public uint Permissions;
            public uint MaxUses;
            public uint CurrentUses;
            public IntPtr Path;
            public IntPtr Password;
            public uint Reserved;
            public IntPtr SecurityDescriptor;
        }

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, EntryPoint = "GetNamedSecurityInfoW")]
        private static extern uint GetNamedSecurityInfo(
            string name, int objectType, uint securityInfo, out IntPtr owner,
            out IntPtr group, out IntPtr dacl, out IntPtr sacl, out IntPtr descriptor);

        [DllImport("advapi32.dll")]
        private static extern uint GetSecurityInfo(
            SafeFileHandle handle, int objectType, uint securityInfo, out IntPtr owner,
            out IntPtr group, out IntPtr dacl, out IntPtr sacl, out IntPtr descriptor);

        [DllImport("advapi32.dll")]
        private static extern uint GetSecurityInfo(
            IntPtr handle, int objectType, uint securityInfo, out IntPtr owner,
            out IntPtr group, out IntPtr dacl, out IntPtr sacl, out IntPtr descriptor);

        [DllImport("advapi32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetSecurityDescriptorDacl(
            IntPtr descriptor, [MarshalAs(UnmanagedType.Bool)] out bool present,
            out IntPtr dacl, [MarshalAs(UnmanagedType.Bool)] out bool defaulted);

        [DllImport("advapi32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetAclInformation(
            IntPtr acl, out AclSizeInformation information, uint length, int informationClass);

        [DllImport("advapi32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsValidSecurityDescriptor(IntPtr descriptor);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "ConvertStringSecurityDescriptorToSecurityDescriptorW")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ConvertStringSecurityDescriptorToSecurityDescriptor(
            string sddl, uint revision, out IntPtr descriptor, IntPtr descriptorSize);

        [DllImport("kernel32.dll")]
        private static extern IntPtr LocalFree(IntPtr memory);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "CreateFileW")]
        private static extern SafeFileHandle CreateFile(
            string name, uint desiredAccess, uint shareMode, IntPtr securityAttributes,
            uint creationDisposition, uint flagsAndAttributes, IntPtr templateFile);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "OpenSCManagerW")]
        private static extern IntPtr OpenSCManager(string machine, string database, uint access);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "OpenServiceW")]
        private static extern IntPtr OpenService(IntPtr manager, string name, uint access);

        [DllImport("advapi32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool QueryServiceObjectSecurity(
            IntPtr service, uint securityInfo, IntPtr buffer, uint bufferSize, out uint bytesNeeded);

        [DllImport("advapi32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CloseServiceHandle(IntPtr handle);

        [DllImport("ntdll.dll")]
        private static extern int NtOpenFile(out IntPtr handle, uint desiredAccess,
            ref ObjectAttributes attributes, out IoStatusBlock statusBlock,
            uint shareAccess, uint openOptions);

        [DllImport("ntdll.dll")]
        private static extern int NtQueryDirectoryFile(
            SafeFileHandle handle, IntPtr eventHandle, IntPtr apcRoutine,
            IntPtr apcContext, out IoStatusBlock statusBlock, IntPtr information,
            uint length, int informationClass, [MarshalAs(UnmanagedType.U1)] bool returnSingleEntry,
            IntPtr fileName, [MarshalAs(UnmanagedType.U1)] bool restartScan);

        [DllImport("ntdll.dll")]
        private static extern uint RtlNtStatusToDosError(int status);

        [DllImport("netapi32.dll", CharSet = CharSet.Unicode)]
        private static extern uint NetShareEnum(
            string serverName, uint level, out IntPtr buffer, uint preferredMaximumLength,
            out uint entriesRead, out uint totalEntries, ref uint resumeHandle);

        [DllImport("netapi32.dll")]
        private static extern uint NetApiBufferFree(IntPtr buffer);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, EntryPoint = "RegOpenKeyExW")]
        private static extern int RegOpenKeyEx(IntPtr key, string subkey, uint options,
            uint desiredAccess, out IntPtr result);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, EntryPoint = "RegEnumKeyExW")]
        private static extern int RegEnumKeyEx(IntPtr key, uint index,
            StringBuilder name, ref uint nameLength, IntPtr reserved,
            IntPtr className, IntPtr classLength, IntPtr lastWriteTime);

        [DllImport("advapi32.dll")]
        private static extern int RegCloseKey(IntPtr key);

        private static IntPtr RegistryHive(string hive)
        {
            switch (hive.ToUpperInvariant()) {
                case "HKLM": return new IntPtr(unchecked((int)0x80000002));
                case "HKCU": return new IntPtr(unchecked((int)0x80000001));
                case "HKCR": return new IntPtr(unchecked((int)0x80000000));
                case "HKU": return new IntPtr(unchecked((int)0x80000003));
                case "HKCC": return new IntPtr(unchecked((int)0x80000005));
                default: throw new ArgumentException("Unsupported registry hive: " + hive);
            }
        }

        private static DaclResult Classify(string name, IntPtr descriptor)
        {
            if (descriptor == IntPtr.Zero || !IsValidSecurityDescriptor(descriptor))
                return DaclResult.Failure(name, 1338); // ERROR_INVALID_SECURITY_DESCR

            bool present, defaulted;
            IntPtr dacl;
            if (!GetSecurityDescriptorDacl(descriptor, out present, out dacl, out defaulted))
                return DaclResult.Failure(name, Marshal.GetLastWin32Error());

            if (!present)
                return new DaclResult { Name = name, State = "Absent", AceCount = -1 };
            if (dacl == IntPtr.Zero)
                return new DaclResult { Name = name, State = "Null", AceCount = -1 };

            AclSizeInformation info;
            if (!GetAclInformation(dacl, out info,
                (uint)Marshal.SizeOf(typeof(AclSizeInformation)), 2))
                return DaclResult.Failure(name, Marshal.GetLastWin32Error());

            return new DaclResult {
                Name = name, State = info.AceCount == 0 ? "Empty" : "Populated",
                AceCount = checked((int)info.AceCount)
            };
        }

        // Task Scheduler returns SDDL, not a descriptor handle. Parse with the Windows
        // security API and reuse the same DACL-present/pointer/ACE classifier.
        public static DaclResult ClassifySddl(string name, string sddl)
        {
            if (sddl != null && sddl.Length > MAX_SDDL_LENGTH)
                return new DaclResult { Name = name, State = "Unknown", AceCount = -1,
                    ErrorCode = ERROR_INSUFFICIENT_BUFFER,
                    Error = "Task Scheduler SDDL exceeds the 1 MiB character parsing limit." };
            if (String.IsNullOrWhiteSpace(sddl) || sddl.IndexOf('\0') >= 0)
                return DaclResult.Failure(name, ERROR_INVALID_PARAMETER);

            IntPtr descriptor = IntPtr.Zero;
            if (!ConvertStringSecurityDescriptorToSecurityDescriptor(
                sddl, 1, out descriptor, IntPtr.Zero)) {
                int code = Marshal.GetLastWin32Error();
                if (descriptor != IntPtr.Zero) LocalFree(descriptor);
                return DaclResult.Failure(name, code);
            }
            try {
                return Classify(name, descriptor);
            } finally {
                if (descriptor != IntPtr.Zero) LocalFree(descriptor);
            }
        }

        public static DaclResult QueryFile(string path)
        {
            IntPtr owner, group, dacl, sacl, descriptor;
            uint code = GetNamedSecurityInfo(path, SE_FILE_OBJECT, DACL_SECURITY_INFORMATION,
                out owner, out group, out dacl, out sacl, out descriptor);
            try {
                return code == 0 ? Classify(path, descriptor) : DaclResult.Failure(path, checked((int)code));
            } finally {
                if (descriptor != IntPtr.Zero) LocalFree(descriptor);
            }
        }

        public static DaclResult QueryPipe(string name)
        {
            string path = @"\\.\pipe\" + name;
            using (SafeFileHandle handle = CreateFile(path, READ_CONTROL,
                FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                IntPtr.Zero, OPEN_EXISTING, 0, IntPtr.Zero)) {
                if (handle.IsInvalid)
                    return DaclResult.Failure(path, Marshal.GetLastWin32Error());
                IntPtr owner, group, dacl, sacl, descriptor;
                uint code = GetSecurityInfo(handle, SE_FILE_OBJECT, DACL_SECURITY_INFORMATION,
                    out owner, out group, out dacl, out sacl, out descriptor);
                try {
                    return code == 0 ? Classify(path, descriptor) : DaclResult.Failure(path, checked((int)code));
                } finally {
                    if (descriptor != IntPtr.Zero) LocalFree(descriptor);
                }
            }
        }

        public static DaclResult QueryService(string name)
        {
            IntPtr manager = OpenSCManager(null, null, SC_MANAGER_CONNECT);
            if (manager == IntPtr.Zero)
                return DaclResult.Failure(name, Marshal.GetLastWin32Error());
            try {
                IntPtr service = OpenService(manager, name, READ_CONTROL);
                if (service == IntPtr.Zero)
                    return DaclResult.Failure(name, Marshal.GetLastWin32Error());
                try {
                    uint needed;
                    QueryServiceObjectSecurity(service, DACL_SECURITY_INFORMATION,
                        IntPtr.Zero, 0, out needed);
                    int code = Marshal.GetLastWin32Error();
                    if (needed > 8192)
                        return new DaclResult { Name = name, State = "Unknown", AceCount = -1,
                            ErrorCode = ERROR_INSUFFICIENT_BUFFER,
                            Error = "Service descriptor exceeds the 8192-byte API limit." };
                    if (code != ERROR_INSUFFICIENT_BUFFER || needed == 0)
                        return DaclResult.Failure(name, code);
                    IntPtr buffer = Marshal.AllocHGlobal(checked((int)needed));
                    try {
                        if (!QueryServiceObjectSecurity(service, DACL_SECURITY_INFORMATION,
                            buffer, needed, out needed))
                            return DaclResult.Failure(name, Marshal.GetLastWin32Error());
                        return Classify(name, buffer);
                    } finally {
                        Marshal.FreeHGlobal(buffer);
                    }
                } finally {
                    CloseServiceHandle(service);
                }
            } finally {
                CloseServiceHandle(manager);
            }
        }

        public static DaclResult QueryRegistry(string hive, string subkey)
        {
            string name = hive + @"\" + subkey;
            IntPtr handle;
            int code = RegOpenKeyEx(RegistryHive(hive), subkey, 0, READ_CONTROL, out handle);
            if (code != 0) return DaclResult.Failure(name, code);
            try {
                IntPtr owner, group, dacl, sacl, descriptor;
                uint queryCode = GetSecurityInfo(handle, SE_REGISTRY_KEY, DACL_SECURITY_INFORMATION,
                    out owner, out group, out dacl, out sacl, out descriptor);
                try {
                    return queryCode == 0 ? Classify(name, descriptor)
                        : DaclResult.Failure(name, checked((int)queryCode));
                } finally {
                    if (descriptor != IntPtr.Zero) LocalFree(descriptor);
                }
            } finally {
                RegCloseKey(handle);
            }
        }

        public static string[] EnumerateRegistrySubkeys(string hive, string subkey, int maxNames)
        {
            if (maxNames < 0) throw new ArgumentOutOfRangeException("maxNames");
            IntPtr handle;
            int code = RegOpenKeyEx(RegistryHive(hive), subkey, 0, 0x0008, out handle);
            if (code != 0) throw new Win32Exception(code);
            try {
                var names = new List<string>();
                for (uint index = 0; ; index++) {
                    var buffer = new StringBuilder(256);
                    uint length = 256;
                    code = RegEnumKeyEx(handle, index, buffer, ref length,
                        IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
                    if (code == ERROR_NO_MORE_ITEMS) break;
                    if (code != 0) throw new Win32Exception(code);
                    names.Add(buffer.ToString());
                    if (names.Count > maxNames) break;
                }
                names.Sort(StringComparer.OrdinalIgnoreCase);
                return names.ToArray();
            } finally {
                RegCloseKey(handle);
            }
        }

        public static string[] EnumeratePipes(int maxNames)
        {
            if (maxNames < 1) throw new ArgumentOutOfRangeException("maxNames");
            const string path = @"\Device\NamedPipe\";
            IntPtr nameBuffer = Marshal.StringToHGlobalUni(path);
            IntPtr nameStruct = IntPtr.Zero;
            try {
                var name = new UnicodeString {
                    Length = checked((ushort)(path.Length * 2)),
                    MaximumLength = checked((ushort)((path.Length + 1) * 2)),
                    Buffer = nameBuffer
                };
                nameStruct = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(UnicodeString)));
                Marshal.StructureToPtr(name, nameStruct, false);
                var attributes = new ObjectAttributes {
                    Length = (uint)Marshal.SizeOf(typeof(ObjectAttributes)),
                    ObjectName = nameStruct,
                    Attributes = 0x40 // OBJ_CASE_INSENSITIVE
                };
                IoStatusBlock openStatus;
                IntPtr rawHandle;
                int status = NtOpenFile(out rawHandle, 0x00100001, ref attributes,
                    out openStatus, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                    0x21); // FILE_DIRECTORY_FILE | FILE_SYNCHRONOUS_IO_NONALERT
                if (status != 0)
                    throw new Win32Exception(checked((int)RtlNtStatusToDosError(status)));
                using (var handle = new SafeFileHandle(rawHandle, true)) {
                    var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    int bufferSize = 65536;
                    IntPtr buffer = Marshal.AllocHGlobal(bufferSize);
                    try {
                        bool restart = true;
                        for (int call = 0; call < 10000; call++) {
                            IoStatusBlock queryStatus;
                            status = NtQueryDirectoryFile(handle, IntPtr.Zero, IntPtr.Zero,
                                IntPtr.Zero, out queryStatus, buffer, (uint)bufferSize,
                                1, false, IntPtr.Zero, restart); // FileDirectoryInformation
                            if (status == unchecked((int)0x80000006) ||
                                status == unchecked((int)0xC000000F)) // no more / no such file
                                break;
                            if (status == unchecked((int)0x80000005) ||
                                (status == 0 && queryStatus.Information.ToInt64() == 0)) {
                                if (bufferSize >= 1048576)
                                    throw new InvalidOperationException("Pipe directory entry does not fit the 1 MiB buffer bound.");
                                Marshal.FreeHGlobal(buffer);
                                buffer = IntPtr.Zero;
                                bufferSize = 1048576;
                                buffer = Marshal.AllocHGlobal(bufferSize);
                                continue;
                            }
                            if (status != 0)
                                throw new Win32Exception(checked((int)RtlNtStatusToDosError(status)));
                            long bytes = queryStatus.Information.ToInt64();
                            if (bytes < 64 || bytes > bufferSize)
                                throw new InvalidOperationException("Pipe directory returned an invalid entry batch.");
                            int offset = 0;
                            while (true) {
                                if (offset + 64 > bytes)
                                    throw new InvalidOperationException("Pipe directory entry header exceeds the buffer.");
                                int next = Marshal.ReadInt32(buffer, offset);
                                int nameLength = Marshal.ReadInt32(buffer, offset + 60);
                                if (nameLength < 0 || (nameLength & 1) != 0 ||
                                    offset + 64L + nameLength > bytes)
                                    throw new InvalidOperationException("Pipe directory entry name exceeds the buffer.");
                                string pipeName = Marshal.PtrToStringUni(
                                    IntPtr.Add(buffer, offset + 64), nameLength / 2);
                                if (pipeName != "." && pipeName != "..") names.Add(pipeName);
                                if (names.Count > maxNames) break;
                                if (next == 0) break;
                                if (next < 64 || offset + (long)next >= bytes)
                                    throw new InvalidOperationException("Pipe directory next-entry offset is invalid.");
                                offset += next;
                            }
                            if (names.Count > maxNames) break;
                            restart = false;
                            if (call == 9999)
                                throw new InvalidOperationException("Pipe directory exceeded the 10000-batch safety bound.");
                        }
                    } finally {
                        if (buffer != IntPtr.Zero) Marshal.FreeHGlobal(buffer);
                    }
                    var sorted = new List<string>(names);
                    sorted.Sort(StringComparer.OrdinalIgnoreCase);
                    return sorted.ToArray();
                }
            } finally {
                if (nameStruct != IntPtr.Zero) Marshal.FreeHGlobal(nameStruct);
                Marshal.FreeHGlobal(nameBuffer);
            }
        }

        public static DaclResult[] QueryShares()
        {
            var results = new List<DaclResult>();
            uint resume = 0;
            for (int batch = 0; batch < 100; batch++) {
                IntPtr buffer;
                uint read, total;
                uint previousResume = resume;
                uint code = NetShareEnum(null, 502, out buffer, MAX_PREFERRED_LENGTH,
                    out read, out total, ref resume);
                try {
                    if (code != 0 && code != ERROR_MORE_DATA)
                        throw new Win32Exception(checked((int)code));
                    if (read > 0 && buffer == IntPtr.Zero)
                        throw new InvalidOperationException("Share enumeration returned entries without a buffer.");
                    int size = Marshal.SizeOf(typeof(ShareInfo502));
                    for (uint i = 0; i < read; i++) {
                        var share = (ShareInfo502)Marshal.PtrToStructure(
                            IntPtr.Add(buffer, checked((int)i * size)), typeof(ShareInfo502));
                        string name = Marshal.PtrToStringUni(share.Name) ?? "<unnamed>";
                        results.Add(share.SecurityDescriptor == IntPtr.Zero
                            ? new DaclResult { Name = name, State = "Unknown", AceCount = -1,
                                Error = "Share descriptor was not returned." }
                            : Classify(name, share.SecurityDescriptor));
                    }
                } finally {
                    if (buffer != IntPtr.Zero) NetApiBufferFree(buffer);
                }
                if (code == 0) break;
                if (read == 0 && resume == previousResume)
                    throw new InvalidOperationException("Share enumeration made no progress.");
                if (batch == 99)
                    throw new InvalidOperationException("Share enumeration exceeded the 100-batch safety bound.");
            }
            return results.ToArray();
        }
    }

    public sealed class HuntCallerContext
    {
        public string Sid { get; set; }
        public string Account { get; set; }
        public string Integrity { get; set; }
        public uint IntegrityRid { get; set; }
        public string ElevationType { get; set; }
        public bool IsAdministrator { get; set; }
        public bool IsAppContainer { get; set; }
        public bool IsServiceLogon { get; set; }
        public bool IsStandardMediumUser { get; set; }

        private const int TOKEN_ELEVATION_TYPE = 18;
        private const int TOKEN_INTEGRITY_LEVEL = 25;
        private const int TOKEN_IS_APP_CONTAINER = 29;

        [DllImport("advapi32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetTokenInformation(
            IntPtr token, int informationClass, IntPtr buffer, int length, out int needed);

        [DllImport("advapi32.dll")]
        private static extern IntPtr GetSidSubAuthorityCount(IntPtr sid);

        [DllImport("advapi32.dll")]
        private static extern IntPtr GetSidSubAuthority(IntPtr sid, uint index);

        private static IntPtr TokenInfo(IntPtr token, int informationClass, int maxLength)
        {
            int needed;
            GetTokenInformation(token, informationClass, IntPtr.Zero, 0, out needed);
            int code = Marshal.GetLastWin32Error();
            if (code != 122 || needed <= 0 || needed > maxLength)
                throw new Win32Exception(code == 0 ? 87 : code);
            IntPtr buffer = Marshal.AllocHGlobal(needed);
            try {
                if (!GetTokenInformation(token, informationClass, buffer, needed, out needed))
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                return buffer;
            } catch {
                Marshal.FreeHGlobal(buffer);
                throw;
            }
        }

        private static int TokenInt(IntPtr token, int informationClass)
        {
            IntPtr buffer = TokenInfo(token, informationClass, 16);
            try { return Marshal.ReadInt32(buffer); }
            finally { Marshal.FreeHGlobal(buffer); }
        }

        private static uint IntegrityValue(IntPtr token)
        {
            IntPtr buffer = TokenInfo(token, TOKEN_INTEGRITY_LEVEL, 256);
            try {
                IntPtr sid = Marshal.ReadIntPtr(buffer);
                if (sid == IntPtr.Zero) throw new InvalidOperationException("Token has no integrity SID.");
                IntPtr countPointer = GetSidSubAuthorityCount(sid);
                if (countPointer == IntPtr.Zero)
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                byte count = Marshal.ReadByte(countPointer);
                if (count == 0) throw new InvalidOperationException("Token integrity SID has no RID.");
                IntPtr ridPointer = GetSidSubAuthority(sid, (uint)count - 1);
                if (ridPointer == IntPtr.Zero)
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                return unchecked((uint)Marshal.ReadInt32(ridPointer));
            } finally {
                Marshal.FreeHGlobal(buffer);
            }
        }

        public static HuntCallerContext Current()
        {
            using (WindowsIdentity identity = WindowsIdentity.GetCurrent()) {
                if (identity == null || identity.User == null)
                    throw new InvalidOperationException("Current Windows identity is unavailable.");
                int elevation = TokenInt(identity.Token, TOKEN_ELEVATION_TYPE);
                uint integrity = IntegrityValue(identity.Token);
                bool serviceLogon = false;
                if (identity.Groups == null)
                    throw new InvalidOperationException("Current token groups are unavailable.");
                foreach (IdentityReference group in identity.Groups) {
                    SecurityIdentifier sid = group as SecurityIdentifier;
                    if (sid != null && sid.Value == "S-1-5-6") serviceLogon = true;
                }
                bool admin = new WindowsPrincipal(identity).IsInRole(
                    WindowsBuiltInRole.Administrator);
                bool appContainer = TokenInt(identity.Token, TOKEN_IS_APP_CONTAINER) != 0;
                string elevationName = elevation == 1 ? "Default" :
                    elevation == 2 ? "Full" : elevation == 3 ? "Limited" : "Unknown";
                string integrityName = integrity < 0x1000 ? "Untrusted" :
                    integrity < 0x2000 ? "Low" : integrity == 0x2100 ? "MediumPlus" :
                    integrity < 0x3000 ? "Medium" : integrity < 0x4000 ? "High" : "System";
                bool isSystem = identity.User.Value == "S-1-5-18";
                return new HuntCallerContext {
                    Sid = identity.User.Value,
                    Account = identity.Name,
                    Integrity = integrityName,
                    IntegrityRid = integrity,
                    ElevationType = elevationName,
                    IsAdministrator = admin,
                    IsAppContainer = appContainer,
                    IsServiceLogon = serviceLogon,
                    IsStandardMediumUser = integrity == 0x2000 &&
                        elevation == 1 && !admin && !isSystem && !appContainer && !serviceLogon
                };
            }
        }
    }

    public sealed class HuntRightResult
    {
        public string Name { get; set; }
        public string State { get; set; }
        public int ErrorCode { get; set; }
        public string Reason { get; set; }
    }

    public sealed class HuntServiceRightResult
    {
        public string Name { get; set; }
        public HuntRightResult[] Rights { get; set; }
        public string MetadataState { get; set; }
        public int MetadataErrorCode { get; set; }
        public string StartName { get; set; }
        public string BinaryPath { get; set; }
        public uint? ServiceType { get; set; }
        public uint? StartType { get; set; }
    }

    public sealed class HuntServiceRightScanner : IDisposable
    {
        private const uint SC_MANAGER_CONNECT = 0x0001;
        private const uint SERVICE_QUERY_CONFIG = 0x0001;
        private const uint SERVICE_CHANGE_CONFIG = 0x0002;
        private const uint WRITE_DAC = 0x00040000;
        private const uint WRITE_OWNER = 0x00080000;
        private const int ERROR_ACCESS_DENIED = 5;
        private const int ERROR_INSUFFICIENT_BUFFER = 122;
        private IntPtr manager;

        [StructLayout(LayoutKind.Sequential)]
        private struct QueryServiceConfig
        {
            public uint ServiceType;
            public uint StartType;
            public uint ErrorControl;
            public IntPtr BinaryPath;
            public IntPtr LoadOrderGroup;
            public uint TagId;
            public IntPtr Dependencies;
            public IntPtr StartName;
            public IntPtr DisplayName;
        }

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "OpenSCManagerW")]
        private static extern IntPtr OpenSCManager(string machine, string database, uint access);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "OpenServiceW")]
        private static extern IntPtr OpenService(IntPtr manager, string name, uint access);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "QueryServiceConfigW")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool QueryServiceConfigNative(
            IntPtr service, IntPtr buffer, uint bufferSize, out uint needed);

        [DllImport("advapi32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CloseServiceHandle(IntPtr handle);

        public HuntServiceRightScanner()
        {
            manager = OpenSCManager(null, null, SC_MANAGER_CONNECT);
            if (manager == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error());
        }

        private HuntRightResult ProbeRight(string name, string right, uint access)
        {
            IntPtr service = OpenService(manager, name, access);
            if (service != IntPtr.Zero) {
                CloseServiceHandle(service);
                return new HuntRightResult { Name = right, State = "Allowed" };
            }
            int code = Marshal.GetLastWin32Error();
            return new HuntRightResult {
                Name = right, State = code == ERROR_ACCESS_DENIED ? "Denied" : "Unknown",
                ErrorCode = code
            };
        }

        private void ReadMetadata(string name, HuntServiceRightResult result)
        {
            IntPtr service = OpenService(manager, name, SERVICE_QUERY_CONFIG);
            if (service == IntPtr.Zero) {
                result.MetadataErrorCode = Marshal.GetLastWin32Error();
                result.MetadataState = result.MetadataErrorCode == ERROR_ACCESS_DENIED ?
                    "Denied" : "Unknown";
                return;
            }
            try {
                uint needed;
                QueryServiceConfigNative(service, IntPtr.Zero, 0, out needed);
                int code = Marshal.GetLastWin32Error();
                if (code != ERROR_INSUFFICIENT_BUFFER || needed == 0 || needed > 8192) {
                    result.MetadataState = "Unknown";
                    result.MetadataErrorCode = code == 0 ? 87 : code;
                    return;
                }
                IntPtr buffer = Marshal.AllocHGlobal(checked((int)needed));
                try {
                    if (!QueryServiceConfigNative(service, buffer, needed, out needed)) {
                        result.MetadataState = "Unknown";
                        result.MetadataErrorCode = Marshal.GetLastWin32Error();
                        return;
                    }
                    var config = (QueryServiceConfig)Marshal.PtrToStructure(
                        buffer, typeof(QueryServiceConfig));
                    result.MetadataState = "Available";
                    result.StartName = Marshal.PtrToStringUni(config.StartName);
                    result.BinaryPath = Marshal.PtrToStringUni(config.BinaryPath);
                    result.ServiceType = config.ServiceType;
                    result.StartType = config.StartType;
                } finally {
                    Marshal.FreeHGlobal(buffer);
                }
            } finally {
                CloseServiceHandle(service);
            }
        }

        public HuntServiceRightResult ReadConfiguration(string name)
        {
            if (manager == IntPtr.Zero) throw new ObjectDisposedException("HuntServiceRightScanner");
            if (String.IsNullOrWhiteSpace(name)) throw new ArgumentException("Service name is empty.");
            var result = new HuntServiceRightResult { Name = name, Rights = new HuntRightResult[0] };
            ReadMetadata(name, result);
            return result;
        }

        public HuntServiceRightResult Probe(string name)
        {
            if (manager == IntPtr.Zero) throw new ObjectDisposedException("HuntServiceRightScanner");
            if (String.IsNullOrWhiteSpace(name)) throw new ArgumentException("Service name is empty.");
            var result = new HuntServiceRightResult { Name = name };
            result.Rights = new HuntRightResult[] {
                ProbeRight(name, "SERVICE_CHANGE_CONFIG", SERVICE_CHANGE_CONFIG),
                ProbeRight(name, "WRITE_DAC", WRITE_DAC),
                ProbeRight(name, "WRITE_OWNER", WRITE_OWNER)
            };
            ReadMetadata(name, result);
            return result;
        }

        public void Dispose()
        {
            if (manager != IntPtr.Zero) {
                CloseServiceHandle(manager);
                manager = IntPtr.Zero;
            }
        }
    }

    public sealed class HuntImagePathResult
    {
        public string State { get; set; }
        public string Path { get; set; }
        public string Reason { get; set; }
    }

    public static class HuntServiceImagePath
    {
        private static HuntImagePathResult Unknown(string reason)
        {
            return new HuntImagePathResult { State = "Unknown", Reason = reason };
        }

        // QueryServiceConfigW may include arguments. We accept only a quoted
        // executable or an unquoted first token that is itself an absolute EXE.
        // Ambiguous unquoted paths, variables, devices, and network paths stay Unknown.
        public static HuntImagePathResult Resolve(string binaryPath)
        {
            if (String.IsNullOrWhiteSpace(binaryPath)) return Unknown("Service image path is empty.");
            string input = binaryPath.Trim();
            string candidate;
            if (input[0] == '"') {
                int close = input.IndexOf('"', 1);
                if (close < 0 || (close + 1 < input.Length && !Char.IsWhiteSpace(input[close + 1])))
                    return Unknown("Quoted service image path is malformed.");
                candidate = input.Substring(1, close - 1);
            } else {
                int end = 0;
                while (end < input.Length && !Char.IsWhiteSpace(input[end])) end++;
                candidate = input.Substring(0, end);
            }
            if (candidate.Length < 7 ||
                !((candidate[0] >= 'A' && candidate[0] <= 'Z') ||
                  (candidate[0] >= 'a' && candidate[0] <= 'z')) ||
                candidate[1] != ':' || candidate[2] != '\\' ||
                !candidate.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                return Unknown("Image is not an unambiguous absolute local EXE path.");
            if (candidate.IndexOfAny(new char[] { '"', '%', '?', '*', '<', '>', '|', '/' }) >= 0 ||
                candidate.IndexOf(':', 2) >= 0 || candidate.IndexOf('\0') >= 0)
                return Unknown("Image path contains unsupported syntax.");
            foreach (char c in candidate) {
                if (Char.IsControl(c)) return Unknown("Image path contains a control character.");
            }
            string[] parts = candidate.Substring(3).Split('\\');
            foreach (string part in parts) {
                if (part.Length == 0 || part == "." || part == ".." ||
                    part.EndsWith(".", StringComparison.Ordinal) ||
                    part.EndsWith(" ", StringComparison.Ordinal))
                    return Unknown("Image path contains an ambiguous segment.");
            }
            return new HuntImagePathResult { State = "Resolved", Path = candidate };
        }
    }

    public static class HuntFileRightProbe
    {
        private const uint FILE_WRITE_DATA = 0x0002;
        private const uint FILE_SHARE_READ = 0x0001;
        private const uint FILE_SHARE_WRITE = 0x0002;
        private const uint FILE_SHARE_DELETE = 0x0004;
        private const uint OPEN_EXISTING = 3;
        private const uint FILE_FLAG_OPEN_REPARSE_POINT = 0x00200000;
        private const uint FILE_ATTRIBUTE_DIRECTORY = 0x00000010;
        private const uint FILE_ATTRIBUTE_REPARSE_POINT = 0x00000400;
        private const uint INVALID_FILE_ATTRIBUTES = 0xffffffff;
        private const uint DRIVE_FIXED = 3;
        private const int ERROR_ACCESS_DENIED = 5;

        [StructLayout(LayoutKind.Sequential)]
        private struct ByHandleFileInformation
        {
            public uint Attributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME CreationTime;
            public System.Runtime.InteropServices.ComTypes.FILETIME LastAccessTime;
            public System.Runtime.InteropServices.ComTypes.FILETIME LastWriteTime;
            public uint VolumeSerialNumber;
            public uint FileSizeHigh;
            public uint FileSizeLow;
            public uint NumberOfLinks;
            public uint FileIndexHigh;
            public uint FileIndexLow;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "GetFileAttributesW")]
        private static extern uint GetFileAttributes(string path);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "GetDriveTypeW")]
        private static extern uint GetDriveType(string root);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "CreateFileW")]
        private static extern SafeFileHandle CreateFile(string path, uint desiredAccess,
            uint shareMode, IntPtr securityAttributes, uint creationDisposition,
            uint flagsAndAttributes, IntPtr templateFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetFileInformationByHandle(
            SafeFileHandle handle, out ByHandleFileInformation information);

        private static HuntRightResult Unknown(int code, string reason)
        {
            return new HuntRightResult {
                Name = "FILE_WRITE_DATA", State = "Unknown", ErrorCode = code,
                Reason = reason
            };
        }

        private static HuntRightResult CheckAncestors(string path)
        {
            string root = path.Substring(0, 3);
            uint rootAttributes = GetFileAttributes(root);
            if (rootAttributes == INVALID_FILE_ATTRIBUTES)
                return Unknown(Marshal.GetLastWin32Error(), "Image drive root attributes were unavailable.");
            if ((rootAttributes & FILE_ATTRIBUTE_DIRECTORY) == 0 ||
                (rootAttributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0)
                return Unknown(0, "Image drive root is not an ordinary directory.");
            int separator = path.IndexOf('\\', 3);
            while (separator >= 0) {
                string ancestor = path.Substring(0, separator);
                uint attributes = GetFileAttributes(ancestor);
                if (attributes == INVALID_FILE_ATTRIBUTES)
                    return Unknown(Marshal.GetLastWin32Error(), "Image ancestor attributes were unavailable.");
                if ((attributes & FILE_ATTRIBUTE_DIRECTORY) == 0 ||
                    (attributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0)
                    return Unknown(0, "Image ancestor is not an ordinary directory.");
                separator = path.IndexOf('\\', separator + 1);
            }
            return null;
        }

        public static HuntRightResult ProbeWriteData(string path)
        {
            if (String.IsNullOrWhiteSpace(path)) return Unknown(0, "Image path is empty.");
            if (path.Length < 3 || GetDriveType(path.Substring(0, 3)) != DRIVE_FIXED)
                return Unknown(0, "Image drive is not a local fixed volume.");
            HuntRightResult ancestorError = CheckAncestors(path);
            if (ancestorError != null) return ancestorError;
            uint attributes = GetFileAttributes(path);
            if (attributes == INVALID_FILE_ATTRIBUTES)
                return Unknown(Marshal.GetLastWin32Error(), "Image attributes were unavailable.");
            if ((attributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0)
                return Unknown(0, "Image is a directory or reparse point.");
            using (SafeFileHandle handle = CreateFile(path, FILE_WRITE_DATA,
                FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                IntPtr.Zero, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, IntPtr.Zero)) {
                if (handle.IsInvalid) {
                    int code = Marshal.GetLastWin32Error();
                    return code == ERROR_ACCESS_DENIED ?
                        new HuntRightResult { Name = "FILE_WRITE_DATA", State = "Denied", ErrorCode = code } :
                        Unknown(code, "Exact image write-data handle could not be opened.");
                }
                ByHandleFileInformation actual;
                if (!GetFileInformationByHandle(handle, out actual))
                    return Unknown(Marshal.GetLastWin32Error(), "Open image handle attributes were unavailable.");
                if ((actual.Attributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0)
                    return Unknown(0, "Image changed to a directory or reparse point during the probe.");
                ancestorError = CheckAncestors(path);
                if (ancestorError != null) return ancestorError;
                return new HuntRightResult { Name = "FILE_WRITE_DATA", State = "Allowed" };
            }
        }
    }
}
