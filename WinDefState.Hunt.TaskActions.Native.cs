// Exact, no-write Windows file-handle checks for scheduled-task action paths.
// No task-registration, file setter, WriteFile, or deletion API is imported.
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace WinDefState.Hunt
{
    public sealed class TaskFileResult
    {
        public string State { get; set; }
        public string Path { get; set; }
        public string Reason { get; set; }
        public int ErrorCode { get; set; }
    }

    public static class TaskActionFileProbe
    {
        private const uint FILE_WRITE_DATA = 0x0002;
        private const uint FILE_APPEND_DATA = 0x0004;
        private const uint FILE_DELETE_CHILD = 0x0040;
        private const uint DELETE = 0x00010000;
        private const uint WRITE_DAC = 0x00040000;
        private const uint WRITE_OWNER = 0x00080000;
        private const uint FILE_SHARE_ALL = 7;
        private const uint OPEN_EXISTING = 3;
        private const uint FILE_FLAG_OPEN_REPARSE_POINT = 0x00200000;
        private const uint FILE_FLAG_BACKUP_SEMANTICS = 0x02000000;
        private const uint FILE_NAME_OPENED = 0x8;
        private const uint FILE_ATTRIBUTE_DIRECTORY = 0x10;
        private const uint FILE_ATTRIBUTE_REPARSE_POINT = 0x400;
        private const uint INVALID_FILE_ATTRIBUTES = 0xffffffff;
        private const uint DRIVE_FIXED = 3;
        private const int ERROR_ACCESS_DENIED = 5;
        private const uint OWNER_SECURITY_INFORMATION = 1;
        private const int SE_FILE_OBJECT = 1;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "GetFileAttributesW")]
        private static extern uint GetFileAttributes(string path);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode,
            EntryPoint = "GetDriveTypeW")]
        private static extern uint GetDriveType(string root);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "CreateFileW")]
        private static extern SafeFileHandle CreateFile(string path, uint access,
            uint share, IntPtr security, uint disposition, uint flags, IntPtr template);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true,
            EntryPoint = "GetFinalPathNameByHandleW")]
        private static extern uint GetFinalPathNameByHandle(SafeFileHandle handle,
            StringBuilder path, uint length, uint flags);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode,
            EntryPoint = "GetNamedSecurityInfoW")]
        private static extern uint GetNamedSecurityInfo(string name, int type,
            uint information, out IntPtr owner, out IntPtr group, out IntPtr dacl,
            out IntPtr sacl, out IntPtr descriptor);

        [DllImport("kernel32.dll")]
        private static extern IntPtr LocalFree(IntPtr memory);

        private static TaskFileResult Result(string state, string path,
            string reason = null, int code = 0)
        {
            return new TaskFileResult { State = state, Path = path,
                Reason = reason, ErrorCode = code };
        }

        private static TaskFileResult Unknown(string path, string reason,
            int code = 0)
        {
            return Result("Unknown", path, reason, code);
        }

        // ExecAction.Path is a file path, not a shell command line. Never parse
        // arguments or expand this process's environment in its place.
        public static TaskFileResult Resolve(string raw)
        {
            if (String.IsNullOrWhiteSpace(raw))
                return Unknown(raw, "Task action path is empty.");
            if (!String.Equals(raw, raw.Trim(), StringComparison.Ordinal))
                return Unknown(raw, "Task action path has surrounding whitespace.");
            if (raw.Length < 7 ||
                !((raw[0] >= 'A' && raw[0] <= 'Z') ||
                  (raw[0] >= 'a' && raw[0] <= 'z')) || raw[1] != ':' ||
                raw[2] != '\\' ||
                !(raw.EndsWith(".exe", StringComparison.OrdinalIgnoreCase) ||
                  raw.EndsWith(".com", StringComparison.OrdinalIgnoreCase)))
                return Unknown(raw, "Task action is not a drive-rooted local EXE/COM file.");
            if (raw.IndexOfAny(new char[] { '"', '%', '?', '*', '<', '>', '|', '/' }) >= 0 ||
                raw.IndexOf(':', 2) >= 0 || raw.IndexOf('\0') >= 0)
                return Unknown(raw, "Task action path contains unsupported syntax.");
            foreach (char c in raw) {
                if (Char.IsControl(c))
                    return Unknown(raw, "Task action path contains a control character.");
            }
            string[] components = raw.Substring(3).Split('\\');
            foreach (string part in components) {
                if (part.Length == 0 || part == "." || part == ".." ||
                    part.EndsWith(".", StringComparison.Ordinal) ||
                    part.EndsWith(" ", StringComparison.Ordinal))
                    return Unknown(raw, "Task action path contains an ambiguous segment.");
            }
            return Result("Resolved", raw);
        }

        private static TaskFileResult CheckComponents(string path, bool isFile)
        {
            if (path.Length < 3 || GetDriveType(path.Substring(0, 3)) != DRIVE_FIXED)
                return Unknown(path, "Path drive is not a local fixed volume.");
            string root = path.Substring(0, 3);
            uint rootAttributes = GetFileAttributes(root);
            if (rootAttributes == INVALID_FILE_ATTRIBUTES)
                return Unknown(path, "Drive root attributes unavailable.",
                    Marshal.GetLastWin32Error());
            if ((rootAttributes & FILE_ATTRIBUTE_DIRECTORY) == 0 ||
                (rootAttributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0)
                return Unknown(path, "Drive root is not an ordinary directory.");
            int cursor = path.IndexOf('\\', 3);
            while (cursor >= 0) {
                string ancestor = path.Substring(0, cursor);
                uint attrs = GetFileAttributes(ancestor);
                if (attrs == INVALID_FILE_ATTRIBUTES)
                    return Unknown(path, "Path ancestor attributes unavailable.",
                        Marshal.GetLastWin32Error());
                if ((attrs & FILE_ATTRIBUTE_DIRECTORY) == 0 ||
                    (attrs & FILE_ATTRIBUTE_REPARSE_POINT) != 0)
                    return Unknown(path, "Path ancestor is not an ordinary directory.");
                cursor = path.IndexOf('\\', cursor + 1);
            }
            uint last = GetFileAttributes(path);
            if (last == INVALID_FILE_ATTRIBUTES)
                return Unknown(path, "Path attributes unavailable.",
                    Marshal.GetLastWin32Error());
            if ((last & FILE_ATTRIBUTE_REPARSE_POINT) != 0 ||
                ((last & FILE_ATTRIBUTE_DIRECTORY) != 0) == isFile)
                return Unknown(path, "Path type or reparse state is unsupported.");
            return null;
        }

        private static string OwnerSid(string path)
        {
            IntPtr owner, group, dacl, sacl, descriptor;
            uint code = GetNamedSecurityInfo(path, SE_FILE_OBJECT,
                OWNER_SECURITY_INFORMATION, out owner, out group, out dacl,
                out sacl, out descriptor);
            if (code != 0) throw new Win32Exception((int)code);
            try {
                if (owner == IntPtr.Zero) throw new InvalidOperationException(
                    "Owner SID was absent.");
                return new SecurityIdentifier(owner).Value;
            } finally {
                if (descriptor != IntPtr.Zero) LocalFree(descriptor);
            }
        }

        private static TaskFileResult Access(string path, uint right, bool directory)
        {
            using (SafeFileHandle handle = CreateFile(path, right, FILE_SHARE_ALL,
                IntPtr.Zero, OPEN_EXISTING,
                FILE_FLAG_OPEN_REPARSE_POINT |
                  (directory ? FILE_FLAG_BACKUP_SEMANTICS : 0), IntPtr.Zero)) {
                if (handle.IsInvalid) {
                    int code = Marshal.GetLastWin32Error();
                    return code == ERROR_ACCESS_DENIED ?
                        Result("Denied", path, null, code) :
                        Unknown(path, "Exact access handle could not be opened.", code);
                }
                return Result("Allowed", path);
            }
        }

        public static TaskFileResult ProbeWriteData(string path)
        {
            TaskFileResult resolved = Resolve(path);
            if (resolved.State != "Resolved") return resolved;
            TaskFileResult components = CheckComponents(path, true);
            if (components != null) return components;
            using (SafeFileHandle handle = CreateFile(path, FILE_WRITE_DATA,
                FILE_SHARE_ALL, IntPtr.Zero, OPEN_EXISTING,
                FILE_FLAG_OPEN_REPARSE_POINT, IntPtr.Zero)) {
                if (handle.IsInvalid) {
                    int code = Marshal.GetLastWin32Error();
                    return code == ERROR_ACCESS_DENIED ?
                        Result("Denied", path, null, code) :
                        Unknown(path, "Exact FILE_WRITE_DATA handle could not be opened.", code);
                }
                var finalPath = new StringBuilder(32768);
                uint length = GetFinalPathNameByHandle(handle, finalPath,
                    (uint)finalPath.Capacity, FILE_NAME_OPENED);
                if (length == 0 || length >= finalPath.Capacity)
                    return Unknown(path, "Final opened path was unavailable.",
                        Marshal.GetLastWin32Error());
                if (!String.Equals(finalPath.ToString(), @"\\?\" + path,
                    StringComparison.OrdinalIgnoreCase))
                    return Unknown(path, "Opened file path differs from configured task action.");
                components = CheckComponents(path, true);
                if (components != null) return components;
                return Result("Allowed", path);
            }
        }

        // This checks that a SYSTEM-generated inventory file cannot be edited or
        // replaced through the current Medium token's exact file/ancestor rights.
        // It is a bounded check, not a transactional seal against all races.
        public static TaskFileResult CheckProtectedInventory(string path)
        {
            if (String.IsNullOrWhiteSpace(path) || path.Length < 8 ||
                !((path[0] >= 'A' && path[0] <= 'Z') ||
                  (path[0] >= 'a' && path[0] <= 'z')) ||
                path[1] != ':' || path[2] != '\\' ||
                !path.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
                return Unknown(path, "Inventory must be a drive-rooted local JSON file.");
            if (path.IndexOfAny(new char[] { '"', '%', '?', '*', '<', '>', '|', '/' }) >= 0 ||
                path.IndexOf(':', 2) >= 0 || path.IndexOf('\0') >= 0)
                return Unknown(path, "Inventory path contains unsupported syntax.");
            string[] inventoryComponents = path.Substring(3).Split('\\');
            if (inventoryComponents.Length < 2)
                return Unknown(path, "Inventory must be inside a protected directory.");
            foreach (string part in inventoryComponents) {
                if (part.Length == 0 || part == "." || part == ".." ||
                    part.EndsWith(".", StringComparison.Ordinal) ||
                    part.EndsWith(" ", StringComparison.Ordinal))
                    return Unknown(path, "Inventory path contains an ambiguous segment.");
                foreach (char c in part) {
                    if (Char.IsControl(c))
                        return Unknown(path, "Inventory path contains a control character.");
                }
            }
            TaskFileResult components = CheckComponents(path, true);
            if (components != null) return components;
            string parent = path.Substring(0, path.LastIndexOf('\\'));
            try {
                if (OwnerSid(path) != "S-1-5-18")
                    return Unknown(path, "Inventory file is not owned by LocalSystem.");
                string parentOwner = OwnerSid(parent);
                if (parentOwner != "S-1-5-18" && parentOwner != "S-1-5-32-544")
                    return Unknown(path, "Inventory parent is not SYSTEM/Administrators-owned.");
            } catch (Exception e) {
                return Unknown(path, "Inventory owner could not be verified: " + e.Message);
            }
            uint[] fileRights = { FILE_WRITE_DATA, FILE_APPEND_DATA, DELETE,
                WRITE_DAC, WRITE_OWNER };
            foreach (uint right in fileRights) {
                TaskFileResult result = Access(path, right, false);
                if (result.State != "Denied")
                    return Unknown(path, "Inventory file has writable or unknown access for caller.",
                        result.ErrorCode);
            }
            // Test the root and each ancestor: deleting/replacing a parent can
            // redirect the inventory even when the file itself denies writes.
            string root = path.Substring(0, 3);
            int cursor = path.IndexOf('\\', 3);
            while (true) {
                string directory = cursor < 0 ? parent : path.Substring(0, cursor);
                // Creating an unrelated sibling in ProgramData does not let
                // this caller replace a protected child. Require create/add
                // denial only on the inventory's immediate parent.
                bool immediateParent = String.Equals(directory, parent,
                    StringComparison.OrdinalIgnoreCase);
                uint[] directoryRights = immediateParent ?
                    new uint[] { FILE_WRITE_DATA, FILE_APPEND_DATA,
                        FILE_DELETE_CHILD, DELETE, WRITE_DAC, WRITE_OWNER } :
                    new uint[] { FILE_DELETE_CHILD, DELETE, WRITE_DAC, WRITE_OWNER };
                foreach (uint right in directoryRights) {
                    TaskFileResult result = Access(directory, right, true);
                    if (result.State != "Denied")
                        return Unknown(path, "Inventory ancestor has writable or unknown access for caller.",
                            result.ErrorCode);
                }
                if (cursor < 0 || immediateParent) break;
                cursor = path.IndexOf('\\', cursor + 1);
            }
            // The loop above begins at the first non-root directory; also
            // inspect the drive root independently.
            uint[] rootRights = { FILE_DELETE_CHILD, DELETE, WRITE_DAC, WRITE_OWNER };
            foreach (uint right in rootRights) {
                TaskFileResult result = Access(root, right, true);
                if (result.State != "Denied")
                    return Unknown(path, "Inventory drive root has writable or unknown access for caller.",
                        result.ErrorCode);
            }
            components = CheckComponents(path, true);
            return components ?? Result("ProtectedAtProbe", path);
        }
    }
}
