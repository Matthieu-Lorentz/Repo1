using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;

internal sealed record OpcCredentials(string UserName, string Password);

internal static class WindowsCredentials
{
    private const uint Generic = 1;
    private const uint LocalMachine = 2; // The same Windows user across logon sessions on this PC.
    private const int NotFound = 1168;

    public static OpcCredentials? Read(string target)
    {
        if (!CredRead(target, Generic, 0, out var pointer))
        {
            int error = Marshal.GetLastWin32Error();
            if (error == NotFound) return null;
            throw new Win32Exception(error);
        }

        try
        {
            var entry = Marshal.PtrToStructure<Credential>(pointer);
            string password = Marshal.PtrToStringUni(entry.Blob, checked((int)entry.BlobSize / 2)) ?? "";
            return new OpcCredentials(entry.UserName, password);
        }
        finally { CredFree(pointer); }
    }

    public static void Save(string target, OpcCredentials credentials)
    {
        var bytes = Encoding.Unicode.GetBytes(credentials.Password);
        IntPtr pointer = IntPtr.Zero;
        try
        {
            pointer = Marshal.AllocCoTaskMem(Math.Max(bytes.Length, 1));
            Marshal.Copy(bytes, 0, pointer, bytes.Length);
            var entry = new Credential
            {
                Type = Generic,
                TargetName = target,
                Persist = LocalMachine,
                UserName = credentials.UserName,
                Blob = pointer,
                BlobSize = (uint)bytes.Length
            };
            if (!CredWrite(ref entry, 0)) throw new Win32Exception(Marshal.GetLastWin32Error());
        }
        finally
        {
            CryptographicOperations.ZeroMemory(bytes);
            if (pointer != IntPtr.Zero)
            {
                Marshal.Copy(bytes, 0, pointer, bytes.Length);
                Marshal.FreeCoTaskMem(pointer);
            }
        }
    }

    public static void Forget(string target)
    {
        if (CredDelete(target, Generic, 0)) return;
        int error = Marshal.GetLastWin32Error();
        if (error != NotFound) throw new Win32Exception(error);
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct Credential
    {
        public uint Flags;
        public uint Type;
        public string TargetName;
        public string? Comment;
        public System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
        public uint BlobSize;
        public IntPtr Blob;
        public uint Persist;
        public uint AttributeCount;
        public IntPtr Attributes;
        public string? TargetAlias;
        public string UserName;
    }

    [DllImport("advapi32.dll", EntryPoint = "CredReadW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CredRead(string target, uint type, uint flags, out IntPtr credential);

    [DllImport("advapi32.dll", EntryPoint = "CredWriteW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CredWrite(ref Credential credential, uint flags);

    [DllImport("advapi32.dll", EntryPoint = "CredDeleteW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CredDelete(string target, uint type, uint flags);

    [DllImport("advapi32.dll")]
    private static extern void CredFree(IntPtr buffer);
}
