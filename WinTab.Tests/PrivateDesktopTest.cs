using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

/// <summary>
/// Runs a filtered native window test in a child process on a desktop that is never switched to.
/// A new process is necessary: COM can create windows before an STA thread can change desktops.
/// </summary>
internal static class PrivateDesktopTest
{
    private const string Prefix = "WinTab-Taskbar-Test-";

    internal static async Task Run(string testName, Func<Task> body)
    {
        var name = new StringBuilder(256);
        if (!GetUserObjectInformation(GetThreadDesktop(GetCurrentThreadId()), 2, name, name.Capacity * 2, out _))
            throw new Win32Exception();
        if (name.ToString().StartsWith(Prefix, StringComparison.Ordinal))
        {
            await body();
            return;
        }

        var desktopName = Prefix + Guid.NewGuid().ToString("N");
        var desktop = CreateDesktop(desktopName, 0, 0, 0, 0x10000000, 0);
        if (desktop == 0) throw new Win32Exception();
        try
        {
            // Inherit the runner's output so a child assertion reports its actual failure, not only an exit code.
            var startup = new StartupInfo
            {
                Size = Marshal.SizeOf<StartupInfo>(), Desktop = desktopName, Flags = 0x100,
                Stdin = GetStdHandle(-10), Stdout = GetStdHandle(-11), Stderr = GetStdHandle(-12)
            };
            var executable = Environment.ProcessPath!;
            var command = new StringBuilder($"\"{executable}\" --filter \"{testName}\"");
            if (!CreateProcess(executable, command, 0, 0, true, 0x08000000, 0, null, ref startup, out var process))
                throw new Win32Exception();
            CloseHandle(process.Thread);
            try
            {
                var wait = await Task.Run(() => WaitForSingleObject(process.Process, 15_000));
                if (wait != 0)
                {
                    // Only this test's own child is terminated; keep its desktop alive until it exits.
                    TerminateProcess(process.Process, 1);
                    WaitForSingleObject(process.Process, 5_000);
                    throw new InvalidOperationException("Private desktop test did not finish within 15 seconds");
                }
                if (!GetExitCodeProcess(process.Process, out var code)) throw new Win32Exception();
                Check.Equal(0u, code, "Private desktop regression failed; see the child assertion above");
            }
            finally { CloseHandle(process.Process); }
        }
        finally { Check.That(CloseDesktop(desktop), "Release the private taskbar desktop"); }
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct StartupInfo
    {
        public int Size;
        public string? Reserved, Desktop, Title;
        public int X, Y, Width, Height, Columns, Rows, Fill, Flags;
        public short Show, ReservedSize;
        public nint ReservedPointer, Stdin, Stdout, Stderr;
    }
    [StructLayout(LayoutKind.Sequential)]
    private struct ProcessInfo { public nint Process, Thread; public uint Pid, Tid; }
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern nint CreateDesktop(string name, nint device, nint mode, uint flags, uint access, nint security);
    [DllImport("user32.dll", SetLastError = true)] private static extern bool CloseDesktop(nint desktop);
    [DllImport("user32.dll")] private static extern nint GetThreadDesktop(uint thread);
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool GetUserObjectInformation(nint handle, int index, StringBuilder buffer, int size, out int needed);
    [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    [DllImport("kernel32.dll")] private static extern nint GetStdHandle(int handle);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateProcess(string app, StringBuilder command, nint processAttrs, nint threadAttrs,
        bool inherit, uint flags, nint environment, string? directory, ref StartupInfo startup, out ProcessInfo process);
    [DllImport("kernel32.dll")] private static extern uint WaitForSingleObject(nint handle, uint milliseconds);
    [DllImport("kernel32.dll", SetLastError = true)] private static extern bool GetExitCodeProcess(nint process, out uint code);
    [DllImport("kernel32.dll")] private static extern bool TerminateProcess(nint process, uint code);
    [DllImport("kernel32.dll")] private static extern bool CloseHandle(nint handle);
}
