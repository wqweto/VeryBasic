# Invoke-Program runs a program with a time limit on a desktop of its own
#
# Its windows and message boxes do not appear on the desktop of the user. At the time limit
# the program is ended with everything it has started, and the text of its windows is returned
#
# On a desktop without ctfmon.exe Windows loads InputSwitch.dll in a program with windows. The VB6 runtime can then wait
# forever in ExitProcess for a lock of COM that a thread of this DLL had. Such a program is ended with its exit code
#
# The programs and the script itself have idle priority, so that they run only when nothing else needs a processor.
# Windows chooses the processors, because programs that are kept on some of them slow down everything else there
#
# A console that the user has opened keeps its priority, other programs can be started from it later
$aShell = [Environment]::GetCommandLineArgs()
if ($aShell.Count -gt 1 -and $aShell -notcontains '-NoExit') { (Get-Process -Id $PID).PriorityClass = 'Idle' }
if (-not ('VeryBasic.Runner' -as [type])) {
    Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace VeryBasic
{
    public class RunResult
    {
        public int Exit;
        public bool TimedOut;
        public byte[] Output;
        public byte[] Error;
        public string Windows;
    }

    public static class Runner
    {
        static readonly object s_lock = new object();
        static int s_count;

        public static RunResult Run(string exe, string arguments, string folder, byte[] input, int timeout)
        {
            RunResult result = new RunResult();
            PROCESS_INFORMATION process = new PROCESS_INFORMATION();
            IntPtr job = CreateJobObject(IntPtr.Zero, null);
            IntPtr desktop = IntPtr.Zero;
            AnonymousPipeServerStream stdin = null;
            AnonymousPipeServerStream stdout = null;
            AnonymousPipeServerStream stderr = null;
            try
            {
                JOBOBJECT_EXTENDED_LIMIT_INFORMATION limits = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION();
                // ends with the job, idle priority also for what the program starts
                limits.LimitFlags = 0x2000 | 0x20;
                limits.PriorityClass = 0x40;
                if (!SetInformationJobObject(job, 9, ref limits, Marshal.SizeOf(limits))) throw new Win32Exception();
                // one at a time, so that a program does not inherit the pipes of another one
                lock (s_lock)
                {
                    // not shared, a program can look for the window under the mouse
                    string desktopName = "VeryBasicTests" + Process.GetCurrentProcess().Id + "-" + ++s_count;
                    desktop = CreateDesktop(desktopName, IntPtr.Zero, IntPtr.Zero, 0, 0x10000000, IntPtr.Zero);
                    if (desktop == IntPtr.Zero) throw new Win32Exception();
                    stdin = new AnonymousPipeServerStream(PipeDirection.Out, HandleInheritability.Inheritable);
                    stdout = new AnonymousPipeServerStream(PipeDirection.In, HandleInheritability.Inheritable);
                    stderr = new AnonymousPipeServerStream(PipeDirection.In, HandleInheritability.Inheritable);
                    STARTUPINFO startup = new STARTUPINFO();
                    startup.cb = Marshal.SizeOf(startup);
                    startup.lpDesktop = desktopName;
                    startup.dwFlags = 0x100;
                    startup.hStdInput = stdin.ClientSafePipeHandle.DangerousGetHandle();
                    startup.hStdOutput = stdout.ClientSafePipeHandle.DangerousGetHandle();
                    startup.hStdError = stderr.ClientSafePipeHandle.DangerousGetHandle();
                    StringBuilder command = new StringBuilder("\"" + exe + "\" " + arguments);
                    // suspended, without a console window, idle
                    bool started = CreateProcess(exe, command, IntPtr.Zero, IntPtr.Zero, true, 0x08000044, IntPtr.Zero, folder, ref startup, out process);
                    int error = Marshal.GetLastWin32Error();
                    stdin.DisposeLocalCopyOfClientHandle();
                    stdout.DisposeLocalCopyOfClientHandle();
                    stderr.DisposeLocalCopyOfClientHandle();
                    if (!started) throw new Win32Exception(error);
                }
                if (!AssignProcessToJobObject(job, process.hProcess))
                {
                    int error = Marshal.GetLastWin32Error();
                    TerminateProcess(process.hProcess, 1);
                    throw new Win32Exception(error);
                }
                ResumeThread(process.hThread);
                Task<byte[]> output = ReadAll(stdout);
                Task<byte[]> errors = ReadAll(stderr);
                Task writer = WriteAll(stdin, input);
                int start = Environment.TickCount;
                while (WaitForSingleObject(process.hProcess, (uint)Math.Min(timeout, 2000)) != 0)
                {
                    result.TimedOut = Environment.TickCount - start >= timeout;
                    if (result.TimedOut) break;
                    FinishProcesses(job);
                }
                if (result.TimedOut)
                {
                    result.Windows = GetWindowTexts(job, desktop);
                }
                else
                {
                    GetExitCodeProcess(process.hProcess, out result.Exit);
                }
                TerminateJobObject(job, 1);
                result.Output = output.Result;
                result.Error = errors.Result;
                writer.Wait();
            }
            finally
            {
                if (stdin != null) stdin.Dispose();
                if (stdout != null) stdout.Dispose();
                if (stderr != null) stderr.Dispose();
                if (process.hThread != IntPtr.Zero) CloseHandle(process.hThread);
                if (process.hProcess != IntPtr.Zero) CloseHandle(process.hProcess);
                CloseHandle(job);
                if (desktop != IntPtr.Zero) CloseDesktop(desktop);
            }
            return result;
        }

        static Task<byte[]> ReadAll(Stream stream)
        {
            return Task.Factory.StartNew(delegate
            {
                MemoryStream memory = new MemoryStream();
                stream.CopyTo(memory);
                return memory.ToArray();
            }, TaskCreationOptions.LongRunning);
        }

        static Task WriteAll(Stream stream, byte[] input)
        {
            return Task.Factory.StartNew(delegate
            {
                try
                {
                    stream.Write(input, 0, input.Length);
                }
                catch (IOException)
                {
                    // the program ended without reading its input
                }
                stream.Dispose();
            }, TaskCreationOptions.LongRunning);
        }

        // such a process already has an exit code, but only its last thread knows that it has ended
        static void FinishProcesses(IntPtr job)
        {
            JOBOBJECT_BASIC_PROCESS_ID_LIST list = new JOBOBJECT_BASIC_PROCESS_ID_LIST();
            QueryInformationJobObject(job, 3, out list, Marshal.SizeOf(list), IntPtr.Zero);
            for (int i = 0; i < list.Count; i++)
            {
                int code;
                IntPtr process = OpenProcess(0x1001, false, (uint)list.Ids[i]);
                if (process == IntPtr.Zero) continue;
                if (GetExitCodeProcess(process, out code) && code != 259) TerminateProcess(process, (uint)code);
                CloseHandle(process);
            }
        }
        static string GetWindowTexts(IntPtr job, IntPtr desktop)
        {
            List<string> texts = new List<string>();
            EnumWindowsProc add = delegate(IntPtr window, IntPtr param)
            {
                StringBuilder text = new StringBuilder(1024);
                if (IsWindowVisible(window) && GetWindowText(window, text, text.Capacity) > 0) texts.Add(text.ToString());
                return true;
            };
            EnumWindowsProc addTop = delegate(IntPtr window, IntPtr param)
            {
                uint id;
                bool inJob = false;
                GetWindowThreadProcessId(window, out id);
                IntPtr process = OpenProcess(0x1000, false, id);
                if (process != IntPtr.Zero)
                {
                    IsProcessInJob(process, job, out inJob);
                    CloseHandle(process);
                }
                //--- a program made with VB6 has an empty window that nobody sees
                StringBuilder name = new StringBuilder(64);
                GetClassName(window, name, name.Capacity);
                if (inJob && IsWindowVisible(window) && name.ToString() != "ThunderRT6Main")
                {
                    add(window, param);
                    EnumChildWindows(window, add, param);
                }
                return true;
            };
            EnumDesktopWindows(desktop, addTop, IntPtr.Zero);
            return string.Join(" | ", texts.ToArray());
        }

        delegate bool EnumWindowsProc(IntPtr window, IntPtr param);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct STARTUPINFO
        {
            public int cb;
            public string lpReserved;
            public string lpDesktop;
            public string lpTitle;
            public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
            public short wShowWindow, cbReserved2;
            public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct PROCESS_INFORMATION
        {
            public IntPtr hProcess, hThread;
            public int dwProcessId, dwThreadId;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct JOBOBJECT_BASIC_PROCESS_ID_LIST
        {
            public int Assigned, Count;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = 64)]
            public UIntPtr[] Ids;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
        {
            public long PerProcessUserTimeLimit, PerJobUserTimeLimit;
            public uint LimitFlags;
            public UIntPtr MinimumWorkingSetSize, MaximumWorkingSetSize;
            public uint ActiveProcessLimit;
            public UIntPtr Affinity;
            public uint PriorityClass, SchedulingClass;
            public ulong Io1, Io2, Io3, Io4, Io5, Io6;
            public UIntPtr ProcessMemoryLimit, JobMemoryLimit, PeakProcessMemoryUsed, PeakJobMemoryUsed;
        }

        [DllImport("user32", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern IntPtr CreateDesktop(string name, IntPtr device, IntPtr mode, uint flags, uint access, IntPtr security);
        [DllImport("user32")]
        static extern bool CloseDesktop(IntPtr desktop);
        [DllImport("user32")]
        static extern bool EnumDesktopWindows(IntPtr desktop, EnumWindowsProc proc, IntPtr param);
        [DllImport("user32")]
        static extern bool EnumChildWindows(IntPtr window, EnumWindowsProc proc, IntPtr param);
        [DllImport("user32")]
        static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32", CharSet = CharSet.Unicode)]
        static extern int GetWindowText(IntPtr window, StringBuilder text, int size);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern int GetClassName(IntPtr window, StringBuilder text, int size);
        [DllImport("user32")]
        static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
        [DllImport("kernel32", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CreateProcess(string application, StringBuilder command, IntPtr processSecurity, IntPtr threadSecurity, bool inherit, uint flags, IntPtr environment, string folder, ref STARTUPINFO startup, out PROCESS_INFORMATION process);
        [DllImport("kernel32")]
        static extern uint ResumeThread(IntPtr thread);
        [DllImport("kernel32")]
        static extern bool TerminateProcess(IntPtr process, uint exitCode);
        [DllImport("kernel32")]
        static extern uint WaitForSingleObject(IntPtr handle, uint timeout);
        [DllImport("kernel32")]
        static extern bool GetExitCodeProcess(IntPtr process, out int exitCode);
        [DllImport("kernel32")]
        static extern bool CloseHandle(IntPtr handle);
        [DllImport("kernel32")]
        static extern IntPtr OpenProcess(uint access, bool inherit, uint processId);
        [DllImport("kernel32", CharSet = CharSet.Unicode)]
        static extern IntPtr CreateJobObject(IntPtr security, string name);
        [DllImport("kernel32", SetLastError = true)]
        static extern bool SetInformationJobObject(IntPtr job, int type, ref JOBOBJECT_EXTENDED_LIMIT_INFORMATION info, int size);
        [DllImport("kernel32", SetLastError = true)]
        static extern bool QueryInformationJobObject(IntPtr job, int type, out JOBOBJECT_BASIC_PROCESS_ID_LIST list, int size, IntPtr needed);
        [DllImport("kernel32", SetLastError = true)]
        static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);
        [DllImport("kernel32")]
        static extern bool TerminateJobObject(IntPtr job, uint exitCode);
        [DllImport("kernel32")]
        static extern bool IsProcessInJob(IntPtr process, IntPtr job, out bool result);
    }
}
"@
}

# Text goes in and comes out as UTF-8. Exit is 'timeout' when the time limit was reached
function Invoke-Program([string]$Exe, [string]$Arguments, [string]$Folder, [string]$InputText = '', [int]$Timeout = 20) {
    $oUtf8 = New-Object Text.UTF8Encoding $false
    $oResult = [VeryBasic.Runner]::Run($Exe, $Arguments, $Folder, $oUtf8.GetBytes($InputText), $Timeout * 1000)
    $sError = $oUtf8.GetString($oResult.Error).Replace("`r", '')
    if ($oResult.Windows) { $sError += "windows: $($oResult.Windows)`n" }
    @{
        Exit = $(if ($oResult.TimedOut) { 'timeout' } else { [string]$oResult.Exit })
        Output = $oUtf8.GetString($oResult.Output).Replace("`r", '')
        Error = $sError
    }
}
