using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

// 昇格中でも、Explorer のトークン（非昇格）でファイルを開くための処理。
// 非昇格の AlwaysIME をヘルパーとして起動し、ヘルパーが既定のアプリで開いて終了を待つ。
static class NonElevatedLauncher
{
    public const string HelperArgument = "--open-and-wait";

    public const int Closed = 0;   // エディタの終了を確認した
    public const int Failed = 1;   // 開けなかった
    public const int NoWait = 2;   // 開いたが、待てるプロセスがない

    // ヘルパー側（非昇格）。Main の先頭、ミューテックス作成より前に呼ぶ
    public static int RunHelper(string path)
    {
        try
        {
            using Process editor = Process.Start(new ProcessStartInfo { FileName = path, UseShellExecute = true });
            if (editor == null)
            {
                return NoWait;
            }
            editor.WaitForExit();
            return Closed;
        }
        catch (Exception ex)
        {
            MessageBox.Show("設定ファイルを開けませんでした: " + ex.Message, "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return Failed;
        }
    }

    // 呼び出し側。エディタが閉じられるまで待つ。失敗時は例外（昇格したままでは開かない）
    public static int OpenAndWait(string path)
    {
        if (!AppLog.IsElevatedProcess)
        {
            return RunHelper(path);
        }

        string exePath = Environment.ProcessPath
            ?? throw new InvalidOperationException("実行ファイルのパスを取得できません。");

        IntPtr shellWindow = GetShellWindow();
        if (shellWindow == IntPtr.Zero)
        {
            throw new InvalidOperationException("Explorer が起動していません。");
        }
        GetWindowThreadProcessId(shellWindow, out uint shellPid);

        IntPtr process = IntPtr.Zero, shellToken = IntPtr.Zero, primaryToken = IntPtr.Zero;
        var info = new PROCESS_INFORMATION();
        try
        {
            process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, shellPid);
            if (process == IntPtr.Zero) throw new Win32Exception();

            if (!OpenProcessToken(process, TOKEN_DUPLICATE, out shellToken)) throw new Win32Exception();

            if (!DuplicateTokenEx(shellToken, TOKEN_FOR_CREATE, IntPtr.Zero,
                    SecurityImpersonation, TokenPrimary, out primaryToken)) throw new Win32Exception();

            var startup = new STARTUPINFO { cb = Marshal.SizeOf<STARTUPINFO>() };
            var commandLine = new StringBuilder($"\"{exePath}\" {HelperArgument} \"{path}\"");

            if (!CreateProcessWithTokenW(primaryToken, 0, exePath, commandLine, 0,
                    IntPtr.Zero, Path.GetDirectoryName(exePath), ref startup, out info)) throw new Win32Exception();

            // ヘルパーが開くエディタを前面に出せるようにする
            AllowSetForegroundWindow(info.dwProcessId);

            if (WaitForSingleObject(info.hProcess, INFINITE) != 0) throw new Win32Exception();
            if (!GetExitCodeProcess(info.hProcess, out uint exitCode)) throw new Win32Exception();
            return (int)exitCode;
        }
        finally
        {
            foreach (IntPtr handle in new[] { info.hThread, info.hProcess, primaryToken, shellToken, process })
            {
                if (handle != IntPtr.Zero) CloseHandle(handle);
            }
        }
    }

    const uint PROCESS_QUERY_LIMITED_INFORMATION = 0x1000;
    const uint TOKEN_DUPLICATE = 0x0002;
    // ASSIGN_PRIMARY | DUPLICATE | QUERY | ADJUST_DEFAULT | ADJUST_SESSIONID
    const uint TOKEN_FOR_CREATE = 0x0001 | 0x0002 | 0x0008 | 0x0080 | 0x0100;
    const int SecurityImpersonation = 2;
    const int TokenPrimary = 1;
    const uint INFINITE = 0xFFFFFFFF;

    [StructLayout(LayoutKind.Sequential)]
    struct STARTUPINFO
    {
        public int cb;
        public IntPtr lpReserved, lpDesktop, lpTitle;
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

    [DllImport("user32.dll")]
    static extern IntPtr GetShellWindow();

    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    [DllImport("user32.dll")]
    static extern bool AllowSetForegroundWindow(int processId);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr OpenProcess(uint access, bool inherit, uint processId);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetExitCodeProcess(IntPtr process, out uint exitCode);

    [DllImport("kernel32.dll")]
    static extern bool CloseHandle(IntPtr handle);

    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool DuplicateTokenEx(IntPtr token, uint access, IntPtr attributes,
        int impersonationLevel, int tokenType, out IntPtr newToken);

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateProcessWithTokenW(IntPtr token, uint logonFlags, string applicationName,
        StringBuilder commandLine, uint creationFlags, IntPtr environment, string currentDirectory,
        ref STARTUPINFO startupInfo, out PROCESS_INFORMATION processInformation);
}
