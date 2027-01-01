using Microsoft.Win32;
using System.Configuration;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

/*
 参考
 C#でIMEの変換モードを監視・変更する #C# - Qiita
 https://qiita.com/kob58im/items/a1644b36366f4d094a2c
 C#: タスクトレイに常駐するアプリの作り方
 https://pineplanter.moo.jp/non-it-salaryman/2017/06/01/c-sharp-tasktray/
*/

class MainWindow
{
    static Mutex mutex;
    static EventWaitHandle restartSignalEvent;
    const string RestartSignalEventName = "AlwaysIME_RestartSignal";
    static RegisteredWaitHandle restartSignalRegisteredWait;
    static EventWaitHandle exitSignalEvent;
    const string ExitSignalEventName = "AlwaysIME_ExitSignal";
    static RegisteredWaitHandle exitSignalRegisteredWait;
    static ResidentTest residentForm;
    // 再起動を求められた。通常の終了処理を済ませたあとで、新しいプロセスを起動する
    static volatile bool restartAfterExit;

    [STAThread]
    static void Main(string[] args)
    {
        // インストーラーなどから呼ばれる管理用コマンド（常駐は開始しない）
        //   --exit              起動中のAlwaysIMEを、「常駐の終了」と同じ手順で終了させる
        //   --remove-autostart  自動起動の登録（スタートアップ、タスクスケジューラ）を解除する
        if (HasArgument(args, "--exit"))
        {
            Environment.ExitCode = RunExitCommand();
            return;
        }
        if (HasArgument(args, "--remove-autostart"))
        {
            Environment.ExitCode = RunRemoveAutoStartCommand();
            return;
        }

        bool createdNew;
        mutex = new Mutex(true, "AlwaysIME", out createdNew);

        if (createdNew)
        {
            // フォームを作る前に、未処理例外の記録を有効にする
            GlobalExceptionHandler.Install();
            AppLog.LogStartup();
            ApplicationConfiguration.Initialize();
            // 既定フォント（Meiryoが無い環境では代替フォントを使う。csprojのApplicationDefaultFontは使わない）
            Application.SetDefaultFont(UiFont.Create(9));
            // 設定ファイルの場所を決定する（ConfigurationManagerを最初に使う前に行う必要がある）
            if (!ConfigStore.Initialize())
            {
                AppLog.EnsureLocation();
                AppLog.Warn("設定ファイルの場所を決定できなかったため、起動を中止します");
                mutex.ReleaseMutex();
                return;
            }
            // ログの保存先を、設定ファイルと同じ方式（ポータブル / ユーザー別）で確定する
            AppLog.Configure(ConfigStore.IsPortable);
            AppLog.Info($"設定ファイル: {ConfigStore.FilePath}（{(ConfigStore.IsPortable ? "ポータブル" : "ユーザー別")}）");
            // 設定の検証・復元と、バックアップ監視の開始
            if (!BackupService.OnStartup())
            {
                AppLog.Warn("設定の検証・復元ができなかったため、起動を中止します");
                mutex.ReleaseMutex();
                return;
            }
            // 設定ファイルの不足キーを補い、不正な値をひな形の値に置き換える（壊れたファイルの復旧が済んだ後に行う）
            ConfigStore.RepairResult repair = ConfigStore.RepairUserConfig();
            if (repair.Changed && !repair.WriteFailed)
            {
                // AppLog.Configure() などが修復前の内容を読んでいるため、キャッシュを破棄して修復後のファイルを読み直させる
                ConfigurationManager.RefreshSection("appSettings");
            }
            if (repair.Replaced.Count > 0)
            {
                string keys = string.Join(", ", repair.Replaced.Select(r => r.Key));
                string note = repair.WriteFailed ? "\n※ 設定ファイルには書き込めませんでした。" : "";
                string logHint = AppLog.IsEnabled ? "\n詳細はログを参照してください: " + AppLog.FilePath : "";
                MessageBox.Show("設定の一部が不正だったため、ひな形の値に戻しました。\n\n対象: " + keys + note + logHint,
                    "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            ResidentTest.InitializeAppConfig();
            ResidentTest rm = new ResidentTest();
            residentForm = rm;
            _ = rm.Handle; // 別スレッドからの終了要求を、UIスレッドへ渡せるようにする（表示はしない）
            WatchForRestartSignal();
            // 実行ファイルを移動していた場合に、自動起動の登録を新しい場所へ更新する（起動を遅らせないよう別スレッドで行う）
            Task.Run(AutoStart.VerifyRegisteredPath);
            Application.Run();
            AppLog.Info("終了します");
            BackupService.OnExit();
            restartSignalRegisteredWait?.Unregister(null);
            restartSignalEvent?.Dispose();
            exitSignalRegisteredWait?.Unregister(null);
            exitSignalEvent?.Dispose();
            mutex.ReleaseMutex();
            if (restartAfterExit)
            {
                StartNewInstance();
            }
        }
        else
        {
            // すでに起動しているインスタンスがある場合は、再起動シグナルを送信
            // （ログの設定を読めるよう、既存の設定ファイルの場所を使う）
            ConfigStore.TryActivateExisting();
            AppLog.EnsureLocation();
            try
            {
                using EventWaitHandle signalEvent = EventWaitHandle.OpenExisting(RestartSignalEventName);
                signalEvent.Set();
                AppLog.Info("起動中のインスタンスへ再起動シグナルを送信しました");
            }
            catch (WaitHandleCannotBeOpenedException)
            {
                // 既存インスタンスがまだイベントを作成していない場合は何もできない
                AppLog.Warn("再起動シグナル用イベントが見つかりません。");
            }
        }
    }

    static void WatchForRestartSignal()
    {
        // AutoReset: Set()を受け取ったら自動的に非シグナル状態に戻る
        restartSignalEvent = new EventWaitHandle(false, EventResetMode.AutoReset, RestartSignalEventName);

        // イベントがシグナルされたらスレッドプールのスレッドでコールバックを実行する
        restartSignalRegisteredWait = ThreadPool.RegisterWaitForSingleObject(
            restartSignalEvent,
            (state, timedOut) => OnRestartSignalReceived(),
            null,
            Timeout.Infinite,
            executeOnlyOnce: false);

        exitSignalEvent = new EventWaitHandle(false, EventResetMode.AutoReset, ExitSignalEventName);
        exitSignalRegisteredWait = ThreadPool.RegisterWaitForSingleObject(
            exitSignalEvent,
            (state, timedOut) => OnExitSignalReceived(),
            null,
            Timeout.Infinite,
            executeOnlyOnce: false);
    }

    // --exit で届いた終了要求。確認ダイアログは出さず、メニューの「常駐の終了」と同じ後始末をして終了する
    static void OnExitSignalReceived()
    {
        AppLog.Info("終了要求を受け取りました");
        try
        {
            ResidentTest form = residentForm;
            form?.BeginInvoke(new Action(form.ExitApplicationNow));
        }
        catch (Exception ex)
        {
            AppLog.Warn("終了要求を処理できませんでした", ex);
        }
    }

    static bool HasArgument(string[] args, string name)
    {
        return args != null && args.Any(a => string.Equals(a, name, StringComparison.OrdinalIgnoreCase));
    }

    // 起動中のAlwaysIMEに終了を求め、終了するまで待つ。戻り値: 0=終了した（または起動していない）、1=終了を確認できなかった
    static int RunExitCommand()
    {
        if (!Mutex.TryOpenExisting("AlwaysIME", out Mutex running))
        {
            return 0;
        }
        using (running)
        {
            // 同じセッションで動いているAlwaysIMEのプロセス（自分は除く）。終了の確認に使う
            var targets = new List<Process>();
            try
            {
                int session = Process.GetCurrentProcess().SessionId;
                foreach (Process p in Process.GetProcessesByName("AlwaysIME"))
                {
                    if (p.Id != Environment.ProcessId && p.SessionId == session)
                    {
                        targets.Add(p);
                    }
                    else
                    {
                        p.Dispose();
                    }
                }
            }
            catch
            {
                // 取得できなければ、下のミューテックスの待機で確認する
            }

            // 起動の途中だと、終了用のイベントがまだ無いため、少し待って再試行する
            EventWaitHandle signal = null;
            DateTime limit = DateTime.UtcNow.AddSeconds(5);
            while (signal == null)
            {
                try
                {
                    signal = EventWaitHandle.OpenExisting(ExitSignalEventName);
                }
                catch (WaitHandleCannotBeOpenedException)
                {
                    if (DateTime.UtcNow > limit)
                    {
                        targets.ForEach(p => p.Dispose());
                        return 1;
                    }
                    Thread.Sleep(100);
                }
            }
            using (signal)
            {
                signal.Set();
            }

            bool exited = true;
            if (targets.Count > 0)
            {
                foreach (Process p in targets)
                {
                    try
                    {
                        if (!p.WaitForExit(20000))
                        {
                            exited = false;
                        }
                    }
                    catch
                    {
                        // 待てなかったプロセスは、終了したものとして扱う
                    }
                    finally
                    {
                        p.Dispose();
                    }
                }
            }
            else
            {
                try
                {
                    if (running.WaitOne(TimeSpan.FromSeconds(20)))
                    {
                        running.ReleaseMutex();
                    }
                    else
                    {
                        exited = false;
                    }
                }
                catch (AbandonedMutexException)
                {
                    // 相手が終了した
                }
            }
            return exited ? 0 : 1;
        }
    }

    // 自動起動の登録を解除する。戻り値: 0=解除した、1=解除できなかった（管理者権限で登録されている場合など）
    static int RunRemoveAutoStartCommand()
    {
        // ログの設定を読めるよう、既存の設定ファイルの場所を使う
        ConfigStore.TryActivateExisting();
        AppLog.EnsureLocation();
        bool ok = AutoStart.TryApply(AutoStartMode.None, out string error);
        if (!ok)
        {
            AppLog.Warn("--remove-autostart: " + error);
        }
        return ok ? 0 : 1;
    }

    static void OnRestartSignalReceived()
    {
        RestartApplication();
    }

    // 再起動する。外部からの再起動シグナルと、設定画面の「保存して再起動」から呼ばれる（どのスレッドからでも呼べる）。
    // メニューの「常駐の終了」と同じ終了処理（レジストリ・キー割り当ての復元、トレイアイコンの削除）を通して終了し、
    // Main がミューテックスを解放したあとで、新しいプロセスを起動する。
    internal static void RestartApplication()
    {
        AppLog.Info("再起動します");
        ResidentTest form = residentForm;
        if (form == null)
        {
            AppLog.Warn("再起動できませんでした（常駐の準備ができていません）");
            return;
        }
        restartAfterExit = true;
        try
        {
            form.BeginInvoke(new Action(form.ExitApplicationNow));
        }
        catch (Exception ex)
        {
            restartAfterExit = false;
            AppLog.Warn("再起動を開始できませんでした", ex);
        }
    }

    // 終了処理が済んだあとに、新しいプロセスを起動する
    static void StartNewInstance()
    {
        try
        {
            // 新しいプロセスが「すでに起動している」と判断しないよう、ミューテックスのハンドルを閉じてから起動する
            mutex.Dispose();
            string exePath = Environment.ProcessPath
                ?? throw new InvalidOperationException("実行ファイルのパスを取得できません。");
            Process.Start(exePath);
        }
        catch (Exception ex)
        {
            AppLog.Error("再起動できませんでした", ex);
        }
    }
}

class ResidentTest : Form
{
    private System.Windows.Forms.Timer timer;
    private NotifyIcon icon;
    private int iconsize;
    private ToolStripMenuItem menuPunctuation;
    private ToolStripMenuItem menuRegistration;
    private ToolStripMenuItem menuSpace;
    private ToolStripSeparator separatorPunct;
    private ToolStripSeparator separatorSpace;
    private static ResidentTest currentInstance;
    const int ICON_GREEN = 1;
    const int ICON_GRAY = 2;
    const int ICON_ORANGE = 3;
    static int previousIconColor = ICON_GREEN;
    static string previousWindowTitle;
    static string RegistrationprocessName;
    const int IMEMODE_ON = 1;
    const int IMEMODE_OFF = 2;
    const int IMEMODE_GLOBAL = 3;
    static int ImeModeGlobal = IMEMODE_ON;
    // トレイメニュー「更新間隔」の3段階（ミリ秒）
    const int IntervalHighPerformance = 66;
    const int IntervalBalanced = 200;
    const int IntervalDebug = 1000;
    // モード2（既定がIMEオフ）では、ImeOffList / ImeOffTitle に載せたものが例外として「IMEオン」になる。
    // 設定キー名は互換性のため変えず、画面上の表記だけをモードに合わせる
    internal static bool ListMeansOn => ImeModeGlobal == IMEMODE_OFF;
    internal static string ListStateText => ListMeansOn ? "オン" : "オフ";
    internal static string ListStateTag => ListMeansOn ? "ON" : "OFF";
    internal static string RegistrationLabel => "IME" + ListStateText + "に登録";
    internal static bool darkModeEnabled;
    static bool previousimeEnabled = true;
    internal static bool AppExitEndEnabled = true;
    static bool changeIme;
    static bool noKeyInput;
    static string foregroundprocessName;
    private static string foregroundWindowTitle;
    // デバッグ出力専用：直前に監視したフォアグラウンドウィンドウ（ウィンドウ遷移の判定に使う）
    static IntPtr debugPreviousWindowHandle = IntPtr.Zero;
    static string debugPreviousProcessName;
    static string RegistrationWindowTitle;
    internal static readonly string[][] List = new string[6][];
    internal const int PassArray = 0;
    internal const int ImeOffArray = 1;
    internal const int ImeOffTitleArray = 2;
    internal const int RemoveUpdateTagArray = 3;
    internal const int ImeOffClassArray = 4;
    internal const int FirstOffFixArray = 5;
    // 初回IMEオフ補正（FirstOffFixList）。対象アプリは、起動のたびに1回だけ、オフに戻されたIMEをオンに戻す
    private enum FirstOffState
    {
        NotApplied,   // まだIMEオンを反映していない
        WaitingOff,   // オンを反映した。最初のオフを待っている
        Done,         // 補正済み（または対象外）。以後は通常の制御だけ
    }
    // キーはPID。開始時刻で、PIDの再利用を区別する（取得できないときは DateTime.MinValue）
    private static readonly Dictionary<int, (DateTime Start, FirstOffState State)> firstOffStates = new();
    // これより前に起動していたアプリは、起動直後ではないので対象外
    private static readonly DateTime ownStartTime = Process.GetCurrentProcess().StartTime;
    private int foregroundProcessId;
    // フォーカスのあるコントロールのクラス名（ImeOffClass に一覧があるときだけ取得する）と、前面のアプリ名との組が一覧にマッチしているか
    static string focusClassName = "";
    static bool focusClassMatchedNow;
    // IMEの設定を最後に反映したときの、focusClassMatchedNow の値。変わったら設定をやり直す
    static bool previousFocusClassMatched;
    // 直前の SetIme～ が、目標どおりの状態にできたとき true
    static bool lastImeSetOk;
    // 次の5つは既定値を持たない。起動時に InitializeAppConfig() が、検証済みの設定値で必ず設定する
    // （既定値はひな形ファイルだけが持つ）
    private static int imeInterval;
    private static int SuspendFewInterval;
    private static int SuspendInterval;
    // 「カタカナ・ひらがな・ローマ字キー」での一時停止。0: 使わない / 1: 「一時停止」の時間（SuspendFewTime） / 2: 「しばらく停止」の時間（SuspendTime）
    private static int KanaKeyMode;
    // 一時停止に使うキー（SuspendKey）。kana / henkan / muhenkan / pause
    private static SuspendKeyKind suspendKey;
    // 一時停止に入るときのIME。0: 変更しない / 1: オフにする / 2: オンにする（メニューからでも、キーからでも同じ）
    private static int SuspendImeMode;
    internal static int noKeyInputInterval;
    // 一時停止中は、その待機を取り消すためのフラグを持つ（null = 停止していない）。
    // メニューの「一時停止」「しばらく停止」「再開」と「カタカナ・ひらがなキー」は、すべてこの状態を共有する
    private CancellationTokenSource suspendCts;
    private DateTime suspendUntil;
    private bool IsSuspended => suspendCts != null;
    // トレイメニューの一時停止関連の項目（動作中は「一時停止」「しばらく停止」、停止中は「再開」だけを表示する）
    private ToolStripMenuItem suspendFewMenuItem;
    private ToolStripMenuItem suspendMenuItem;
    private ToolStripMenuItem resumeMenuItem;
    private KanaKeyWatcher kanaKeyWatcher;
    private readonly Dictionary<int, Icon> iconCache = new Dictionary<int, Icon>();
    IntPtr imwd;
    int imeConvMode = 0;
    bool imeEnabled;
    internal static readonly char[] separator = [','];

    [DllImport("user32.dll")]
    private static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);

    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int GetWindowText(IntPtr hWnd, [Out] char[] lpString, int nMaxCount);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, [Out] char[] lpClassName, int nMaxCount);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsIconic(IntPtr hWnd);

    [DllImport("user32.dll", SetLastError = true)]
    static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam, uint fuFlags, uint uTimeout, out IntPtr lpdwResult);

    // SMTO_ABORTIFHUNG: 相手のアプリが応答していない（固まっている）ときは、待たずにすぐ戻る
    const uint SMTO_ABORTIFHUNG = 0x0002;
    // IMEへの問い合わせの待ち時間（ミリ秒）。応答しないアプリに、AlwaysIME全体が止められないようにする
    const uint ImeSendTimeoutMs = 500;
    // 直前の SendMessage が、応答なし・時間切れ・失敗だった場合に true になる（自動では false に戻らない）。
    // 呼び出す側が、一連の呼び出しの前に false にして、後で確認する。
    // この値は、UIスレッドだけで使う
    static bool ImeSendFailed;

    // IMEのウィンドウへのメッセージ送信。以前の SendMessage と同じ使い方ができる。
    // 応答がない場合は、0 を返して ImeSendFailed を true にする（「IMEがオフ」と区別するため）
    static int SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam)
    {
        if (hWnd == IntPtr.Zero)
        {
            return 0;
        }
        IntPtr result;
        IntPtr ret = SendMessageTimeout(hWnd, Msg, wParam, lParam, SMTO_ABORTIFHUNG, ImeSendTimeoutMs, out result);
        if (ret == IntPtr.Zero)
        {
            ImeSendFailed = true;
            return 0;
        }
        return unchecked((int)result.ToInt64());
    }

    [DllImport("imm32.dll")]
    static extern IntPtr ImmGetDefaultIMEWnd(IntPtr hWnd);

    [DllImport("user32.dll")]
    static extern bool GetGUIThreadInfo(uint dwthreadid, ref GUITHREADINFO lpguithreadinfo);

    [StructLayout(LayoutKind.Sequential)]
    struct LASTINPUTINFO
    {
        public uint cbSize;
        public uint dwTime;
    }
    public struct GUITHREADINFO
    {
        public int cbSize;
        public int flags;
        public IntPtr hwndActive;
        public IntPtr hwndFocus;
        public IntPtr hwndCapture;
        public IntPtr hwndMenuOwner;
        public IntPtr hwndMoveSize;
        public IntPtr hwndCaret;
        public Rectangle rcCaret;
    }

    const int WM_IME_CONTROL = 0x283;
    const int IMC_GETCONVERSIONMODE = 1;
    const int IMC_SETCONVERSIONMODE = 2;
    const int IMC_GETOPENSTATUS = 5;
    const int IMC_SETOPENSTATUS = 6;

    const int IME_CMODE_DISABLED = 0;
    const int IME_CMODE_NATIVE = 1;
    const int IME_CMODE_KATAKANA = 2;
    const int IME_CMODE_FULLSHAPE = 8;
    const int IME_CMODE_ROMAN = 16;

    const int CMode_HankakuKana = IME_CMODE_ROMAN | IME_CMODE_KATAKANA | IME_CMODE_NATIVE;
    const int CMode_ZenkakuEisu = IME_CMODE_ROMAN | IME_CMODE_FULLSHAPE;
    const int CMode_Hiragana = IME_CMODE_ROMAN | IME_CMODE_FULLSHAPE | IME_CMODE_NATIVE;
    const int CMode_ZenkakuKana = IME_CMODE_ROMAN | IME_CMODE_FULLSHAPE | IME_CMODE_KATAKANA | IME_CMODE_NATIVE;
    // 実験してみた結果
    // 00 :× IMEが無効です                0000 0000
    // 19 :カ 半角カナ                     0001 0011
    // 24 :Ａ 全角英数                     0001 1000
    // 25 :あ ひらがな（漢字変換モード）   0001 1001
    // 27 :   全角カナ                     0001 1011
    const int CModeMS_HankakuKana = IME_CMODE_KATAKANA | IME_CMODE_NATIVE;
    const int CModeMS_ZenkakuEisu = IME_CMODE_FULLSHAPE;
    const int CModeMS_Hiragana = IME_CMODE_FULLSHAPE | IME_CMODE_NATIVE;
    const int CModeMS_ZenkakuKana = IME_CMODE_FULLSHAPE | IME_CMODE_KATAKANA | IME_CMODE_NATIVE;
    // MS-IMEはIME_CMODE_ROMANが立たなくなった (2024/4)
    // 00 :× IMEが無効です                0000 0000
    // 03 :カ 半角カナ                     0000 0011
    // 08 :Ａ 全角英数                     0000 1000
    // 09 :あ ひらがな（漢字変換モード）   0000 1001
    // 11 :   全角カナ                     0000 1011

    static readonly int[][] val = new int[3][];
    const int ConfigPunctuation = 0;
    const int ConfigSpaceWidth = 1;
    static int SetPunctuationMode;
    static int SetSpaceMode;
    // MS-IME入力設定(レジストリ)
    const string MsImeRegistryPath = @"Software\Microsoft\IME\15.0\IMEJP\MSIME";
    // 「変換キー」/「無変換キー」へのIMEオン・オフ割り当て: 変更前の値を保持して終了時に復元する
    static bool keyAssignmentRecorded;
    static int origKeyAssignment = -1; // -1 = 元々値が存在しなかった
    static readonly string[] keyPath = new string[2];
    static readonly string[] valueName = new string[2];
    static readonly RegistryValueKind[] valueType = new RegistryValueKind[2];
    // 0: は「現在の入力モード」だが「ひらがな（漢字変換モード）」しか想定していないので全角スペースとする
    private readonly string[] SpaceWidthText = ["全角", "全角", "半角"];
    internal const int IME_AUTO_WIDTH_SPACE = 0;
    internal const int IME_FULL_WIDTH_SPACE = 1;
    internal const int IME_HALF_WIDTH_SPACE = 2;
    // 0: 現在の入力モード
    // 1: 常に全角
    // 2: 常に半角

    private readonly string[] PunctuationText = ["，．", "、。", "、．", "，。"];
    const int IME_COMMA_PERIOD = 0;
    internal const int IME_TOUTEN_KUTENN = 1;
    const int IME_TOUTEN_PERIOD = 2;
    internal const int IME_COMMA_KUTENN = 3;
    // 0001 01XX 0010 0000
    // ビットマスク(mode >> 16) & 0x3
    // 0001 0100 0010 0000	COMMA_PERIOD = 0
    // 0001 0101 0010 0000	TOUTEN_KUTENN = 1
    // 0001 0110 0010 0000	TOUTEN_PERIOD = 2
    // 0001 0111 0010 0000	COMMA_KUTENN = 3
    // 0: ，．
    // 1: 、。
    // 2: 、．
    // 3: ，。

    // ---- ウィンドウ切替・タイトル変更の通知（SetWinEventHook） ----
    // ポーリング（timer）に加えて、OSからの通知でも MonitorActiveWindow を呼ぶ。
    //  ・EVENT_SYSTEM_FOREGROUND  : 前面のウィンドウが切り替わった瞬間
    //  ・EVENT_OBJECT_NAMECHANGE  : 前面ウィンドウのタイトルが変わった瞬間
    // WINEVENT_OUTOFCONTEXT なので、他プロセスにDLLは入らない。コールバックは、フックを入れたUIスレッドで呼ばれる。
    // タイマーは止めない。IMEの変換モードを戻す処理（カタカナ等 → ひらがな）や、無入力の判定が、時間経過で動くため。
    // 通知が来る環境ではタイマーの間隔（intervalTime）を長くしても、切替への反応は遅れない。
    private const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
    private const uint EVENT_OBJECT_NAMECHANGE = 0x800C;
    private const uint WINEVENT_OUTOFCONTEXT = 0x0000;
    private const int OBJID_WINDOW = 0;
    private const int CHILDID_SELF = 0;
    private const int WinEventMinGapMs = 16;     // 通知への反応は待たずに行う。ただし直前の処理からこの時間以内に届いた通知は、この時間が過ぎてから1回にまとめる
    private const uint EVENT_OBJECT_FOCUS = 0x8005;   // フォーカスの移動（入力欄をクリックしたとき、など）
    private const uint GA_ROOT = 2;
    private const int WinEventRetryMs = 30;           // 反映できなかったときの再試行の間隔（最初の WinEventFastRetries 回）。切替直後のIMEの準備を短い間隔で待つ
    private const int WinEventFastRetries = 10;       // 30ms × 10回 = 0.3秒。これで反映できなければ、あとはポーリング（timer）に任せる

    private delegate void WinEventProc(IntPtr hWinEventHook, uint eventType, IntPtr hwnd,
        int idObject, int idChild, uint dwEventThread, uint dwmsEventTime);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc,
        WinEventProc lpfnWinEventProc, uint idProcess, uint idThread, uint dwFlags);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool UnhookWinEvent(IntPtr hWinEventHook);

    [DllImport("user32.dll")]
    private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

    private WinEventProc winEventProc;           // フックの間、GCに回収されないよう保持しておく
    private IntPtr foregroundHook = IntPtr.Zero;
    private IntPtr nameChangeHook = IntPtr.Zero;
    private IntPtr focusHook = IntPtr.Zero;
    private System.Windows.Forms.Timer winEventTimer;
    private int winEventRetryCount;
    private long lastWindowCheckTick;
    // 直前の MonitorActiveWindow が、前面のウィンドウへIMEの設定をまだ反映できていない（IMEが無効・応答なし・設定の失敗）とき true。
    // 起動直後は入力欄がなくIMEが無効で、入力欄をクリックして初めて有効になるアプリがある。反映できるまで、再試行を続けるために使う
    private static bool windowCheckPending;
    // 前面のウィンドウでIMEが「無効」になったのを見たら true。IMEが有効に戻ったとき、タイトルが同じでも、IMEの設定をもう一度反映する。
    // 切替の通知は早く届くので、アプリがIMEの設定を終える前の一時的な状態へ反映してしまうことがある（ClassiNy など）。
    // 入力欄をクリックするとIMEのコンテキストが作り直され、閉じた状態に戻る。そのときに反映し直すために使う
    private static bool imeContextLost;
    private static IntPtr offConfirmedFocus;   // IMEが「無効」ではなくオフだと確認済みの入力欄
    // 切替の直後は、アプリ側の初期化でIMEの状態が戻されることがある（「名前を付けて保存」ダイアログなど）。
    // 反映してからこの時間内は、状態が目標と違っていれば設定し直す。これより後の変更は、利用者の操作とみなす
    private static int ReapplyGraceMs = 500;        // 設定 ReapplyGraceMs
    // IME共有モードの猶予時間。短時間の利用者の操作を戻さないように短くする。
    // アプリがIMEを戻すより短いと、その状態を共有状態に取り込むので、実機（Firefoxの保存ダイアログなど）で調整する
    private static int SharedImeGraceMs = 300;      // 設定 SharedImeGraceMs
    private static IntPtr reapplyWindow;
    private static IntPtr appliedFocus;   // 最後に設定を反映した入力欄（フォーカス先）
    // IMEオン/オフのモードで、設定を反映したことがある入力欄。戻ったときは利用者の切り替えを残す
    private static readonly HashSet<IntPtr> visitedFocus = new HashSet<IntPtr>();
    private static int visitedMode;   // visitedFocus を記録したときのモード
    private static long reapplyUntil;
    private static bool reapplyWantOn;

    // UIスレッドで呼ぶ。失敗してもポーリングだけで動き続ける
    private void InstallWinEventHooks()
    {
        winEventTimer = new System.Windows.Forms.Timer();
        winEventTimer.Interval = WinEventMinGapMs;
        winEventTimer.Tick += WinEventTimer_Tick;

        winEventProc = OnWinEvent;
        foregroundHook = SetWinEventHook(EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_FOREGROUND,
            IntPtr.Zero, winEventProc, 0, 0, WINEVENT_OUTOFCONTEXT);
        int fgError = foregroundHook == IntPtr.Zero ? Marshal.GetLastWin32Error() : 0;
        nameChangeHook = SetWinEventHook(EVENT_OBJECT_NAMECHANGE, EVENT_OBJECT_NAMECHANGE,
            IntPtr.Zero, winEventProc, 0, 0, WINEVENT_OUTOFCONTEXT);
        int nameError = nameChangeHook == IntPtr.Zero ? Marshal.GetLastWin32Error() : 0;
        focusHook = SetWinEventHook(EVENT_OBJECT_FOCUS, EVENT_OBJECT_FOCUS,
            IntPtr.Zero, winEventProc, 0, 0, WINEVENT_OUTOFCONTEXT);
        int focusError = focusHook == IntPtr.Zero ? Marshal.GetLastWin32Error() : 0;

        if (foregroundHook != IntPtr.Zero && nameChangeHook != IntPtr.Zero && focusHook != IntPtr.Zero)
        {
            AppLog.Info("ウィンドウ切替・タイトル変更・フォーカス移動の通知を開始しました");
        }
        else
        {
            AppLog.Warn($"ウィンドウの通知を開始できませんでした（切替: {(foregroundHook != IntPtr.Zero ? "成功" : "エラー " + fgError)}、タイトル: {(nameChangeHook != IntPtr.Zero ? "成功" : "エラー " + nameError)}、フォーカス: {(focusHook != IntPtr.Zero ? "成功" : "エラー " + focusError)}）。ポーリングのみで動作します");
        }
    }

    private void UninstallWinEventHooks()
    {
        winEventTimer?.Stop();
        if (foregroundHook != IntPtr.Zero)
        {
            UnhookWinEvent(foregroundHook);
            foregroundHook = IntPtr.Zero;
        }
        if (nameChangeHook != IntPtr.Zero)
        {
            UnhookWinEvent(nameChangeHook);
            nameChangeHook = IntPtr.Zero;
        }
        if (focusHook != IntPtr.Zero)
        {
            UnhookWinEvent(focusHook);
            focusHook = IntPtr.Zero;
        }
    }

    // OSからの通知。ここで MonitorActiveWindow まで行う（切替の瞬間に割り込むため、待たない）
    private void OnWinEvent(IntPtr hWinEventHook, uint eventType, IntPtr hwnd,
        int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
    {
        if (IsSuspended)
        {
            return;
        }
        if (eventType == EVENT_OBJECT_NAMECHANGE)
        {
            // ウィンドウ自身の名前の変更で、かつ前面のウィンドウのものだけを扱う（他は大量に届く）
            if (idObject != OBJID_WINDOW || idChild != CHILDID_SELF || hwnd == IntPtr.Zero || hwnd != GetForegroundWindow())
            {
                return;
            }
        }
        else if (eventType == EVENT_OBJECT_FOCUS)
        {
            // 前面のウィンドウの中（入力欄などの子ウィンドウを含む）へフォーカスが移ったときだけ扱う
            if (hwnd == IntPtr.Zero || GetAncestor(hwnd, GA_ROOT) != GetForegroundWindow())
            {
                return;
            }
        }
        Debug.WriteLine($"WinEvent:{(eventType == EVENT_SYSTEM_FOREGROUND ? "前面切替" : eventType == EVENT_OBJECT_FOCUS ? "フォーカス移動" : "タイトル変更")} ハンドル:0x{hwnd.ToInt64():X}");
        RequestWindowCheck();
    }

    // 通知を受けたときに呼ぶ（UIスレッド）。直前の処理から WinEventMinGapMs 以上たっていれば、その場で MonitorActiveWindow を呼ぶ。
    // それより短い間隔で届いた通知は、WinEventMinGapMs が過ぎてから1回にまとめる
    private void RequestWindowCheck()
    {
        if (winEventTimer == null)
        {
            return;
        }
        winEventRetryCount = 0;
        long elapsed = Environment.TickCount64 - lastWindowCheckTick;
        if (elapsed >= WinEventMinGapMs)
        {
            RunWindowCheck();
        }
        else
        {
            winEventTimer.Stop();
            winEventTimer.Interval = (int)Math.Max(1, WinEventMinGapMs - elapsed);
            winEventTimer.Start();
        }
    }

    private void WinEventTimer_Tick(object sender, EventArgs e)
    {
        RunWindowCheck();
    }

    private void RunWindowCheck()
    {
        winEventTimer.Stop();
        if (IsSuspended)
        {
            return;
        }
        lastWindowCheckTick = Environment.TickCount64;
        MonitorActiveWindow();
        // まだ反映できていなければ、短い間隔で WinEventFastRetries 回までやり直す。
        // それでも反映できなければ、ここでは打ち切る。ポーリング（timer）が intervalTime ごとに同じ判定をしていて、
        // 反映できるまで（入力欄をクリックしてIMEが有効になるまで）続けてくれる。新しい通知が来たときは、数え直す。
        // PassList・タイトルが空のウィンドウは「反映しないもの」なので、そもそも再試行しない
        if (windowCheckPending && winEventRetryCount < WinEventFastRetries)
        {
            winEventRetryCount++;
            winEventTimer.Interval = WinEventRetryMs;
            winEventTimer.Start();
        }
    }

    public ResidentTest()
    {
        this.ShowInTaskbar = false;
        currentInstance = this;
        this.setComponents();
        this.timer = new System.Windows.Forms.Timer();
        this.timer.Interval = imeInterval;
        this.timer.Tick += new EventHandler(Timer_Tick);
        this.timer.Start();
        InstallWinEventHooks();
    }

    // フォームのハンドルができたら、設定に合わせてカタカナ・ひらがなキーの監視を始める
    // （キーが押されたときの処理を、BeginInvoke でUIスレッドへ渡すため、ハンドルが必要）
    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        SyncKanaKeyWatcher();
    }

    // 設定（KanaKeySuspend、SuspendKey）に合わせて、キーの監視を開始・停止する・キーを切り替える。
    // 使わない設定のときは、キーボードフックそのものを入れない
    private void SyncKanaKeyWatcher()
    {
        if (!IsHandleCreated)
        {
            return; // ハンドルができたときに、OnHandleCreated がもう一度呼ぶ
        }
        bool needed = KanaKeyMode != 0 && !exiting;
        if (needed && kanaKeyWatcher == null)
        {
            kanaKeyWatcher = new KanaKeyWatcher(suspendKey, () =>
            {
                try
                {
                    if (IsHandleCreated)
                    {
                        BeginInvoke(new Action(OnKanaKeyPressed));
                    }
                }
                catch (InvalidOperationException)
                {
                    // 終了処理中（ObjectDisposedException も、これに含まれる）
                }
            });
            kanaKeyWatcher.Start();
        }
        else if (needed && kanaKeyWatcher.Key != suspendKey)
        {
            // 設定でキーが変わったときは、フックを入れたまま、監視するキーだけ切り替える
            kanaKeyWatcher.Key = suspendKey;
            AppLog.Info($"一時停止キーを変更しました（{SuspendKeyInfo.Label(suspendKey)}）");
        }
        else if (!needed && kanaKeyWatcher != null)
        {
            kanaKeyWatcher.Dispose();
            kanaKeyWatcher = null;
            AppLog.Info("一時停止キーの監視を停止しました");
        }
    }

    // 設定値が不正な場合に確認ダイアログを表示する。
    // 「初期値にする」: ひな形の値をAlwaysIME.dll.configへ書き戻して続行(呼び出し元の
    //                   GetSetting()がメモリ上でもひな形の値を使う)。
    // 「設定を確認」  : AlwaysIME.dll.configを既定のアプリで開き、閉じたら設定を
    //                   再読み込みして最初からやり直す。
    private static void HandleInvalidConfigValue(string settingKey)
    {
        using (var dialog = new ConfigWarningDialog($"{settingKey}の設定が間違っています。"))
        {
            DialogResult result = dialog.ShowDialog();
            if (result == DialogResult.Yes)
            {
                // 初期値にする
                UpdateConfigDefaultValue(settingKey);
            }
            else
            {
                // 設定を確認する
                OpenConfigFileAndReload();
            }
        }
    }

    // 指定した設定項目の値をAlwaysIME.dll.config上でひな形の値に書き換える
    private static void UpdateConfigDefaultValue(string settingKey)
    {
        if (!ConfigStore.Defaults.TryGetValue(settingKey, out string defaultValue))
        {
            return;
        }

        try
        {
            var map = new ExeConfigurationFileMap { ExeConfigFilename = ConfigStore.FilePath };
            Configuration config = ConfigurationManager.OpenMappedExeConfiguration(map, ConfigurationUserLevel.None);

            if (config.AppSettings.Settings[settingKey] != null)
            {
                config.AppSettings.Settings[settingKey].Value = defaultValue;
            }
            else
            {
                config.AppSettings.Settings.Add(settingKey, defaultValue);
            }

            config.Save(ConfigurationSaveMode.Modified);
            ConfigurationManager.RefreshSection("appSettings");
        }
        catch (Exception ex)
        {
            MessageBox.Show("設定ファイルへの書き込みに失敗しました: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // AlwaysIME.dll.configを既定のアプリケーションで開き、閉じられたら設定を
    // 再読み込みして最初からやり直す。再読み込みに成功した場合は
    // ConfigReloadRequestedExceptionを送出し、呼び出し元に残る古い状態の
    // 処理(不正値のままの続行部分)を打ち切る。
    private static void OpenConfigFileAndReload()
    {
        string configFilePath = ConfigStore.FilePath;

        try
        {
            Process editorProcess = Process.Start(new ProcessStartInfo
            {
                FileName = configFilePath,
                UseShellExecute = true
            });

            if (editorProcess != null)
            {
                // エディタが閉じられるまで待機
                editorProcess.WaitForExit();

                // 変更後の内容を反映して最初からやり直す
                ConfigurationManager.RefreshSection("appSettings");
                InitializeAppConfig();

                // 上のInitializeAppConfig()で最新状態まで処理済みのため、
                // 呼び出し元(古い設定値のまま処理を続けようとしている箇所)を打ち切る
                throw new ConfigReloadRequestedException();
            }
        }
        catch (ConfigReloadRequestedException)
        {
            throw;
        }
        catch (Exception ex)
        {
            MessageBox.Show("設定ファイルを開けませんでした: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // 設定値が不正なときに「初期値にする」か「設定を確認」かを選択させるダイアログ
    private class ConfigWarningDialog : Form
    {
        public ConfigWarningDialog(string message)
        {
            float UIScale;
            using (Graphics graphics = Graphics.FromHwnd(IntPtr.Zero))
                UIScale = graphics.DpiX / 96;
            this.Font = UiFont.Create((int)(9 * Math.Pow(UIScale, 1.0 / 3.0)));
            this.Text = "AlwaysIME";
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Size = new Size((int)(400 * UIScale), (int)(170 * UIScale));

            Label messageLabel = new Label();
            messageLabel.Text = message + "\n初期値にするか、設定を確認してください。";
            messageLabel.Location = new Point((int)(20 * UIScale), (int)(20 * UIScale));
            messageLabel.Size = new Size((int)(360 * UIScale), (int)(60 * UIScale));

            Button defaultButton = new Button();
            defaultButton.Text = "初期値にする(&D)";
            defaultButton.Size = new Size((int)(160 * UIScale), (int)(32 * UIScale));
            defaultButton.Location = new Point((int)(30 * UIScale), (int)(95 * UIScale));
            defaultButton.DialogResult = DialogResult.Yes;

            Button checkButton = new Button();
            checkButton.Text = "設定を確認(&C)";
            checkButton.Size = new Size((int)(160 * UIScale), (int)(32 * UIScale));
            checkButton.Location = new Point((int)(205 * UIScale), (int)(95 * UIScale));
            checkButton.DialogResult = DialogResult.No;

            if (darkModeEnabled)
            {
                this.BackColor = Color.FromArgb(32, 32, 32);
                this.ForeColor = Color.White;
                defaultButton.BackColor = Color.FromArgb(55, 55, 55);
                defaultButton.ForeColor = Color.White;
                defaultButton.FlatStyle = FlatStyle.Flat;
                checkButton.BackColor = Color.FromArgb(55, 55, 55);
                checkButton.ForeColor = Color.White;
                checkButton.FlatStyle = FlatStyle.Flat;
            }

            this.Controls.Add(messageLabel);
            this.Controls.Add(defaultButton);
            this.Controls.Add(checkButton);
            this.AcceptButton = defaultButton;
            this.CancelButton = defaultButton;
        }
    }

    // 設定の再読み込みが発生したことを示すための内部シグナル用例外。
    // 「設定を確認」でエディタを閉じた後に最新状態で処理をやり直した場合、
    // 呼び出し元に残っている古い状態の処理を打ち切るために使う。
    private class ConfigReloadRequestedException : Exception { }

    public static void InitializeAppConfig()
    {
        try
        {
            InitializeAppConfigCore();
            // ログの設定（出力の有無、レベル、サイズ）を反映する
            AppLog.ReloadSettings();
            // 一時停止キーの監視を、設定に合わせて開始・停止する・キーを切り替える
            currentInstance?.SyncKanaKeyWatcher();
            // トレイメニューの「一時停止（N分）」「しばらく停止（N分）」の分数を、設定に合わせる
            currentInstance?.UpdateSuspendMenu();
        }
        catch (ConfigReloadRequestedException)
        {
            // 内部でInitializeAppConfig()を再実行済みのため、
            // ここでは何もせず古い状態の処理を終了する。
        }
    }

    // 設定ファイルの値を、メモリ上の状態へ反映する。
    // 先頭で「クリア状態」(null / [0, 0] / 未設定)に戻してから、検証済みの値だけを反映する。
    // 既定値はここに持たない。ファイルに無い値・不正な値は GetSetting() がひな形の値で扱う。
    private static void InitializeAppConfigCore()
    {
        // ---- クリア状態 ----
        List[PassArray] = null;
        List[ImeOffArray] = null;
        List[ImeOffTitleArray] = null;
        List[RemoveUpdateTagArray] = null;
        List[ImeOffClassArray] = null;
        List[FirstOffFixArray] = null;
        val[ConfigPunctuation] = [0, 0];
        val[ConfigSpaceWidth] = [0, 0];
        keyPath[ConfigPunctuation] = @"Software\Microsoft\IME\15.0\IMEJP\MSIME";
        valueName[ConfigPunctuation] = "option1";
        valueType[ConfigPunctuation] = RegistryValueKind.DWord;
        keyPath[ConfigSpaceWidth] = @"Software\Microsoft\IME\15.0\IMEJP\MSIME";
        valueName[ConfigSpaceWidth] = "InputSpace";
        valueType[ConfigSpaceWidth] = RegistryValueKind.DWord;

        // ---- 設定値の反映 ----
        string buff = GetSetting("AlwaysIMEMode").ToLowerInvariant();
        if (buff == "off")
        {
            // 互換設定
            ImeModeGlobal = IMEMODE_GLOBAL;
        }
        else if (buff == "on")
        {
            ImeModeGlobal = IMEMODE_ON;
        }
        else
        {
            ImeModeGlobal = int.Parse(buff, System.Globalization.CultureInfo.InvariantCulture);
        }
        darkModeEnabled = ResolveDarkMode(GetSetting("Theme"));
        List[PassArray] = SplitList(GetSetting("PassList"));
        List[ImeOffArray] = SplitList(GetSetting("ImeOffList"));
        List[ImeOffTitleArray] = SplitList(GetSetting("ImeOffTitle"));
        List[ImeOffClassArray] = SplitList(GetSetting("ImeOffClass"));
        List[FirstOffFixArray] = SplitList(GetSetting("FirstOffFixList"));
        List[RemoveUpdateTagArray] = SplitList(GetSetting("UpdateTag"));
        imeInterval = ParseInt(GetSetting("intervalTime"));
        ReapplyGraceMs = ParseInt(GetSetting("ReapplyGraceMs"));
        SharedImeGraceMs = ParseInt(GetSetting("SharedImeGraceMs"));
        SuspendFewInterval = ParseInt(GetSetting("SuspendFewTime"));
        SuspendInterval = ParseInt(GetSetting("SuspendTime"));
        KanaKeyMode = ParseInt(GetSetting("KanaKeySuspend"));
        suspendKey = SuspendKeyInfo.Parse(GetSetting("SuspendKey"));
        SuspendImeMode = ParseInt(GetSetting("SuspendIme"));
        noKeyInputInterval = (int)Math.Round(ParseDouble(GetSetting("NoKeyInputTime")) * 60 * 1000);

        // MS-IME入力設定(スペース/句読点切替)の有効/無効
        // "0" のときだけ、レジストリへの書き込みと切替を行わない。
        bool msImeSwitchActive = GetSetting("MsImeSwitch") != "0";
        buff = GetSetting("Punctuation");
        if (buff.Length > 0 && msImeSwitchActive && TryParseConfigPair(buff, 3, out int punctInit, out int punctTarget))
        {
            int temp = 0x7FFCFFFF & (int)ReadRegistryValue(RegistryHive.CurrentUser, keyPath[ConfigPunctuation], valueName[ConfigPunctuation], valueType[ConfigPunctuation]);
            val[ConfigPunctuation] = [temp | punctInit << 16, temp | punctTarget << 16];
            SetPunctuationMode = val[ConfigPunctuation][0];
            if (val[ConfigPunctuation][0] == 0 && val[ConfigPunctuation][1] == 0)
            {
                /* Nothing to do */
            }
            else
            {
                if (WriteRegistryValue(RegistryHive.CurrentUser, keyPath[ConfigPunctuation], valueName[ConfigPunctuation], SetPunctuationMode, valueType[ConfigPunctuation]))
                {
                    Debug.WriteLine($"句読点の初期化をしました");
                }
                else
                {
                    AppLog.Warn("Failed to write registry.");
                }
            }
        }
        buff = GetSetting("SpaceWidth");
        if (buff.Length > 0 && msImeSwitchActive && TryParseConfigPair(buff, 2, out int spaceInit, out int spaceTarget))
        {
            val[ConfigSpaceWidth] = [spaceInit, spaceTarget];
            SetSpaceMode = val[ConfigSpaceWidth][0];
            if (val[ConfigSpaceWidth][0] == 0 && val[ConfigSpaceWidth][1] == 0)
            {
                /* Nothing to do */
            }
            else
            {
                if (WriteRegistryValue(RegistryHive.CurrentUser, keyPath[ConfigSpaceWidth], valueName[ConfigSpaceWidth], SetSpaceMode, valueType[ConfigSpaceWidth]))
                {
                    Debug.WriteLine($"スペースの初期化をしました");
                }
                else
                {
                    AppLog.Warn("Failed to write registry.");
                }
            }
        }
        buff = GetSetting("KeyAssignment");
        if (buff.Length > 0)
        {
            ApplyKeyAssignment(buff == "1");
        }
        else
        {
            // 管理対象外になった場合は元の設定に戻す
            RestoreKeyAssignment();
        }
        AppExitEndEnabled = GetSetting("AppExitEnd") == "1";
    }

    // 設定値を取得する。戻り値は必ず ConfigSchema の検証を通った値（空欄は、空欄を許すキーだけ）。
    //  ・ファイルにキーが無い     : ひな形の値を使う
    //  ・値が不正（手編集など）   : 確認ダイアログを出す。「初期値にする」ならひな形の値を書き戻して使い、
    //                               「設定を確認」なら編集後に再読み込みして、この処理は打ち切る
    private static string GetSetting(string key)
    {
        string raw = ConfigurationManager.AppSettings[key];
        if (raw == null)
        {
            AppLog.Warn($"設定ファイルにキーが無いため、ひな形の値を使います: {key}");
            return ConfigStore.Defaults[key];
        }
        string reason = ConfigSchema.Check(key, raw);
        if (reason == null)
        {
            return raw;
        }
        AppLog.Warn($"設定値が不正です: {key} = \"{raw}\"（{reason}）");
        HandleInvalidConfigValue(key);
        return ConfigStore.Defaults[key];
    }

    // 配色（テーマ）の設定値から、ダークで表示するかを決める。
    //  system : Windows のアプリのテーマ（ライト/ダーク）に合わせる
    //  light  : 常にライト
    //  dark   : 常にダーク
    internal static bool ResolveDarkMode(string theme)
    {
        switch ((theme ?? "").Trim().ToLowerInvariant())
        {
            case "dark":
                return true;
            case "system":
                return IsSystemDarkMode();
            default:
                return false;
        }
    }

    // Windows の「アプリのモード」がダークか。取得できない場合（古いWindowsなど）はライトとみなす
    private static bool IsSystemDarkMode()
    {
        try
        {
            object value = Registry.GetValue(
                @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
                "AppsUseLightTheme", null);
            return value is int appsUseLightTheme && appsUseLightTheme == 0;
        }
        catch (Exception ex)
        {
            AppLog.Warn("システムのテーマを取得できませんでした。ライトで表示します", ex);
            return false;
        }
    }

    // GetSetting() で検証済みの値だけを渡すこと
    private static int ParseInt(string s) => int.Parse(s, System.Globalization.CultureInfo.InvariantCulture);
    private static double ParseDouble(string s) => double.Parse(s, System.Globalization.CultureInfo.InvariantCulture);
    private static string[] SplitList(string s) => s.Length > 0 ? s.Split(separator, StringSplitOptions.RemoveEmptyEntries) : null;

    // ============================================================
    // MS-IME入力設定
    // ============================================================

    // "初期値,切替先" 形式の設定値が、未設定("0,0"/空)以外になっているか
    internal static bool IsMsImePairConfigured(string buff)
    {
        if (string.IsNullOrWhiteSpace(buff))
            return false;
        return buff.Replace(" ", "") != "0,0";
    }

    // "初期値,切替先" 形式の設定値を解析する(各値は 0～max)
    internal static bool TryParseConfigPair(string buff, int max, out int init, out int target)
    {
        init = 0;
        target = 0;
        if (string.IsNullOrEmpty(buff))
            return false;
        string[] parts = buff.Split(',');
        return parts.Length == 2
            && int.TryParse(parts[0], out init) && init >= 0 && init <= max
            && int.TryParse(parts[1], out target) && target >= 0 && target <= max;
    }

    // MS-IMEのレジストリ値(DWORD)を読み取る。読み取れない場合は null
    internal static int? ReadMsImeDword(string name)
    {
        try
        {
            object value = ReadRegistryValue(RegistryHive.CurrentUser, MsImeRegistryPath, name, RegistryValueKind.DWord);
            return value is int intValue ? intValue : null;
        }
        catch (Exception ex)
        {
            AppLog.Warn($"ReadMsImeDword({name}) failed", ex);
            return null;
        }
    }

    // 「変換キー」→IME-ON / 「無変換キー」→IME-OFF の割り当てを有効化・無効化する
    private static void ApplyKeyAssignment(bool enable)
    {
        if (ImeEnvironment.GetStatus() == ImeEnvironment.Status.CompatMode)
        {
            LegacyKeyAssignment.Apply(enable);
            return;
        }
        if (!keyAssignmentRecorded)
        {
            origKeyAssignment = ReadMsImeDword("IsKeyAssignmentEnabled") ?? -1;
            keyAssignmentRecorded = true;
        }
        bool ok;
        if (enable)
        {
            ok = WriteRegistryValue(RegistryHive.CurrentUser, MsImeRegistryPath, "IsKeyAssignmentEnabled", 1, RegistryValueKind.DWord);
            ok &= WriteRegistryValue(RegistryHive.CurrentUser, MsImeRegistryPath, "KeyAssignmentHenkan", 0, RegistryValueKind.DWord);   // 「変換キー」 → IME-ON
            ok &= WriteRegistryValue(RegistryHive.CurrentUser, MsImeRegistryPath, "KeyAssignmentMuhenkan", 1, RegistryValueKind.DWord); // 「無変換キー」 → IME-OFF
        }
        else
        {
            ok = WriteRegistryValue(RegistryHive.CurrentUser, MsImeRegistryPath, "IsKeyAssignmentEnabled", 0, RegistryValueKind.DWord);
        }
        if (ok)
        {
            Debug.WriteLine($"キー割り当てを{(enable ? "有効" : "無効")}にしました");
        }
        else
        {
            AppLog.Warn("Failed to write registry.");
        }
    }

    // キー割り当てを変更前の値に戻す
    private static void RestoreKeyAssignment()
    {
        LegacyKeyAssignment.Restore();
        if (!keyAssignmentRecorded)
            return;
        WriteRegistryValue(RegistryHive.CurrentUser, MsImeRegistryPath, "IsKeyAssignmentEnabled", origKeyAssignment >= 0 ? origKeyAssignment : 0, RegistryValueKind.DWord);
        keyAssignmentRecorded = false;
    }

    // スペース/句読点を初期値に戻す(切替が有効な場合のみ)
    // 設定の再読み込み前に呼ぶことで、無効化・値変更時にレジストリが切替先のまま残らないようにする
    private static void RestoreMsImeSwitchValues()
    {
        if (val[ConfigPunctuation] != null && val[ConfigPunctuation][0] != val[ConfigPunctuation][1])
        {
            WriteRegistryValue(RegistryHive.CurrentUser, keyPath[ConfigPunctuation], valueName[ConfigPunctuation], val[ConfigPunctuation][0], valueType[ConfigPunctuation]);
        }
        if (val[ConfigSpaceWidth] != null && val[ConfigSpaceWidth][0] != val[ConfigSpaceWidth][1])
        {
            WriteRegistryValue(RegistryHive.CurrentUser, keyPath[ConfigSpaceWidth], valueName[ConfigSpaceWidth], val[ConfigSpaceWidth][0], valueType[ConfigSpaceWidth]);
        }
    }

    // 保存したMS-IME入力設定をレジストリとトレイメニューへ反映する(設定画面の「適用」用)
    internal static void ApplyMsImeSettings()
    {
        RestoreMsImeSwitchValues();
        InitializeAppConfig();
        currentInstance?.UpdateMsImeMenu();
    }

    // トレイメニューの句読点/スペース切替項目の表示・文言を現在の設定に合わせる
    private void UpdateMsImeMenu()
    {
        if (menuRegistration != null)
        {
            menuRegistration.Text = RegistrationLabel;
        }
        bool punctSwitch = val[ConfigPunctuation][0] != val[ConfigPunctuation][1];
        bool spaceSwitch = val[ConfigSpaceWidth][0] != val[ConfigSpaceWidth][1];
        // クリックしたときに適用される値を表示する
        int nextPunct = (SetPunctuationMode == val[ConfigPunctuation][0]) ? val[ConfigPunctuation][1] : val[ConfigPunctuation][0];
        int nextSpace = (SetSpaceMode == val[ConfigSpaceWidth][0]) ? val[ConfigSpaceWidth][1] : val[ConfigSpaceWidth][0];
        menuPunctuation.Text = "「" + PunctuationText[(nextPunct >> 16) & 0x3] + "」に切替(&P)";
        menuSpace.Text = SpaceWidthText[nextSpace] + "スペースに切替(&S)";
        menuPunctuation.Visible = punctSwitch;
        separatorPunct.Visible = punctSwitch;
        menuSpace.Visible = spaceSwitch;
        separatorSpace.Visible = spaceSwitch;
    }

    private void Close_Click(object sender, EventArgs e)
    {
        DialogResult result = MessageBox.Show("AlwaysIME を終了します。", "確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

        if (result == DialogResult.Yes)
        {
            ExitApplicationNow();
        }
    }
    // 終了の後始末（スペース・句読点・キー割り当てを戻す）をして、アプリを終了する。
    // メニューの「常駐の終了」（確認後）と、--exit の終了要求から呼ばれる。UIスレッドで呼ぶこと
    private bool exiting;
    internal void ExitApplicationNow()
    {
        if (exiting)
        {
            return;
        }
        exiting = true;
        if (val[ConfigPunctuation][0] != val[ConfigPunctuation][1])
        {
            SetPunctuationMode = val[ConfigPunctuation][1];
            Punctuation_Click(this, EventArgs.Empty);
        }
        if (val[ConfigSpaceWidth][0] != val[ConfigSpaceWidth][1])
        {
            SetSpaceMode = val[ConfigSpaceWidth][1];
            Space_Click(this, EventArgs.Empty);
        }
        RestoreKeyAssignment();
        UninstallWinEventHooks();
        kanaKeyWatcher?.Dispose();
        icon.Visible = false;
        icon.Dispose();
        DisposeIconCache();
        Application.Exit();
    }
    private void DisposeIconCache()
    {
        foreach (Icon cached in iconCache.Values.Distinct())
        {
            cached.Dispose();
        }

        iconCache.Clear();
    }
    // ダークモード用のトレイメニュー描画。
    // 標準のレンダラーはセパレーターを背景色と無関係に明るい灰色で描画するため、
    // 背景を塗りつぶしてからダーク向けの色で線を描画する。
    // 外枠も標準の色（明るい灰色）のままだと、ダークの背景と噛み合わず途切れて見えるため、
    // 背景・左端の列・外枠を同じ配色にそろえて、メニュー全体を一体に見せる。
    private sealed class DarkMenuRenderer : ToolStripProfessionalRenderer
    {
        private static readonly Color MenuBackColor = Color.FromArgb(32, 32, 32);
        private static readonly Color SeparatorColor = Color.FromArgb(96, 96, 96);
        private static readonly Color MenuBorderColor = Color.FromArgb(96, 96, 96);
        private static readonly Color MenuItemSelectedColor = Color.FromArgb(62, 62, 62);

        public DarkMenuRenderer() : base(new DarkMenuColorTable())
        {
        }

        // 標準の描画が参照する色もダーク向けにそろえる（左端の列のグラデーションや枠の色が明るく残らないようにする）
        private sealed class DarkMenuColorTable : ProfessionalColorTable
        {
            public override Color MenuBorder => MenuBorderColor;
            public override Color ToolStripDropDownBackground => MenuBackColor;
            public override Color ImageMarginGradientBegin => MenuBackColor;
            public override Color ImageMarginGradientMiddle => MenuBackColor;
            public override Color ImageMarginGradientEnd => MenuBackColor;
            // 選択中（マウスオーバー・キー選択）の項目の背景と枠
            public override Color MenuItemSelected => MenuItemSelectedColor;
            public override Color MenuItemBorder => MenuItemSelectedColor;
        }

        // メニュー全体を同じ背景色で塗る
        protected override void OnRenderToolStripBackground(ToolStripRenderEventArgs e)
        {
            using (var backBrush = new SolidBrush(MenuBackColor))
            {
                e.Graphics.FillRectangle(backBrush, e.AffectedBounds);
            }
        }

        // 外枠は四辺を同じ色・同じ太さで、最後に描く（左端の列や項目の背景に上書きされない）
        protected override void OnRenderToolStripBorder(ToolStripRenderEventArgs e)
        {
            if (e.ToolStrip is ToolStripDropDown)
            {
                Rectangle r = new Rectangle(0, 0, e.ToolStrip.Width - 1, e.ToolStrip.Height - 1);
                using (var borderPen = new Pen(MenuBorderColor))
                {
                    e.Graphics.DrawRectangle(borderPen, r);
                }
            }
            else
            {
                base.OnRenderToolStripBorder(e);
            }
        }

        // 標準では、チェックを置く左端の列が明るい色で塗られる。背景と同じ色にして、白いチェックを見えるようにする
        protected override void OnRenderImageMargin(ToolStripRenderEventArgs e)
        {
            using (var backBrush = new SolidBrush(MenuBackColor))
            {
                e.Graphics.FillRectangle(backBrush, e.AffectedBounds);
            }
        }

        protected override void OnRenderItemCheck(ToolStripItemImageRenderEventArgs e)
        {
            Rectangle r = e.ImageRectangle;
            var oldMode = e.Graphics.SmoothingMode;
            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using (var pen = new Pen(Color.White, 2f))
            {
                e.Graphics.DrawLines(pen, new[]
                {
                    new Point(r.Left + 3, r.Top + r.Height / 2),
                    new Point(r.Left + r.Width / 2 - 1, r.Bottom - 5),
                    new Point(r.Right - 3, r.Top + 4),
                });
            }
            e.Graphics.SmoothingMode = oldMode;
        }

        protected override void OnRenderSeparator(ToolStripSeparatorRenderEventArgs e)
        {
            Rectangle bounds = new Rectangle(Point.Empty, e.Item.Size);
            using (var backBrush = new SolidBrush(MenuBackColor))
            using (var linePen = new Pen(SeparatorColor))
            {
                e.Graphics.FillRectangle(backBrush, bounds);
                if (e.Vertical)
                {
                    int x = bounds.Width / 2;
                    e.Graphics.DrawLine(linePen, x, bounds.Top + 3, x, bounds.Bottom - 3);
                }
                else
                {
                    int y = bounds.Height / 2;
                    e.Graphics.DrawLine(linePen, bounds.Left + 4, y, bounds.Right - 4, y);
                }
            }
        }
    }

    private void setComponents()
    {
        using (Graphics graphics = Graphics.FromHwnd(IntPtr.Zero))
            iconsize = (int)(16 * graphics.DpiX / 96);
        icon = new NotifyIcon();
        icon.Icon = GetIcon(ICON_GREEN);
        icon.Visible = true;
        UpdateIconText();
        ContextMenuStrip menu = new ContextMenuStrip();

        suspendFewMenuItem = new ToolStripMenuItem();
        suspendFewMenuItem.Click += new EventHandler(SuspendFewMenuItem_Click);

        suspendMenuItem = new ToolStripMenuItem();
        suspendMenuItem.Click += new EventHandler(SuspendMenuItem_Click);

        resumeMenuItem = new ToolStripMenuItem();
        resumeMenuItem.Click += new EventHandler(ResumeMenuItem_Click);
        UpdateSuspendMenu();

        ToolStripSeparator separator1 = new ToolStripSeparator();

        ToolStripMenuItem updateModeMenuItem = new ToolStripMenuItem("IME Mode");
        ToolStripMenuItem menuItemModeOn = new ToolStripMenuItem("IMEオン");
        menuItemModeOn.Click += new EventHandler((sender, e) => ChangeAlwaysIMEModeAndSave(IMEMODE_ON));
        ToolStripMenuItem menuItemModeOff = new ToolStripMenuItem("IMEオフ");
        menuItemModeOff.Click += new EventHandler((sender, e) => ChangeAlwaysIMEModeAndSave(IMEMODE_OFF));
        ToolStripMenuItem menuItemModeGlobal = new ToolStripMenuItem("IME共有");
        menuItemModeGlobal.Click += new EventHandler((sender, e) => ChangeAlwaysIMEModeAndSave(IMEMODE_GLOBAL));

        ToolStripSeparator separator2 = new ToolStripSeparator();

        ToolStripMenuItem updateTimeMenuItem = new ToolStripMenuItem("更新間隔");
        ToolStripMenuItem menuInterval1 = new ToolStripMenuItem("高速（66 ms）");
        menuInterval1.Click += new EventHandler((sender, e) => ChangeIntervalAndSave(IntervalHighPerformance));
        ToolStripMenuItem menuInterval2 = new ToolStripMenuItem("標準（200 ms）");
        menuInterval2.Click += new EventHandler((sender, e) => ChangeIntervalAndSave(IntervalBalanced));
        ToolStripMenuItem menuInterval3 = new ToolStripMenuItem("低速（1000 ms）");
        menuInterval3.Click += new EventHandler((sender, e) => ChangeIntervalAndSave(IntervalDebug));

        ToolStripSeparator separator3 = new ToolStripSeparator();

        ToolStripMenuItem MenuItemShowConfig = new ToolStripMenuItem();
        MenuItemShowConfig.Text = "設定を表示(&C)";
        MenuItemShowConfig.Click += MenuItemShowConfig_Click;

        ToolStripMenuItem MenuItemRegistrationDialog = new ToolStripMenuItem();
        MenuItemRegistrationDialog.Text = RegistrationLabel; // モード変更時は UpdateMsImeMenu() で更新
        MenuItemRegistrationDialog.Click += MenuItemRegistrationDialog_Click;
        menuRegistration = MenuItemRegistrationDialog;

        ToolStripMenuItem MenuItemReload = new ToolStripMenuItem();
        MenuItemReload.Text = "設定の再読み込み";
        MenuItemReload.Click += MenuReload_Click;

        ToolStripSeparator separator4 = new ToolStripSeparator();
        separatorPunct = separator4;

        menuPunctuation = new ToolStripMenuItem();
        // menuPunctuation.Text = "句読点切替(&P)";
        menuPunctuation.Text = "「" + PunctuationText[(val[ConfigPunctuation][1] >> 16) & 0x3] + "」に切替(&P)";
        menuPunctuation.Click += new EventHandler((sender, e) =>
        {
            Punctuation_Click(sender, e);
            RestoreForegroundAfterMenu("Punctuation");
        });

        ToolStripSeparator separator5 = new ToolStripSeparator();
        separatorSpace = separator5;

        menuSpace = new ToolStripMenuItem();
        // menuSpace.Text = "スペース切替(&S)";
        menuSpace.Text = SpaceWidthText[val[ConfigSpaceWidth][1]] + "スペースに切替(&S)";

        menuSpace.Click += new EventHandler((sender, e) =>
        {
            Space_Click(sender, e);
            RestoreForegroundAfterMenu("Space");
        });

        ToolStripSeparator separator6 = new ToolStripSeparator();

        ToolStripMenuItem menuItem = new ToolStripMenuItem();
        menuItem.Text = "常駐の終了(&X)";
        menuItem.Click += new EventHandler(Close_Click);

        if (darkModeEnabled)
        {
            menu.Renderer = new DarkMenuRenderer();
            menuItemModeOn.BackColor = Color.FromArgb(32, 32, 32);
            menuItemModeOn.ForeColor = Color.White;
            menuItemModeOff.BackColor = Color.FromArgb(32, 32, 32);
            menuItemModeOff.ForeColor = Color.White;
            menuItemModeGlobal.BackColor = Color.FromArgb(32, 32, 32);
            menuItemModeGlobal.ForeColor = Color.White;
            menuInterval1.BackColor = Color.FromArgb(32, 32, 32);
            menuInterval1.ForeColor = Color.White;
            menuInterval2.BackColor = Color.FromArgb(32, 32, 32);
            menuInterval2.ForeColor = Color.White;
            menuInterval3.BackColor = Color.FromArgb(32, 32, 32);
            menuInterval3.ForeColor = Color.White;
            suspendFewMenuItem.BackColor = Color.FromArgb(32, 32, 32);
            suspendFewMenuItem.ForeColor = Color.White;
            suspendMenuItem.BackColor = Color.FromArgb(32, 32, 32);
            suspendMenuItem.ForeColor = Color.White;
            resumeMenuItem.BackColor = Color.FromArgb(32, 32, 32);
            resumeMenuItem.ForeColor = Color.White;
            updateModeMenuItem.BackColor = Color.FromArgb(32, 32, 32);
            updateModeMenuItem.ForeColor = Color.White;
            updateTimeMenuItem.BackColor = Color.FromArgb(32, 32, 32);
            updateTimeMenuItem.ForeColor = Color.White;
            MenuItemShowConfig.BackColor = Color.FromArgb(32, 32, 32);
            MenuItemShowConfig.ForeColor = Color.White;
            MenuItemRegistrationDialog.BackColor = Color.FromArgb(32, 32, 32);
            MenuItemRegistrationDialog.ForeColor = Color.White;
            MenuItemReload.BackColor = Color.FromArgb(32, 32, 32);
            MenuItemReload.ForeColor = Color.White;
            menuPunctuation.BackColor = Color.FromArgb(32, 32, 32);
            menuPunctuation.ForeColor = Color.White;
            menuSpace.BackColor = Color.FromArgb(32, 32, 32);
            menuSpace.ForeColor = Color.White;
            menuItem.BackColor = Color.FromArgb(32, 32, 32);
            menuItem.ForeColor = Color.White;
        }
        updateModeMenuItem.DropDownItems.Add(menuItemModeOn);
        updateModeMenuItem.DropDownItems.Add(menuItemModeOff);
        updateModeMenuItem.DropDownItems.Add(menuItemModeGlobal);
        updateTimeMenuItem.DropDownItems.Add(menuInterval1);
        updateTimeMenuItem.DropDownItems.Add(menuInterval2);
        updateTimeMenuItem.DropDownItems.Add(menuInterval3);
        // 選択中の項目にチェックを付ける。開く直前に現在の設定から決めるので、
        // 設定画面や設定ファイルの再読み込みで値が変わった場合も追従する
        updateModeMenuItem.DropDownOpening += (sender, e) =>
        {
            menuItemModeOn.Checked = ImeModeGlobal == IMEMODE_ON;
            menuItemModeOff.Checked = ImeModeGlobal == IMEMODE_OFF;
            menuItemModeGlobal.Checked = ImeModeGlobal == IMEMODE_GLOBAL;
        };
        updateTimeMenuItem.DropDownOpening += (sender, e) =>
        {
            // 3段階のどれにも当たらない値（設定画面で指定した値など）のときは、どれにもチェックを付けない
            menuInterval1.Checked = imeInterval == IntervalHighPerformance;
            menuInterval2.Checked = imeInterval == IntervalBalanced;
            menuInterval3.Checked = imeInterval == IntervalDebug;
        };
        menu.Items.Add(suspendFewMenuItem);
        menu.Items.Add(suspendMenuItem);
        menu.Items.Add(resumeMenuItem);
        menu.Items.Add(separator1);
        menu.Items.Add(updateModeMenuItem);
        if (!AppExitEndEnabled)
        {
            menu.Items.Add(separator6);
            menu.Items.Add(menuItem);
        }
        menu.Items.Add(separator2);
        menu.Items.Add(updateTimeMenuItem);
        menu.Items.Add(separator3);
        menu.Items.Add(MenuItemShowConfig);
        menu.Items.Add(MenuItemRegistrationDialog);
        menu.Items.Add(MenuItemReload);
        // 表示/非表示は UpdateMsImeMenu() で切り替える
        // (設定画面から有効/無効を変更したときに再起動なしで反映するため)
        menu.Items.Add(separator4);
        menu.Items.Add(menuPunctuation);
        menu.Items.Add(separator5);
        menu.Items.Add(menuSpace);
        if (AppExitEndEnabled)
        {
            menu.Items.Add(separator6);
            menu.Items.Add(menuItem);
        }
        UpdateMsImeMenu();
        icon.ContextMenuStrip = menu;
    }
    public class DialogForm : Form
    {
        private Label titleLabel;
        private TextBox titleTextBox;
        private Label appLabel;
        private TextBox appTextBox;
        private RadioButton titleRadioButton;
        private RadioButton appRadioButton;
        private Button okButton;
        private Button cancelButton;

        public DialogForm()
        {
            InitializeDialogComponents();
        }

        private void InitializeDialogComponents()
        {
            float UIScale;
            using (Graphics graphics = Graphics.FromHwnd(IntPtr.Zero))
                UIScale = graphics.DpiX / 96;
            this.Font = UiFont.Create((int)(9 * Math.Pow(UIScale, 1.0 / 3.0)));
            this.Text = RegistrationLabel;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Size = new Size((int)(440 * UIScale), (int)(200 * UIScale));

            titleLabel = new Label();
            titleLabel.Text = "タイトル:";
            titleLabel.Size = new Size((int)(80 * UIScale), (int)(20 * UIScale));
            titleLabel.Location = new Point((int)(20 * UIScale), (int)(20 * UIScale));
            titleTextBox = new TextBox();
            titleTextBox.Location = new Point((int)(100 * UIScale), (int)(20 * UIScale));
            titleTextBox.Size = new Size((int)(300 * UIScale), (int)(20 * UIScale));
            titleTextBox.Text = RegistrationWindowTitle;
            appLabel = new Label();
            appLabel.Text = "アプリ名:";
            appLabel.Size = new Size((int)(80 * UIScale), (int)(20 * UIScale));
            appLabel.Location = new Point((int)(20 * UIScale), (int)(50 * UIScale));
            appTextBox = new TextBox();
            appTextBox.Location = new Point((int)(100 * UIScale), (int)(50 * UIScale));
            appTextBox.Size = new Size((int)(300 * UIScale), (int)(20 * UIScale));
            appTextBox.Text = RegistrationprocessName;
            titleRadioButton = new RadioButton();
            titleRadioButton.Text = "タイトル";
            titleRadioButton.Size = new Size((int)(90 * UIScale), (int)(30 * UIScale));
            titleRadioButton.Location = new Point((int)(100 * UIScale), (int)(80 * UIScale));
            appRadioButton = new RadioButton();
            appRadioButton.Text = "アプリ名";
            appRadioButton.Size = new Size((int)(90 * UIScale), (int)(30 * UIScale));
            appRadioButton.Location = new Point((int)(220 * UIScale), (int)(80 * UIScale));
            appRadioButton.Checked = true;
            okButton = new Button();
            okButton.Text = "登録(&R)";
            okButton.Size = new Size((int)(110 * UIScale), (int)(32 * UIScale));
            okButton.DialogResult = DialogResult.OK;
            okButton.Location = new Point((int)(100 * UIScale), (int)(110 * UIScale));
            okButton.Click += OkButton_Click;
            cancelButton = new Button();
            cancelButton.Text = "キャンセル(&C)";
            cancelButton.Size = new Size((int)(110 * UIScale), (int)(32 * UIScale));
            cancelButton.DialogResult = DialogResult.Cancel;
            cancelButton.Location = new System.Drawing.Point((int)(220 * UIScale), (int)(110 * UIScale));

            if (darkModeEnabled)
            {
                this.BackColor = Color.FromArgb(32, 32, 32);
                this.ForeColor = Color.White;
                titleTextBox.BackColor = Color.FromArgb(45, 45, 45);
                titleTextBox.ForeColor = Color.White;
                appTextBox.BackColor = Color.FromArgb(45, 45, 45);
                appTextBox.ForeColor = Color.White;
                okButton.BackColor = Color.FromArgb(55, 55, 55);
                okButton.ForeColor = Color.White;
                cancelButton.BackColor = Color.FromArgb(55, 55, 55);
                cancelButton.ForeColor = Color.White;
            }

            this.Controls.Add(titleLabel);
            this.Controls.Add(titleTextBox);
            this.Controls.Add(appLabel);
            this.Controls.Add(appTextBox);
            this.Controls.Add(titleRadioButton);
            this.Controls.Add(appRadioButton);
            this.Controls.Add(okButton);
            this.Controls.Add(cancelButton);
        }
        private void OkButton_Click(object sender, EventArgs e)
        {
            bool isTitle = titleRadioButton.Checked;
            string value = isTitle ? titleTextBox.Text : appTextBox.Text;
            if (string.IsNullOrWhiteSpace(value))
            {
                // 空の正規表現は全てのタイトルに一致してしまうため、登録しない
                return;
            }

            try
            {
                if (isTitle)
                {
                    // タイトルは正規表現として照合される。区切り文字「,」はRegex.Escapeでは
                    // エスケープされず、設定値の分割で壊れるため \x2C に置き換える
                    string pattern = Regex.Escape(value).Replace(",", "\\x2C");
                    AddToImeList(ImeOffTitleArray, "ImeOffTitle", pattern);
                }
                else
                {
                    AddToImeList(ImeOffArray, "ImeOffList", value);
                }
            }
            catch (Exception ex)
            {
                AppLog.Warn($"登録に失敗しました: {ex.Message}");
                Debug.WriteLine("登録に失敗：" + ex);
            }
        }

        // 指定の一覧へ追加し、設定ファイルへ保存する。
        // ・一覧が空のとき List[...] は null なので、null を許容する
        // ・設定ファイルにキーが無いとき Settings[key] は null なので、キーを追加する
        private static void AddToImeList(int arrayIndex, string key, string entry)
        {
            List<string> list = new List<string>(List[arrayIndex] ?? Array.Empty<string>());
            list.Add(entry);
            List[arrayIndex] = list.Distinct().ToArray();
            string buff = string.Join(",", List[arrayIndex]);

            Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
            KeyValueConfigurationElement element = config.AppSettings.Settings[key];
            if (element == null)
            {
                config.AppSettings.Settings.Add(key, buff);
            }
            else
            {
                element.Value = buff;
            }
            config.Save(ConfigurationSaveMode.Modified);
            ConfigurationManager.RefreshSection("appSettings");
            Debug.WriteLine($"{key}に追加：{buff}");
        }
    }
    private void MenuItemRegistrationDialog_Click(object sender, EventArgs e)
    {
        using (var dialog = new DialogForm())
        {
            dialog.ShowDialog();
        }
    }
    private void MenuItemShowConfig_Click(object sender, EventArgs e)
    {
        bool restart = false;
        using (var configForm = new ConfigForm())
        {
            if (configForm.ShowDialog() == DialogResult.OK)
            {
                // 設定を保存した場合は再読み込みして即時反映する
                ConfigurationManager.RefreshSection("appSettings");
                InitializeAppConfig();
                UpdateMsImeMenu();
                this.timer.Interval = imeInterval;
                restart = configForm.RestartRequested;
            }
        }
        // 「テーマ」の「保存して再起動」。設定画面を閉じてから再起動する
        if (restart)
        {
            MainWindow.RestartApplication();
        }
    }

    private void MenuReload_Click(object sender, EventArgs e)
    {
        string configFilePath = ConfigStore.FilePath;
        try
        {
            // app.configを既定のアプリケーションで開く
            Process editorProcess = Process.Start(new ProcessStartInfo
            {
                FileName = configFilePath,
                UseShellExecute = true
            });

            if (editorProcess != null)
            {
                // プロセスの終了を待機する
                editorProcess.WaitForExit();

                // appSettingsセクションを再読み込み
                ConfigurationManager.RefreshSection("appSettings");
                RestoreMsImeSwitchValues();
                InitializeAppConfig();
                UpdateMsImeMenu();
                this.timer.Interval = imeInterval;
                // メニュー - 終了の位置も再起動後に有効
                MessageBox.Show("設定を反映しました。\n※配色（テーマ）は再起動後に有効。", "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("設定の再読み込みに失敗しました: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
    private void Punctuation_Click(object sender, EventArgs e)
    {
        int newValue;
        if (SetPunctuationMode == val[ConfigPunctuation][0])
        {
            newValue = val[ConfigPunctuation][1];
            menuPunctuation.Text = "「" + PunctuationText[(val[ConfigPunctuation][0] >> 16) & 0x3] + "」に切替(&P)";
        }
        else
        {
            newValue = val[ConfigPunctuation][0];
            menuPunctuation.Text = "「" + PunctuationText[(val[ConfigPunctuation][1] >> 16) & 0x3] + "」に切替(&P)";
        }
        if (WriteRegistryValue(RegistryHive.CurrentUser, keyPath[ConfigPunctuation], valueName[ConfigPunctuation], newValue, valueType[ConfigPunctuation]))
        {
            switch ((newValue >> 16) & 0x3)
            {
                case IME_COMMA_PERIOD:
                    Debug.WriteLine($"句読点を「{PunctuationText[IME_COMMA_PERIOD]}」にしました 0x{newValue:X8}");
                    break;
                case IME_TOUTEN_KUTENN:
                    Debug.WriteLine($"句読点を「{PunctuationText[IME_TOUTEN_KUTENN]}」にしました 0x{newValue:X8}");
                    break;
                case IME_TOUTEN_PERIOD:
                    Debug.WriteLine($"句読点を「{PunctuationText[IME_TOUTEN_PERIOD]}」にしました 0x{newValue:X8}");
                    break;
                case IME_COMMA_KUTENN:
                    Debug.WriteLine($"句読点を「{PunctuationText[IME_COMMA_KUTENN]}」にしました 0x{newValue:X8}");
                    break;
                default:
                    /* Nothing to do */
                    break;
            }
            SetPunctuationMode = newValue;
        }
        else
        {
            AppLog.Warn("Failed to write registry.");
        }
    }
    private void Space_Click(object sender, EventArgs e)
    {
        int newValue;
        if (SetSpaceMode == val[ConfigSpaceWidth][0])
        {
            newValue = val[ConfigSpaceWidth][1];
            menuSpace.Text = SpaceWidthText[val[ConfigSpaceWidth][0]] + "スペースに切替(&S)";
        }
        else
        {
            newValue = val[ConfigSpaceWidth][0];
            menuSpace.Text = SpaceWidthText[val[ConfigSpaceWidth][1]] + "スペースに切替(&S)";
        }
        if (WriteRegistryValue(RegistryHive.CurrentUser, keyPath[ConfigSpaceWidth], valueName[ConfigSpaceWidth], newValue, valueType[ConfigSpaceWidth]))
        {
            switch (newValue)
            {
                case IME_AUTO_WIDTH_SPACE:
                    Debug.WriteLine($"スペースを現在の入力モードにしました");
                    break;
                case IME_FULL_WIDTH_SPACE:
                    Debug.WriteLine($"スペースを常に{SpaceWidthText[IME_FULL_WIDTH_SPACE]}にしました");
                    break;
                case IME_HALF_WIDTH_SPACE:
                    Debug.WriteLine($"スペースを常に{SpaceWidthText[IME_HALF_WIDTH_SPACE]}にしました");
                    break;
                default:
                    /* Nothing to do */
                    break;
            }
            SetSpaceMode = newValue;
        }
        else
        {
            AppLog.Warn("Failed to write registry.");
        }
    }
    private void ResumeMenuItem_Click(object sender, EventArgs e)
    {
        Resume("クリック");
    }
    private async void SuspendFewMenuItem_Click(object sender, EventArgs e)
    {
        await SuspendAsync(TimeSpan.FromMinutes(SuspendFewInterval), "クリック");
    }
    private async void SuspendMenuItem_Click(object sender, EventArgs e)
    {
        await SuspendAsync(TimeSpan.FromMinutes(SuspendInterval), "クリック");
    }

    // 一時停止キー（SuspendKey で選んだキー。既定は「カタカナ・ひらがな・ローマ字キー」）が押されたとき（UIスレッドで呼ぶ）。キー自体の動作（IMEの切り替え）は妨げない。
    //  動作中: 設定（KanaKeySuspend）で選んだ「一時停止」または「しばらく停止」の時間だけ、自動制御を止める
    //  停止中: 再開する（メニューの「一時停止」「しばらく停止」で止めた場合も同じ）
    private void OnKanaKeyPressed()
    {
        if (exiting || KanaKeyMode == 0)
        {
            return;
        }
        if (IsSuspended)
        {
            Resume(SuspendKeyInfo.Label(suspendKey));
        }
        else
        {
            int minutes = KanaKeyMode == 1 ? SuspendFewInterval : SuspendInterval;
            _ = SuspendAsync(TimeSpan.FromMinutes(minutes), SuspendKeyInfo.Label(suspendKey), true);
        }
    }

    // 自動制御を止め、指定の時間が過ぎたら自動で再開する。
    // すでに止めている間に呼ばれたときは、前の待機を取り消して、時間を数え直す。
    // fromKey: 一時停止キーから呼ばれた場合は true（IME設定の対象を、押した時点の前面ウィンドウに固定する）
    private async Task SuspendAsync(TimeSpan duration, string trigger, bool fromKey = false)
    {
        CancellationTokenSource previous = suspendCts;
        var cts = new CancellationTokenSource();
        suspendCts = cts;
        suspendUntil = DateTime.Now + duration;
        previous?.Cancel();
        previous?.Dispose();

        this.timer.Stop();
        SetIcon(ICON_ORANGE);
        UpdateIconText();
        UpdateSuspendMenu();
        AppLog.Info($"{trigger}により、{duration.TotalMinutes}分間一時停止します({suspendUntil}まで)");
        _ = ApplySuspendImeAsync(cts, fromKey);

        try
        {
            await Task.Delay(duration, cts.Token);
        }
        catch (OperationCanceledException)
        {
            // 再開された、または時間が数え直された。後始末は、取り消した側が済ませている
            return;
        }

        // 待機が終わっても、その直前に再開や数え直しが済んでいたら何もしない
        if (!ReferenceEquals(suspendCts, cts))
        {
            return;
        }
        suspendCts = null;
        cts.Dispose();
        this.timer.Start();
        RequestWindowCheck();   // 再開の直後に、いまの前面ウィンドウへ合わせる
        SetIcon(ICON_GREEN);
        UpdateIconText();
        UpdateSuspendMenu();
        AppLog.Info("時間が経過したため、再開しました");
    }

    // 一時停止に入るときに、設定（SuspendIme）に従って、IMEをオフ / オンへ直接セットする（切り替えではない）。
    // 少し待ってから行う理由:
    //  ・キーで止めたとき、キー本来の動作（「カタカナ・ひらがな・ローマ字」ならIMEオン）が、このあとに届くため
    //  ・メニューで止めたとき、メニューが閉じて、元のウィンドウへフォーカスが戻るのを待つため
    // 待つ間に再開や数え直しがあったときは、何もしない
    // fromKey が true（一時停止キー）のとき:
    //  ・押した時点の前面ウィンドウを覚え、待機後に変わっていたら、IMEは操作しない（切り替え先のIMEを触らないため）
    //  ・押した時点で、前面がこのアプリ自身のウィンドウ（設定画面など）なら、IMEは操作しない
    //  ・前面ウィンドウを戻す処理は行わない（キーを押す時点で、入力先が前面にあるため。ウィンドウには触れない）
    private async Task ApplySuspendImeAsync(CancellationTokenSource cts, bool fromKey)
    {
        if (SuspendImeMode != 1 && SuspendImeMode != 2)
        {
            return;
        }
        // フォーカスが戻ったかを確認するための情報（Debug出力のみ。ウィンドウタイトルはログファイルへ書かない）
        IntPtr foregroundBefore = GetForegroundWindow();
        Debug.WriteLine($"[SuspendIme] 停止直後の前面ウィンドウ: {DescribeWindow(foregroundBefore)}");
        if (fromKey && (foregroundBefore == IntPtr.Zero || GetProcessIdOf(foregroundBefore) == (uint)Environment.ProcessId))
        {
            Debug.WriteLine("[SuspendIme] キー押下時の前面がこのアプリ自身（または無し）のため、IMEは操作しません");
            return;
        }

        try
        {
            await Task.Delay(SuspendImeKeyDelayMs, cts.Token);
        }
        catch (OperationCanceledException)
        {
            Debug.WriteLine("[SuspendIme] 待機中に再開または数え直しがあったため、IMEは操作しません");
            return;
        }
        if (!ReferenceEquals(suspendCts, cts) || exiting)
        {
            Debug.WriteLine("[SuspendIme] 待機後に停止状態が変わっていたため、IMEは操作しません");
            return;
        }

        IntPtr foregroundAfter = GetForegroundWindow();
        Debug.WriteLine($"[SuspendIme] 待機後の前面ウィンドウ: {DescribeWindow(foregroundAfter)}");
        if (fromKey && foregroundAfter != foregroundBefore)
        {
            AppLog.Info("一時停止キーを押したあとに前面のウィンドウが変わったため、IMEは操作しませんでした");
            return;
        }

        // メニューから止めたときは、AlwaysIME自身の（見えない）ウィンドウが前面のまま残る。
        // そのままでは、AlwaysIME自身のIMEを操作してしまうため、直前に使っていたウィンドウへ前面を戻す
        if (!fromKey)
        {
            try
            {
                if (!await RestoreExternalForegroundAsync("SuspendIme", cts.Token))
                {
                    AppLog.Warn("一時停止時のIME設定: 元のウィンドウへ前面を戻せなかったため、IMEは操作しません");
                    return;
                }
            }
            catch (OperationCanceledException)
            {
                Debug.WriteLine("[SuspendIme] 前面を戻す間に再開または数え直しがあったため、IMEは操作しません");
                return;
            }
            if (!ReferenceEquals(suspendCts, cts) || exiting)
            {
                return;
            }
        }

        bool wantOn = SuspendImeMode == 2;
        IntPtr wnd = GetFocusedImeWindow("一時停止時のIME設定", out IntPtr focus);
        if (wnd == IntPtr.Zero)
        {
            return;
        }
        Debug.WriteLine($"[SuspendIme] IME操作の対象フォーカス: {DescribeWindow(focus)}");

        IntPtr foregroundAtSet = GetForegroundWindow();
        TryGetImeOpen(wnd, out bool wasOn);
        bool ok = TrySetImeOpen(wnd, wantOn, out bool isOn);
        Debug.WriteLine($"[SuspendIme] IMEウィンドウ=0x{wnd.ToInt64():X} 設定前={(wasOn ? "オン" : "オフ")} 目標={(wantOn ? "オン" : "オフ")} 設定後={(isOn ? "オン" : "オフ")} 応答={(ImeSendFailed ? "なし" : "あり")}");

        // 設定した直後は目標の状態でも、IME側で遅れて処理されるキー本来の動作で、戻されることがある。
        // 少し待ってもう一度確認し、違っていれば1回だけ再設定する
        try
        {
            await Task.Delay(SuspendImeRecheckDelayMs, cts.Token);
        }
        catch (OperationCanceledException)
        {
            Debug.WriteLine("[SuspendIme] 再確認の待機中に再開または数え直しがあったため、再確認しません");
            return;
        }
        if (!ReferenceEquals(suspendCts, cts) || exiting)
        {
            return;
        }
        if (GetForegroundWindow() != foregroundAtSet)
        {
            // 入力先が変わった。別のアプリのIMEは触らない
            Debug.WriteLine("[SuspendIme] 再確認の前に前面ウィンドウが変わったため、再確認しません");
            ReportSuspendIme(ok, false, wantOn);
            return;
        }
        IntPtr wnd2 = GetFocusedImeWindow("一時停止時のIME再確認", out _);
        if (wnd2 == IntPtr.Zero)
        {
            ReportSuspendIme(ok, false, wantOn);
            return;
        }
        bool nowOk = TryGetImeOpen(wnd2, out bool nowOn) && nowOn == wantOn;
        bool resent = false;
        if (!nowOk)
        {
            Debug.WriteLine($"[SuspendIme] 再確認: 状態が目標と違うため、再設定します（現在={(nowOn ? "オン" : "オフ")}）");
            resent = true;
            nowOk = TrySetImeOpen(wnd2, wantOn, out nowOn);
            Debug.WriteLine($"[SuspendIme] 再設定後={(nowOn ? "オン" : "オフ")} 応答={(ImeSendFailed ? "なし" : "あり")}");
        }
        ReportSuspendIme(nowOk, resent, wantOn);
    }

    // 一時停止に入ってから、IMEを直接セットするまでの待ち時間（ミリ秒）。
    // キー本来の動作（「カタカナ・ひらがな・ローマ字」ならIMEオン）が先に届くのを待つための時間。
    // 短くすると、押した直後の入力の取りこぼしは減るが、IMEオンに上書きされやすくなる
    // （上書きされた場合は、下の再確認で再設定される）。長くすると、その逆になる
    private const int SuspendImeKeyDelayMs = 150;

    // IMEをセットしてから、状態を再確認するまでの待ち時間（ミリ秒）。
    // 遅れて処理されたキー本来の動作でIMEの状態が戻されていないかを確かめ、戻っていたら1回だけ再設定する
    private const int SuspendImeRecheckDelayMs = 200;

    private static void ReportSuspendIme(bool success, bool resent, bool wantOn)
    {
        string state = wantOn ? "オン" : "オフ";
        if (success)
        {
            AppLog.Info(resent
                ? $"一時停止に合わせて、IMEを{state}にしました（再設定しました）"
                : $"一時停止に合わせて、IMEを{state}にしました");
        }
        else
        {
            AppLog.Warn($"一時停止時に、IMEを{state}にできませんでした");
        }
    }

    // 入力先（フォーカスのあるウィンドウ）のIMEのウィンドウを得る。得られなければ IntPtr.Zero
    private static IntPtr GetFocusedImeWindow(string tag, out IntPtr focus)
    {
        focus = IntPtr.Zero;
        GUITHREADINFO gti = new GUITHREADINFO();
        gti.cbSize = Marshal.SizeOf(gti);
        if (!GetGUIThreadInfo(0, ref gti))
        {
            AppLog.Warn($"{tag}: GetGUIThreadInfo failed");
            return IntPtr.Zero;
        }
        focus = gti.hwndFocus;
        IntPtr wnd = ImmGetDefaultIMEWnd(gti.hwndFocus);
        if (wnd == IntPtr.Zero)
        {
            AppLog.Warn($"{tag}: IMEのウィンドウを取得できませんでした");
        }
        return wnd;
    }

    // IMEのオン/オフを読む。応答がなければ false（isOpen は信用しない）
    private static bool TryGetImeOpen(IntPtr wnd, out bool isOpen)
    {
        ImeSendFailed = false;
        isOpen = SendMessage(wnd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0;
        return !ImeSendFailed;
    }

    // IMEのオン/オフを設定して、読み直す。応答があり、目標の状態になっていれば true
    private static bool TrySetImeOpen(IntPtr wnd, bool wantOn, out bool isOn)
    {
        ImeSendFailed = false;
        SendMessage(wnd, WM_IME_CONTROL, (IntPtr)IMC_SETOPENSTATUS, wantOn ? (IntPtr)1 : IntPtr.Zero);
        isOn = SendMessage(wnd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0;
        return !ImeSendFailed && isOn == wantOn;
    }

    // トレイメニューを操作したあと、AlwaysIME自身の（見えない）ウィンドウが前面に残っていたら、
    // 直前に使っていた外部アプリのウィンドウへ、前面を戻す。
    //  戻り値: 戻す必要がなかった、または戻せた場合は true。戻せなかった場合は false
    //  （戻す先が無い・閉じられた・最小化されている、または、前面にならなかった）
    private static async Task<bool> RestoreExternalForegroundAsync(string tag, CancellationToken token)
    {
        IntPtr foreground = GetForegroundWindow();
        if (GetProcessIdOf(foreground) != (uint)Environment.ProcessId)
        {
            return true;   // すでに、外部のアプリが前面にある
        }
        IntPtr last = lastExternalWindow;
        Debug.WriteLine($"[{tag}] このアプリ自身が前面です。戻す先: {DescribeWindow(last)}");
        if (last == IntPtr.Zero || !IsWindow(last) || !IsWindowVisible(last) || IsIconic(last))
        {
            Debug.WriteLine($"[{tag}] 戻す先のウィンドウが見つかりません");
            return false;
        }
        SetForegroundWindow(last);
        for (int i = 0; i < 10 && GetForegroundWindow() != last; i++)
        {
            await Task.Delay(30, token);
        }
        bool restored = GetForegroundWindow() == last;
        if (restored)
        {
            await Task.Delay(50, token);   // フォーカスが落ち着くのを待つ
        }
        Debug.WriteLine($"[{tag}] 前面を戻した後: {DescribeWindow(GetForegroundWindow())} / {(restored ? "戻りました" : "戻れませんでした")}");
        return restored;
    }

    // スペース・句読点の切替メニューを押したあとに、前面を元のウィンドウへ戻す。
    // メニューが閉じるのを少し待ってから行う
    private async void RestoreForegroundAfterMenu(string tag)
    {
        try
        {
            await Task.Delay(150);
            if (exiting)
            {
                return;
            }
            if (!await RestoreExternalForegroundAsync(tag, CancellationToken.None))
            {
                AppLog.Warn("メニュー操作のあと、元のウィンドウへ前面を戻せませんでした");
            }
        }
        catch (Exception ex)
        {
            AppLog.Warn($"メニュー操作のあと、前面を戻す処理に失敗しました: {ex.Message}");
        }
    }

    // 直前に使っていた「外部のアプリ」のウィンドウ（メニューから止めたとき、前面を戻す先）。
    // このアプリ自身のウィンドウと、タスクバー・通知領域まわりのウィンドウは対象にしない
    private static IntPtr lastExternalWindow;
    private static readonly HashSet<string> ShellWindowClasses = new HashSet<string>(StringComparer.Ordinal)
    {
        "Shell_TrayWnd",                          // タスクバー
        "Shell_SecondaryTrayWnd",                 // 2枚目以降のモニターのタスクバー
        "NotifyIconOverflowWindow",               // 通知領域のオーバーフロー（Windows 10）
        "TopLevelWindowForOverflowXamlIsland",    // 通知領域のオーバーフロー（Windows 11）
    };

    // 監視のたびに呼ぶ。前面が外部のアプリなら、そのウィンドウを覚える
    private static void TrackExternalForeground()
    {
        IntPtr h = GetForegroundWindow();
        if (h == IntPtr.Zero || h == lastExternalWindow)
        {
            return;
        }
        uint pid = GetProcessIdOf(h);
        if (pid == 0 || pid == (uint)Environment.ProcessId)
        {
            return;
        }
        var cls = new char[256];
        int length = GetClassName(h, cls, cls.Length);
        if (length > 0 && ShellWindowClasses.Contains(new string(cls, 0, length)))
        {
            return;
        }
        lastExternalWindow = h;
    }

    // Debug出力用。ウィンドウのハンドル、プロセス名、タイトルを1行にまとめる
    private static string DescribeWindow(IntPtr hWnd)
    {
        if (hWnd == IntPtr.Zero)
        {
            return "なし(0x0)";
        }
        string process = "?";
        uint pid = GetProcessIdOf(hWnd);
        if (pid != 0)
        {
            try
            {
                process = Process.GetProcessById((int)pid).ProcessName;
            }
            catch (Exception)
            {
                // すでに終了している、またはアクセスできない
            }
        }
        var title = new char[256];
        int length = GetWindowText(hWnd, title, title.Length);
        string windowTitle = length > 0 ? new string(title, 0, length) : "";

        return $"0x{hWnd.ToInt64():X} pid={pid} {process} 「{windowTitle}」";
    }

    // ウィンドウを持つプロセスのIDを返す。取得できないときは 0
    private static uint GetProcessIdOf(IntPtr hWnd)
    {
        if (hWnd == IntPtr.Zero)
        {
            return 0;
        }
        return GetWindowThreadProcessId(hWnd, out uint pid) != 0 ? pid : 0;
    }

    // 停止中なら再開する（待機中の自動再開も取り消す）。停止していなければ何もしない
    private void Resume(string trigger)
    {
        CancellationTokenSource cts = suspendCts;
        if (cts == null)
        {
            return;
        }
        suspendCts = null;
        cts.Cancel();
        cts.Dispose();
        this.timer.Start();
        RequestWindowCheck();   // 再開の直後に、いまの前面ウィンドウへ合わせる
        SetIcon(ICON_GREEN);
        UpdateIconText();
        UpdateSuspendMenu();
        AppLog.Info($"{trigger}により再開しました");
    }

    // トレイメニューの一時停止関連の項目を、現在の状態と設定値に合わせる（UIスレッドで呼ぶ）。
    //  動作中: 「一時停止（N分）」「しばらく停止（N分）」を表示し、「再開」は隠す
    //  停止中: 「再開」だけを表示する
    // N は SuspendFewTime / SuspendTime の値。設定を反映し直したときにも呼ぶ（メニューの作成前は何もしない）
    private void UpdateSuspendMenu()
    {
        if (suspendFewMenuItem == null || suspendMenuItem == null || resumeMenuItem == null)
        {
            return;
        }
        suspendFewMenuItem.Text = $"一時停止(&D)（{SuspendFewInterval}分）";
        suspendMenuItem.Text = $"しばらく停止(&W)（{SuspendInterval}分）";
        resumeMenuItem.Text = "再開(&R)";
        bool suspended = IsSuspended;
        suspendFewMenuItem.Visible = !suspended;
        suspendMenuItem.Visible = !suspended;
        resumeMenuItem.Visible = suspended;
    }

    // トレイアイコンにカーソルを合わせたときの表示。一時停止中は、再開する時刻も示す
    private void UpdateIconText()
    {
        string name = AppLog.IsElevatedProcess ? "AlwaysIME（管理者）" : "AlwaysIME";
        icon.Text = IsSuspended ? $"{name} 一時停止中（{suspendUntil:H:mm}まで）" : name;
    }
    private void ChangeAlwaysIMEModeAndSave(int mode)
    {
        // App.config の更新
        Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
        config.AppSettings.Settings["AlwaysIMEMode"].Value = mode.ToString(CultureInfo.InvariantCulture);
        config.Save(ConfigurationSaveMode.Modified);
        ConfigurationManager.RefreshSection("appSettings");

        ImeModeGlobal = mode;
        UpdateMsImeMenu();
    }
    private void ChangeIntervalAndSave(int interval)
    {
        // App.config の更新
        Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
        config.AppSettings.Settings["intervalTime"].Value = interval.ToString(CultureInfo.InvariantCulture);
        config.Save(ConfigurationSaveMode.Modified);
        ConfigurationManager.RefreshSection("appSettings");

        // タイマーのインターバルを変更（imeInterval も更新する。一時停止からの再開時に timer.Interval へ戻す値のため）
        imeInterval = interval;
        this.timer.Interval = interval;
    }
    private void Timer_Tick(object sender, EventArgs e)
    {
        if (IsSuspended)
        {
            return;
        }
        MonitorActiveWindow();
    }
    private void SetIcon(int param)
    {
        if (previousIconColor != param)
        {
            icon.Icon = GetIcon(param);
        }
        previousIconColor = param;
    }
    // アイコンは色ごとに1度だけ読み込む。読み込めないときは、状態の違いが分かる別のアイコンで代用する
    // （一時停止の色が出せなくても、アプリは止めない）
    private Icon GetIcon(int color)
    {
        if (iconCache.TryGetValue(color, out Icon cached))
        {
            return cached;
        }
        string file = color switch
        {
            ICON_GRAY => "Gray.ico",
            ICON_ORANGE => "Orange.ico",
            _ => "Green.ico",
        };
        Icon loaded;
        try
        {
            loaded = new Icon("Resources\\" + file, iconsize, iconsize);
        }
        catch (Exception ex)
        {
            AppLog.Warn($"アイコンを読み込めません: {file}", ex);
            loaded = color == ICON_GREEN ? SystemIcons.Application
                : GetIcon(color == ICON_ORANGE ? ICON_GRAY : ICON_GREEN);
        }
        iconCache[color] = loaded;
        return loaded;
    }
    private bool CheckforegroundprocessName(int param)
    {
        if (List[param] != null)
        {
            if (!string.IsNullOrEmpty(foregroundprocessName))
            {
                for (int i = 0; i < List[param].Length; i++)
                {
                    if (foregroundprocessName.Equals(List[param][i], StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
        }
        return false;
    }
    // 初回IMEオフ補正。applied は、今回の監視で通常のIME設定を行ったかどうか。
    // PassList、タイトルが空、IMEが「無効」の場合は、呼び出し前に MonitorActiveWindow を抜けている
    private void ApplyFirstOffFix(bool applied)
    {
        if (!CheckforegroundprocessName(FirstOffFixArray))
        {
            return;
        }
        // いまの目標がオンのときだけ扱う（オフの一覧に載っている場合などは何もしない）
        bool listed = CheckforegroundprocessName(ImeOffArray) || MatchesImeOffRule();
        bool wantOn = ImeModeGlobal == IMEMODE_OFF
            ? listed
            : !listed && (ImeModeGlobal != IMEMODE_GLOBAL || previousimeEnabled);
        if (!wantOn)
        {
            return;
        }

        var entry = GetFirstOffEntry(foregroundProcessId);
        if (entry.State == FirstOffState.NotApplied)
        {
            if (applied && lastImeSetOk && imeEnabled)
            {
                firstOffStates[foregroundProcessId] = (entry.Start, FirstOffState.WaitingOff);
                Debug.WriteLine($"[FirstOffFix] オンを反映しました。最初のオフを待ちます PID={foregroundProcessId}");
            }
        }
        // 通常の設定をした回は数えない（切替直後の戻りは、通常の再設定で直す）
        else if (entry.State == FirstOffState.WaitingOff && !applied && !imeEnabled)
        {
            ImeSendFailed = false;
            SetImePreset();
            if (!ImeSendFailed && imeEnabled)
            {
                firstOffStates[foregroundProcessId] = (entry.Start, FirstOffState.Done);
                AppLog.Info("初回IMEオフ補正: IMEをオンに戻しました");
            }
        }
    }

    // PIDの補正状態を得る。無ければ作る
    private static (DateTime Start, FirstOffState State) GetFirstOffEntry(int pid)
    {
        DateTime start = DateTime.MinValue;
        try
        {
            using Process process = Process.GetProcessById(pid);
            start = process.StartTime;
        }
        catch (Exception ex)
        {
            // 管理者権限のプロセスなどは取得できないことがある。PIDだけで扱う
            Debug.WriteLine($"[FirstOffFix] 開始時刻を取得できません: {ex.Message}");
        }
        if (firstOffStates.TryGetValue(pid, out var entry) && entry.Start == start)
        {
            return entry;
        }
        RemoveExitedFirstOffStates();
        bool startedBefore = start != DateTime.MinValue && start < ownStartTime;
        entry = (start, startedBefore ? FirstOffState.Done : FirstOffState.NotApplied);
        firstOffStates[pid] = entry;
        return entry;
    }

    // 終了したプロセスの状態を捨てる（項目を追加するときに掃除する）
    private static void RemoveExitedFirstOffStates()
    {
        var running = new HashSet<int>();
        foreach (Process process in Process.GetProcesses())
        {
            running.Add(process.Id);
            process.Dispose();
        }
        foreach (int pid in new List<int>(firstOffStates.Keys))
        {
            if (!running.Contains(pid))
            {
                firstOffStates.Remove(pid);
            }
        }
    }
    private bool CheckforegroundWindowTitleRegex(int param)
    {
        if (List[param] != null)
        {
            for (int i = 0; i < List[param].Length; i++)
            {
                if (Regex.IsMatch(foregroundWindowTitle, List[param][i]))
                {
                    return true;
                }
            }
        }
        return false;
    }
    // ImeOffClass の各項目は「アプリ名:クラス名の正規表現」。
    // 前面のアプリ名（実行ファイル名、拡張子なし。大文字小文字は区別しない）が一致し、
    // かつフォーカスのあるコントロールのクラス名が正規表現にマッチしたら true。
    // 区切りは最初の「:」だけ（正規表現の中に「:」があってもよい）
    private bool CheckFocusClassRegex()
    {
        if (List[ImeOffClassArray] == null || focusClassName.Length == 0 || string.IsNullOrEmpty(foregroundprocessName))
        {
            return false;
        }
        foreach (string entry in List[ImeOffClassArray])
        {
            int colon = entry.IndexOf(':');
            if (colon <= 0 || colon == entry.Length - 1)
            {
                continue;   // 形式が正しくない項目は無視する（設定ファイルの検証で警告される）
            }
            string app = entry.Substring(0, colon).Trim();
            if (!foregroundprocessName.Equals(app, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }
            try
            {
                if (Regex.IsMatch(focusClassName, entry.Substring(colon + 1)))
                {
                    return true;
                }
            }
            catch (ArgumentException)
            {
                // 正規表現が不正な項目は無視する
            }
        }
        return false;
    }
    // 「IMEオフ（モード2ではオン）にする」対象か。タイトルのパターン、またはフォーカス先のクラス名で判定する
    private bool MatchesImeOffRule()
    {
        return CheckforegroundWindowTitleRegex(ImeOffTitleArray) || focusClassMatchedNow;
    }
    private bool CheckRemoveUpdateTagRegex(int param)
    {
        string RegexforegroundWindowTitle = foregroundWindowTitle;
        if (List[param] != null)
        {
            if (!string.IsNullOrEmpty(foregroundWindowTitle))
            {
                for (int i = 0; i < List[param].Length; i++)
                {
                    RegexforegroundWindowTitle = Regex.Replace(RegexforegroundWindowTitle, List[RemoveUpdateTagArray][i], "").Trim();
                }
                if (RegexforegroundWindowTitle != foregroundWindowTitle)
                {
                    Debug.WriteLine($"foregroundWindowTitle:{foregroundWindowTitle}");
                    Debug.WriteLine($"previousWindowTitle--:{previousWindowTitle}");
                    Debug.WriteLine($"RegexWindowTitle-----:{RegexforegroundWindowTitle}");
                    Debug.WriteLine($"CheckRemoveUpdateTagRegex:{(previousWindowTitle == RegexforegroundWindowTitle ? "成功" : "失敗")}");
                    return true;
                }
            }
        }
        return false;
    }
    private void RemoveUpdateTagRegex()
    {
        if (List[RemoveUpdateTagArray] != null)
        {
            if (!string.IsNullOrEmpty(foregroundWindowTitle))
            {
                for (int i = 0; i < List[RemoveUpdateTagArray].Length; i++)
                {
                    foregroundWindowTitle = Regex.Replace(foregroundWindowTitle, List[RemoveUpdateTagArray][i], "").Trim();
                }
            }
        }
    }
    private void CheckLastKeyInput()
    {
        LASTINPUTINFO lastInputInfo = new LASTINPUTINFO();
        lastInputInfo.cbSize = (uint)Marshal.SizeOf(lastInputInfo);
        if (GetLastInputInfo(ref lastInputInfo))
        {
            uint idleMs = unchecked((uint)Environment.TickCount - lastInputInfo.dwTime);
            if (idleMs >= noKeyInputInterval)
            {
                // PassList のアプリは操作しない（ImeOffClass に一致するときは、通常の判定と同じく優先する）
                if (!noKeyInput && (!CheckforegroundprocessName(PassArray) || focusClassMatchedNow))
                {
                    Debug.WriteLine($"{noKeyInputInterval / 1000}秒間キーボードやマウス入力がありません");
                    // メインの判定と同じ基準で復元する（アプリ名とタイトルの両方を見る）。
                    // モード2では一覧が「オンにする例外」なので、オフ/オンを逆にする
                    bool listed = CheckforegroundprocessName(ImeOffArray)
                        || MatchesImeOffRule();
                    bool wantOff = ListMeansOn ? !listed : listed;
                    if (wantOff)
                    {
                        SetImeOffList();
                    }
                    else if (ImeModeGlobal == IMEMODE_GLOBAL)
                    {
                        SetImeGlobal();   // 別のウィンドウへの切り替えと同じく、共有状態を復元する
                    }
                    else
                    {
                        SetImePreset();
                    }
                    noKeyInput = true;
                }
            }
            else
            {
                noKeyInput = false;
            }
        }
    }

    private void SetImeGlobal()
    {
        if (previousimeEnabled)
        {
            SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETOPENSTATUS, (IntPtr)1);
            imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);
            if (imeEnabled)
            {
                EnsureNativeMode();
                Debug.WriteLine("IMEを有効にしました");
                changeIme = true;
                imeContextLost = false;
            }
            else
            {
                AppLog.Warn("IMEが有効になりません");
                changeIme = false;
            }
        }
        else
        {
            SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETOPENSTATUS, IntPtr.Zero);
            imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);
            if (!imeEnabled)
            {
                Debug.WriteLine("IMEを無効にしました");
                changeIme = true;
                imeContextLost = false;
            }
            else
            {
                AppLog.Warn("IMEが無効になりません");
                changeIme = false;
            }
        }
        lastImeSetOk = (imeEnabled == previousimeEnabled);
    }
    private void SetImeOffList()
    {
        // previousWindowTitle：更新 previousimeEnabled：そのまま
        SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETOPENSTATUS, IntPtr.Zero);
        imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);
        if (!imeEnabled)
        {
            Debug.WriteLine("SetImeOffList：IMEを無効にしました");
            changeIme = false;
            previousWindowTitle = foregroundWindowTitle;
            imeContextLost = false;
        }
        else
        {
            AppLog.Warn("SetImeOffList：IMEが無効になりません");
            changeIme = false;
        }
        lastImeSetOk = !imeEnabled;
    }
    // 開いていても変換モードが0なら、ひらがなにする（Copilot Keyboardの手動オフはこの状態になる）
    private void EnsureNativeMode()
    {
        ImeSendFailed = false;
        int mode = SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETCONVERSIONMODE, IntPtr.Zero);
        if (!ImeSendFailed && mode == IME_CMODE_DISABLED)
        {
            SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETCONVERSIONMODE, (IntPtr)CModeMS_Hiragana);
            mode = SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETCONVERSIONMODE, IntPtr.Zero);
        }
        if (!ImeSendFailed)
        {
            imeConvMode = mode;
            Debug.WriteLine($"オン反映後の status code:{mode}");
        }
    }
    private void SetImePreset()
    {
        SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETOPENSTATUS, (IntPtr)1);
        imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);
        if (imeEnabled)
        {
            EnsureNativeMode();
            Debug.WriteLine("IMEを有効にしました");
            changeIme = true;
            imeContextLost = false;
        }
        else
        {
            AppLog.Warn("IMEが有効になりません");
            changeIme = false;
        }
        lastImeSetOk = imeEnabled;
    }
    static object ReadRegistryValue(RegistryHive hive, string keyPath, string valueName, RegistryValueKind valueType)
    {
        using (var regKey = RegistryKey.OpenBaseKey(hive, RegistryView.Default).OpenSubKey(keyPath))
        {
            if (regKey != null)
            {
                object value = regKey.GetValue(valueName, null);
                if (value != null && regKey.GetValueKind(valueName) == valueType)
                {
                    return value;
                }
            }
        }
        return null;
    }
    static bool WriteRegistryValue(RegistryHive hive, string keyPath, string valueName, object value, RegistryValueKind valueType)
    {
        try
        {
            using (var regKey = RegistryKey.OpenBaseKey(hive, RegistryView.Default).CreateSubKey(keyPath))
            {
                if (regKey != null)
                {
                    regKey.SetValue(valueName, value, valueType);
                    return true;
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error writing registry value: {ex.Message}");
        }
        return false;
    }
    // デバッグ出力専用：直前のフォアグラウンドウィンドウと比べて、どう遷移したかを返す。呼ぶたびに「直前」を更新する
    static string TrackForegroundWindow(IntPtr handle, string processName)
    {
        string result;
        if (debugPreviousWindowHandle == IntPtr.Zero)
        {
            result = "初回";
        }
        else if (handle == debugPreviousWindowHandle)
        {
            result = "同じウィンドウ";
        }
        else if (string.Equals(processName, debugPreviousProcessName, StringComparison.OrdinalIgnoreCase))
        {
            result = $"同じアプリの別ウィンドウ(前:0x{debugPreviousWindowHandle.ToInt64():X})";
        }
        else
        {
            result = $"別のアプリへ移動(前:{debugPreviousProcessName} 0x{debugPreviousWindowHandle.ToInt64():X})";
        }
        debugPreviousWindowHandle = handle;
        debugPreviousProcessName = processName;
        return result;
    }
    // 半角カナ/全角英数/カタカナ モードを強制的に「ひらがな」モードに変更する
    void MonitorActiveWindow()
    {
        windowCheckPending = false;
        TrackExternalForeground();
        // IME状態の取得
        GUITHREADINFO gti = new GUITHREADINFO();
        gti.cbSize = Marshal.SizeOf(gti);

        if (!GetGUIThreadInfo(0, ref gti))
        {
            AppLog.Warn("GetGUIThreadInfo failed");
            windowCheckPending = true;
            // スタートアップやロック解除時に例外0x80004005が発生する
            //throw new System.ComponentModel.Win32Exception();
            return;
        }

        imwd = ImmGetDefaultIMEWnd(gti.hwndFocus);

        // フォーカス先のクラス名で判定する設定（ImeOffClass）があるときだけ、クラス名を取得する
        if (List[ImeOffClassArray] != null && List[ImeOffClassArray].Length > 0)
        {
            var classBuffer = new char[256];
            int length = gti.hwndFocus != IntPtr.Zero
                ? GetClassName(gti.hwndFocus, classBuffer, classBuffer.Length)
                : 0;

            focusClassName = length > 0
                ? new string(classBuffer, 0, length)
                : "";
        }
        else
        {
            focusClassName = "";
        }

        // IMEの有効/無効の状態を確認
        int prevImeConvMode = imeConvMode;
        bool prevImeEnabled = imeEnabled;
        ImeSendFailed = false;
        imeConvMode = SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETCONVERSIONMODE, IntPtr.Zero);
        imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);
        if (ImeSendFailed)
        {
            // 応答がない（固まっているアプリなど）。「IMEがオフ」とは区別して、今回の判定は見送る
            imeConvMode = prevImeConvMode;
            imeEnabled = prevImeEnabled;
            Debug.WriteLine("IMEから応答がなかったため、今回の判定は見送ります");
            windowCheckPending = true;
            return;
        }

        Debug.WriteLine($"{imeEnabled} status code:{imeConvMode}");
        // Copilot Keyboardはオフのときも「無効」と同じ値を返すことがあるので、開けるかどうかで見分ける
        if (!imeEnabled && imeConvMode == IME_CMODE_DISABLED)
        {
            if (gti.hwndFocus == IntPtr.Zero || gti.hwndFocus != offConfirmedFocus)
            {
                if (!TrySetImeOpen(imwd, true, out _))
                {
                    AppLog.Info("IMEが無効です");
                    windowCheckPending = true;   // 入力欄をクリックするとIMEが有効になるアプリがある。そのときに反映する
                    imeContextLost = true;       // 有効に戻ったときは、タイトルが同じでも反映し直す
                    changeIme = false;
                    SetIcon(ICON_GREEN);
                    return;
                }
                TrySetImeOpen(imwd, false, out _);   // 元に戻し、以降は通常の判定に任せる
                offConfirmedFocus = gti.hwndFocus;
            }
        }
        else
        {
            offConfirmedFocus = IntPtr.Zero;
        }

        // キーボードやマウス未入力ならIMEの状態を復元する
        CheckLastKeyInput();

        // アクティブウィンドウが変更された場合、IMEの状態を復元する
        IntPtr foregroundWindowHandle = GetForegroundWindow();
        if (foregroundWindowHandle != IntPtr.Zero)
        {
            try
            {
                // プロセスIDを取得
                if (GetWindowThreadProcessId(foregroundWindowHandle, out uint processId) != 0)
                {
                    try
                    {
                        // プロセスを取得
                        Process process = Process.GetProcessById((int)processId);
                        // プロセス名を取得
                        foregroundprocessName = process.ProcessName;
                        foregroundProcessId = (int)processId;
                        // 直前のウィンドウと比べた遷移（デバッグ出力用）
                        string windowChange = TrackForegroundWindow(foregroundWindowHandle, foregroundprocessName);
                        // ウィンドウのタイトルを取得
                        const int nChars = 256;
                        char[] titleBuffer = new char[nChars];
                        int length = GetWindowText(foregroundWindowHandle, titleBuffer, titleBuffer.Length);

                        if (length > 0)
                        {
                            foregroundWindowTitle = new string(titleBuffer, 0, length);

                            if (CheckRemoveUpdateTagRegex(RemoveUpdateTagArray))
                            {
                                RemoveUpdateTagRegex();
                                Debug.WriteLine($"タイトルから更新タグを削除しました。");
                            }
                            Debug.WriteLine($"タイトル:{foregroundWindowTitle} プロセス名:{foregroundprocessName} ハンドル:0x{foregroundWindowHandle.ToInt64():X} 遷移:{windowChange}");
                        }
                        else
                        {
                            foregroundWindowTitle = "";
                            // ウィンドウタイトルやプロセス名はファイルログには出さない（デバッガー専用）
                            Debug.WriteLine($"タイトルを取得できません。タイトル:{foregroundWindowTitle} プロセス名:{foregroundprocessName} ハンドル:0x{foregroundWindowHandle.ToInt64():X} 遷移:{windowChange}");
                            /* タイトルが空欄のプロセスが存在するので後でreturn;をする */
                            // return;
                        }
                    }
                    catch (Exception ex)
                    {
                        AppLog.Warn("GetProcessById Failed", ex);
                        return;
                    }
                }
                else
                {
                    AppLog.Warn("GetWindowThreadProcessId Failed");
                    return;
                }
            }
            catch (Exception ex)
            {
                AppLog.Warn("Getting window information Failed", ex);
                return;
            }
        }
        else
        {
            AppLog.Warn("GetForegroundWindow Failed");
            return;
        }

        // 前面のアプリ名が決まったので、フォーカス先のクラス名の判定（ImeOffClass）を行う
        focusClassMatchedNow = CheckFocusClassRegex();

        if (CheckforegroundprocessName(PassArray))
        {
            Debug.WriteLine($"{foregroundprocessName} はPassListに含まれています");
            SetIcon(ICON_GRAY);
            // ImeOffClass は PassList より優先する。ただし、反映するのは「一致するクラスに入ったとき」だけ。
            // 出たときは、PassList の「IMEを操作しない」を守って、何もしない
            if (focusClassMatchedNow)
            {
                if (!previousFocusClassMatched || imeContextLost)
                {
                    lastImeSetOk = false;
                    if (ImeModeGlobal == IMEMODE_OFF)
                    {
                        SetImePreset();
                    }
                    else
                    {
                        SetImeOffList();
                    }
                    changeIme = false;   // PassList のアプリでは、直前のIMEの状態（previousimeEnabled）を更新しない
                    if (lastImeSetOk)
                    {
                        previousFocusClassMatched = true;
                    }
                    else
                    {
                        windowCheckPending = true;   // 設定に失敗した場合は、やり直す
                    }
                }
            }
            else
            {
                previousFocusClassMatched = false;
            }
            return;
        }
        if (string.IsNullOrEmpty(foregroundWindowTitle))
        {
            /* 先に出力してある */
            // Trace.WriteLine($"タイトルを取得できません。タイトル:{foregroundWindowTitle} プロセス名:{foregroundprocessName}");
            SetIcon(ICON_GREEN);
            return;
        }
        bool overwritten = foregroundWindowHandle == reapplyWindow
            && Environment.TickCount64 < reapplyUntil
            && (imeEnabled && imeConvMode != IME_CMODE_DISABLED) != reapplyWantOn;
        if (overwritten)
        {
            // IME共有モードで、戻された状態を引き継がないようにする。強制オフの欄は共有状態を変えない
            if (!CheckforegroundprocessName(ImeOffArray) && !MatchesImeOffRule())
            {
                previousimeEnabled = reapplyWantOn;
            }
            Debug.WriteLine("切替直後にIMEの状態が変わったため、設定し直します");
        }
        if (visitedMode != ImeModeGlobal)
        {
            visitedFocus.Clear();
            visitedMode = ImeModeGlobal;
        }
        // ウィンドウもタイトルも同じで入力欄だけが変わる場合に使う。
        // IME共有モードは入力欄が変わるたび、IMEオン/オフのモードは初めての入力欄だけを対象にする
        bool focusChanged = gti.hwndFocus != IntPtr.Zero
            && (ImeModeGlobal == IMEMODE_GLOBAL ? gti.hwndFocus != appliedFocus : !visitedFocus.Contains(gti.hwndFocus));
        bool applying = foregroundWindowTitle != previousWindowTitle || imeContextLost || focusClassMatchedNow != previousFocusClassMatched || overwritten
            || focusChanged
            // IME共有モードでは、タイトルが同じでも別のウィンドウなら共有状態を適用する
            || (ImeModeGlobal == IMEMODE_GLOBAL && foregroundWindowHandle != reapplyWindow);
        if (applying)
        {
            lastImeSetOk = false;
            if (ImeModeGlobal == IMEMODE_GLOBAL)
            {
                if (CheckforegroundprocessName(ImeOffArray))
                {
                    SetImeOffList();
                }
                else if (MatchesImeOffRule())
                {
                    SetImeOffList();
                }
                else
                {
                    SetImeGlobal();
                }
            }
            if (ImeModeGlobal == IMEMODE_ON)
            {
                if (CheckforegroundprocessName(ImeOffArray))
                {
                    SetImeOffList();
                }
                else if (MatchesImeOffRule())
                {
                    SetImeOffList();
                }
                else
                {
                    SetImePreset();
                }
            }
            if (ImeModeGlobal == IMEMODE_OFF)
            {
                if (CheckforegroundprocessName(ImeOffArray))
                {
                    SetImePreset();
                }
                else if (MatchesImeOffRule())
                {
                    SetImePreset();
                }
                else
                {
                    SetImeOffList();
                }
            }
            // タスクバーをクリックするとタイトルが空欄のexplorerがヒット
            // ＆ 自身のプロセスで上書きしない
            if (foregroundprocessName != "explorer" && foregroundprocessName != "AlwaysIME")
            {
                RegistrationWindowTitle = foregroundWindowTitle;
                RegistrationprocessName = foregroundprocessName;
            }
            // 設定を反映できたときだけ、「クラス名の一致」を済みにする（できなかったときは、やり直す）
            if (lastImeSetOk)
            {
                previousFocusClassMatched = focusClassMatchedNow;
                reapplyWantOn = imeEnabled;
                appliedFocus = gti.hwndFocus;
                visitedFocus.RemoveWhere(h => !IsWindow(h));   // 閉じられた入力欄を除く
                if (gti.hwndFocus != IntPtr.Zero)
                {
                    visitedFocus.Add(gti.hwndFocus);
                }
                if (!overwritten)   // 設定し直しでは期間を延ばさない
                {
                    reapplyWindow = foregroundWindowHandle;
                    reapplyUntil = Environment.TickCount64
                        + (ImeModeGlobal == IMEMODE_GLOBAL ? SharedImeGraceMs : ReapplyGraceMs);
                }
            }
        }
        ApplyFirstOffFix(applying);
        if (imeEnabled)
        {
            int hiraganaMode = 0;

            switch (imeConvMode)
            {
                case CMode_Hiragana:
                case CModeMS_Hiragana:
                    // すでにひらがななので変更不要
                    break;
                case CMode_HankakuKana:
                case CMode_ZenkakuEisu:
                case CMode_ZenkakuKana:
                    hiraganaMode = CMode_Hiragana;
                    break;
                case CModeMS_HankakuKana:
                case CModeMS_ZenkakuEisu:
                case CModeMS_ZenkakuKana:
                    hiraganaMode = CModeMS_Hiragana;
                    break;
                default:
                    /* Copilot KeyboardでIMEを手動でオフにすると飛んでくる */
                    Console.WriteLine($"不明な status code:{imeConvMode}");
                    break;
            }

            if (hiraganaMode != 0)
            {
                IntPtr result = SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETCONVERSIONMODE, (IntPtr)hiraganaMode);
                Console.WriteLine("SendMessage result: " + result.ToInt64());
            }
        }/* else 無変換(半角英数) */
        if (changeIme)
        {
            previousWindowTitle = foregroundWindowTitle;
            previousimeEnabled = imeEnabled && imeConvMode != IME_CMODE_DISABLED;
        }
        windowCheckPending = foregroundWindowTitle != previousWindowTitle || imeContextLost || focusClassMatchedNow != previousFocusClassMatched;   // 設定に失敗した場合は、やり直す
        SetIcon(ICON_GREEN);
    }
}
