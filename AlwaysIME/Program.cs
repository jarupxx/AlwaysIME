using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Forms;

/*
 参考
 C#でIMEの変換モードを監視・変更する #C# - Qiita
 https://qiita.com/kob58im/items/a1644b36366f4d094a2c
 C#: タスクトレイに常駐するアプリの作り方
 https://pineplanter.moo.jp/non-it-salaryman/2017/06/01/c-sharp-tasktray/
*/

class MainWindow
{
    static void Main()
    {
        bool createdNew;
        Mutex mutex = new Mutex(true, "AlwaysIME", out createdNew);

        if (createdNew)
        {
            EnsureConfigFile();
            ResidentTest rm = new ResidentTest();
            rm.InitializeAppConfig();
            System.Windows.Forms.Application.Run();
            mutex.ReleaseMutex();
        }
    }

    // 設定ファイル（AlwaysIME.exe.config）が無ければ、同梱の AlwaysIME.exe.config.default をコピーして作る。
    // ConfigurationManager は最初に読んだ内容を保持するので、設定を読む前（ResidentTest を作る前）に呼ぶ。
    // 書き込めない場所などで失敗しても止めない（読めない設定は組み込みの既定値で動く）
    static void EnsureConfigFile()
    {
        try
        {
            string configPath = AppDomain.CurrentDomain.SetupInformation.ConfigurationFile;
            string defaultPath = configPath + ".default";
            if (!File.Exists(configPath) && File.Exists(defaultPath))
            {
                File.Copy(defaultPath, configPath, false);
                Trace.WriteLine("設定ファイルを作成しました: " + configPath);
            }
        }
        catch (Exception ex)
        {
            Trace.WriteLine("設定ファイルを作成できませんでした: " + ex.Message);
        }
    }
}

class ResidentTest : Form
{
    private System.Windows.Forms.Timer timer;
    private NotifyIcon icon;
    private int iconsize;
    const int ICON_RED = 0;
    const int ICON_GREEN = 1;
    const int ICON_GRAY = 2;
    static int previousIconColor = ICON_GREEN;
    static string previousWindowTitle;
    static string previousprocessName;
    static string RegistrationprocessName;
    static bool ImeModeGlobal = true;
    static bool previousimeEnabled = true;
    static bool changeIme = false;
    static bool noKeyInput = false;
    static bool flagOnActivated = false;
    static bool ScheduleRunBackgroundApp = false;
    static int delayRunBackgroundApp = 2147483647;
    static string foregroundprocessName;
    private string foregroundWindowTitle;
    static string RegistrationWindowTitle;
    static readonly string[][] List = new string[6][];
    const int PassArray = 0;
    const int ImeOffArray = 1;
    const int ImeOffTitleArray = 2;
    const int OnActivatedAppArray = 3;
    const int BackgroundArray = 4;
    const int RemoveUpdateTagArray = 5;
    private string RunOnActivatedAppPath;
    private string RunOnActivatedArgv;
    private string RunBackgroundAppPath;
    private string FWBackgroundArgv;
    private int imeInterval = 500;
    private int SuspendFewInterval = 5;
    private int SuspendInterval = 45;
    private int DelayBackgroundInterval = 2147483647;
    private int noKeyInputInterval = 6000;
    private DateTime lastInputTime;
    IntPtr imwd;
    int imeConvMode = 0;
    bool imeEnabled = false;

    [DllImport("user32.dll")]
    private static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);

    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
    private static extern int GetWindowText(IntPtr hWnd, System.Text.StringBuilder lpString, int nMaxCount);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    [DllImport("User32.dll")]
    static extern int SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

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
        public System.Drawing.Rectangle rcCaret;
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

    // ---- ウィンドウ切替・タイトル変更の通知（SetWinEventHook） ----
    // ポーリング（timer）に加えて、OSからの通知でも MonitorActiveWindow を呼ぶ。
    //  ・EVENT_SYSTEM_FOREGROUND  : 前面のウィンドウが切り替わった瞬間
    //  ・EVENT_OBJECT_NAMECHANGE  : 前面ウィンドウのタイトルが変わった瞬間
    //  ・EVENT_OBJECT_FOCUS       : 前面ウィンドウの中でフォーカスが移った瞬間
    // WINEVENT_OUTOFCONTEXT なので、他プロセスにDLLは入らない。コールバックは、フックを入れたUIスレッドで呼ばれる。
    // タイマーは止めない。IMEの変換モードを戻す処理（カタカナ等 → ひらがな）や、無入力の判定が、時間経過で動くため。
    // 通知が来る環境ではタイマーの間隔（intervalTime）を長くしても、切替への反応は遅れない。
    private const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
    private const uint EVENT_OBJECT_NAMECHANGE = 0x800C;
    private const uint EVENT_OBJECT_FOCUS = 0x8005;
    private const uint WINEVENT_OUTOFCONTEXT = 0x0000;
    private const int OBJID_WINDOW = 0;
    private const int CHILDID_SELF = 0;
    private const uint GA_ROOT = 2;
    private const int WinEventMinGapMs = 10;     // 通知への反応は待たずに行う。ただし直前の処理からこの時間以内に届いた通知は、この時間が過ぎてから1回にまとめる
    private const int WinEventRetryMs = 30;      // 反映できなかったときの再試行の間隔（最初の WinEventFastRetries 回）。切替直後のIMEの準備を短い間隔で待つ
    private const int WinEventFastRetries = 10;  // 30ms × 10回 = 0.3秒。これで反映できなければ、あとはポーリング（timer）に任せる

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
    // .NET Framework 4 には Environment.TickCount64 がないので、桁あふれしない Stopwatch で経過時間を測る
    private readonly Stopwatch winEventClock = Stopwatch.StartNew();
    private long lastWindowCheckMs = -1000000;   // 起動直後の最初の通知は、必ずその場で処理する
    // 通知から呼ばれた MonitorActiveWindow のとき true。
    // RunBackgroundApp は「timer の呼び出し回数 = 経過時間」で数えているため、通知による呼び出しでは数えない
    private bool fromWinEvent;
    // 直前の MonitorActiveWindow が、前面のウィンドウへIMEの設定をまだ反映できていない（IMEが無効・設定の失敗）とき true。
    // 起動直後は入力欄がなくIMEが無効で、入力欄をクリックして初めて有効になるアプリがある。反映できるまで、再試行を続けるために使う
    private static bool windowCheckPending;
    // 前面のウィンドウでIMEが「無効」になったのを見たら true。IMEが有効に戻ったとき、タイトルが同じでも、IMEの設定をもう一度反映する。
    // 切替の通知は早く届くので、アプリがIMEの設定を終える前の一時的な状態へ反映してしまうことがある。
    // 入力欄をクリックするとIMEのコンテキストが作り直され、閉じた状態に戻る。そのときに反映し直すために使う
    private static bool imeContextLost;

    // 無効にしている間（timer を止めている間）は、通知にも反応しない
    private bool IsSuspended
    {
        get { return timer == null || !timer.Enabled; }
    }

    // UIスレッドで呼ぶ。失敗してもポーリングだけで動き続ける
    private void InstallWinEventHooks()
    {
        winEventTimer = new System.Windows.Forms.Timer();
        winEventTimer.Interval = WinEventMinGapMs;
        winEventTimer.Tick += new EventHandler(WinEventTimer_Tick);

        winEventProc = new WinEventProc(OnWinEvent);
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
            Trace.WriteLine("ウィンドウ切替・タイトル変更・フォーカス移動の通知を開始しました");
        }
        else
        {
            Trace.WriteLine($"ウィンドウの通知を開始できませんでした（切替: {(foregroundHook != IntPtr.Zero ? "成功" : "エラー " + fgError)}、タイトル: {(nameChangeHook != IntPtr.Zero ? "成功" : "エラー " + nameError)}、フォーカス: {(focusHook != IntPtr.Zero ? "成功" : "エラー " + focusError)}）。ポーリングのみで動作します");
        }
    }

    private void UninstallWinEventHooks()
    {
        if (winEventTimer != null)
        {
            winEventTimer.Stop();
        }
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
        long elapsed = winEventClock.ElapsedMilliseconds - lastWindowCheckMs;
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
        lastWindowCheckMs = winEventClock.ElapsedMilliseconds;
        fromWinEvent = true;
        try
        {
            MonitorActiveWindow();
        }
        finally
        {
            fromWinEvent = false;
        }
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
        this.setComponents();
        this.timer = new System.Windows.Forms.Timer();
        this.timer.Interval = imeInterval;
        this.timer.Tick += new EventHandler(Timer_Tick);
        this.timer.Start();
        InstallWinEventHooks();
        this.lastInputTime = DateTime.Now;
    }

    public void InitializeAppConfig()
    {
        List[PassArray] = null;
        List[ImeOffArray] = null;
        List[ImeOffTitleArray] = null;
        List[OnActivatedAppArray] = null;
        List[BackgroundArray] = null;
        List[RemoveUpdateTagArray] = null;
        string buff = ConfigurationManager.AppSettings["AlwaysIMEMode"];
        if (!string.IsNullOrEmpty(buff))
        {
            if (buff.ToLower().CompareTo("off") == 0)
            {
                ImeModeGlobal = true;
            }
            else
            {
                ImeModeGlobal = false;
            }
        }
        else
        {
            ImeModeGlobal = false;
        }
        buff = ConfigurationManager.AppSettings["PassList"];
        if (!string.IsNullOrEmpty(buff))
        {
            List[PassArray] = buff.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        }
        buff = ConfigurationManager.AppSettings["ImeOffList"];
        if (!string.IsNullOrEmpty(buff))
        {
            List[ImeOffArray] = buff.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        }
        buff = ConfigurationManager.AppSettings["ImeOffTitle"];
        if (!string.IsNullOrEmpty(buff))
        {
            List[ImeOffTitleArray] = buff.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        }
        buff = ConfigurationManager.AppSettings["UpdateTag"];
        if (!string.IsNullOrEmpty(buff))
        {
            List[RemoveUpdateTagArray] = buff.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        }
        buff = ConfigurationManager.AppSettings["intervalTime"];
        if (!string.IsNullOrEmpty(buff))
        {
            imeInterval = int.Parse(buff);
        }
        buff = ConfigurationManager.AppSettings["SuspendFewTime"];
        if (!string.IsNullOrEmpty(buff))
        {
            SuspendFewInterval = int.Parse(buff);
        }
        buff = ConfigurationManager.AppSettings["SuspendTime"];
        if (!string.IsNullOrEmpty(buff))
        {
            SuspendInterval = int.Parse(buff);
        }
        buff = ConfigurationManager.AppSettings["NoKeyInputTime"];
        if (!string.IsNullOrEmpty(buff))
        {
            noKeyInputInterval = (int)(float.Parse(buff) * 60 * 1000);
        }
        buff = ConfigurationManager.AppSettings["DelayBackgroundTime"];
        if (!string.IsNullOrEmpty(buff))
        {
            DelayBackgroundInterval = (int)(float.Parse(buff) * 60 * 1000 / imeInterval);
        }
        buff = ConfigurationManager.AppSettings["OnActivatedAppList"];
        if (!string.IsNullOrEmpty(buff))
        {
            List[OnActivatedAppArray] = buff.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        }
        buff = (ConfigurationManager.AppSettings["OnActivatedAppPath"]);
        if (!string.IsNullOrEmpty(buff))
        {
            if (!File.Exists(buff))
            {
                System.Windows.Forms.MessageBox.Show("OnActivatedAppPath に指定したアプリが見つかりません");
            }
            else
            {
                RunOnActivatedAppPath = buff;
            }
        }
        /* else
        {
            List[OnActivatedAppArray] = null;
        } */
        buff = ConfigurationManager.AppSettings["OnActivatedArgv"];
        if (!string.IsNullOrEmpty(buff))
        {
            RunOnActivatedArgv = buff;
        }
        buff = ConfigurationManager.AppSettings["BackgroundAppList"];
        if (!string.IsNullOrEmpty(buff))
        {
            List[BackgroundArray] = buff.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        }
        buff = (ConfigurationManager.AppSettings["BackgroundAppPath"]);
        if (!string.IsNullOrEmpty(buff))
        {
            if (!File.Exists(buff))
            {
                System.Windows.Forms.MessageBox.Show("BackgroundAppPath に指定したアプリが見つかりません");
                ScheduleRunBackgroundApp = false;
            }
            else
            {
                RunBackgroundAppPath = buff;
            }
        }
        /* else
        {
            List[BackgroundArray] = null;
        } */
        buff = ConfigurationManager.AppSettings["BackgroundArgv"];
        if (!string.IsNullOrEmpty(buff))
        {
            FWBackgroundArgv = buff;
        }
    }

    // キーがあれば値を更新し、無ければ追加する（キーが無いと Settings[key] は null で、.Value で例外になる）
    private static void SetAppSetting(Configuration config, string key, string value)
    {
        KeyValueConfigurationElement element = config.AppSettings.Settings[key];
        if (element == null)
        {
            config.AppSettings.Settings.Add(key, value);
        }
        else
        {
            element.Value = value;
        }
    }

    private void Close_Click(object sender, EventArgs e)
    {
        UninstallWinEventHooks();
        icon.Visible = false;
        icon.Dispose();
        System.Windows.Forms.Application.Exit();
    }
    private void setComponents()
    {
        using (Graphics graphics = Graphics.FromHwnd(IntPtr.Zero))
            iconsize = (int)(SystemParameters.SmallIconWidth * graphics.DpiX / 96);
        icon = new NotifyIcon();
        icon.Icon = new Icon("Resources\\Green.ico", iconsize, iconsize);
        icon.Visible = true;
        icon.Text = "AlwaysIME";
        ContextMenuStrip menu = new ContextMenuStrip();

        ToolStripMenuItem suspendFewMenuItem = new ToolStripMenuItem();
        suspendFewMenuItem.Text = "少し無効(&S)";
        suspendFewMenuItem.Click += new EventHandler(SuspendFewMenuItem_Click);
        menu.Items.Add(suspendFewMenuItem);
        ToolStripMenuItem suspendMenuItem = new ToolStripMenuItem();
        suspendMenuItem.Text = "しばらく無効(&P)";
        suspendMenuItem.Click += new EventHandler(SuspendMenuItem_Click);
        menu.Items.Add(suspendMenuItem);
        ToolStripMenuItem resumeMenuItem = new ToolStripMenuItem();
        resumeMenuItem.Text = "再度有効(&R)";
        resumeMenuItem.Click += new EventHandler(ResumeMenuItem_Click);
        menu.Items.Add(resumeMenuItem);

        ToolStripSeparator separator1 = new ToolStripSeparator();
        menu.Items.Add(separator1);

        ToolStripMenuItem updateModeMenuItem = new ToolStripMenuItem("IME Mode");
        ToolStripMenuItem menuItemModeOn = new ToolStripMenuItem("IMEオン");
        menuItemModeOn.Click += new EventHandler((sender, e) => ChangeAlwaysIMEModeAndSave("on"));
        ToolStripMenuItem menuItemModeOff = new ToolStripMenuItem("グローバル");
        menuItemModeOff.Click += new EventHandler((sender, e) => ChangeAlwaysIMEModeAndSave("off"));
        updateModeMenuItem.DropDownItems.Add(menuItemModeOn);
        updateModeMenuItem.DropDownItems.Add(menuItemModeOff);
        menu.Items.Add(updateModeMenuItem);

        ToolStripSeparator separator2 = new ToolStripSeparator();
        menu.Items.Add(separator2);

        ToolStripMenuItem updateTimeMenuItem = new ToolStripMenuItem("更新時間");
        ToolStripMenuItem menuItem250 = new ToolStripMenuItem("250 ms");
        menuItem250.Click += new EventHandler((sender, e) => ChangeIntervalAndSave(250));
        ToolStripMenuItem menuItem500 = new ToolStripMenuItem("500 ms");
        menuItem500.Click += new EventHandler((sender, e) => ChangeIntervalAndSave(500));
        ToolStripMenuItem menuItem1000 = new ToolStripMenuItem("1000 ms");
        menuItem1000.Click += new EventHandler((sender, e) => ChangeIntervalAndSave(1000));
        updateTimeMenuItem.DropDownItems.Add(menuItem250);
        updateTimeMenuItem.DropDownItems.Add(menuItem500);
        updateTimeMenuItem.DropDownItems.Add(menuItem1000);
        menu.Items.Add(updateTimeMenuItem);

        ToolStripSeparator separator3 = new ToolStripSeparator();
        menu.Items.Add(separator3);

        ToolStripMenuItem MenuItemRegistrationDialog = new ToolStripMenuItem();
        MenuItemRegistrationDialog.Text = "IMEオフに登録";
        MenuItemRegistrationDialog.Click += MenuItemRegistrationDialog_Click;
        menu.Items.Add(MenuItemRegistrationDialog);

        ToolStripSeparator separator4 = new ToolStripSeparator();
        menu.Items.Add(separator4);

        ToolStripMenuItem menuItem = new ToolStripMenuItem();
        menuItem.Text = "常駐の終了(&X)";
        menuItem.Click += new EventHandler(Close_Click);
        menu.Items.Add(menuItem);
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
            float Zoom;
            using (Graphics graphics = Graphics.FromHwnd(IntPtr.Zero))
                Zoom = graphics.DpiX / 96;
            Font font = new Font("Meiryo", (int)(9 * Math.Pow(Zoom, 1.0 / 3.0)), FontStyle.Regular);
            this.Text = "IMEオフに登録";
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Size = new System.Drawing.Size((int)(440 * Zoom), (int)(200 * Zoom));

            titleLabel = new Label();
            titleLabel.Text = "タイトル:";
            titleLabel.Size = new Size((int)(80 * Zoom), (int)(20 * Zoom));
            titleLabel.Location = new System.Drawing.Point((int)(20 * Zoom), (int)(20 * Zoom));
            titleTextBox = new TextBox();
            titleTextBox.Location = new System.Drawing.Point((int)(100 * Zoom), (int)(20 * Zoom));
            titleTextBox.Size = new System.Drawing.Size((int)(300 * Zoom), (int)(20 * Zoom));
            titleTextBox.Text = RegistrationWindowTitle;
            appLabel = new Label();
            appLabel.Text = "アプリ名:";
            appLabel.Size = new Size((int)(80 * Zoom), (int)(20 * Zoom));
            appLabel.Location = new System.Drawing.Point((int)(20 * Zoom), (int)(50 * Zoom));
            appTextBox = new TextBox();
            appTextBox.Location = new System.Drawing.Point((int)(100 * Zoom), (int)(50 * Zoom));
            appTextBox.Size = new System.Drawing.Size((int)(300 * Zoom), (int)(20 * Zoom));
            appTextBox.Text = RegistrationprocessName;
            titleRadioButton = new RadioButton();
            titleRadioButton.Text = "タイトル";
            titleRadioButton.Size = new Size((int)(90 * Zoom), (int)(30 * Zoom));
            titleRadioButton.Location = new System.Drawing.Point((int)(100 * Zoom), (int)(80 * Zoom));
            appRadioButton = new RadioButton();
            appRadioButton.Text = "アプリ名";
            appRadioButton.Size = new Size((int)(90 * Zoom), (int)(30 * Zoom));
            appRadioButton.Location = new System.Drawing.Point((int)(220 * Zoom), (int)(80 * Zoom));
            appRadioButton.Checked = true;
            okButton = new Button();
            okButton.Text = "登録(&R)";
            okButton.Size = new System.Drawing.Size((int)(110 * Zoom), (int)(32 * Zoom));
            okButton.DialogResult = DialogResult.OK;
            okButton.Location = new System.Drawing.Point((int)(100 * Zoom), (int)(110 * Zoom));
            okButton.Click += OkButton_Click;
            cancelButton = new Button();
            cancelButton.Text = "キャンセル(&C)";
            cancelButton.Size = new System.Drawing.Size((int)(110 * Zoom), (int)(32 * Zoom));
            cancelButton.DialogResult = DialogResult.Cancel;
            cancelButton.Location = new System.Drawing.Point((int)(220 * Zoom), (int)(110 * Zoom));
            this.Controls.Add(titleLabel);
            this.Controls.Add(titleTextBox);
            this.Controls.Add(appLabel);
            this.Controls.Add(appTextBox);
            this.Controls.Add(titleRadioButton);
            this.Controls.Add(appRadioButton);
            this.Controls.Add(okButton);
            this.Controls.Add(cancelButton);
            foreach (Control control in this.Controls)
            {
                control.Font = font;
            }
        }
        private void OkButton_Click(object sender, EventArgs e)
        {
            string selectedOption = titleRadioButton.Checked ? "Title" : "App";
            string title = titleTextBox.Text;
            string app = appTextBox.Text;

            Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
            if (selectedOption == "Title")
            {
                List<string> list = List[ImeOffTitleArray] != null ? new List<string>(List[ImeOffTitleArray]) : new List<string>();
                list.Add(Regex.Escape(title));
                List[ImeOffTitleArray] = list.ToArray();
                String buff = string.Join(",", List[ImeOffTitleArray]);
                SetAppSetting(config, "ImeOffTitle", buff);
                config.Save(ConfigurationSaveMode.Modified);
                ConfigurationManager.RefreshSection("appSettings");
                Debug.WriteLine("ImeOffTitleに追加：" + buff);
            }
            else if (selectedOption == "App")
            {
                List<string> list = List[ImeOffArray] != null ? new List<string>(List[ImeOffArray]) : new List<string>();
                list.Add(app);
                List[ImeOffArray] = list.ToArray();
                String buff = string.Join(",", List[ImeOffArray]);
                buff = string.Join(",", List[ImeOffArray]);
                SetAppSetting(config, "ImeOffList", buff);
                config.Save(ConfigurationSaveMode.Modified);
                ConfigurationManager.RefreshSection("appSettings");
                Debug.WriteLine("ImeOffListに追加：" + buff);
            }
        }
    }
    private void MenuItemRegistrationDialog_Click(object sender, EventArgs e)
    {
        using (var dialog = new DialogForm())
        {
            dialog.ShowDialog();
        }
    }
    private void ResumeMenuItem_Click(object sender, EventArgs e)
    {
        this.timer.Start();
        SetIcon(ICON_GREEN);
        Trace.WriteLine("クリックにより再開しました");
    }
    private async void SuspendFewMenuItem_Click(object sender, EventArgs e)
    {
        await SuspendAsync(TimeSpan.FromMinutes(SuspendFewInterval));
    }
    private async void SuspendMenuItem_Click(object sender, EventArgs e)
    {
        await SuspendAsync(TimeSpan.FromMinutes(SuspendInterval));
    }

    private async Task SuspendAsync(TimeSpan duration)
    {
        SetIcon(ICON_GRAY);
        Trace.WriteLine($"{duration.TotalMinutes}分間無効にします({DateTime.Now + duration}まで)");

        this.timer.Stop();
        await Task.Delay(duration);
        this.timer.Start();

        SetIcon(ICON_GREEN);
        Trace.WriteLine("再開しました");
    }
    private void ChangeAlwaysIMEModeAndSave(String mode)
    {
        // App.config の更新
        Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
        SetAppSetting(config, "AlwaysIMEMode", mode);
        config.Save(ConfigurationSaveMode.Modified);
        ConfigurationManager.RefreshSection("appSettings");

        if (mode.CompareTo("off") == 0)
        {
            ImeModeGlobal = true;
        }
        else
        {
            ImeModeGlobal = false;
        }
    }
    private void ChangeIntervalAndSave(int interval)
    {
        // App.config の更新
        Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
        SetAppSetting(config, "intervalTime", interval.ToString());
        config.Save(ConfigurationSaveMode.Modified);
        ConfigurationManager.RefreshSection("appSettings");

        // タイマーのインターバルを変更
        this.timer.Interval = interval;
    }
    private void Timer_Tick(object sender, EventArgs e)
    {
        MonitorActiveWindow();
    }
    private void SetIcon(int param)
    {
        if (ScheduleRunBackgroundApp && param == ICON_GREEN)
            param = ICON_RED;
        if (previousIconColor != param)
        {
            switch (param)
            {
                case ICON_RED:
                    icon.Icon = new Icon("Resources\\Red.ico", iconsize, iconsize);
                    break;
                case ICON_GRAY:
                    icon.Icon = new Icon("Resources\\Gray.ico", iconsize, iconsize);
                    break;
                default: /* ICON_GREEN */
                    icon.Icon = new Icon("Resources\\Green.ico", iconsize, iconsize);
                    break;
            }
        }
        previousIconColor = param;
    }
    private bool CheckforegroundprocessName(int param)
    {
        if (List[param] != null)
        {
            if (!string.IsNullOrEmpty(foregroundprocessName))
            {
                for (int i = 0; i < List[param].Length; i++)
                {
                    if (foregroundprocessName.Equals(List[param][i], StringComparison.CurrentCultureIgnoreCase))
                    {
                        return true;
                    }
                }
            }
        }
        return false;
    }
    // 更新タグ（保存していない印など、編集中にタイトルへ付いたり消えたりする部分）を取り除くと、タイトルが変わるかを調べる
    private bool CheckRemoveUpdateTagRegex(int param)
    {
        string RegexforegroundWindowTitle = foregroundWindowTitle;
        if (List[param] != null)
        {
            if (!string.IsNullOrEmpty(foregroundWindowTitle))
            {
                for (int i = 0; i < List[param].Length; i++)
                {
                    RegexforegroundWindowTitle = Regex.Replace(RegexforegroundWindowTitle, List[param][i], "").Trim();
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
    // 更新タグをタイトルから取り除く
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
    private bool CheckpreviousprocessName(int param)
    {
        if (List[param] != null)
        {
            if (!string.IsNullOrEmpty(previousprocessName))
            {
                for (int i = 0; i < List[param].Length; i++)
                {
                    if (previousprocessName.Equals(List[param][i], StringComparison.CurrentCultureIgnoreCase))
                    {
                        return true;
                    }
                }
            }
        }
        return false;
    }
    private void CheckLastKeyInput()
    {
        LASTINPUTINFO lastInputInfo = new LASTINPUTINFO();
        lastInputInfo.cbSize = (uint)Marshal.SizeOf(lastInputInfo);
        GetLastInputInfo(ref lastInputInfo);
        lastInputTime = DateTime.Now.AddMilliseconds(-(Environment.TickCount - lastInputInfo.dwTime));
        if ((DateTime.Now - lastInputTime).TotalMilliseconds >= noKeyInputInterval)
        {
            if (!noKeyInput)
            {
                Debug.WriteLine($"{noKeyInputInterval / 1000}秒間キーボード入力がありません");
                if (CheckforegroundprocessName(ImeOffArray))
                {
                    SetImeOffList();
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

    private void SetImeGlobal()
    {
        if (previousimeEnabled)
        {
            SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETOPENSTATUS, (IntPtr)1);
            imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);
            if (imeEnabled)
            {
                Debug.WriteLine("IMEを有効にしました");
                changeIme = true;
                imeContextLost = false;
            }
            else
            {
                Trace.WriteLine("IMEが有効になりません");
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
                Trace.WriteLine("IMEが無効になりません");
                changeIme = false;
            }
        }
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
            Trace.WriteLine("SetImeOffList：IMEが無効になりません");
            changeIme = false;
        }
    }
    private void SetImePreset()
    {
        SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETOPENSTATUS, (IntPtr)1);
        imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);
        if (imeEnabled)
        {
            Debug.WriteLine("IMEを有効にしました");
            changeIme = true;
            imeContextLost = false;
        }
        else
        {
            Trace.WriteLine("IMEが有効になりません");
            changeIme = false;
        }
    }
    private void MonitorOnActivated(int param)
    {
        if (List[param] != null)
        {
            if (!string.IsNullOrEmpty(foregroundprocessName))
            {
                if (!flagOnActivated)
                {
                    Trace.WriteLine($"{foregroundprocessName} により連携アプリが起動します");
                    Process.Start(RunOnActivatedAppPath, RunOnActivatedArgv);
                    flagOnActivated = true;
                    SetIcon(ICON_RED);
                }
            }
        }
    }
    private void MonitorBackground(int param)
    {
        Trace.WriteLine($"{previousprocessName},{foregroundprocessName}");
        // 非アクティブになってから指定回数ループで解除する
        if (List[param] != null)
        {
            delayRunBackgroundApp = DelayBackgroundInterval;
            SetIcon(ICON_RED);
            ScheduleRunBackgroundApp = true;
            Debug.WriteLine("Set ScheduleRunBackgroundApp = true;");
        }
    }
    private void RunBackgroundApp()
    {
        delayRunBackgroundApp--;
        if (delayRunBackgroundApp == 0)
        {
            // 何日かすると桁あふれするのでリセットする
            delayRunBackgroundApp = 2147483647;
            if (ScheduleRunBackgroundApp)
            {
                // 非アクティブならFirewallを解除する
                Process.Start(RunBackgroundAppPath, FWBackgroundArgv);
                ScheduleRunBackgroundApp = false;
                SetIcon(ICON_GREEN);
                Debug.WriteLine("時間経過により連携アプリが起動します");
            }
        }
    }

    // 半角カナ/全角英数/カタカナ モードを強制的に「ひらがな」モードに変更する
    void MonitorActiveWindow()
    {
        windowCheckPending = false;
        // IME状態の取得
        GUITHREADINFO gti = new GUITHREADINFO();
        gti.cbSize = Marshal.SizeOf(gti);

        if (!GetGUIThreadInfo(0, ref gti))
        {
            Trace.WriteLine("GetGUIThreadInfo failed");
            windowCheckPending = true;
            // スタートアップやロック解除時に例外0x80004005が発生する
            //throw new System.ComponentModel.Win32Exception();
            return;
        }

        imwd = ImmGetDefaultIMEWnd(gti.hwndFocus);

        // IMEの有効/無効の状態を確認
        imeConvMode = SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETCONVERSIONMODE, IntPtr.Zero);
        imeEnabled = (SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_GETOPENSTATUS, IntPtr.Zero) != 0);

        Debug.WriteLine($"{imeEnabled} status code:{imeConvMode}");
        if (!imeEnabled & imeConvMode == IME_CMODE_DISABLED)
        {
            Trace.WriteLine("IMEが無効です");
            windowCheckPending = true;   // 入力欄をクリックするとIMEが有効になるアプリがある。そのときに反映する
            imeContextLost = true;       // 有効に戻ったときは、タイトルが同じでも反映し直す
            changeIme = false;
            SetIcon(ICON_GREEN);
            return;
        }

        // キーボード未入力ならIMEの状態を復元する
        CheckLastKeyInput();

        // プロセスの変更を追跡するために保存する
        previousprocessName = foregroundprocessName;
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
                        // ウィンドウのタイトルを取得
                        const int nChars = 256;
                        StringBuilder titleBuilder = new StringBuilder(nChars);
                        if (GetWindowText(foregroundWindowHandle, titleBuilder, titleBuilder.Capacity) > 0)
                        {
                            foregroundWindowTitle = titleBuilder.ToString();
                            if (CheckRemoveUpdateTagRegex(RemoveUpdateTagArray))
                            {
                                RemoveUpdateTagRegex();
                                Debug.WriteLine("タイトルから更新タグを削除しました。");
                            }
                            Debug.WriteLine($"タイトル:{foregroundWindowTitle} プロセス名:{foregroundprocessName}");
                        }
                        else
                        {
                            foregroundWindowTitle = "";
                            Trace.WriteLine($"タイトルを取得できません。タイトル:{foregroundWindowTitle} プロセス名:{foregroundprocessName}");
                            /* タイトルが空欄のプロセスが存在するので後でreturn;をする */
                            // return;
                        }
                    }
                    catch (Exception ex)
                    {
                        Trace.WriteLine("GetProcessById Failed: " + ex.Message);
                        return;
                    }
                }
                else
                {
                    Trace.WriteLine("GetWindowThreadProcessId Failed");
                    return;
                }
            }
            catch (Exception ex)
            {
                Trace.WriteLine("Getting window information Failed: " + ex.Message);
                return;
            }
        }
        else
        {
            Trace.WriteLine("GetForegroundWindow Failed");
            return;
        }

        if (CheckforegroundprocessName(PassArray))
        {
            Debug.WriteLine($"{foregroundprocessName} はPassListに含まれています");
            SetIcon(ICON_GRAY);
            return;
        }
        if (CheckforegroundprocessName(OnActivatedAppArray))
        {
            Debug.WriteLine($"{foregroundprocessName} はOnActivatedAppListに含まれています");
            MonitorOnActivated(OnActivatedAppArray);
        }
        else
        {
            flagOnActivated = false;
        }
        if (CheckpreviousprocessName(BackgroundArray))
        {
            Debug.WriteLine($"{previousprocessName} はBackgroundAppListに含まれています");
            MonitorBackground(BackgroundArray);
        }
        else if (!fromWinEvent)
        {
            // 経過時間を呼び出し回数で数えているので、通知による呼び出しでは数えない
            RunBackgroundApp();
        }
        if (string.IsNullOrEmpty(foregroundWindowTitle))
        {
            /* 先に出力してある */
            // Trace.WriteLine($"タイトルを取得できません。タイトル:{foregroundWindowTitle} プロセス名:{foregroundprocessName}");
            SetIcon(ICON_GREEN);
            return;
        }
        if (foregroundWindowTitle != previousWindowTitle || imeContextLost)
        {
            if (ImeModeGlobal)
            {
                if (CheckforegroundprocessName(ImeOffArray))
                {
                    SetImeOffList();
                }
                else if (CheckforegroundWindowTitleRegex(ImeOffTitleArray))
                {
                    SetImeOffList();
                }
                else
                {
                    SetImeGlobal();
                }
            }
            if (!ImeModeGlobal)
            {
                if (CheckforegroundprocessName(ImeOffArray))
                {
                    SetImeOffList();
                }
                else if (CheckforegroundWindowTitleRegex(ImeOffTitleArray))
                {
                    SetImeOffList();
                }
                else
                {
                    SetImePreset();
                }
            }
            // タスクバーをクリックするとタイトルが空欄のexplorerがヒット
            // ＆ 自身のプロセスで上書きしない
            if (foregroundprocessName != "explorer" && foregroundprocessName != "AlwaysIME")
            {
                RegistrationWindowTitle = foregroundWindowTitle;
                RegistrationprocessName = foregroundprocessName;
            }
        }
        if (imeEnabled)
        {
            switch (imeConvMode)
            {
                case CMode_Hiragana:
                    /* Nothing to do */
                    break;
                case CMode_HankakuKana: /* through */
                case CMode_ZenkakuEisu: /* through */
                case CMode_ZenkakuKana:
                    SendMessage(imwd, WM_IME_CONTROL, (IntPtr)IMC_SETCONVERSIONMODE, (IntPtr)CMode_Hiragana); // ひらがなモードに設定
                    break;
                default:
                    /* Nothing to do */
                    /* 環境によっては上のcaseをやめてここに飛ばしたほうがよいかも */
                    break;
            }
        }/* else 無変換(半角英数) */
        if (changeIme)
        {
            previousWindowTitle = foregroundWindowTitle;
            previousimeEnabled = imeEnabled;
        }
        windowCheckPending = foregroundWindowTitle != previousWindowTitle || imeContextLost;   // 設定に失敗した場合は、やり直す
        SetIcon(ICON_GREEN);
    }
}
