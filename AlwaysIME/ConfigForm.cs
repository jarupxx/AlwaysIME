using System.Configuration;
using System.Diagnostics;
using System.Globalization;

// ============================================================
// 設定ウィンドウ
// カテゴリー一覧（左） + 選択カテゴリーの編集パネル（右）の
// 2ペイン構成。リスト系設定はその場で追加・編集・削除・並べ替えができる。
// ============================================================
[System.ComponentModel.DesignerCategory("Code")]
public class ConfigForm : Form
{
    private class ConfigCategory
    {
        public string AppSettingKey;   // App.configのキー名（"seconds"/"advanced"タイプではnull可）
        public string Label;           // 左のカテゴリー一覧に表示する名前
        public string Desc;            // 説明文
        public string Type;            // "list" / "seconds" / "msime" / "advanced"
        public int ListIndex = -1;     // "list"タイプの場合、List[] 配列のインデックス
    }

    // モード2では一覧が「例外（IMEオン）」になることを説明に添える（設定キー名はImeOffList/ImeOffTitleのまま）
    private static string ModeNote => ResidentTest.ListMeansOn
        ? "\r\n（IMEの制御モードが2のため、IMEは通常オフで、ここに載せたものだけオンになります）"
        : "";

    private readonly ConfigCategory[] categories = new ConfigCategory[]
    {
        new ConfigCategory
        {
            AppSettingKey = "PassList",
            Label = "制御しないアプリ",
            Desc = "IMEを一切操作しないアプリです。\r\n実行ファイル名（拡張子なし）を1行1件で入力してください。\r\n例: AlwaysIME",
            Type = "list",
            ListIndex = ResidentTest.PassArray,
        },
        new ConfigCategory
        {
            AppSettingKey = "ImeOffList",
            Label = "IME-" + ResidentTest.ListStateTag + "アプリ",
            Desc = "アプリの切り替えやウィンドウタイトルの変化時に、IMEを" + ResidentTest.ListStateText + "にするアプリです。" + ModeNote + "\r\n実行ファイル名（拡張子なし）を1行1件で入力してください。\r\n例: cmd, powershell",
            Type = "list",
            ListIndex = ResidentTest.ImeOffArray,
        },
        new ConfigCategory
        {
            AppSettingKey = "ImeOffTitle",
            Label = "IME-" + ResidentTest.ListStateTag + "タイトルパターン",
            Desc = "ウィンドウタイトルにマッチしたら、IMEを" + ResidentTest.ListStateText + "にする正規表現です。" + ModeNote + "\r\n1行1パターン、全アプリ共通で適用されます。\r\n例: \\.cs$",
            Type = "list",
            ListIndex = ResidentTest.ImeOffTitleArray,
        },
        new ConfigCategory
        {
            AppSettingKey = "ImeOffClass",
            Label = "IME-" + ResidentTest.ListStateTag + "にする入力欄",
            Desc = "特定の入力欄にフォーカスが移ったとき、IMEを" + ResidentTest.ListStateText + "にする設定です。" + ModeNote + "\r\n「アプリ名:クラス名の正規表現」を1行に1件ずつ入力してください。\r\nアプリ名は実行ファイル名（拡張子なし）、クラス名は入力欄の種類を識別する情報です。\r\n例: EXCEL:^EXCEL<$（Excelの数式バー）",
            Type = "list",
            ListIndex = ResidentTest.ImeOffClassArray,
        },
        new ConfigCategory
        {
            AppSettingKey = "UpdateTag",
            Label = "タイトル除外タグ",
            Desc = "ウィンドウタイトルの変化を判定する際に、無視する部分を表す正規表現です。\r\nマッチした部分を除去してから変化を判定します。\r\n例: \\(更新\\)",
            Type = "list",
            ListIndex = ResidentTest.RemoveUpdateTagArray,
        },
        new ConfigCategory
        {
            AppSettingKey = "NoKeyInputTime",
            Label = "未入力タイムアウト",
            Desc = "この時間、キーボードやマウスの入力が無かったら、IMEの制御状態を復元します。\r\n秒単位で入力してください。",
            Type = "seconds",
        },
        new ConfigCategory
        {
            AppSettingKey = null,
            Label = "MS-IME入力設定",
            Desc = "MS-IMEのスペース・句読点をレジストリ経由で制御します。\r\n有効にするとトレイメニューから切替できます。\r\n終了時はレジストリを元の値に復元します。",
            Type = "msime",
        },
        new ConfigCategory
        {
            AppSettingKey = "ImeControlMethod",
            Label = "IME制御方式",
            Desc = "IMEをオン/オフする方法を選びます。\r\n通常は「SendMessage」のままで使えます。\r\n切り替わらないアプリがある場合は「仮想キー」を試してください。",
            Type = "imecontrol",
        },
        new ConfigCategory
        {
            AppSettingKey = "KanaKeySuspend",
            Label = "一時停止キー",
            Desc = "選んだキー（カタカナ・ひらがな・ローマ字 / 変換 / 無変換 / Pause）を押すと、IMEの自動制御を一時停止します。\r\nもう一度押すか、設定した時間が過ぎると再開します。\r\nトレイメニューの「一時停止」「しばらく停止」と同じ停止状態です。",
            Type = "kanakey",
        },
        new ConfigCategory
        {
            AppSettingKey = "Theme",
            Label = "テーマ",
            Desc = "ウィンドウとトレイメニューの配色を選びます。\r\n「システム」を選ぶと、Windowsのアプリのテーマ（ライト/ダーク）に合わせます。",
            Type = "theme",
        },
        new ConfigCategory
        {
            AppSettingKey = null,
            Label = "自動起動",
            Desc = "Windowsへのログオン時に、AlwaysIMEを自動で起動する方法を選びます。\r\n現在のユーザーだけが対象で、管理者権限は不要です。",
            Type = "startup",
        },
        new ConfigCategory
        {
            AppSettingKey = null,
            Label = "上級者向け設定",
            Desc = "動作に詳しい方向けの設定です。\r\n通常は変更不要です。",
            Type = "advanced",
        },
        new ConfigCategory
        {
            AppSettingKey = null,
            Label = "バックアップ",
            Desc = "設定ファイルのバックアップと復元を行います。\r\n保存先は設定ファイルと同じ場所の backup フォルダーです。\r\nバックアップの対象は保存済みの設定です。",
            Type = "backup",
        },
        new ConfigCategory
        {
            AppSettingKey = null,
            Label = "拡張設定",
            Desc = "AlwaysIME.dll.config の全設定をここで変更できます。\r\n設定内容の詳細が分からないまま変更しないでください。\r\n「リセット」で初期値に戻せます（保存して閉じる／適用で反映）。",
            Type = "extended",
        },
        new ConfigCategory
        {
            AppSettingKey = null,
            Label = "バージョン情報",
            Desc = "AlwaysIMEのバージョンと、設定・ログの保存場所です。\r\n問い合わせの際は、この内容をお知らせください。",
            Type = "about",
        },
    };

    // カテゴリーごとの作業用リスト（"list"タイプのみ使用）
    private readonly Dictionary<int, List<string>> categoryItems = new Dictionary<int, List<string>>();
    private int selectedCategoryIndex = 0;
    private int editingIndex = -1; // -1 = 新規追加モード
    private float uiScale = 1f;

    // ---- コントロール ----
    private ListBox catList;
    private Label descLabel;
    // 説明文が長いときにリスト編集パネルをずらすための基準値（コンストラクターで設定）
    private int descBaseHeight, listBaseTop, listBaseHeight;

    private ListBox itemList;
    private Button btnEdit, btnDelete, btnUp, btnDown;
    private Label valLabel;
    private TextBox inputEdit;
    private Button btnAddOK;

    private Label secondsLabel;
    private NumericUpDown secondsCtrl;

    private CheckBox chkAppExitEnd;
    private Label advNote;

    // ログ出力の設定（上級者向け設定パネルの下半分）
    private static readonly string[] LogLevelLabels = ["情報以上（すべて記録）", "警告以上", "エラーのみ"];
    private static readonly string[] LogLevelValues = ["info", "warn", "error"];
    private static readonly int[] LogSizeChoices = [1, 2, 5, 10];
    private static readonly int[] LogKeepChoices = [1, 3, 5, 10];
    private readonly List<int> logSizeValues = new List<int>();
    private readonly List<int> logKeepValues = new List<int>();
    private CheckBox chkLogEnabled;
    private ComboBox cmbLogLevel, cmbLogSize, cmbLogKeep;
    private LinkLabel linkLogFolder;
    private Control[] logControls;

    // 自動起動パネル（登録の有無は、設定ファイルではなく実際のショートカット/タスクで判断する）
    private RadioButton rbAutoNone, rbAutoStartup, rbAutoTask, rbAutoTaskAdmin;
    private Label lblAutoStatus;
    private Control[] startupControls;

    // バージョン情報パネル
    private const string ReleasesUrl = "https://github.com/jarupxx/AlwaysIME/releases";
    private Label lblAboutInfo;
    private Control[] aboutControls;
    private bool autoStartLoaded = false;          // 自動起動パネルを表示して、状態を調べたか
    private AutoStartMode loadedAutoStartMode = AutoStartMode.None;
    private bool autoStartConflict = false;        // 両方に登録されていた

    // MS-IME入力設定パネル
    private static readonly string[] InputSpaceLabels = ["現在の入力モード", "常に全角", "常に半角"];
    private static readonly string[] PunctuationLabels = ["「，．」", "「、。」", "「、．」", "「，。」"];
    private CheckBox chkKeyAssign;
    private CheckBox chkMsImeSwitch;
    private ComboBox cmbSpaceInit, cmbSpaceTo, cmbPunctInit, cmbPunctTo;
    private Control[] msimeControls;
    private Label lblImeNotice;   // 対応していないIMEを使っているときの警告（MS-IME入力設定の下部）

    // 一時停止キーのパネル（「カタカナ・ひらがな・ローマ字キー」）
    private static readonly string[] KanaKeyKindLabels = ["「一時停止」の時間", "「しばらく停止」の時間"];
    // 設定値（SuspendKey）と、画面に出す名前。並びは同じ
    private static readonly string[] SuspendKeyValues = ["kana", "henkan", "muhenkan", "pause"];
    private static readonly string[] SuspendKeyLabels = ["カタカナ・ひらがな・ローマ字", "変換", "無変換", "Pause"];
    private ComboBox cmbSuspendKey;
    private static readonly string[] SuspendImeLabels = ["変更しない", "オフにする", "オンにする"];   // SuspendIme の 0 / 1 / 2 に対応
    private ComboBox cmbSuspendIme;
    private CheckBox chkKanaKey;
    private ComboBox cmbKanaKind;
    private NumericUpDown numSuspendFew, numSuspendLong;
    private Control[] kanaKeyControls;

    // テーマのパネル。設定値（Theme）と、画面に出す名前。並びは同じ
    private static readonly string[] ThemeValues = ["system", "light", "dark"];
    private static readonly string[] ThemeLabels = ["システム", "ライト", "ダーク"];
    private ComboBox cmbTheme;

    // IME制御方式のパネル。設定値（ImeControlMethod）と、画面に出す名前。並びは同じ
    private static readonly string[] ImeControlValues = ["message", "key"];
    private static readonly string[] ImeControlLabels = ["SendMessage", "仮想キー"];
    private ComboBox cmbImeControl;
    private Control[] imeControlControls;
    private Control[] themeControls;

    // バックアップパネル
    private static readonly double[] BackupHoursChoices = [1, 6, 12, 24, 48, 72];
    private static readonly int[] BackupKeepChoices = [3, 5, 10, 20, 50];
    private static readonly string[] RestoreScopeLabels = ["すべての設定", "アプリ一覧のみ", "それ以外の設定のみ"];
    // リンクの色（通常モード / ダークモードそれぞれの背景で読みやすい緑）
    private static readonly Color BackupLinkColor = Color.FromArgb(26, 127, 55);
    private static readonly Color BackupLinkColorDark = Color.FromArgb(63, 185, 80);
    private ComboBox cmbBackupHours, cmbBackupKeep, cmbRestoreDate, cmbRestoreScope;
    private readonly List<double> backupHoursValues = new List<double>();
    private readonly List<int> backupKeepValues = new List<int>();
    private List<BackupService.BackupEntry> backupChoices = new List<BackupService.BackupEntry>();
    private LinkLabel linkBackupFolder, linkBackupNow;
    private Label lblBackupLatest;
    private Button btnRestore;
    private Font backupItalicFont;
    private Control[] backupControls;

    // 拡張設定パネル（キー / 値 / リセット）
    private const string ExtColKey = "colKey";
    private const string ExtColValue = "colValue";
    private const string ExtColReset = "colReset";
    private TextBox extFilter;
    private DataGridView extGrid;
    private Font extBoldFont;

    // 拡張設定の各キーの説明（セルにマウスを合わせたときのポップアップ表示）
    private static readonly Dictionary<string, string> ConfigDescriptions = new Dictionary<string, string>
    {
        { "AlwaysIMEMode", "IMEの制御モードです。\n1: IMEオン（常にオンにする）\n2: IMEオフ\n3: グローバル（直前のIME状態を維持する）" },
        { "ImeControlMethod", "IMEをオン/オフする方法です。\nmessage: SendMessageでIMEに指示する\nkey: 仮想キー（VK_IME_ON / VK_IME_OFF）を送る\n※ key でも、直前に操作がないときは SendMessage を使います。" },
        { "Theme", "ウィンドウとトレイメニューの配色です。\nsystem: Windowsのアプリのテーマ（ライト/ダーク）に合わせる\nlight: ライト\ndark: ダーク\n※ トレイメニューへの反映は再起動後です。" },
        { "PassList", "IMEを一切操作しないアプリです。\n実行ファイル名（拡張子なし）をカンマ区切りで指定します。\n例: AlwaysIME,notepad" },
        { "ImeOffList", "アプリの切り替えやウィンドウタイトルの変化時に、IMEをオフにするアプリです。\n実行ファイル名（拡張子なし）をカンマ区切りで指定します。\n例: cmd,powershell" },
        { "ImeOffTitle", "ウィンドウタイトルにマッチしたらIMEをオフにする正規表現です。\nカンマ区切りで複数指定でき、全アプリ共通で適用されます。\n例: \\.cs$" },
        { "ImeOffClass", "特定の入力欄にフォーカスが移ったとき、IMEを自動的にオフにするIMEをオフにする設定です。\n「アプリ名:クラス名の正規表現」をカンマ区切りで複数指定できます。\nアプリ名は実行ファイル名（拡張子なし）、クラス名は入力欄の種類を識別する情報です。\n例: EXCEL:^EXCEL<$（Excelの数式バー）" },
        { "UpdateTag", "ウィンドウタイトルの変化を判定するときに無視する部分の正規表現です。\nマッチした部分を除去してから変化を判定します。カンマ区切りで複数指定できます。\n例: \\(更新\\)" },
        { "intervalTime", "IMEの状態を監視する間隔です（ミリ秒）。\n小さいほど反応が早くなりますが、負荷が増えます。\n例: 200" },
        { "SuspendFewTime", "トレイメニュー「一時停止」で、機能を停止する時間です（分）。\nKanaKeySuspend が 1 のときは、一時停止キー（SuspendKey で選んだキー）でも、この時間だけ停止します。" },
        { "SuspendTime", "トレイメニュー「しばらく停止」で、機能を停止する時間です（分）。\nKanaKeySuspend が 2 のときは、一時停止キー（SuspendKey で選んだキー）でも、この時間だけ停止します。" },
        { "KanaKeySuspend", "SuspendKey で選んだキーを押したときに、機能を一時停止するかどうかです。停止中にもう一度押すと再開します。\n0: 使わない\n1: 「一時停止」の時間（SuspendFewTime）だけ停止\n2: 「しばらく停止」の時間（SuspendTime）だけ停止\n※ キー自体の動作（IMEの切り替え）は妨げません。" },
        { "SuspendIme", "一時停止に入るときの、IMEの状態です。トレイメニューの「一時停止」「しばらく停止」でも、一時停止キーでも、同じ設定です。\n0: 変更しない\n1: オフにする（切り替えではなく、オフへ直接セットします）\n2: オンにする\n※ キーを押した直後のIME切り替え（「カタカナ・ひらがな・ローマ字」キーなど）のあとに反映するため、少し遅れます。" },
        { "SuspendKey", "一時停止に使うキーです。KanaKeySuspend が 1 または 2 のときに有効です。\nkana: カタカナ・ひらがな・ローマ字\nhenkan: 変換\nmuhenkan: 無変換\npause: Pause" },
        { "NoKeyInputTime", "この時間、キーボードやマウスの入力が無かったら、IMEの制御状態を復元します。\n単位は分です。" },
        { "Punctuation", "MS-IMEの句読点を「初期値,切替先」の形式で指定します。\n0: ，．  1: 、。  2: 、．  3: ，。\n例: 1,3\n※ MsImeSwitch が 1 のときに有効です。" },
        { "SpaceWidth", "MS-IMEのスペース入力を「初期値,切替先」の形式で指定します。\n0: 現在の入力モード  1: 常に全角  2: 常に半角\n例: 1,2\n※ MsImeSwitch が 1 のときに有効です。" },
        { "MsImeSwitch", "スペース / 句読点の切替を有効にするかどうかです。\n1: 有効（トレイメニューから切替できます）\n0: 無効（レジストリへの書き込みを行いません）" },
        { "KeyAssignment", "「変換キー」→IME-ON / 「無変換キー」→IME-OFF の割り当てです。\n1: 割り当てる  0: 割り当てない\n空欄: 管理しない（終了時には変更前の設定に戻します）" },
        { "AppExitEnd", "トレイメニューの「常駐の終了」の位置です。\n1: メニューの末尾に配置  0: 上部に配置\n※ 反映は再起動後です。" },
        { "BackupStableHours", "設定を変更してから、アプリがこの時間（単位: 時間）動作し続けたら、安定動作を確認できたとみなして「安定版バックアップ」を作成します。\n設定を試行錯誤している間は作成されません。\n0 を指定すると、確認のたびに作成します。" },
        { "BackupKeep", "保持する安定版バックアップの世代数です（1〜50）。\n超えた分は古いものから削除します。\n保存先: 設定ファイルと同じ場所の backup フォルダー" },
        { "LogEnabled", "動作ログをファイルに出力するかどうかです。\n1: 出力する  0: 出力しない\n保存先: ポータブル=実行ファイルと同じフォルダーの logs / ユーザー別=%AppData%\\AlwaysIME\\logs\nウィンドウタイトルなど、作業内容が分かる情報は記録しません。" },
        { "LogLevel", "記録するログのレベルです。\ninfo: 情報・警告・エラーをすべて記録\nwarn: 警告とエラーのみ\nerror: エラーのみ" },
        { "LogMaxSizeMB", "ログ1ファイルの最大サイズです（MB、1〜100）。\n超えると新しいファイルに切り替えます。" },
        { "LogKeep", "残しておく過去ログの数です（1〜20）。\n超えた分は古いものから削除します。" },
    };
    private Control[] extControls;
    private bool extLoading = false;
    // 読み込み時点（保存済み）の値 / 未保存の変更
    private readonly Dictionary<string, string> extBaseline = new Dictionary<string, string>();
    private readonly Dictionary<string, string> extPending = new Dictionary<string, string>();

    private Button btnSave, btnApply, btnCancel;

    // 「テーマ」で「保存して再起動」を押して閉じた。呼び出し元が、画面を閉じたあとに再起動する
    public bool RestartRequested { get; private set; }

    public ConfigForm()
    {
        InitializeComponents();
        LoadCurrentValues();
        LoadExtendedSettings();
        RenderCategory(0);
    }

    private void InitializeComponents()
    {
        using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
            uiScale = g.DpiX / 96;

        int W = (int)(720 * uiScale);
        int H = (int)(430 * uiScale);
        int LW = (int)(170 * uiScale);
        int SP = (int)(8 * uiScale);

        this.Text = AppLog.IsElevatedProcess ? "AlwaysIME 設定（管理者）" : "AlwaysIME 設定";
        this.Font = new Font("Meiryo UI", 9);
        this.FormBorderStyle = FormBorderStyle.FixedDialog;
        this.MaximizeBox = false;
        this.MinimizeBox = false;
        this.StartPosition = FormStartPosition.CenterScreen;
        this.ClientSize = new Size(W, H);

        if (ResidentTest.darkModeEnabled)
        {
            this.BackColor = Color.FromArgb(32, 32, 32);
            this.ForeColor = Color.White;
        }
        else
        {
            this.BackColor = Color.FromArgb(240, 240, 240);
        }

        // ---- 左側：カテゴリー一覧 ----
        catList = new ListBox();
        catList.Location = new Point(SP, SP);
        catList.Size = new Size(LW - SP * 2, H - SP * 2 - (int)(40 * uiScale));
        catList.IntegralHeight = false;
        foreach (var cat in categories)
            catList.Items.Add(cat.Label);
        catList.SelectedIndexChanged += CatList_SelectedIndexChanged;
        this.Controls.Add(catList);

        int RX = LW + SP;
        int RW = W - RX - SP;

        // ---- 右側：説明文 ----
        descLabel = new Label();
        descLabel.Location = new Point(RX, SP);
        descLabel.Size = new Size(RW, (int)(56 * uiScale));
        descLabel.AutoSize = false;
        this.Controls.Add(descLabel);

        int panelTop = SP + (int)(60 * uiScale);
        int panelHeight = H - panelTop - (int)(48 * uiScale);
        descBaseHeight = descLabel.Height;
        listBaseTop = panelTop;

        // ---- リスト編集パネル ----
        int btnW = (int)(76 * uiScale);
        itemList = new ListBox();
        itemList.Location = new Point(RX, panelTop);
        itemList.Size = new Size(RW - btnW - SP, panelHeight - (int)(32 * uiScale));
        itemList.IntegralHeight = false;
        listBaseHeight = itemList.Height;
        itemList.DoubleClick += (s, e) => StartEdit();
        this.Controls.Add(itemList);

        int BX = RX + RW - btnW;
        btnEdit = new Button { Text = "編集", Location = new Point(BX, panelTop), Size = new Size(btnW, (int)(24 * uiScale)) };
        btnDelete = new Button { Text = "削除", Location = new Point(BX, panelTop + (int)(28 * uiScale)), Size = new Size(btnW, (int)(24 * uiScale)) };
        btnUp = new Button { Text = "↑ 上へ", Location = new Point(BX, panelTop + (int)(60 * uiScale)), Size = new Size(btnW, (int)(24 * uiScale)) };
        btnDown = new Button { Text = "↓ 下へ", Location = new Point(BX, panelTop + (int)(88 * uiScale)), Size = new Size(btnW, (int)(24 * uiScale)) };
        btnEdit.Click += (s, e) => StartEdit();
        btnDelete.Click += (s, e) => DeleteItem();
        btnUp.Click += (s, e) => MoveItem(-1);
        btnDown.Click += (s, e) => MoveItem(1);
        this.Controls.Add(btnEdit);
        this.Controls.Add(btnDelete);
        this.Controls.Add(btnUp);
        this.Controls.Add(btnDown);

        int inputY = panelTop + panelHeight - (int)(28 * uiScale);
        valLabel = new Label { Text = "値：", Location = new Point(RX, inputY + (int)(4 * uiScale)), Size = new Size((int)(28 * uiScale), (int)(20 * uiScale)) };
        inputEdit = new TextBox { Location = new Point(RX + (int)(30 * uiScale), inputY), Size = new Size(RW - btnW - SP - (int)(34 * uiScale), (int)(24 * uiScale)) };
        btnAddOK = new Button { Text = "リストへ追加", Location = new Point(BX, inputY), Size = new Size(btnW, (int)(24 * uiScale)) };
        btnAddOK.Click += (s, e) => CommitItem();
        this.Controls.Add(valLabel);
        this.Controls.Add(inputEdit);
        this.Controls.Add(btnAddOK);

        // ---- 秒数パネル ----
        secondsLabel = new Label { Text = "秒数：", Location = new Point(RX, panelTop), Size = new Size((int)(60 * uiScale), (int)(24 * uiScale)) };
        secondsCtrl = new NumericUpDown
        {
            Location = new Point(RX + (int)(64 * uiScale), panelTop),
            Size = new Size((int)(80 * uiScale), (int)(24 * uiScale)),
            Minimum = 6,   // 6秒 = 0.1分（NoKeyInputTime の下限）
            Maximum = 3600,
            Value = 45,
        };
        this.Controls.Add(secondsLabel);
        this.Controls.Add(secondsCtrl);

        // ---- 上級者向け設定パネル ----
        chkAppExitEnd = new CheckBox
        {
            Text = "トレイメニューに「常駐の終了」を表示する",
            Location = new Point(RX, panelTop),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        advNote = new Label
        {
            Text = "※ ここで変更した内容は「保存して閉じる」または「適用」を押すまで反映されません。",
            Location = new Point(RX, panelTop + (int)(32 * uiScale)),
            Size = new Size(RW, (int)(40 * uiScale)),
        };
        this.Controls.Add(chkAppExitEnd);
        this.Controls.Add(advNote);

        // ---- MS-IME入力設定パネル ----
        chkKeyAssign = new CheckBox
        {
            Text = "「変換キー」→IME-ON / 「無変換キー」→IME-OFFに割り当てる",
            Location = new Point(RX, panelTop),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        chkMsImeSwitch = new CheckBox
        {
            Text = "スペース / 句読点切替を有効にする",
            Location = new Point(RX, panelTop + (int)(28 * uiScale)),
            Size = new Size(RW, (int)(24 * uiScale)),
        };

        // 左カラム：スペース設定  右カラム：句読点設定
        int colGap = (int)(16 * uiScale);
        int halfW = (RW - colGap) / 2;
        int colL = RX;
        int colR = RX + halfW + colGap;
        int lblW = (int)(56 * uiScale);
        int ddX = lblW + (int)(4 * uiScale);
        int ddW = (int)((halfW - ddX) * 0.8);
        int rowH = (int)(20 * uiScale);
        int yHeader = panelTop + (int)(62 * uiScale);
        int yInit = panelTop + (int)(81 * uiScale);
        int yTo = panelTop + (int)(109 * uiScale);
        int lblDy = (int)(4 * uiScale);

        Label lblSpaceHeader = MakeMsImeLabel("── スペース ──────────", colL, yHeader, halfW, (int)(18 * uiScale));
        Label lblSpaceInit = MakeMsImeLabel("初期値：", colL, yInit + lblDy, lblW, rowH);
        cmbSpaceInit = MakeMsImeCombo(InputSpaceLabels, colL + ddX, yInit, ddW);
        Label lblSpaceTo = MakeMsImeLabel("切替先：", colL, yTo + lblDy, lblW, rowH);
        cmbSpaceTo = MakeMsImeCombo(InputSpaceLabels, colL + ddX, yTo, ddW);

        Label lblPunctHeader = MakeMsImeLabel("── 句読点 ──────────", colR, yHeader, halfW, (int)(18 * uiScale));
        Label lblPunctInit = MakeMsImeLabel("初期値：", colR, yInit + lblDy, lblW, rowH);
        cmbPunctInit = MakeMsImeCombo(PunctuationLabels, colR + ddX, yInit, ddW);
        Label lblPunctTo = MakeMsImeLabel("切替先：", colR, yTo + lblDy, lblW, rowH);
        cmbPunctTo = MakeMsImeCombo(PunctuationLabels, colR + ddX, yTo, ddW);

        Label msimeHint = MakeMsImeLabel(
            "初期値：起動時・保存時にMS-IMEへ書き込む設定値です。\r\n" +
            "切替先：トレイメニューの切替項目を押したときの値です。もう一度押すと初期値に戻ります。\r\n" +
            "終了時はスペース・句読点を初期値に、キー割り当てを変更前の設定に戻します。",
            RX, panelTop + (int)(144 * uiScale), RW, (int)(110 * uiScale));

        msimeControls = new Control[]
        {
            chkKeyAssign, chkMsImeSwitch,
            lblSpaceHeader, lblSpaceInit, cmbSpaceInit, lblSpaceTo, cmbSpaceTo,
            lblPunctHeader, lblPunctInit, cmbPunctInit, lblPunctTo, cmbPunctTo,
            msimeHint,
        };
        this.Controls.AddRange(msimeControls);

        lblImeNotice = new Label
        {
            Location = new Point(RX, panelTop + (int)(262 * uiScale)),
            Size = new Size(RW, (int)(36 * uiScale)),
            ForeColor = ResidentTest.darkModeEnabled ? Color.FromArgb(255, 170, 60) : Color.FromArgb(192, 80, 0),
            Visible = false,
        };
        this.Controls.Add(lblImeNotice);
        // 入力方式の切り替えや、他のウィンドウから戻ったときに、判定をやり直す
        this.Activated += (s, e) => RefreshImeNotice();
        this.InputLanguageChanged += (s, e) => RefreshImeNotice();

        // ---- 拡張設定パネル（キー / 値 / リセット） ----
        extFilter = new TextBox
        {
            Location = new Point(RX, panelTop),
            Size = new Size(RW, (int)(24 * uiScale)),
            PlaceholderText = "フィルタ設定",
        };
        extFilter.TextChanged += (s, e) => ApplyExtFilter();

        extGrid = new DataGridView
        {
            Location = new Point(RX, panelTop + (int)(28 * uiScale)),
            Size = new Size(RW, panelHeight - (int)(28 * uiScale)),
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.CellSelect,
            EditMode = DataGridViewEditMode.EditOnEnter,
            BackgroundColor = SystemColors.Window,
            BorderStyle = BorderStyle.FixedSingle,
        };
        extGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = ExtColKey,
            HeaderText = "キー",
            ReadOnly = true,
            Width = (int)(150 * uiScale),
            SortMode = DataGridViewColumnSortMode.Automatic,
        });
        extGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = ExtColValue,
            HeaderText = "値",
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
            SortMode = DataGridViewColumnSortMode.NotSortable,
        });
        extGrid.Columns.Add(new DataGridViewButtonColumn
        {
            Name = ExtColReset,
            HeaderText = "",
            Text = "リセット",
            UseColumnTextForButtonValue = true,
            FlatStyle = FlatStyle.Flat,
            Width = (int)(76 * uiScale),
            SortMode = DataGridViewColumnSortMode.NotSortable,
        });
        extBoldFont = new Font(extGrid.Font, FontStyle.Bold);
        extGrid.CellContentClick += ExtGrid_CellContentClick;
        extGrid.CellEndEdit += ExtGrid_CellEndEdit;
        extGrid.DataError += (s, e) => e.ThrowException = false;

        if (ResidentTest.darkModeEnabled)
        {
            extGrid.BackgroundColor = Color.FromArgb(32, 32, 32);
            extGrid.GridColor = Color.FromArgb(70, 70, 70);
            extGrid.EnableHeadersVisualStyles = false;
            extGrid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(55, 55, 55);
            extGrid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            extGrid.DefaultCellStyle.BackColor = Color.FromArgb(45, 45, 45);
            extGrid.DefaultCellStyle.ForeColor = Color.White;
            extGrid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(80, 80, 120);
            extGrid.DefaultCellStyle.SelectionForeColor = Color.White;
        }

        extControls = new Control[] { extFilter, extGrid };
        this.Controls.AddRange(extControls);

        // ---- バックアップパネル ----
        int bkComboW = (int)(RW * 0.42);
        int bkComboX = RX + RW - bkComboW;
        int bkRow1 = panelTop + (int)(28 * uiScale);
        int bkRow2 = panelTop + (int)(56 * uiScale);
        int bkLblDy = (int)(4 * uiScale);
        int bkLblW = RW - bkComboW - SP;

        Label hdrAuto = new Label
        {
            Text = "自動バックアップ",
            Location = new Point(RX, panelTop),
            Size = new Size(RW, (int)(20 * uiScale)),
            Font = extBoldFont,
        };
        Label lblBackupHours = MakeMsImeLabel("安定版の作成タイミング", RX, bkRow1 + bkLblDy, bkLblW, (int)(20 * uiScale));
        cmbBackupHours = MakeMsImeCombo(Array.Empty<string>(), bkComboX, bkRow1, bkComboW);
        Label lblBackupKeep = MakeMsImeLabel("バックアップの最大数", RX, bkRow2 + bkLblDy, bkLblW, (int)(20 * uiScale));
        cmbBackupKeep = MakeMsImeCombo(Array.Empty<string>(), bkComboX, bkRow2, bkComboW);

        Color backupLinkColor = ResidentTest.darkModeEnabled ? BackupLinkColorDark : BackupLinkColor;
        linkBackupFolder = new LinkLabel
        {
            Text = "バックアップフォルダーを表示📂",
            Location = new Point(RX, panelTop + (int)(92 * uiScale)),
            AutoSize = true,
            LinkColor = backupLinkColor,
            ActiveLinkColor = backupLinkColor,
            VisitedLinkColor = backupLinkColor,
            LinkBehavior = LinkBehavior.HoverUnderline,
        };
        linkBackupFolder.LinkClicked += (s, e) => OpenBackupFolder();

        linkBackupNow = new LinkLabel
        {
            Text = "今すぐバックアップ💾",
            Location = new Point(RX, panelTop + (int)(116 * uiScale)),
            AutoSize = true,
            LinkColor = backupLinkColor,
            ActiveLinkColor = backupLinkColor,
            VisitedLinkColor = backupLinkColor,
            LinkBehavior = LinkBehavior.HoverUnderline,
        };
        linkBackupNow.LinkClicked += (s, e) => BackupNowClicked();

        backupItalicFont = new Font(this.Font, FontStyle.Italic);
        lblBackupLatest = new Label
        {
            Location = new Point(RX, panelTop + (int)(138 * uiScale)),
            Size = new Size(RW, (int)(36 * uiScale)),
            Font = backupItalicFont,
        };

        Label backupSeparator = new Label
        {
            BorderStyle = BorderStyle.Fixed3D,
            Location = new Point(RX, panelTop + (int)(180 * uiScale)),
            Size = new Size(RW, 2),
        };

        Label hdrRestore = new Label
        {
            Text = "バックアップの復元",
            Location = new Point(RX, panelTop + (int)(190 * uiScale)),
            Size = new Size(RW, (int)(20 * uiScale)),
            Font = extBoldFont,
        };
        int restoreW = (int)(RW * 0.7);
        cmbRestoreDate = MakeMsImeCombo(Array.Empty<string>(), RX, panelTop + (int)(216 * uiScale), restoreW);
        cmbRestoreScope = MakeMsImeCombo(Array.Empty<string>(), RX, panelTop + (int)(244 * uiScale), restoreW);
        cmbRestoreScope.Items.Add("復元オプションを選択");
        cmbRestoreScope.Items.AddRange(RestoreScopeLabels);
        cmbRestoreScope.SelectedIndex = 0;
        btnRestore = new Button
        {
            Text = "復元する",
            Enabled = false,
            Location = new Point(RX, panelTop + (int)(274 * uiScale)),
            Size = new Size(restoreW, (int)(26 * uiScale)),
        };
        cmbRestoreDate.SelectedIndexChanged += (s, e) => UpdateRestoreButton();
        cmbRestoreScope.SelectedIndexChanged += (s, e) => UpdateRestoreButton();
        btnRestore.Click += (s, e) => RestoreSelectedBackup();

        backupControls = new Control[]
        {
            hdrAuto, lblBackupHours, cmbBackupHours, lblBackupKeep, cmbBackupKeep,
            linkBackupFolder, linkBackupNow, lblBackupLatest, backupSeparator,
            hdrRestore, cmbRestoreDate, cmbRestoreScope, btnRestore,
        };
        this.Controls.AddRange(backupControls);

        // ---- 上級者向け設定パネル：ログ出力 ----
        int lgSep = panelTop + (int)(36 * uiScale);
        int lgHdr = panelTop + (int)(44 * uiScale);
        int lgChk = panelTop + (int)(68 * uiScale);
        int lgRow1 = panelTop + (int)(96 * uiScale);
        int lgRow2 = panelTop + (int)(124 * uiScale);
        int lgRow3 = panelTop + (int)(152 * uiScale);

        Label logSeparator = new Label
        {
            BorderStyle = BorderStyle.Fixed3D,
            Location = new Point(RX, lgSep),
            Size = new Size(RW, 2),
        };
        Label hdrLog = new Label
        {
            Text = "ログ出力",
            Location = new Point(RX, lgHdr),
            Size = new Size(RW, (int)(20 * uiScale)),
            Font = extBoldFont,
        };
        chkLogEnabled = new CheckBox
        {
            Text = "動作ログをファイルに出力する",
            Location = new Point(RX, lgChk),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        chkLogEnabled.CheckedChanged += (s, e) => UpdateLogControlsEnabled();
        Label lblLogLevel = MakeMsImeLabel("記録するレベル", RX, lgRow1 + bkLblDy, bkLblW, (int)(20 * uiScale));
        cmbLogLevel = MakeMsImeCombo(LogLevelLabels, bkComboX, lgRow1, bkComboW);
        Label lblLogSize = MakeMsImeLabel("1ファイルの最大サイズ", RX, lgRow2 + bkLblDy, bkLblW, (int)(20 * uiScale));
        cmbLogSize = MakeMsImeCombo(Array.Empty<string>(), bkComboX, lgRow2, bkComboW);
        Label lblLogKeep = MakeMsImeLabel("残す過去ログの数", RX, lgRow3 + bkLblDy, bkLblW, (int)(20 * uiScale));
        cmbLogKeep = MakeMsImeCombo(Array.Empty<string>(), bkComboX, lgRow3, bkComboW);

        linkLogFolder = new LinkLabel
        {
            Text = "ログフォルダーを表示📂",
            Location = new Point(RX, panelTop + (int)(184 * uiScale)),
            AutoSize = true,
            LinkColor = backupLinkColor,
            ActiveLinkColor = backupLinkColor,
            VisitedLinkColor = backupLinkColor,
            LinkBehavior = LinkBehavior.HoverUnderline,
        };
        linkLogFolder.LinkClicked += (s, e) => OpenLogFolder();

        // 注記は、ログ出力の設定の下に置く
        advNote.Location = new Point(RX, panelTop + (int)(212 * uiScale));

        logControls = new Control[]
        {
            logSeparator, hdrLog, chkLogEnabled,
            lblLogLevel, cmbLogLevel, lblLogSize, cmbLogSize, lblLogKeep, cmbLogKeep,
            linkLogFolder,
        };
        this.Controls.AddRange(logControls);

        // ---- 一時停止キーのパネル ----
        int kcComboW = (int)(RW * 0.42);
        int kcValueX = RX + RW - kcComboW;
        int kcLblW = RW - kcComboW - SP;
        int kcDy = (int)(4 * uiScale);
        int kcNumW = (int)(80 * uiScale);
        int kcRowKey = panelTop + (int)(28 * uiScale);
        int kcRowKind = panelTop + (int)(54 * uiScale);
        int kcRowFew = panelTop + (int)(114 * uiScale);
        int kcRowLong = panelTop + (int)(142 * uiScale);
        int kcRowIme = panelTop + (int)(172 * uiScale);

        chkKanaKey = new CheckBox
        {
            Text = "指定のキーで一時停止 / 再開する",
            Location = new Point(RX, panelTop),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        chkKanaKey.CheckedChanged += (s, e) => UpdateKanaKeyControlsEnabled();
        Label lblSuspendKey = MakeMsImeLabel("一時停止に使うキー", RX, kcRowKey + kcDy, kcLblW, (int)(20 * uiScale));
        cmbSuspendKey = MakeMsImeCombo(SuspendKeyLabels, kcValueX, kcRowKey, kcComboW);
        Label lblKanaKind = MakeMsImeLabel("キーを押したときに停止する時間", RX, kcRowKind + kcDy, kcLblW, (int)(20 * uiScale));
        cmbKanaKind = MakeMsImeCombo(KanaKeyKindLabels, kcValueX, kcRowKind, kcComboW);

        Label kanaSeparator = new Label
        {
            BorderStyle = BorderStyle.Fixed3D,
            Location = new Point(RX, panelTop + (int)(86 * uiScale)),
            Size = new Size(RW, 2),
        };
        Label hdrKanaTime = new Label
        {
            Text = "停止時間の長さ（トレイメニューの項目と共通）",
            Location = new Point(RX, panelTop + (int)(92 * uiScale)),
            Size = new Size(RW, (int)(20 * uiScale)),
            Font = extBoldFont,
        };
        Label lblKanaFew = MakeMsImeLabel("「一時停止」の時間", RX, kcRowFew + kcDy, kcLblW, (int)(20 * uiScale));
        numSuspendFew = new NumericUpDown
        {
            Location = new Point(kcValueX, kcRowFew),
            Size = new Size(kcNumW, (int)(24 * uiScale)),
            Minimum = 1,     // SuspendFewTime / SuspendTime の範囲（1〜1440分）
            Maximum = 1440,
            Value = 5,
        };
        Label lblKanaFewUnit = MakeMsImeLabel("分", kcValueX + kcNumW + SP, kcRowFew + kcDy, (int)(30 * uiScale), (int)(20 * uiScale));
        Label lblKanaLong = MakeMsImeLabel("「しばらく停止」の時間", RX, kcRowLong + kcDy, kcLblW, (int)(20 * uiScale));
        numSuspendLong = new NumericUpDown
        {
            Location = new Point(kcValueX, kcRowLong),
            Size = new Size(kcNumW, (int)(24 * uiScale)),
            Minimum = 1,
            Maximum = 1440,
            Value = 45,
        };
        Label lblKanaLongUnit = MakeMsImeLabel("分", kcValueX + kcNumW + SP, kcRowLong + kcDy, (int)(30 * uiScale), (int)(20 * uiScale));

        Label lblSuspendIme = MakeMsImeLabel("一時停止するときのIME（メニュー・キー共通）", RX, kcRowIme + kcDy, kcLblW, (int)(20 * uiScale));
        cmbSuspendIme = MakeMsImeCombo(SuspendImeLabels, kcValueX, kcRowIme, kcComboW);

        Label kanaHint = MakeMsImeLabel(
            "・一時停止中にもう一度キーを押すと、すぐに再開します。\r\n" +
            "・一時停止中は、トレイアイコンがオレンジ色になり、一時停止マークが表示されます。\r\n" +
            "・キー本来の動作は、そのまま使用できます。\r\n" +
            "・管理者権限で動作しているウィンドウでは、キーを検出できない場合があります。\r\n" +
            "　その場合は、AlwaysIMEも管理者として起動してください。 \r\n" +
            "※ 変更は「保存して閉じる」または「適用」を押すと反映されます。",
            RX, panelTop + (int)(202 * uiScale), RW, (int)(112 * uiScale));

        kanaKeyControls = new Control[]
        {
            chkKanaKey, lblSuspendKey, cmbSuspendKey, lblKanaKind, cmbKanaKind, kanaSeparator, hdrKanaTime,
            lblKanaFew, numSuspendFew, lblKanaFewUnit,
            lblKanaLong, numSuspendLong, lblKanaLongUnit,
            lblSuspendIme, cmbSuspendIme,
            kanaHint,
        };
        this.Controls.AddRange(kanaKeyControls);

        // ---- テーマのパネル ----
        int thLblW = (int)(48 * uiScale);
        Label lblTheme = MakeMsImeLabel("配色:", RX, panelTop + (int)(4 * uiScale), thLblW, (int)(20 * uiScale));
        cmbTheme = MakeMsImeCombo(ThemeLabels, RX + thLblW, panelTop, (int)(180 * uiScale));
        Label themeHint = MakeMsImeLabel(
            "・「保存して再起動」を押すと、設定を保存してAlwaysIMEを再起動し、テーマが全体に反映されます。\r\n" +
            "・「適用」を押すと保存だけ行います。トレイメニューへの反映は次の再起動後、設定画面の配色は開き直すと変わります。",
            RX, panelTop + (int)(44 * uiScale), RW, (int)(96 * uiScale));
        themeControls = new Control[] { lblTheme, cmbTheme, themeHint };
        this.Controls.AddRange(themeControls);

        // ---- IME制御方式のパネル ----
        int icLblW = (int)(48 * uiScale);
        Label lblImeControl = MakeMsImeLabel("方式:", RX, panelTop + (int)(4 * uiScale), icLblW, (int)(20 * uiScale));
        cmbImeControl = MakeMsImeCombo(ImeControlLabels, RX + icLblW, panelTop, (int)(180 * uiScale));
        Label imeControlHint = MakeMsImeLabel(
            "・SendMessage: IMEのウィンドウへ直接指示します。\r\n" +
            "・仮想キー: IMEオン / IMEオフのキーを押したのと同じ操作をします。\r\n" +
            "　キーボードやマウスの操作直後以外は、スリープを妨げないようにSendMessageを使います。\r\n" +
            "・IMEの種類によっては、仮想キーに対応していない場合があります。\r\n" +
            "※ 変更は「保存して閉じる」または「適用」を押すと反映されます。",
            RX, panelTop + (int)(44 * uiScale), RW, (int)(112 * uiScale));
        imeControlControls = new Control[] { lblImeControl, cmbImeControl, imeControlHint };
        this.Controls.AddRange(imeControlControls);

        // ---- 自動起動パネル ----
        int hintX = RX + (int)(22 * uiScale);
        int hintW = RW - (int)(22 * uiScale);
        rbAutoNone = new RadioButton
        {
            Text = "自動起動しない",
            Location = new Point(RX, panelTop),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        rbAutoStartup = new RadioButton
        {
            Text = "スタートアップにショートカットを作成する",
            Location = new Point(RX, panelTop + (int)(26 * uiScale)),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        Label hintStartup = MakeMsImeLabel(
            "Windowsへのログオン後、すぐに起動します。\r\n現在のユーザーの「スタートアップ」フォルダーにショートカットを作成します。",
            hintX, panelTop + (int)(50 * uiScale), hintW, (int)(34 * uiScale));
        rbAutoTask = new RadioButton
        {
            Text = "タスクスケジューラに登録する",
            Location = new Point(RX, panelTop + (int)(88 * uiScale)),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        Label hintTask = MakeMsImeLabel(
            "ログオンの10秒後に起動します。管理者権限は不要です。\r\n組織の設定によっては、登録できない場合があります。",
            hintX, panelTop + (int)(112 * uiScale), hintW, (int)(34 * uiScale));
        rbAutoTaskAdmin = new RadioButton
        {
            Text = "タスクスケジューラに登録する（管理者権限で実行）",
            Location = new Point(RX, panelTop + (int)(150 * uiScale)),
            Size = new Size(RW, (int)(24 * uiScale)),
        };
        Label hintTaskAdmin = MakeMsImeLabel(
            "管理者権限で動くウィンドウでも、IMEを制御できます。\r\n" +
            "AlwaysIMEを管理者として起動しているときだけ、選べます。",
            hintX, panelTop + (int)(174 * uiScale), hintW, (int)(34 * uiScale));
        lblAutoStatus = new Label
        {
            Location = new Point(RX, panelTop + (int)(228 * uiScale)),
            Size = new Size(RW, (int)(34 * uiScale)),
            Font = extBoldFont,
        };
        Label autoNote = MakeMsImeLabel(
            "※ 2つの方法は同時に使えません。選ばなかった方法の登録は削除します。\r\n" +
            "※ 実行ファイルを移動すると、次回の起動時に登録内容を自動で更新します。\r\n" +
            "※ 変更は「保存して閉じる」または「適用」を押すと反映されます。",
            RX, panelTop + (int)(266 * uiScale), RW, (int)(48 * uiScale));

        startupControls = new Control[]
        {
            rbAutoNone, rbAutoStartup, hintStartup, rbAutoTask, hintTask,
            rbAutoTaskAdmin, hintTaskAdmin, lblAutoStatus, autoNote,
        };
        this.Controls.AddRange(startupControls);

        // ---- バージョン情報パネル ----
        Color aboutLinkColor = ResidentTest.darkModeEnabled ? BackupLinkColorDark : BackupLinkColor;
        Label lblAboutName = new Label
        {
            Text = "AlwaysIME",
            Location = new Point(RX, panelTop),
            Size = new Size(RW, (int)(24 * uiScale)),
            Font = new Font(this.Font.FontFamily, this.Font.Size + 3, FontStyle.Bold),
        };
        lblAboutInfo = new Label
        {
            Location = new Point(RX, panelTop + (int)(32 * uiScale)),
            Size = new Size(RW, (int)(150 * uiScale)),
        };
        LinkLabel linkReleases = new LinkLabel
        {
            Text = "最新版を確認する（GitHub Releases）",
            Location = new Point(RX, panelTop + (int)(192 * uiScale)),
            AutoSize = true,
            LinkColor = aboutLinkColor,
            ActiveLinkColor = aboutLinkColor,
            VisitedLinkColor = aboutLinkColor,
            LinkBehavior = LinkBehavior.HoverUnderline,
        };
        linkReleases.LinkClicked += (s, e) => OpenReleasesPage();
        LinkLabel linkCopyInfo = new LinkLabel
        {
            Text = "この内容をコピーする",
            Location = new Point(RX, panelTop + (int)(216 * uiScale)),
            AutoSize = true,
            LinkColor = aboutLinkColor,
            ActiveLinkColor = aboutLinkColor,
            VisitedLinkColor = aboutLinkColor,
            LinkBehavior = LinkBehavior.HoverUnderline,
        };
        linkCopyInfo.LinkClicked += (s, e) => CopyAboutInfo();
        aboutControls = new Control[] { lblAboutName, lblAboutInfo, linkReleases, linkCopyInfo };
        this.Controls.AddRange(aboutControls);

        // ---- 下部ボタン ----
        int btnY = H - (int)(36 * uiScale);
        btnSave = new Button { Text = "保存して閉じる", Location = new Point(RX, btnY), Size = new Size((int)(120 * uiScale), (int)(28 * uiScale)) };
        btnApply = new Button { Text = "適用", Location = new Point(RX + (int)(124 * uiScale), btnY), Size = new Size((int)(80 * uiScale), (int)(28 * uiScale)) };
        btnCancel = new Button { Text = "キャンセル", Location = new Point(W - SP - (int)(80 * uiScale), btnY), Size = new Size((int)(80 * uiScale), (int)(28 * uiScale)) };
        btnSave.Click += (s, e) =>
        {
            // 「テーマ」では、このボタンは「保存して再起動」。保存できたときだけ再起動を依頼する
            bool restart = categories[selectedCategoryIndex].Type == "theme";
            if (SaveAll())
            {
                RestartRequested = restart;
                this.DialogResult = DialogResult.OK;
                this.Close();
            }
        };
        btnApply.Click += (s, e) => SaveAll();
        btnCancel.Click += (s, e) => { this.DialogResult = DialogResult.Cancel; this.Close(); };
        this.AcceptButton = btnSave;
        this.Controls.Add(btnSave);
        this.Controls.Add(btnApply);
        this.Controls.Add(btnCancel);

        if (ResidentTest.darkModeEnabled)
        {
            foreach (Control c in this.Controls)
            {
                if (c is Label || c is CheckBox || c is RadioButton)
                    c.ForeColor = Color.White;
                if (c is Button || c is TextBox || c is ListBox || c is NumericUpDown || c is ComboBox)
                {
                    c.BackColor = Color.FromArgb(45, 45, 45);
                    c.ForeColor = Color.White;
                }
            }
        }

        // バックアップ画面の補足の色（ダークモードの一括着色より後に設定する）
        lblBackupLatest.ForeColor = Color.Gray;
    }

    // 「MS-IME入力設定」の下部に、現在選択中のIMEが対応していない旨を表示する（表示だけで、設定は無効にしない）
    private void RefreshImeNotice()
    {
        if (lblImeNotice == null)
            return;
        string text = null;
        if (categories[selectedCategoryIndex].Type == "msime")
        {
            switch (ImeEnvironment.GetStatus())
            {
                case ImeEnvironment.Status.NotMsIme:
                    text = "現在選択中のIMEでは利用できません。\r\nWindows 11の新しいMicrosoft IMEを選ぶと利用できます。";
                    break;
                case ImeEnvironment.Status.CompatMode:
                    text = "互換モード（旧IME）のMicrosoft IMEでは、スペース・句読点の切替を利用できません。\r\n「変換キー」/「無変換キー」の割り当ては利用できます。";
                    break;
            }
        }
        lblImeNotice.Text = text ?? "";
        lblImeNotice.Visible = text != null;
    }

    // ---- バージョン情報 ----
    private static string GetVersionText()
    {
        var asm = typeof(ConfigForm).Assembly;
        string v = null;
        var attrs = asm.GetCustomAttributes(typeof(System.Reflection.AssemblyInformationalVersionAttribute), false);
        if (attrs.Length > 0)
            v = ((System.Reflection.AssemblyInformationalVersionAttribute)attrs[0]).InformationalVersion;
        if (string.IsNullOrEmpty(v))
            v = asm.GetName().Version?.ToString();
        if (string.IsNullOrEmpty(v))
            return "不明";
        // ビルド情報（+コミットハッシュ）は、先頭7文字だけ添える
        int plus = v.IndexOf('+');
        if (plus >= 0)
        {
            string hash = v.Substring(plus + 1);
            v = v.Substring(0, plus) + (hash.Length >= 7 ? " (" + hash.Substring(0, 7) + ")" : "");
        }
        return v;
    }

    // .csprojの<Copyright>（AssemblyCopyrightAttribute）。未設定なら空文字
    private static string GetCopyrightText()
    {
        var attrs = typeof(ConfigForm).Assembly.GetCustomAttributes(typeof(System.Reflection.AssemblyCopyrightAttribute), false);
        return attrs.Length > 0 ? ((System.Reflection.AssemblyCopyrightAttribute)attrs[0]).Copyright ?? "" : "";
    }

    private static string BuildAboutText()
    {
        string copyright = GetCopyrightText();
        string logDir = AppLog.LogDirectory;
        return "バージョン: " + GetVersionText() + "\r\n" +
               "ライセンス: MIT License\r\n" +
               "実行権限: " + (AppLog.IsElevatedProcess ? "管理者" : "通常のユーザー") + "\r\n" +
               (copyright.Length > 0 ? copyright + "\r\n" : "") + "\r\n" +
               "設定ファイル: " + ConfigStore.FilePath + "\r\n" +
               "保存方法: " + (ConfigStore.IsPortable ? "ポータブル（実行ファイルと同じフォルダー）" : "ユーザー別（%AppData%）") + "\r\n" +
               "ログ: " + (string.IsNullOrEmpty(logDir) ? "（なし）" : logDir);
    }

    private void RefreshAboutPanel()
    {
        lblAboutInfo.Text = BuildAboutText();
    }

    private void CopyAboutInfo()
    {
        try
        {
            Clipboard.SetText("AlwaysIME\r\n" + BuildAboutText());
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "コピーできませんでした。\n\n" + ex.Message, "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void OpenReleasesPage()
    {
        try
        {
            Process.Start(new ProcessStartInfo { FileName = ReleasesUrl, UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "ページを開けませんでした。\n\n" + ReleasesUrl + "\n" + ex.Message, "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static Label MakeMsImeLabel(string text, int x, int y, int w, int h)
    {
        return new Label { Text = text, Location = new Point(x, y), Size = new Size(w, h) };
    }

    private static ComboBox MakeMsImeCombo(string[] items, int x, int y, int w)
    {
        var cmb = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Location = new Point(x, y),
            Width = w,
        };
        cmb.Items.AddRange(items);
        return cmb;
    }

    private static void SetAppSetting(Configuration config, string key, string value)
    {
        if (config.AppSettings.Settings[key] != null)
            config.AppSettings.Settings[key].Value = value;
        else
            config.AppSettings.Settings.Add(key, value);
    }

    private void LoadCurrentValues()
    {
        foreach (var cat in categories)
        {
            if (cat.Type == "list")
            {
                string[] source = ResidentTest.List[cat.ListIndex];
                categoryItems[Array.IndexOf(categories, cat)] = source != null
                    ? new List<string>(source)
                    : new List<string>();
            }
        }
        LoadBackupSettings();
        LoadLogSettings();
        secondsCtrl.Value = Math.Max(secondsCtrl.Minimum, Math.Min(secondsCtrl.Maximum, ResidentTest.noKeyInputInterval / 1000));
        chkAppExitEnd.Checked = ResidentTest.AppExitEndEnabled;

        // ---- MS-IME入力設定 ----
        // キー割り当て: 設定済みならその値、未設定ならレジストリの現在値
        // （互換モード（旧IME）では、キー設定テーブルの現在の状態を見る）
        string keyAssignBuff = ConfigurationManager.AppSettings["KeyAssignment"];
        if (!string.IsNullOrEmpty(keyAssignBuff))
        {
            chkKeyAssign.Checked = keyAssignBuff == "1";
        }
        else if (ImeEnvironment.GetStatus() == ImeEnvironment.Status.CompatMode)
        {
            chkKeyAssign.Checked = LegacyKeyAssignment.IsAssigned();
        }
        else
        {
            chkKeyAssign.Checked = ResidentTest.ReadMsImeDword("IsKeyAssignmentEnabled") == 1;
        }

        // 切替の有効/無効: 明示設定があればその値、未設定なら従来の設定値の有無で判定
        string switchBuff = ConfigurationManager.AppSettings["MsImeSwitch"];
        string punctBuff = ConfigurationManager.AppSettings["Punctuation"];
        string spaceBuff = ConfigurationManager.AppSettings["SpaceWidth"];
        chkMsImeSwitch.Checked = string.IsNullOrEmpty(switchBuff)
            ? (ResidentTest.IsMsImePairConfigured(punctBuff) || ResidentTest.IsMsImePairConfigured(spaceBuff))
            : switchBuff == "1";

        // 初期値/切替先: 設定済みならその値、未設定ならレジストリの現在値を初期値にする
        int regSpace = ResidentTest.ReadMsImeDword("InputSpace") ?? ResidentTest.IME_AUTO_WIDTH_SPACE;
        if (regSpace < ResidentTest.IME_AUTO_WIDTH_SPACE || regSpace > ResidentTest.IME_HALF_WIDTH_SPACE)
            regSpace = ResidentTest.IME_AUTO_WIDTH_SPACE;
        int? regOption1 = ResidentTest.ReadMsImeDword("option1");
        int regPunct = regOption1.HasValue ? (regOption1.Value >> 16) & 0x3 : ResidentTest.IME_TOUTEN_KUTENN;

        int spaceInit = regSpace;
        int spaceTo = regSpace == ResidentTest.IME_HALF_WIDTH_SPACE ? ResidentTest.IME_FULL_WIDTH_SPACE : ResidentTest.IME_HALF_WIDTH_SPACE;
        if (ResidentTest.TryParseConfigPair(spaceBuff, ResidentTest.IME_HALF_WIDTH_SPACE, out int cfgSpaceInit, out int cfgSpaceTo)
            && !(cfgSpaceInit == 0 && cfgSpaceTo == 0))
        {
            spaceInit = cfgSpaceInit;
            spaceTo = cfgSpaceTo;
        }

        int punctInit = regPunct;
        int punctTo = ResidentTest.IME_COMMA_KUTENN;
        if (ResidentTest.TryParseConfigPair(punctBuff, ResidentTest.IME_COMMA_KUTENN, out int cfgPunctInit, out int cfgPunctTo)
            && !(cfgPunctInit == 0 && cfgPunctTo == 0))
        {
            punctInit = cfgPunctInit;
            punctTo = cfgPunctTo;
        }

        cmbSpaceInit.SelectedIndex = spaceInit;
        cmbSpaceTo.SelectedIndex = spaceTo;
        cmbPunctInit.SelectedIndex = punctInit;
        cmbPunctTo.SelectedIndex = punctTo;

        // ---- 一時停止キー ----
        LoadKanaKeySettings();

        // ---- テーマ ----
        LoadThemeSetting();
        LoadImeControlSetting();
    }

    private void LoadImeControlSetting()
    {
        string value = ConfigurationManager.AppSettings["ImeControlMethod"];
        int index = Array.IndexOf(ImeControlValues, (value ?? "").Trim().ToLowerInvariant());
        cmbImeControl.SelectedIndex = index < 0 ? 0 : index;
    }

    // 設定ファイルの Theme を読み込む。未設定・不正な値のときは、ひな形の値、それも無ければ「システム」
    private void LoadThemeSetting()
    {
        string value = ConfigurationManager.AppSettings["Theme"];
        int index = Array.IndexOf(ThemeValues, (value ?? "").Trim().ToLowerInvariant());
        if (index < 0 && ConfigStore.Defaults.TryGetValue("Theme", out string defTheme))
        {
            index = Array.IndexOf(ThemeValues, defTheme);
        }
        cmbTheme.SelectedIndex = index < 0 ? 0 : index;
    }

    // ============================================================
    // 一時停止キー（「カタカナ・ひらがな・ローマ字キー」）
    // ============================================================

    private void LoadKanaKeySettings()
    {
        // 0・未設定・不正な値のときは「使わない」。選択は「しばらく停止」から始める
        string mode = ConfigurationManager.AppSettings["KanaKeySuspend"];
        chkKanaKey.Checked = mode == "1" || mode == "2";
        cmbKanaKind.SelectedIndex = mode == "1" ? 0 : 1;
        // 一時停止に使うキー。未設定・不正な値のときは、ひな形の値、それも無ければ「カタカナ・ひらがな・ローマ字」
        string keyValue = ConfigurationManager.AppSettings["SuspendKey"];
        int keyIndex = Array.IndexOf(SuspendKeyValues, (keyValue ?? "").Trim().ToLowerInvariant());
        if (keyIndex < 0 && ConfigStore.Defaults.TryGetValue("SuspendKey", out string defKey))
        {
            keyIndex = Array.IndexOf(SuspendKeyValues, defKey);
        }
        cmbSuspendKey.SelectedIndex = keyIndex < 0 ? 0 : keyIndex;
        // 一時停止するときのIME。未設定・不正な値のときは「変更しない」
        string imeValue = ConfigurationManager.AppSettings["SuspendIme"];
        cmbSuspendIme.SelectedIndex = imeValue == "1" ? 1 : imeValue == "2" ? 2 : 0;
        LoadMinutes(numSuspendFew, "SuspendFewTime");
        LoadMinutes(numSuspendLong, "SuspendTime");
        UpdateKanaKeyControlsEnabled();
    }

    // 設定ファイルの分数を読み込む。読めないときはひな形の値、それも読めないときは下限にする
    private static void LoadMinutes(NumericUpDown ctrl, string key)
    {
        int v;
        if (!int.TryParse(ConfigurationManager.AppSettings[key], NumberStyles.Integer, CultureInfo.InvariantCulture, out v))
        {
            if (!(ConfigStore.Defaults.TryGetValue(key, out string d)
                && int.TryParse(d, NumberStyles.Integer, CultureInfo.InvariantCulture, out v)))
            {
                v = (int)ctrl.Minimum;
            }
        }
        ctrl.Value = Math.Max(ctrl.Minimum, Math.Min(ctrl.Maximum, v));
    }

    // キーでの一時停止を使わない設定のときは、使う時間の選択を操作できないようにする
    // （「一時停止」「しばらく停止」の時間は、メニューでも使うため、常に変更できる）
    private void UpdateKanaKeyControlsEnabled()
    {
        cmbSuspendKey.Enabled = chkKanaKey.Checked;
        cmbKanaKind.Enabled = chkKanaKey.Checked;
    }

    // ============================================================
    // バックアップ（自動バックアップの設定 / 今すぐバックアップ / 復元）
    // ============================================================

    // 設定ファイルの値を、コンボボックスへ読み込む（一覧にない値は選択肢として追加する）
    private void LoadBackupSettings()
    {
        double hours = 24;
        if (double.TryParse(ConfigurationManager.AppSettings["BackupStableHours"], NumberStyles.Float,
                CultureInfo.InvariantCulture, out double h) && h >= 0 && !double.IsInfinity(h))
            hours = h;
        var hoursList = new List<double>(BackupHoursChoices);
        if (!hoursList.Contains(hours))
        {
            hoursList.Add(hours);
            hoursList.Sort();
        }
        backupHoursValues.Clear();
        cmbBackupHours.Items.Clear();
        foreach (double v in hoursList)
        {
            backupHoursValues.Add(v);
            cmbBackupHours.Items.Add(v == 0 ? "確認のたびに作成" : $"変更後 {v:0.##}時間動作したら");
        }
        cmbBackupHours.SelectedIndex = backupHoursValues.IndexOf(hours);

        int keep = 5;
        if (int.TryParse(ConfigurationManager.AppSettings["BackupKeep"], NumberStyles.Integer,
                CultureInfo.InvariantCulture, out int k))
            keep = Math.Clamp(k, 1, 50);
        var keepList = new List<int>(BackupKeepChoices);
        if (!keepList.Contains(keep))
        {
            keepList.Add(keep);
            keepList.Sort();
        }
        backupKeepValues.Clear();
        cmbBackupKeep.Items.Clear();
        foreach (int v in keepList)
        {
            backupKeepValues.Add(v);
            cmbBackupKeep.Items.Add(v.ToString());
        }
        cmbBackupKeep.SelectedIndex = backupKeepValues.IndexOf(keep);
    }

    // ============================================================
    // 自動起動
    // ============================================================

    // 実際の登録状態を調べて、画面に反映する（タスクスケジューラへの問い合わせがあるため、パネルを初めて開いたときに行う）
    private void LoadAutoStartState()
    {
        Cursor previous = this.Cursor;
        this.Cursor = Cursors.WaitCursor;
        try
        {
            AutoStartState state = AutoStart.Detect();
            loadedAutoStartMode = state.Mode;
            autoStartConflict = state.Conflict;
            autoStartLoaded = true;

            rbAutoNone.Checked = state.Mode == AutoStartMode.None;
            rbAutoStartup.Checked = state.Mode == AutoStartMode.StartupFolder;
            rbAutoTask.Checked = state.Mode == AutoStartMode.TaskScheduler;
            rbAutoTaskAdmin.Checked = state.Mode == AutoStartMode.TaskSchedulerElevated;

            // 管理者権限での登録は、管理者として起動した AlwaysIME だけが変更できる。
            //  ・管理者権限で登録済み、かつ通常権限で起動中 : すべての選択肢を無効にして、現在の状態を表示する
            //  ・それ以外で通常権限で起動中                : 「管理者権限で実行」だけを無効にする
            bool locked = state.LockedForCurrentProcess;
            rbAutoNone.Enabled = !locked;
            rbAutoStartup.Enabled = !locked;
            rbAutoTask.Enabled = !locked;
            rbAutoTaskAdmin.Enabled = AppLog.IsElevatedProcess;
            if (locked)
                rbAutoTaskAdmin.Enabled = false;

            string text;
            if (state.Conflict)
                text = "現在の状態: スタートアップとタスクスケジューラの両方に登録されています。\r\n保存すると、選んだ方法だけにします。";
            else if (state.Mode == AutoStartMode.StartupFolder)
                text = "現在の状態: スタートアップにショートカットがあります。";
            else if (state.Mode == AutoStartMode.TaskSchedulerElevated)
                text = locked
                    ? "現在の状態: タスクスケジューラに、管理者権限で登録されています。\r\n変更するには、AlwaysIMEを管理者として起動してください。"
                    : "現在の状態: タスクスケジューラに、管理者権限で登録されています。";
            else if (state.Mode == AutoStartMode.TaskScheduler)
                text = "現在の状態: タスクスケジューラに登録されています。";
            else
                text = "現在の状態: 自動起動は設定されていません。";
            if (state.TaskExists == null)
                text += "\r\n（タスクスケジューラの状態を確認できませんでした。）";
            lblAutoStatus.Text = text;
        }
        finally
        {
            this.Cursor = previous;
        }
    }

    // 選択された方法を登録する（パネルを開いていない場合や、変更がない場合は何もしない）
    private void ApplyAutoStartSelection()
    {
        if (!autoStartLoaded)
            return;

        AutoStartMode selected = rbAutoTaskAdmin.Checked ? AutoStartMode.TaskSchedulerElevated
            : rbAutoTask.Checked ? AutoStartMode.TaskScheduler
            : rbAutoStartup.Checked ? AutoStartMode.StartupFolder
            : AutoStartMode.None;
        if (selected == loadedAutoStartMode && !autoStartConflict)
            return;

        // 管理者権限で自動起動する実行ファイルが、ユーザー権限で書き換えられる場所にあると、
        // 差し替えによって管理者権限を得られてしまう。登録する前に、確認する。
        if (selected == AutoStartMode.TaskSchedulerElevated && !AutoStart.IsProtectedInstallLocation())
        {
            string dir = Path.GetDirectoryName(Environment.ProcessPath) ?? "";
            DialogResult answer = MessageBox.Show(this,
                "この実行ファイルの場所は、通常のユーザー権限で書き換えられる可能性があります。\n" +
                "管理者権限で自動起動する場合、実行ファイルを差し替えられると、管理者権限で実行されるおそれがあります。\n\n" +
                $"場所: {dir}\n\n" +
                "Program Filesなど、管理者だけが書き換えられる場所に置くことを勧めます。\n" +
                "このまま登録しますか？",
                "AlwaysIME", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes)
            {
                LoadAutoStartState();   // 選択を、実際の登録状態に戻す
                return;
            }
        }

        Cursor previous = this.Cursor;
        this.Cursor = Cursors.WaitCursor;
        bool ok;
        string error;
        try
        {
            ok = AutoStart.TryApply(selected, out error);
        }
        finally
        {
            this.Cursor = previous;
        }

        if (!ok)
        {
            MessageBox.Show(this, "自動起動の設定を完全には変更できませんでした。\n\n" + error,
                "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        // 実際の登録状態を読み直して、画面に反映する
        LoadAutoStartState();
    }

    // ログ出力の設定を、コントロールへ読み込む（一覧にない値は選択肢として追加する）
    private void LoadLogSettings()
    {
        chkLogEnabled.Checked = AppLog.ParseEnabled(ConfigurationManager.AppSettings["LogEnabled"]);

        string level = AppLog.ParseLevel(ConfigurationManager.AppSettings["LogLevel"]);
        cmbLogLevel.SelectedIndex = Math.Max(0, Array.IndexOf(LogLevelValues, level));

        int size = AppLog.ParseMaxSizeMB(ConfigurationManager.AppSettings["LogMaxSizeMB"]);
        var sizeList = new List<int>(LogSizeChoices);
        if (!sizeList.Contains(size))
        {
            sizeList.Add(size);
            sizeList.Sort();
        }
        logSizeValues.Clear();
        cmbLogSize.Items.Clear();
        foreach (int v in sizeList)
        {
            logSizeValues.Add(v);
            cmbLogSize.Items.Add($"{v} MB");
        }
        cmbLogSize.SelectedIndex = logSizeValues.IndexOf(size);

        int keep = AppLog.ParseKeep(ConfigurationManager.AppSettings["LogKeep"]);
        var keepList = new List<int>(LogKeepChoices);
        if (!keepList.Contains(keep))
        {
            keepList.Add(keep);
            keepList.Sort();
        }
        logKeepValues.Clear();
        cmbLogKeep.Items.Clear();
        foreach (int v in keepList)
        {
            logKeepValues.Add(v);
            cmbLogKeep.Items.Add($"{v} 個");
        }
        cmbLogKeep.SelectedIndex = logKeepValues.IndexOf(keep);

        UpdateLogControlsEnabled();
    }

    // ログ出力を行わない設定のときは、詳細な設定を操作できないようにする
    private void UpdateLogControlsEnabled()
    {
        bool on = chkLogEnabled.Checked;
        cmbLogLevel.Enabled = on;
        cmbLogSize.Enabled = on;
        cmbLogKeep.Enabled = on;
    }

    private void OpenLogFolder()
    {
        string dir = AppLog.LogDirectory;
        if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
        {
            MessageBox.Show(this, "ログフォルダーがありません。", "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        try
        {
            Process.Start(new ProcessStartInfo { FileName = dir, UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "フォルダーを開けませんでした。\n\n" + ex.Message, "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static string DescribeBackup(BackupService.BackupEntry entry)
    {
        string date = entry.SavedUtc.ToLocalTime().ToString("yyyy/MM/dd HH:mm");
        return entry.Kind switch
        {
            BackupService.BackupKind.Latest => $"最新の設定　{date}",
            BackupService.BackupKind.Stable => $"安定版 #{entry.Seq}　{date}",
            _ => $"復元前の設定 #{entry.Seq}　{date}",
        };
    }

    // 最新のバックアップの表示と、復元できる一覧を更新する
    private void RefreshBackupPanel()
    {
        backupChoices = BackupService.GetBackups();

        cmbRestoreDate.Items.Clear();
        cmbRestoreDate.Items.Add("日付を選択");
        foreach (var entry in backupChoices)
            cmbRestoreDate.Items.Add(DescribeBackup(entry));
        cmbRestoreDate.SelectedIndex = 0;
        cmbRestoreScope.SelectedIndex = 0;

        var latest = backupChoices.FirstOrDefault(b => b.Kind == BackupService.BackupKind.Latest);
        var stable = backupChoices.FirstOrDefault(b => b.Kind == BackupService.BackupKind.Stable);
        lblBackupLatest.Text =
            "最新のバックアップ: " + (latest != null ? latest.SavedUtc.ToLocalTime().ToString("yyyy年M月d日 HH:mm") : "なし") + "\r\n" +
            "最新の安定版: " + (stable != null
                ? $"#{stable.Seq}（{stable.SavedUtc.ToLocalTime():yyyy年M月d日 HH:mm}）"
                : "なし");
        UpdateRestoreButton();
    }

    private void UpdateRestoreButton()
    {
        btnRestore.Enabled = cmbRestoreDate.SelectedIndex > 0 && cmbRestoreScope.SelectedIndex > 0;
    }

    private void OpenBackupFolder()
    {
        string dir = BackupService.BackupDirectory;
        if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
        {
            MessageBox.Show(this, "バックアップフォルダーがありません。", "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        try
        {
            Process.Start(new ProcessStartInfo { FileName = dir, UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "フォルダーを開けませんでした。\n\n" + ex.Message, "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void BackupNowClicked()
    {
        BackupService.BackupNow(out string message);
        RefreshBackupPanel();
        MessageBox.Show(this, message, "バックアップ", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void RestoreSelectedBackup()
    {
        int dateIdx = cmbRestoreDate.SelectedIndex - 1;
        int scopeIdx = cmbRestoreScope.SelectedIndex - 1;
        if (dateIdx < 0 || dateIdx >= backupChoices.Count || scopeIdx < 0)
            return;
        BackupService.BackupEntry entry = backupChoices[dateIdx];
        var scope = (BackupService.RestoreScope)scopeIdx;

        string confirm = $"「{DescribeBackup(entry)}」から復元します。\n復元する範囲: {RestoreScopeLabels[scopeIdx]}\n\n" +
            "現在の設定は「復元前の設定」として残します。\nこの画面で保存していない変更は失われます。\n\n復元しますか？";
        if (MessageBox.Show(this, confirm, "バックアップの復元", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;

        if (!BackupService.RestoreFrom(entry, scope, out string error))
        {
            MessageBox.Show(this, "復元できませんでした。\n\n" + error, "バックアップの復元", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        // 復元した内容をアプリと各画面へ反映する
        ConfigurationManager.RefreshSection("appSettings");
        ResidentTest.ApplyMsImeSettings();
        LoadCurrentValues();
        LoadExtendedSettings();
        RenderCategory(selectedCategoryIndex);
        MessageBox.Show(this, "復元しました。", "バックアップの復元", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            extBoldFont?.Dispose();
            backupItalicFont?.Dispose();
        base.Dispose(disposing);
    }

    // ============================================================
    // 拡張設定（AlwaysIME.dll.config の全キーを キー / 値 / リセット で編集）
    // ============================================================

    // AlwaysIME.dll.config の appSettings を読み込んで一覧を作り直す。
    // ファイルに無い既知のキーは初期値を表示する（編集しない限り書き込まない）。
    private void LoadExtendedSettings()
    {
        extLoading = true;
        try
        {
            extGrid.EndEdit();
            extGrid.CurrentCell = null;
            extGrid.Rows.Clear();
            extBaseline.Clear();
            extPending.Clear();

            Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
            foreach (string key in config.AppSettings.Settings.AllKeys)
                extBaseline[key] = config.AppSettings.Settings[key].Value ?? "";
            foreach (var kv in ConfigStore.Defaults)
            {
                if (!extBaseline.ContainsKey(kv.Key))
                    extBaseline[kv.Key] = kv.Value;
            }

            var keys = new List<string>(extBaseline.Keys);
            keys.Sort(StringComparer.OrdinalIgnoreCase);
            foreach (string key in keys)
            {
                int row = extGrid.Rows.Add(key, extBaseline[key]);
                UpdateExtRowStyle(extGrid.Rows[row]);
                SetExtToolTips(extGrid.Rows[row], key);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("設定ファイルの読み込みに失敗しました: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            extLoading = false;
        }
        ApplyExtFilter();
    }

    // キー・値・リセットの各セルに、説明と初期値をポップアップで表示する
    private static void SetExtToolTips(DataGridViewRow row, string key)
    {
        bool hasDefault = ConfigStore.Defaults.TryGetValue(key, out string defaultValue);
        string description = ConfigDescriptions.TryGetValue(key, out string d)
            ? d
            : "この項目の説明はありません。";
        if (key == "ImeOffList" || key == "ImeOffTitle" || key == "ImeOffClass")
        {
            // モード2では一覧のものが「IMEオン」になるため、説明の「オフ」を現在のモードに合わせる
            description = description.Replace("オフにする", ResidentTest.ListStateText + "にする");
            if (ResidentTest.ListMeansOn)
            {
                description += "\n※ AlwaysIMEMode=2のため、IMEは通常オフで、ここに載せたものだけオンになります。";
            }
        }
        string defaultText = hasDefault
            ? (defaultValue.Length == 0 ? "初期値: （空欄）" : "初期値: " + defaultValue)
            : "初期値: （なし）";

        string text = key + "\n\n" + description + "\n\n" + defaultText;
        row.Cells[ExtColKey].ToolTipText = text;
        row.Cells[ExtColValue].ToolTipText = text;
        row.Cells[ExtColReset].ToolTipText = hasDefault
            ? (defaultValue.Length == 0
                ? "「" + key + "」を初期値（空欄）に戻します。"
                : "「" + key + "」を初期値「" + defaultValue + "」に戻します。")
            : "この項目には初期値がないため、リセットできません。";
    }

    // キーまたは値にフィルタ文字列を含む行だけを表示する
    private void ApplyExtFilter()
    {
        if (extGrid == null || extLoading)
            return;
        string filter = extFilter.Text.Trim();
        extGrid.EndEdit();
        extGrid.CurrentCell = null; // 現在行は非表示にできないため
        foreach (DataGridViewRow row in extGrid.Rows)
        {
            string key = Convert.ToString(row.Cells[ExtColKey].Value) ?? "";
            string value = Convert.ToString(row.Cells[ExtColValue].Value) ?? "";
            row.Visible = filter.Length == 0
                || key.IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0
                || value.IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }

    // 値セルの編集が終わったら変更を記録する
    private void ExtGrid_CellEndEdit(object sender, DataGridViewCellEventArgs e)
    {
        if (extLoading || e.RowIndex < 0 || extGrid.Columns[e.ColumnIndex].Name != ExtColValue)
            return;
        DataGridViewRow row = extGrid.Rows[e.RowIndex];
        SetExtValue(row, Convert.ToString(row.Cells[ExtColValue].Value) ?? "");
    }

    // 「リセット」ボタン: そのキーの値を初期値に戻す
    private void ExtGrid_CellContentClick(object sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || extGrid.Columns[e.ColumnIndex].Name != ExtColReset)
            return;
        DataGridViewRow row = extGrid.Rows[e.RowIndex];
        string key = Convert.ToString(row.Cells[ExtColKey].Value) ?? "";
        if (!ConfigStore.Defaults.TryGetValue(key, out string defaultValue))
            return;
        extGrid.EndEdit();
        SetExtValue(row, defaultValue);
    }

    private void SetExtValue(DataGridViewRow row, string value)
    {
        string key = Convert.ToString(row.Cells[ExtColKey].Value) ?? "";
        extLoading = true;
        row.Cells[ExtColValue].Value = value;
        extLoading = false;

        if (extBaseline.TryGetValue(key, out string baseline) && baseline == value)
            extPending.Remove(key);
        else
            extPending[key] = value;
        UpdateExtRowStyle(row);
    }

    // 変更済みの値は太字+背景色、初期値のままならリセットボタンを灰色にする
    private void UpdateExtRowStyle(DataGridViewRow row)
    {
        string key = Convert.ToString(row.Cells[ExtColKey].Value) ?? "";
        string current = Convert.ToString(row.Cells[ExtColValue].Value) ?? "";
        bool changed = extPending.ContainsKey(key);
        bool atDefault = !ConfigStore.Defaults.TryGetValue(key, out string defaultValue) || current == defaultValue;

        DataGridViewCell valueCell = row.Cells[ExtColValue];
        valueCell.Style.Font = changed ? extBoldFont : null;
        valueCell.Style.BackColor = changed
            ? (ResidentTest.darkModeEnabled ? Color.FromArgb(75, 65, 25) : Color.FromArgb(255, 250, 205))
            : Color.Empty;

        DataGridViewCell resetCell = row.Cells[ExtColReset];
        resetCell.Style.ForeColor = atDefault
            ? Color.Gray
            : (ResidentTest.darkModeEnabled ? Color.White : SystemColors.ControlText);
        resetCell.Style.BackColor = ResidentTest.darkModeEnabled ? Color.FromArgb(55, 55, 55) : SystemColors.Control;
    }

    private void CatList_SelectedIndexChanged(object sender, EventArgs e)
    {
        int idx = catList.SelectedIndex;
        if (idx < 0)
            return;
        extGrid.EndEdit();
        ConfirmPendingInput();
        selectedCategoryIndex = idx;
        RenderCategory(idx);
    }

    // 説明文が既定の高さ（約3行）に収まらないとき、説明ラベルを広げ、その分だけリストと操作ボタンを下げる。
    // 下段の入力欄は動かさず、リストの高さを縮めて収める
    private void FitListPanelToDescription()
    {
        int needed = TextRenderer.MeasureText(descLabel.Text, descLabel.Font,
            new Size(descLabel.Width, int.MaxValue), TextFormatFlags.WordBreak).Height + (int)(4 * uiScale);
        int extra = Math.Max(0, needed - descBaseHeight);
        // リストが小さくなりすぎないよう、ずらす量には上限を設ける
        extra = Math.Min(extra, Math.Max(0, listBaseHeight - (int)(80 * uiScale)));

        descLabel.Height = descBaseHeight + extra;
        int top = listBaseTop + extra;
        itemList.Top = top;
        itemList.Height = listBaseHeight - extra;
        btnEdit.Top = top;
        btnDelete.Top = top + (int)(28 * uiScale);
        btnUp.Top = top + (int)(60 * uiScale);
        btnDown.Top = top + (int)(88 * uiScale);
    }

    private void RenderCategory(int idx)
    {
        catList.SelectedIndexChanged -= CatList_SelectedIndexChanged;
        catList.SelectedIndex = idx;
        catList.SelectedIndexChanged += CatList_SelectedIndexChanged;

        var cat = categories[idx];
        descLabel.Text = cat.Desc;

        bool isList = cat.Type == "list";
        if (isList)
        {
            FitListPanelToDescription();
        }
        else
        {
            descLabel.Height = descBaseHeight;
        }
        bool isSeconds = cat.Type == "seconds";
        bool isAdvanced = cat.Type == "advanced";
        bool isMsIme = cat.Type == "msime";

        itemList.Visible = isList;
        btnEdit.Visible = isList;
        btnDelete.Visible = isList;
        btnUp.Visible = isList;
        btnDown.Visible = isList;
        valLabel.Visible = isList;
        inputEdit.Visible = isList;
        btnAddOK.Visible = isList;

        secondsLabel.Visible = isSeconds;
        secondsCtrl.Visible = isSeconds;

        chkAppExitEnd.Visible = isAdvanced;
        advNote.Visible = isAdvanced;
        foreach (Control c in logControls)
            c.Visible = isAdvanced;

        bool isStartup = cat.Type == "startup";
        foreach (Control c in startupControls)
            c.Visible = isStartup;
        if (isStartup && !autoStartLoaded)
            LoadAutoStartState();

        foreach (Control c in msimeControls)
            c.Visible = isMsIme;
        RefreshImeNotice();

        bool isKanaKey = cat.Type == "kanakey";
        foreach (Control c in kanaKeyControls)
            c.Visible = isKanaKey;

        bool isTheme = cat.Type == "theme";
        foreach (Control c in themeControls)
            c.Visible = isTheme;
        foreach (Control c in imeControlControls)
            c.Visible = cat.Type == "imecontrol";
        // テーマは再起動しないと全体に反映されないため、ボタンの名前を切り替える
        btnSave.Text = isTheme ? "保存して再起動" : "保存して閉じる";

        foreach (Control c in extControls)
            c.Visible = cat.Type == "extended";

        bool isBackup = cat.Type == "backup";
        foreach (Control c in backupControls)
            c.Visible = isBackup;
        if (isBackup)
            RefreshBackupPanel();

        bool isAbout = cat.Type == "about";
        foreach (Control c in aboutControls)
            c.Visible = isAbout;
        if (isAbout)
            RefreshAboutPanel();

        if (isList)
        {
            editingIndex = -1;
            inputEdit.Text = "";
            btnAddOK.Text = "リストへ追加";
            RefreshListBox(0);
        }
    }

    private List<string> CurrentItems => categoryItems[selectedCategoryIndex];

    private void RefreshListBox(int selectOneBased)
    {
        var items = CurrentItems;
        itemList.BeginUpdate();
        itemList.Items.Clear();
        foreach (var v in items)
            itemList.Items.Add(v);
        itemList.EndUpdate();
        if (selectOneBased > 0 && selectOneBased <= items.Count)
            itemList.SelectedIndex = selectOneBased - 1;
        else if (items.Count > 0)
            itemList.SelectedIndex = 0;
    }

    private void StartEdit()
    {
        int idx = itemList.SelectedIndex;
        if (idx < 0)
            return;
        editingIndex = idx;
        inputEdit.Text = CurrentItems[idx];
        btnAddOK.Text = "更新";
        inputEdit.Focus();
    }

    private void CommitItem()
    {
        string val = inputEdit.Text.Trim();
        if (val.Length == 0)
            return;
        var items = CurrentItems;
        if (editingIndex < 0)
        {
            items.Add(val);
            RefreshListBox(items.Count);
        }
        else
        {
            items[editingIndex] = val;
            RefreshListBox(editingIndex + 1);
            editingIndex = -1;
        }
        inputEdit.Text = "";
        btnAddOK.Text = "リストへ追加";
        inputEdit.Focus();
    }

    private void DeleteItem()
    {
        int idx = itemList.SelectedIndex;
        if (idx < 0)
            return;
        var items = CurrentItems;
        items.RemoveAt(idx);
        RefreshListBox(Math.Min(idx + 1, items.Count));
    }

    private void MoveItem(int direction)
    {
        int idx = itemList.SelectedIndex;
        var items = CurrentItems;
        int newIdx = idx + direction;
        if (idx < 0 || newIdx < 0 || newIdx >= items.Count)
            return;
        (items[idx], items[newIdx]) = (items[newIdx], items[idx]);
        RefreshListBox(newIdx + 1);
    }

    // 値欄に未確定の入力が残っていたら確認する
    private void ConfirmPendingInput()
    {
        var cat = categories[selectedCategoryIndex];
        if (cat.Type != "list")
            return;
        string val = inputEdit.Text.Trim();
        if (val.Length == 0)
            return;
        string action = editingIndex < 0 ? "追加" : "更新";
        var result = MessageBox.Show(
            $"値欄に入力が残っています：\n\n    {val}\n\nリストに{action}しますか？",
            "未確定の入力", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (result == DialogResult.Yes)
            CommitItem();
        else
        {
            inputEdit.Text = "";
            btnAddOK.Text = "リストへ追加";
            editingIndex = -1;
        }
    }

    private bool SaveAll()
    {
        ConfirmPendingInput();

        Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);

        for (int i = 0; i < categories.Length; i++)
        {
            var cat = categories[i];
            if (cat.Type == "list")
            {
                string[] arr = categoryItems[i].Distinct().ToArray();
                ResidentTest.List[cat.ListIndex] = arr;
                config.AppSettings.Settings[cat.AppSettingKey].Value = string.Join(",", arr);
            }
        }

        int seconds = (int)secondsCtrl.Value;
        ResidentTest.noKeyInputInterval = seconds * 1000;
        config.AppSettings.Settings["NoKeyInputTime"].Value = (seconds / 60.0).ToString("0.####", System.Globalization.CultureInfo.InvariantCulture);

        ResidentTest.AppExitEndEnabled = chkAppExitEnd.Checked;
        config.AppSettings.Settings["AppExitEnd"].Value = ResidentTest.AppExitEndEnabled ? "1" : "0";

        // テーマ
        SetAppSetting(config, "Theme", ThemeValues[Math.Max(0, cmbTheme.SelectedIndex)]);

        // IME制御方式
        SetAppSetting(config, "ImeControlMethod", ImeControlValues[Math.Max(0, cmbImeControl.SelectedIndex)]);

        // MS-IME入力設定(設定ファイルに項目が無い場合は追加する)
        SetAppSetting(config, "KeyAssignment", chkKeyAssign.Checked ? "1" : "0");
        SetAppSetting(config, "MsImeSwitch", chkMsImeSwitch.Checked ? "1" : "0");
        SetAppSetting(config, "SpaceWidth", $"{cmbSpaceInit.SelectedIndex},{cmbSpaceTo.SelectedIndex}");
        SetAppSetting(config, "Punctuation", $"{cmbPunctInit.SelectedIndex},{cmbPunctTo.SelectedIndex}");

        // 一時停止キー（使わないときは 0。使うときは、停止する時間の種類。1: 一時停止 / 2: しばらく停止）
        SetAppSetting(config, "KanaKeySuspend", !chkKanaKey.Checked ? "0" : (cmbKanaKind.SelectedIndex == 0 ? "1" : "2"));
        SetAppSetting(config, "SuspendIme", Math.Max(0, cmbSuspendIme.SelectedIndex).ToString(CultureInfo.InvariantCulture));
        SetAppSetting(config, "SuspendKey", SuspendKeyValues[Math.Max(0, cmbSuspendKey.SelectedIndex)]);
        SetAppSetting(config, "SuspendFewTime", ((int)numSuspendFew.Value).ToString(CultureInfo.InvariantCulture));
        SetAppSetting(config, "SuspendTime", ((int)numSuspendLong.Value).ToString(CultureInfo.InvariantCulture));

        // 自動バックアップの設定
        if (cmbBackupHours.SelectedIndex >= 0)
            SetAppSetting(config, "BackupStableHours", backupHoursValues[cmbBackupHours.SelectedIndex].ToString("0.####", CultureInfo.InvariantCulture));
        if (cmbBackupKeep.SelectedIndex >= 0)
            SetAppSetting(config, "BackupKeep", backupKeepValues[cmbBackupKeep.SelectedIndex].ToString(CultureInfo.InvariantCulture));

        // ログ出力の設定
        SetAppSetting(config, "LogEnabled", chkLogEnabled.Checked ? "1" : "0");
        if (cmbLogLevel.SelectedIndex >= 0)
            SetAppSetting(config, "LogLevel", LogLevelValues[cmbLogLevel.SelectedIndex]);
        if (cmbLogSize.SelectedIndex >= 0)
            SetAppSetting(config, "LogMaxSizeMB", logSizeValues[cmbLogSize.SelectedIndex].ToString(CultureInfo.InvariantCulture));
        if (cmbLogKeep.SelectedIndex >= 0)
            SetAppSetting(config, "LogKeep", logKeepValues[cmbLogKeep.SelectedIndex].ToString(CultureInfo.InvariantCulture));

        // 拡張設定で変更(リセット含む)したキーを書き込む。他の画面と同じキーを両方で変更した場合は拡張設定を優先する
        extGrid.EndEdit();
        foreach (var kv in extPending)
            SetAppSetting(config, kv.Key, kv.Value);

        try
        {
            config.Save(ConfigurationSaveMode.Modified);
        }
        catch (Exception ex)
        {
            // 書き込めない場所（Program Files配下、読み取り専用など）では、保存できなかったことを知らせる
            AppLog.Error("設定を保存できませんでした: " + ConfigStore.FilePath, ex);
            MessageBox.Show(this,
                "設定を保存できませんでした。\n\n" +
                $"場所: {ConfigStore.FilePath}\n{ex.Message}\n\n" +
                "書き込める場所へ移動するか、設定ファイルの権限を確認してください。",
                "AlwaysIME", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        ConfigurationManager.RefreshSection("appSettings");

        // 設定画面の配色は、次に開くときから変わる（拡張設定で変更した Theme も含めて、保存後の値で決める）
        ResidentTest.darkModeEnabled = ResidentTest.ResolveDarkMode(ConfigurationManager.AppSettings["Theme"]);

        // ログの設定を即時反映する
        AppLog.ReloadSettings();

        // レジストリとトレイメニューへ即時反映する
        ResidentTest.ApplyMsImeSettings();

        // 拡張設定で他の画面と共通のキーを変更した場合に備えて、各画面を保存後の内容で更新する
        bool extChanged = extPending.Count > 0;
        if (extChanged)
            LoadCurrentValues();
        LoadExtendedSettings();
        if (extChanged)
            RenderCategory(selectedCategoryIndex);

        // 自動起動（スタートアップ / タスクスケジューラ）。設定ファイルではなく、直接登録・削除する
        ApplyAutoStartSelection();

        Debug.WriteLine("設定を保存しました");
        return true;
    }
}
