# プライバシーポリシー / Privacy Policy

[日本語](#日本語) | [English](#english)

最終更新 / Last updated: 2026-12-31 (AlwaysIME 0.8.3)

---

## 日本語

AlwaysIME は、Windows のタスクトレイに常駐し、アプリに合わせて IME のオン／オフを切り替えるツールです。
**AlwaysIME は、個人情報を含め、いかなる情報もインターネットや外部のサービスへ送信しません。**

### AlwaysIME が端末内で扱う情報

IME を切り替えるために、次の情報をこの端末の中だけで読み取ります。外部へ送信・共有することはなく、保存もしません。

- 前面ウィンドウのアプリ名、ウィンドウタイトル、クラス名（切り替え対象の判定に使います）
- 最後にキーボード・マウス操作があった時刻（「一定時間入力がなければ IME を初期状態に戻す」機能に使います）
- 一時停止キー（かな・変換・無変換・Pause のいずれか）が押されたかどうか。この機能は**初期設定では無効**で、有効にしたときだけ使います（下記「キーボードの監視について」を参照）

### キーボードの監視について

「一時停止キー」の機能は、初期設定では無効です。有効にした場合だけ、Windows のキーボードフックを使い、利用者が選んだ1つのキー（カタカナ・ひらがな・ローマ字、変換、無変換、Pause のいずれか）が押されたかどうかを調べます。

- Windows の仕組み上、フックにはすべてのキー操作の通知が届きますが、AlwaysIME は選ばれたキーかどうかを判定するだけで、それ以外のキーの情報は、その場で破棄します。保存、ログへの記録、外部への送信は行いません。
- 入力された文字の内容（パスワードや文章など）は、記録しません。
- キー操作は妨げません（キーは、そのまま本来のアプリへ渡されます）。
- 設定画面で無効にすると、キーボードフックそのものを外します。

### 端末内に保存する情報

- 設定ファイルとバックアップ（利用者が設定画面で入力した内容。アプリ名やウィンドウタイトルの判定条件を含みます）
- ログファイル。起動・終了や不具合などの動作記録のみを残し、ウィンドウタイトルや入力内容など作業内容が分かる情報は記録しません。

保存先は、既定では `%AppData%\AlwaysIME` です（ポータブル版は実行ファイルと同じフォルダー）。

### 外部サービス・外部処理・認証情報

- 外部サービスへの通信、解析（アナリティクス）、広告、自動アップデートの確認は行いません。
- データを処理する外部の事業者（プロセッサー）はありません。
- ID、パスワード、トークンなどの認証情報は扱いません。
- 設定画面の「最新版をダウンロード」を押すと、既定のブラウザーで GitHub Releases のページを開きます。これはブラウザーによる通常のアクセスで、AlwaysIME 自身がデータを送るわけではありません。

### 保持期間と削除

- 設定とログは、利用者が削除するまで端末に残ります。ログは、設定した最大サイズと世代数を超えると古いものから自動で削除されます。
- すべて削除するには、AlwaysIME を終了してアンインストールしたあと、`%AppData%\AlwaysIME` フォルダーを削除してください。

### 利用者が選べること

- 設定画面の「上級者向け設定」で、ログの出力とレベルを変更または無効にできます。
- 一時停止キーの機能は、初期設定では無効です。有効にしても、設定画面でいつでも無効にできます（無効にすると、キーボードフックを外します）。
- 自動起動はいつでも解除できます。
- トレイメニューから、一時停止または終了できます。

### 変更・問い合わせ

このポリシーを変更する場合は、このファイルを更新します。
お問い合わせは [GitHub Issues](https://github.com/jarupxx/AlwaysIME/issues) へお願いします。

---

## English

AlwaysIME is a Windows system-tray utility that switches the IME on or off depending on the application you are using.
**AlwaysIME does not send any information, including personal information, to the internet or to any external service.**

### Information handled on your device

To control the IME, AlwaysIME reads the following information locally. It is never sent or shared outside your device.

- The foreground window's application name, window title and window class (used to decide when to switch the IME)
- The time of the last keyboard or mouse input (used by the "reset the IME after a period of inactivity" feature)
- Whether the suspend key (one of Kana, Henkan, Muhenkan or Pause) was pressed. This feature is **disabled by default** and is used only if you enable it (see "About keyboard monitoring" below)

### About keyboard monitoring

The "suspend key" feature is disabled by default. Only when you enable it does AlwaysIME use a Windows keyboard hook to check whether the one key you chose (Katakana/Hiragana/Romaji, Henkan, Muhenkan or Pause) was pressed.

- By design of Windows, the hook is notified of every key event, but AlwaysIME only checks whether it is the chosen key and immediately discards the information for every other key. Nothing is stored, logged or transmitted.
- The content of what you type (passwords, text and so on) is not recorded.
- Key events are not blocked; they are passed on to the application as usual.
- Disabling the feature in the settings window removes the keyboard hook entirely.

### Information stored on your device

- Settings and backups (what you enter in the settings window, including application name and window title matching rules)
- Log files, which contain only operational records such as startup, shutdown and errors. Window titles and typed content are not logged.

By default these are stored in `%AppData%\AlwaysIME` (in the executable's folder for the portable version).

### External services, external processing and credentials

- No network communication, analytics, advertising or automatic update checks.
- There are no third-party processors of your data.
- AlwaysIME does not handle credentials such as IDs, passwords or tokens.
- The "download the latest version" button in the settings window opens the GitHub Releases page in your default browser. That is ordinary browser access; AlwaysIME itself transmits no data.

### Retention and deletion

- Settings and logs stay on your device until you delete them. Logs are rotated automatically and old generations are deleted once the configured size and count limits are reached.
- To remove everything, exit and uninstall AlwaysIME, then delete the `%AppData%\AlwaysIME` folder.

### Your controls

- Logging can be turned off or its level changed under "Advanced settings".
- The suspend key feature is off by default. If you turn it on, you can turn it off again at any time in the settings window, which removes the keyboard hook.
- Auto-start can be disabled at any time.
- You can pause or exit AlwaysIME from the tray menu.

### Changes and contact

If this policy changes, this file will be updated.
Please contact us through [GitHub Issues](https://github.com/jarupxx/AlwaysIME/issues).
