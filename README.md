# AlwaysIME

[English](README.en.md) | [日本語](README.md)

<div align="center">
  <img
    src="https://github.com/user-attachments/assets/2bab68cb-b733-40d7-9427-7ff4a00c2890"
    alt="AlwaysIMEの4コマ漫画 画像生成：Canva（AI）"
    width="472"
  />
  <p>画像生成：Canva（AI）</p>
</div>

## 概要

AlwaysIME は、Windows のタスクトレイに常駐し、アプリに合わせて IME の状態を切り替えるツールです。入力方法を気にせず、日本語をそのまま入力できます。

## 主な機能

- アプリやウィンドウタイトルに応じて、IME をオン／オフ
- 一定時間入力がなければ、IME を初期状態に戻す
- 対応する Microsoft IME のスペース幅・句読点・キー割り当てを設定
- 自動起動、設定のバックアップと復元

## ダウンロード

最新版（.NET 10版）は、GitHub Releases からダウンロードできます。

[**AlwaysIME 最新版をダウンロード**](https://github.com/jarupxx/AlwaysIME/releases)

現在、開発・更新を継続しているのは .NET 10版です。

### 旧バージョン（.NET Framework 4.8版）

こちらは基本的に開発を終了しており、今後の機能追加や不具合修正は原則として予定していません。

[.NET Framework 4.8版（v0.5.9.1）をダウンロード](https://github.com/jarupxx/AlwaysIME/releases/tag/v0.5.9.1)

## はじめかた

### インストーラー（推奨）

1. [GitHub Releases](https://github.com/jarupxx/AlwaysIME/releases) から `AlwaysIME-バージョン-x64-setup.exe` をダウンロードして、実行します（管理者権限は不要です）。
2. 最後の画面で「AlwaysIMEを起動」を選びます。
3. タスクトレイのアイコンを右クリックし、「設定を表示」を選びます。

### winget

```powershell
winget install jarupxx.AlwaysIME
```

winget のリポジトリへの登録後に使えます。.NET 10 デスクトップ ランタイムも、あわせてインストールされます。

### ZIP

1. ZIP を、ドキュメントやデスクトップなど**書き込み可能な場所**に展開します。`C:\Program Files\` は避けてください。
2. `AlwaysIME.exe` を起動します。
3. タスクトレイのアイコンを右クリックし、「設定を表示」を選びます。

`AlwaysIME.dll.config.default` は起動に必要な設定のひな形です。削除・編集しないでください。

## 設定・詳細説明

設定画面で、IME を切り替えるアプリやタイトル、無操作時のIME設定、自動起動などを設定できます。

詳しくは、以下のドキュメントをご覧ください。

- [説明書](AlwaysIME/Documents/Manual_ja.md)：インストール方法、設定画面の使い方、各機能の説明
- [設定キー一覧](AlwaysIME/Documents/Configuration_ja.md)：設定項目の値、既定値、入力範囲などのリファレンス
- [既知の問題と回避策](AlwaysIME/Documents/KnownIssues_ja.md)：アプリごとの症状と設定による回避策
- [仕様書](AlwaysIME/Documents/Specification_ja.md)：ソフトウェアの構成や動作仕様の詳細

## 動作環境と制限

- Windows 10 / 11
- Microsoft IME、ATOK、Google 日本語入力で、IME のオン・オフ制御ができます。
- Microsoft IME では、「変換」キーを IME-ON、「無変換」キーを IME-OFF に割り当てる機能があります。
- 一部のモダン UI アプリ（Microsoft Store など）では、IME を制御できない場合があります。
- 管理者権限で動くアプリを操作するには、AlwaysIME も管理者権限で起動してください。

## ネットワーク通信とプライバシー

AlwaysIME は、外部サービスへの通信、データ収集、アクセス解析、広告、自動アップデートの確認を行いません。
アプリの動作に必要な情報は端末内で処理し、外部へ送信することはありません。

詳しくは [プライバシーポリシー](PRIVACY.md) をご覧ください。

## ランタイム

.NET デスクトップ ランタイム 10.0（x64）が必要です。

winget では、自動でインストールされます。インストーラーは、見つからないと警告します。

[.NET 10 ダウンロード](https://dotnet.microsoft.com/ja-jp/download/dotnet/10.0)

## 更新・ライセンス

更新は、新しいインストーラーを実行するか（`winget upgrade jarupxx.AlwaysIME`）、ZIP 版では新しい ZIP を同じ場所に上書き展開してください。設定ファイルはそのまま残ります。

ライセンスは MIT License です（同梱の `LICENSE.txt` を参照）。

[最新版を GitHub Releases から入手](https://github.com/jarupxx/AlwaysIME/releases)

## [Code signing policy](https://github.com/jarupxx/AlwaysIME/blob/main/CODE_SIGNING_POLICY.md)

SignPath Foundationに承認された場合、SignPath.ioを通じて無料のコード署名サービスを利用します。署名証明書はSignPath Foundationから提供されます。
