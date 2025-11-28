# VBA勉強用リポジトリ

- Ariawaseを使用。
https://github.com/vbaidiot/ariawase
- VBA-Webを使用。
https://github.com/VBA-tools/VBA-Web

## やっていること
- 参照設定をせずに使用できるラッパークラスの作成。
- 有用なライブラリを取り込む他、ネット上に拡散している知見を収集しまとめる。

## ここでは何ができますか？

このリポジトリでは、VBAで様々な機能を**参照設定なし**で使用できるラッパークラスを提供しています。

### 利用可能なモジュール

| モジュール | 説明 |
|-----------|------|
| **BankuraVBA.xlsm** | コアライブラリ。配列操作、文字列操作、ファイル操作、日付処理、HTTP通信、CSV読み書き、暗号化、クリップボード操作、進捗表示、ロギングなど多数のユーティリティクラスを含む |
| **ADODBEx.xlsm** | ADO (ActiveX Data Objects) のラッパー。データベース接続、SQL実行、レコードセット操作などを参照設定なしで使用可能 |
| **CDOEx.xlsm** | CDO (Collaboration Data Objects) のラッパー。メール送信機能を参照設定なしで使用可能 |
| **RegExpEx.xlsm** | 正規表現 (VBScript.RegExp) のラッパー。パターンマッチング、置換などを参照設定なしで使用可能 |
| **SeleniumEx.xlsm** | Selenium WebDriverのラッパー。ブラウザ自動化、Webスクレイピングなどを実行可能 |
| **WMIEx.xlsm** | WMI (Windows Management Instrumentation) のラッパー。システム情報取得、プロセス管理などを参照設定なしで使用可能 |
| **ScriptingWshEx.xlsm** | FileSystemObject、WshShellなどのラッパー。ファイル・フォルダ操作、環境変数、ショートカット作成などを参照設定なしで使用可能 |
| **ShellEx.xlsm** | Shell32のラッパー。シェル操作、フォルダ・ファイル操作などを参照設定なしで使用可能 |
| **WinHttpEx.xlsm** | WinHTTPのラッパー。HTTP/HTTPS通信を参照設定なしで使用可能 |
| **SCEx.xlsm** | ScriptControlのラッパー。VBScript/JScriptの動的実行を参照設定なしで使用可能 |
| **PostgreSQLClient.xlsm** | PostgreSQLデータベースクライアント。psqlコマンドを使用したDB操作を実行可能 |
| **RestAPIClient.xlsm** | REST APIクライアント。HTTPリクエスト/レスポンス処理を簡単に実行可能 |
| **IOSupportSheetTool.xlsm** | Excel入出力支援ツール。シートデータの読み書き、行列操作などを効率的に実行可能 |

### BankuraVBA.xlsm の主な機能

- **配列操作**: `ArrayEx`, `Array2DEx`, `ArrayUtils` - 配列の拡張操作
- **文字列操作**: `StringEx`, `StringUtils`, `CharUtils` - 文字列の拡張操作
- **ファイル操作**: `FileUtils`, `CsvFileReader`, `CsvFileWriter`, `IniFileAccessor` - ファイル読み書き
- **日付操作**: `DateTimeUtils` - 日付・時刻の操作
- **HTTP通信**: `HttpRequest`, `HttpResponse`, `HttpUtils`, `WebClient` - Web API呼び出し
- **暗号化**: `CryptoUtils` - 暗号化・ハッシュ処理
- **コマンド実行**: `Commander`, `DosCommander`, `PowerShellCommander`, `PyCommander`, `PsqlCommander` - 外部コマンド実行
- **進捗表示**: `ProgressController`, `FormProgressReporter`, `SBProgressReporter` - 進捗バー表示
- **Excel操作**: `WorkSheetEx`, `XlBookUtils`, `XlWorkSheetUtils`, `XlRowEnumerator` - Excel操作の拡張
- **コレクション**: `DictionaryEx`, `CollectionUtils` - コレクション操作
- **ロギング**: `Logger` - ログ出力
- **その他**: `ClipBoardUtils`, `NetworkDriveUtils`, `SoundUtils`, `SystemUtils`, `MathUtils`, `ValidateUtils` など

### 使い方

1. 必要なxlsmファイルを`bin`フォルダからダウンロード
2. ダウンロードしたxlsmファイルを開く、または自分のブックにモジュールをインポート
   - VBAエディタ（Alt+F11）を開く
   - ファイル → ファイルのインポートで.cls/.basファイルをインポート
   - または`src`フォルダから直接ソースファイルをインポート
3. 各クラスのインスタンスを作成して使用

```vba
' 例: RegExpExラッパーを使用した正規表現
Dim regExpEx As New RegExpExRegExp
regExpEx.Pattern = "\d+"
regExpEx.Global = True
Dim matches As RegExpExMatchCollection
Set matches = regExpEx.Execute("abc123def456")
' matchesには "123" と "456" が含まれる
```

### ビルド方法

- `build.bat` - ソースコードからxlsmファイルをビルド
- `debuild.bat` - xlsmファイルからソースコードを抽出
