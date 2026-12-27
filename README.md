# Fabric テナント設定エクスポート（日英併記）

Power BI / Microsoft Fabric のテナント設定を、Fabric 管理 REST API で一括取得し、管理ポータルと同じ日本語名・並び順の CSV に出力する PowerShell スクリプトです。容量・ドメイン・ワークスペースに委任されたオーバーライド（上書き設定）もあわせて取得します。

処理はすべて読み取り専用で、テナントの設定は変更しません。

解説記事: [テナント設定の棚卸し、まだ画面で1件ずつ見てる？Fabric管理APIで190項目を日英併記CSVにする](https://yougears-lab.com/fabric-tenant-settings-export/)（業務ハックLab）

## ご利用にあたって

- スクリプトと対訳表は、作者の検証用テナントで動作を確かめたものです。**ご利用は自己責任でお願いします。**
- 本番のテナントで使う前に、検証用のテナントなどで動きを確かめてください。
- スクリプトや対訳表を使ったことで生じた損害について、作者は責任を負いません（[LICENSE](LICENSE) も参照してください）。
- 対訳表の日本語名は、2026年12月27日時点の管理ポータルの画面から作ったものです。Microsoft の更新によって、設定の追加・削除・名前の変更が起きます。

## ファイル

| ファイル | 内容 |
| --- | --- |
| `Export-FabricTenantSettings.ps1` | スクリプト本体 |
| `TenantSettings_ja.csv` | 対訳表（190件、2026年12月27日時点）。設定の内部名（SettingName）に、画面の日本語名・グループ名・表示順を対応させたもの |

## 前提条件

| 項目 | 内容 |
| --- | --- |
| ロール | Fabric 管理者（委任スコープ `Tenant.Read.All`） |
| PowerShell | PowerShell 7 推奨（Windows PowerShell 5.1 でも動作する書き方） |
| モジュール | Az.Accounts。未導入なら初回実行時に CurrentUser スコープへ自動インストール |
| エディター | VS Code（PowerShell 拡張機能） |

## 使い方

### 準備（初回のみ）

1. 2つのファイルを同じフォルダーに置きます（例: `C:\Work\PBIAdmin`）。対訳表はスクリプトと同じフォルダーに置くだけで自動で読み込まれます。
2. ダウンロードしたファイルのブロックを解除します。

   ```powershell
   cd C:\Work\PBIAdmin
   Get-ChildItem *.ps1, *.csv | Unblock-File
   ```

3. VS Code から実行してサインイン画面が「お待ちください」のまま進まない場合は、WAM（Windows のサインイン ブローカー）を無効にします。設定は CurrentUser に保存されます。

   ```powershell
   Update-AzConfig -EnableLoginByWam $false
   ```

4. 実行ポリシーで止められる場合だけ、そのセッションに限って緩めます。

   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
   ```

### 実行

1. VS Code で `Export-FabricTenantSettings.ps1` を開き、**F5** で実行します（ダブルクリック、F8、ターミナルへの貼り付けでは正しく動きません）。
2. フォルダー選択ダイアログで出力先の親フォルダーを選びます。その下に `FabricTenantSettings_yyyyMMdd_HHmmss` フォルダーが作られます。
3. ブラウザーで Fabric 管理者のアカウントでサインインします。
4. `完了:` と `サインアウトしました` が表示されたら終わりです。成功・失敗にかかわらず、最後にサインアウトします。

ターミナルから実行する場合:

```powershell
.\Export-FabricTenantSettings.ps1 -OutputFolder 'C:\Work\PBIAdmin\Output'
```

| パラメーター | 説明 |
| --- | --- |
| `-OutputFolder` | 出力先の親フォルダー。省略するとダイアログで選択 |
| `-TenantId` | サインイン先のテナント ID（複数テナントに所属している場合） |
| `-SkipOverrides` | オーバーライドの取得を省略 |
| `-Language` | 日本語名を付ける言語（既定 `ja-JP`） |
| `-TranslationFile` | 対訳表のパス（既定はスクリプトと同じフォルダーの `TenantSettings_ja.csv`） |

## 出力ファイル

| ファイル | 内容 |
| --- | --- |
| `TenantSettings.csv` | テナント設定の一覧（BOM 付き UTF-8）。管理ポータルの表示順（UiOrder）で並ぶ |
| `TenantSettings.json` | API の応答そのまま |
| `Overrides_All.csv` | オーバーライドの一覧。0件でもヘッダー行だけ出力 |
| `Overrides_Capacity.json` / `Overrides_Domain.json` / `Overrides_Workspace.json` | スコープ別の生データ。0件なら `[]` |

`TenantSettings.csv` の `EnabledSecurityGroups` / `ExcludedSecurityGroups` 列には、セキュリティグループの名前と ID が入ります。共有するときは注意してください。

## 対訳表の更新

スクリプトは、対訳表にない設定を「日本語名なし」として警告します。ただし、警告で分かるのは**追加**だけです。設定の**名前の変更**や**削除**は警告されないので、実行後に次のコードで差分を確かめてください。`<出力フォルダー>` は実行で作られたフォルダーに置き換えます。

```powershell
$out = Import-Csv '<出力フォルダー>\TenantSettings.csv' -Encoding UTF8
$ja  = Import-Csv 'C:\Work\PBIAdmin\TenantSettings_ja.csv' -Encoding UTF8
$map = @{}; $ja | ForEach-Object { $map[$_.SettingName] = $_ }

'--- 新しく増えた設定'
$out | Where-Object { -not $map.ContainsKey($_.SettingName) } |
  Select-Object SettingName, TenantSettingGroup, Title | Format-Table -AutoSize

'--- 英語名が変わった設定（日本語名も変わっている可能性あり）'
$out | Where-Object { $map.ContainsKey($_.SettingName) -and $map[$_.SettingName].Title -ne $_.Title } |
  Select-Object SettingName, @{n='旧Title';e={$map[$_.SettingName].Title}}, Title | Format-List

'--- なくなった設定'
$ja | Where-Object { $_.SettingName -notin $out.SettingName } |
  Select-Object SettingName, Title | Format-Table -AutoSize
```

英語名の末尾にスペースが付いただけの設定も「変わった」と表示されることがあります。その場合、名前の中身は変わっていません。

変化があったら、管理ポータルのテナント設定画面で日本語名と表示位置を確認し、`TenantSettings_ja.csv` を更新します。スクリプトが読むのは `SettingName`・`TitleJa`・`GroupJa`・`UiOrder` の4列だけです。保存は BOM 付き UTF-8 のままにしてください。

## 使用している API

- [Tenants - List Tenant Settings](https://learn.microsoft.com/ja-jp/rest/api/fabric/admin/tenants/list-tenant-settings)（1分あたり最大25要求）
- [Tenants - List Capacities Tenant Settings Overrides](https://learn.microsoft.com/ja-jp/rest/api/fabric/admin/tenants/list-capacities-tenant-settings-overrides)
- [Tenants - List Domains Tenant Settings Overrides](https://learn.microsoft.com/ja-jp/rest/api/fabric/admin/tenants/list-domains-tenant-settings-overrides)
- [Tenants - List Workspaces Tenant Settings Overrides](https://learn.microsoft.com/ja-jp/rest/api/fabric/admin/tenants/list-workspaces-tenant-settings-overrides)

## Issues と Pull Request について

このリポジトリでは、Issues（不具合の報告）と Pull Request（修正の提案）を受け付けていません。改変して使いたい場合は、ライセンスの範囲でフォークしてご利用ください。

## ライセンス

[MIT License](LICENSE)
