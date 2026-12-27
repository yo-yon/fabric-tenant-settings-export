<#
.SYNOPSIS
    Power BI / Fabric のテナント設定と、委任されたオーバーライド（容量・ドメイン・ワークスペース）を一括取得し、
    JSON（生データ）と CSV（Excel で開ける一覧）に出力する。

.DESCRIPTION
    使用 API（Fabric REST API / Admin）:
      GET https://api.fabric.microsoft.com/v1/admin/tenantsettings
      GET https://api.fabric.microsoft.com/v1/admin/capacities/delegatedTenantSettingOverrides
      GET https://api.fabric.microsoft.com/v1/admin/domains/delegatedTenantSettingOverrides
      GET https://api.fabric.microsoft.com/v1/admin/workspaces/delegatedTenantSettingOverrides
    権限: Fabric 管理者（またはサービスプリンシパル）。委任スコープ: Tenant.Read.All
    制限: 各 API とも 1 分あたり最大 25 リクエスト（429 時は待機して再試行）
    終了時: 成功・失敗にかかわらず、トークンを破棄し Disconnect-AzAccount でサインアウトする

.PARAMETER OutputFolder
    出力先の親フォルダー。この下に FabricTenantSettings_yyyyMMdd_HHmmss フォルダーを作って保存する。
    省略すると、実行時にフォルダー選択ダイアログを表示する（キャンセルでサインイン前に終了）

.PARAMETER TenantId
    サインイン先テナント ID（複数テナントに所属している場合に指定）

.PARAMETER SkipOverrides
    指定すると、容量・ドメイン・ワークスペースのオーバーライド取得を省略する

.PARAMETER Language
    設定名・グループ名を併記する言語（既定 ja-JP）。Accept-Language ヘッダーで要求し、
    英語と異なる値が返った場合に TitleJa / TenantSettingGroupJa 列へ出力する。空文字で併記しない

.PARAMETER TranslationFile
    API が日本語を返さない場合に使う対訳表（CSV、列: SettingName, TitleJa、任意で GroupJa、UTF-8）

.EXAMPLE
    .\Export-FabricTenantSettings.ps1
.EXAMPLE
    .\Export-FabricTenantSettings.ps1 -TenantId "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" -OutputFolder "C:\Work\PBI"
#>
[CmdletBinding()]
param(
    [string]$OutputFolder,
    [string]$TenantId,
    [switch]$SkipOverrides,
    # 併記する言語（Accept-Language ヘッダーで要求する）。空文字にすると併記しない
    [string]$Language = 'ja-JP',
    # API が日本語を返さない場合の対訳表（列: SettingName, TitleJa）
    [string]$TranslationFile
)

$ErrorActionPreference = 'Stop'
$BaseUri = 'https://api.fabric.microsoft.com/v1/admin'

# 対訳表の指定がなければ、スクリプトと同じフォルダーの TenantSettings_ja.csv を自動で使う（VS Code の F5 実行向け）
if (-not $TranslationFile -and $PSScriptRoot) {
    $defaultTranslation = Join-Path $PSScriptRoot 'TenantSettings_ja.csv'
    if (Test-Path $defaultTranslation) { $TranslationFile = $defaultTranslation }
}

# ---------------------------------------------------------------
# 出力先の決定（サインインより前に決めておく）
# ---------------------------------------------------------------
function Select-OutputFolder {
    # スクリプトのあるフォルダーを初期表示にする
    $initial = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    try {
        Add-Type -AssemblyName System.Windows.Forms
        $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
        $dialog.Description = 'テナント設定の出力先フォルダーを選択してください'
        $dialog.SelectedPath = $initial
        $dialog.ShowNewFolderButton = $true
        # VS Code などの背面に隠れないよう、最前面のダミーウィンドウを親にする
        $owner = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true }
        $result = $dialog.ShowDialog($owner)
        $owner.Dispose()
        if ($result -eq [System.Windows.Forms.DialogResult]::OK) { return $dialog.SelectedPath }
        return $null
    }
    catch {
        # ダイアログが使えない環境（Windows 以外など）では入力で受け付ける
        $answer = Read-Host "出力先フォルダーを入力してください（空 Enter で $initial）"
        if ([string]::IsNullOrWhiteSpace($answer)) { return $initial }
        return $answer.Trim('"')
    }
}

if (-not $OutputFolder) {
    $OutputFolder = Select-OutputFolder
    if (-not $OutputFolder) {
        Write-Host '出力先が選択されなかったため、終了します。' -ForegroundColor Yellow
        return
    }
}
# 選んだフォルダーの下に、実行日時のフォルダーを作る（前回の結果を上書きしないため）
$OutputFolder = Join-Path $OutputFolder ("FabricTenantSettings_{0}" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
Write-Host "出力先: $OutputFolder" -ForegroundColor Cyan

# ---------------------------------------------------------------
# 0. 前提モジュール（Az.Accounts）
# ---------------------------------------------------------------
if (-not (Get-Module -ListAvailable -Name Az.Accounts)) {
    Write-Host 'Az.Accounts モジュールをインストールします（CurrentUser スコープ）...' -ForegroundColor Yellow
    Install-Module -Name Az.Accounts -Scope CurrentUser -Force -AllowClobber
}
Import-Module Az.Accounts

# ---------------------------------------------------------------
# 1. サインインとアクセストークン取得
# ---------------------------------------------------------------
$connectParams = @{}
if ($TenantId) { $connectParams.TenantId = $TenantId }
# Azure サブスクリプションを持たないアカウントでも警告が出るだけで続行できる
$azProfile = Connect-AzAccount @connectParams -WarningAction SilentlyContinue
# 終了時にこのスクリプトでサインインしたアカウントだけをサインアウトするため控えておく
$signedInAccount = $azProfile.Context.Account.Id

function Get-FabricToken {
    $tokenObj = Get-AzAccessToken -ResourceUrl 'https://api.fabric.microsoft.com' -AsSecureString -WarningAction SilentlyContinue
    # SecureString → 平文（PowerShell 5.1 / 7 の両方で動作する方法）
    return [System.Net.NetworkCredential]::new('', $tokenObj.Token).Password
}

# ---------------------------------------------------------------
# 2. 共通 GET 関数（ページング＋429 再試行）
# ---------------------------------------------------------------
function Invoke-FabricAdminGet {
    param(
        [Parameter(Mandatory)][string]$Uri,
        # 指定すると Accept-Language ヘッダーを付けて要求する
        [string]$AcceptLanguage
    )

    $all = New-Object System.Collections.Generic.List[object]
    $next = $Uri
    while ($next) {
        $retry = 0
        while ($true) {
            try {
                $reqHeaders = $script:Headers.Clone()
                if ($AcceptLanguage) { $reqHeaders['Accept-Language'] = $AcceptLanguage }
                $res = Invoke-RestMethod -Method Get -Uri $next -Headers $reqHeaders
                break
            }
            catch {
                $status = $null
                if ($_.Exception.Response) { $status = [int]$_.Exception.Response.StatusCode }
                if ($status -eq 429 -and $retry -lt 5) {
                    $retry++
                    Write-Host "  429（レート制限）: 60 秒待機して再試行します ($retry/5)" -ForegroundColor Yellow
                    Start-Sleep -Seconds 60
                }
                elseif ($status -eq 401 -and $retry -lt 1) {
                    $retry++
                    Write-Host '  401: トークンを再取得して再試行します' -ForegroundColor Yellow
                    $script:Headers = @{ Authorization = "Bearer $(Get-FabricToken)" }
                }
                else {
                    throw "API 呼び出しに失敗しました ($status): $next`n$($_.ErrorDetails.Message)"
                }
            }
        }
        if ($res.value) { foreach ($v in $res.value) { $all.Add($v) } }
        $next = $res.continuationUri
    }
    return , $all.ToArray()
}

# ---------------------------------------------------------------
# 3. 平坦化（CSV 用）
# ---------------------------------------------------------------
function Join-Groups($groups) {
    if (-not $groups) { return '' }
    ($groups | ForEach-Object { "{0} ({1})" -f $_.name, $_.graphId }) -join '; '
}
function Join-Props($props) {
    if (-not $props) { return '' }
    ($props | ForEach-Object { "{0}={1} [{2}]" -f $_.name, $_.value, $_.type }) -join '; '
}
# 日本語名の対応表（settingName → 日本語タイトル、英語グループ名 → 日本語グループ名）
$script:JaTitles = @{}
$script:JaGroups = @{}
# 管理ポータルでの表示順（settingName → 番号）。対訳表の UiOrder 列から読み込む
$script:UiOrder = @{}

function ConvertTo-SettingRow($s, [string]$Scope = 'Tenant', [string]$ScopeId = '') {
    [pscustomobject]@{
        UiOrder                  = $script:UiOrder["$($s.settingName)"]
        Scope                    = $Scope
        ScopeId                  = $ScopeId
        TenantSettingGroup       = $s.tenantSettingGroup
        TenantSettingGroupJa     = $script:JaGroups["$($s.tenantSettingGroup)"]
        SettingName              = $s.settingName
        Title                    = $s.title
        TitleJa                  = $script:JaTitles["$($s.settingName)"]
        Enabled                  = $s.enabled
        CanSpecifySecurityGroups = $s.canSpecifySecurityGroups
        EnabledSecurityGroups    = Join-Groups $s.enabledSecurityGroups
        ExcludedSecurityGroups   = Join-Groups $s.excludedSecurityGroups
        DelegateToCapacity       = $s.delegateToCapacity
        DelegateToDomain         = $s.delegateToDomain
        DelegateToWorkspace      = $s.delegateToWorkspace
        DelegatedFrom            = $s.delegatedFrom
        Properties               = Join-Props $s.properties
    }
}

# Excel で文字化けしないよう BOM 付き UTF-8 で出力
$csvEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }

# 0 件でも「中身のあるファイル」を出す（JSON は []、CSV は見出し行のみ）
function Export-JsonFile($Data, [string]$Path) {
    ConvertTo-Json -InputObject @($Data) -Depth 10 | Out-File $Path -Encoding utf8
}
function Export-CsvFile($Rows, [string]$Path) {
    # @($Rows).Count は空の List を渡すと PowerShell 7 で例外になるため Measure-Object で数える
    if (($Rows | Measure-Object).Count -gt 0) {
        $Rows | Export-Csv $Path -NoTypeInformation -Encoding $csvEncoding
    }
    else {
        ConvertTo-SettingRow ([pscustomobject]@{}) | ConvertTo-Csv -NoTypeInformation |
            Select-Object -First 1 | Out-File $Path -Encoding $csvEncoding
    }
}

try {
    $script:Headers = @{ Authorization = "Bearer $(Get-FabricToken)" }
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null

    # -----------------------------------------------------------
    # 4. テナント設定
    # -----------------------------------------------------------
    Write-Host '[1] テナント設定を取得中...' -ForegroundColor Cyan
    $tenantSettings = Invoke-FabricAdminGet -Uri "$BaseUri/tenantsettings" -AcceptLanguage 'en-US'

    # -----------------------------------------------------------
    # 4-2. 日本語名の取得（併記用）
    #   ① API に Accept-Language を付けて再取得し、英語と異なる値が返れば採用
    #   ② 返らなければ -TranslationFile の対訳表を使う
    # -----------------------------------------------------------
    if ($Language) {
        Write-Host "[1-2] $Language の表示名を取得中..." -ForegroundColor Cyan
        $localized = Invoke-FabricAdminGet -Uri "$BaseUri/tenantsettings" -AcceptLanguage $Language
        $enTitle = @{}; foreach ($s in $tenantSettings) { $enTitle[$s.settingName] = $s.title }
        $enGroup = @{}; foreach ($s in $tenantSettings) { $enGroup[$s.settingName] = $s.tenantSettingGroup }

        $diffCount = 0
        foreach ($s in $localized) {
            if ($s.title -and $s.title -ne $enTitle[$s.settingName]) {
                $script:JaTitles[$s.settingName] = $s.title
                $diffCount++
            }
            $g = $enGroup[$s.settingName]
            if ($g -and $s.tenantSettingGroup -and $s.tenantSettingGroup -ne $g) {
                $script:JaGroups[$g] = $s.tenantSettingGroup
            }
        }

        if ($diffCount -gt 0) {
            Write-Host ("    API から {0} 件の {1} 表示名を取得しました" -f $diffCount, $Language)
        }
        else {
            Write-Host "    API は $Language の表示名を返しませんでした（英語のまま）" -ForegroundColor Yellow
            if ($TranslationFile) {
                Import-Csv $TranslationFile -Encoding UTF8 | ForEach-Object {
                    if ($_.SettingName -and $_.TitleJa) { $script:JaTitles[$_.SettingName] = $_.TitleJa }
                    if ($_.SettingName -and $_.UiOrder -match '^\d+$') { $script:UiOrder[$_.SettingName] = [int]$_.UiOrder }
                    # GroupJa 列があればグループ名も併記する（英語グループ名は API 側の値から引く）
                    $g = $enGroup[$_.SettingName]
                    if ($g -and $_.GroupJa -and -not $script:JaGroups.ContainsKey($g)) { $script:JaGroups[$g] = $_.GroupJa }
                }
                Write-Host ("    対訳表から {0} 件を読み込みました: {1}" -f $script:JaTitles.Count, $TranslationFile)
            }
            else {
                Write-Host '    TitleJa 列は空になります。-TranslationFile で対訳表を指定できます' -ForegroundColor Yellow
            }
        }

        # 日本語名が埋まらなかった設定（新しく追加された設定の発見にも使える）
        $missing = @($tenantSettings | Where-Object { -not $script:JaTitles.ContainsKey($_.settingName) })
        if ($missing.Count -gt 0 -and $script:JaTitles.Count -gt 0) {
            Write-Host ("    日本語名なし: {0} 件（TitleJa が空の行を確認してください）" -f $missing.Count) -ForegroundColor Yellow
        }
    }

    Export-JsonFile $tenantSettings (Join-Path $OutputFolder 'TenantSettings.json')
    Export-CsvFile ($tenantSettings | ForEach-Object { ConvertTo-SettingRow $_ } | Sort-Object @{ Expression = { if ($null -ne $_.UiOrder) { $_.UiOrder } else { [int]::MaxValue } } }, TenantSettingGroup, Title) `
        (Join-Path $OutputFolder 'TenantSettings.csv')

    Write-Host ("    {0} 件（有効 {1} / 無効 {2}）" -f $tenantSettings.Count,
        @($tenantSettings | Where-Object enabled).Count,
        @($tenantSettings | Where-Object { -not $_.enabled }).Count)

    # -----------------------------------------------------------
    # 5. 委任オーバーライド（容量・ドメイン・ワークスペース）
    # -----------------------------------------------------------
    if (-not $SkipOverrides) {
        $overrideTargets = [ordered]@{
            Capacity  = "$BaseUri/capacities/delegatedTenantSettingOverrides"
            Domain    = "$BaseUri/domains/delegatedTenantSettingOverrides"
            Workspace = "$BaseUri/workspaces/delegatedTenantSettingOverrides"
        }
        $overrideRows = New-Object System.Collections.Generic.List[object]
        $i = 2
        foreach ($scope in $overrideTargets.Keys) {
            Write-Host "[$i] $scope のオーバーライドを取得中..." -ForegroundColor Cyan
            $items = Invoke-FabricAdminGet -Uri $overrideTargets[$scope]
            Export-JsonFile $items (Join-Path $OutputFolder "Overrides_$scope.json")
            foreach ($item in $items) {
                foreach ($s in $item.tenantSettings) {
                    $overrideRows.Add((ConvertTo-SettingRow $s -Scope $scope -ScopeId $item.id))
                }
            }
            Write-Host ("    上書きしている{0}: {1} 件" -f $scope, $items.Count)
            $i++
        }
        Export-CsvFile $overrideRows (Join-Path $OutputFolder 'Overrides_All.csv')
    }

    Write-Host "`n完了: $OutputFolder" -ForegroundColor Green
    Get-ChildItem $OutputFolder | Select-Object Name, Length | Format-Table -AutoSize
}
finally {
    # -----------------------------------------------------------
    # 6. 後始末（成功・失敗にかかわらず実行）
    # -----------------------------------------------------------
    # メモリ上のアクセストークンを破棄
    $script:Headers = $null
    # このスクリプトでサインインしたアカウントの資格情報とコンテキストを削除
    if ($signedInAccount) {
        Disconnect-AzAccount -Username $signedInAccount -ErrorAction SilentlyContinue | Out-Null
        Write-Host "サインアウトしました: $signedInAccount" -ForegroundColor DarkGray
    }
}