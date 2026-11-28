# allin：CopilotClient.ps1（PdfKoseiAssist の写し）が外に求める4関数の代わり（設計 §4.1）。
# 正本の Paths.ps1・Settings.ps1 は写さず、allin の config.json とジョブのログに向ける。
# 読み込み順：AllinHost.ps1 → CopilotClient.ps1 → AllinTurn.ps1（いずれもドットソース）。

$script:AllinRoot = Split-Path -Parent $PSScriptRoot
$script:AllinConfig = $null
$script:AllinLogPath = ''

function ConvertTo-AllinHashtable {
    # ConvertFrom-Json の PSCustomObject を入れ子ごと hashtable にする（PS 5.1 に -AsHashtable が無いため）
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [System.Management.Automation.PSCustomObject]) {
        $h = [ordered]@{}
        foreach ($p in $Value.PSObject.Properties) { $h[$p.Name] = ConvertTo-AllinHashtable $p.Value }
        return $h
    }
    if ($Value -is [System.Array]) { return , @($Value | ForEach-Object { ConvertTo-AllinHashtable $_ }) }
    return $Value
}

function Merge-AllinHashtable {
    # $Over の鍵で $Base を上書きする（入れ子の表は鍵ごとに）
    param($Base, $Over)
    foreach ($k in @($Over.Keys)) {
        if ($Base.Contains($k) -and $Base[$k] -is [System.Collections.IDictionary] -and $Over[$k] -is [System.Collections.IDictionary]) { Merge-AllinHashtable $Base[$k] $Over[$k] }
        else { $Base[$k] = $Over[$k] }
    }
}

function Get-AllinConfig {
    # アプリ直下の config.json を読み、手元の上書き（%LOCALAPPDATA%\allin\config.local.json）があれば重ねる。
    # 上書きは配布物に入れない利用者・開発者の置き場（モデルの添付元 model.attach_dir、実演の区間の芯など）。環境変数は展開して返す。
    param([string]$Path = '')
    if (-not $Path -and $script:AllinConfig) { return $script:AllinConfig }
    $isApp = (-not $Path)
    if ($isApp) { $Path = Join-Path $script:AllinRoot 'config.json' }
    # 読めない設定は、無い物として進めずに config で止まる（A3。上書きを無いものとして進めると、設定した人の意図と違う動きになる）
    $readJson = {
        param($p)
        try { return (ConvertTo-AllinHashtable ([IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) | ConvertFrom-Json)) }
        catch {
            $msg = ('{0} を設定として読めません: {1}' -f (Split-Path -Leaf $p), $_.Exception.Message)
            if (Get-Command New-AllinStop -ErrorAction SilentlyContinue) { throw (New-AllinStop 'config' $msg) }
            throw $msg
        }
    }
    $cfg = & $readJson $Path
    if (-not ($cfg -is [System.Collections.IDictionary])) { throw (New-AllinStop 'config' ('{0} の中身が設定の形ではありません' -f (Split-Path -Leaf $Path))) }
    if ($isApp) {
        $local = Join-Path (Get-AllinDataDir) 'config.local.json'
        if (Test-Path -LiteralPath $local) {
            $over = & $readJson $local
            if (-not ($over -is [System.Collections.IDictionary])) { throw (New-AllinStop 'config' 'config.local.json の中身が設定の形ではありません') }
            Merge-AllinHashtable $cfg $over
        }
    }
    $cfg['edge_profile'] = [Environment]::ExpandEnvironmentVariables([string]$cfg['edge_profile'])
    if ($isApp) { $script:AllinConfig = $cfg }
    return $cfg
}

function Set-AllinConfig {
    # 試験で設定を差し替える（edge_profile を空の一時フォルダにする等）
    param([Parameter(Mandatory = $true)]$Config)
    $script:AllinConfig = $Config
}

function Get-AllinDataDir {
    $d = Join-Path $env:LOCALAPPDATA 'allin'
    if ($env:ALLIN_DATA_DIR) { $d = $env:ALLIN_DATA_DIR }
    [IO.Directory]::CreateDirectory($d) | Out-Null
    return $d
}

function Set-AllinLogPath {
    # ジョブのログ（%LOCALAPPDATA%\allin\jobs\<ジョブ>\driver.log）。CopilotClient の記録もここへ入る
    param([Parameter(Mandatory = $true)][string]$Path)
    $dir = Split-Path -Parent $Path
    if ($dir) { [IO.Directory]::CreateDirectory($dir) | Out-Null }
    $script:AllinLogPath = $Path
}

# ---- CopilotClient が呼ぶ4関数 -------------------------------------------------

function Get-KoseiSubDir {
    # 'edge-profile' は専用プロファイル（config.edge_profile）。ほかは %LOCALAPPDATA%\allin\<名前>
    param([Parameter(Mandatory = $true)][string]$Name)
    if ($Name -eq 'edge-profile') {
        $p = [string](Get-AllinConfig)['edge_profile']
        [IO.Directory]::CreateDirectory($p) | Out-Null
        return $p
    }
    $d = Join-Path (Get-AllinDataDir) $Name
    [IO.Directory]::CreateDirectory($d) | Out-Null
    return $d
}

function Write-KoseiLog {
    # ジョブのログへ追記する。画面には出さない（設計 §7.3）
    param([string]$Message, [string]$Level = 'INFO')
    $path = $script:AllinLogPath
    if (-not $path) { $path = Join-Path (Get-KoseiSubDir 'logs') 'driver.log' }
    $line = '{0} [{1}] {2}' -f (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss.fff'), $Level, $Message
    for ($i = 0; $i -lt 5; $i++) {
        try { [IO.File]::AppendAllText($path, $line + "`r`n", (New-Object Text.UTF8Encoding($false))); return } catch { Start-Sleep -Milliseconds 50 }
    }
}

function Get-KoseiSettings {
    # 正本 Settings.ps1 の既定値のうち CopilotClient が読む鍵を、config.json で上書きして返す。
    # セレクタは正本の 63〜77 行の写し。file_input_fallback だけ text/plain に替える（添付はすべて .txt）。
    $cfg = Get-AllinConfig
    $cp = $cfg['copilot']
    if ($null -eq $cp) { $cp = @{} }
    $pick = { param($k, $def) if ($cp.Contains($k) -and $null -ne $cp[$k]) { $cp[$k] } elseif ($cfg.Contains($k) -and $null -ne $cfg[$k]) { $cfg[$k] } else { $def } }
    $selectors = [ordered]@{
        file_input          = '#upload-file-button'
        file_input_fallback = 'input[type="file"][accept*="text/plain"]'
        attachment_list_any = @('[focusgroup^="toolbar"][aria-label="添付ファイル"]', '[focusgroup^="toolbar"][aria-label*="attach" i]', 'div[role="toolbar"][aria-label="添付ファイル"]', '[role="toolbar"][aria-label*="attach" i]', '.fai-AttachmentList')
        attachment_item_any = @('[data-overflow-item="true"][aria-label]', '.fai-BebopAttachment', '.fai-Attachment', '[class*="Attachment"][data-overflow-item]')
        attachment_name_any = @('[data-overflow-item="true"][aria-label]', '.fai-BebopAttachment__content > span:first-child', '.fai-Attachment__content span')
        upload_done_pattern = '完了しました|upload(ed)?\s*(complete|finished)'
        upload_fail_pattern = '失敗|エラー|failed|error'
        model_switcher      = '#gptModeSwitcher'
        chat_input_any      = @('#m365-chat-editor-target-element', '[data-lexical-editor="true"][contenteditable]', '[role="textbox"][contenteditable]')
    }
    return [pscustomobject]([ordered]@{
        copilot_url                    = [string](& $pick 'copilot_url' 'https://copilot.cloud.microsoft/chat')
        cdp_port                       = [int](& $pick 'cdp_port' 9455)
        max_prompt_chars               = [int](& $pick 'max_prompt_chars' 60000)
        attach_wait_seconds            = [int](& $pick 'attach_wait_seconds' 60)
        attach_wait_seconds_per_mb     = [int](& $pick 'attach_wait_seconds_per_mb' 20)
        attach_settle_ms               = [int](& $pick 'attach_settle_ms' 0)
        copilot_model                  = [string](& $pick 'copilot_model' '')
        browser_display_mode           = [string](& $pick 'browser_display_mode' 'offscreen')
        poll_interval_ms               = [int](& $pick 'poll_interval_ms' 2000)
        response_stall_seconds         = [int](& $pick 'response_stall_seconds' 180)
        # 以下は正本の既定値。allin が呼ばない校正用の関数だけが読む
        request_timeout                = 600
        response_end_marker            = 'KOSEI_END'
        response_stable_accept_seconds = 45
        selectors                      = $selectors
    })
}

function Get-KoseiSelector {
    # 正本 Settings.ps1 123〜129 行の写し
    param([Parameter(Mandatory=$true)]$Settings, [Parameter(Mandatory=$true)][string]$Name)
    $sel = $Settings.selectors
    if ($sel -is [System.Collections.IDictionary]) { return $sel[$Name] }
    return $sel.PSObject.Properties[$Name].Value
}
