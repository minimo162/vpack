# allin：Copilot との1往復（添付→送信→応答待ち→回収→ハッシュ照合）。設計 §4.2・§4.3・§5.2（投入経路）。
# 送信までは CopilotClient.ps1（正本の写し）の関数をそのまま呼ぶ。正本に無い次の物をここに置く：
#   - 応答待ち（ALLIN-<段>-DONE/FAIL の印、「続けて」、利用上限、時間切れ）
#   - 回収（Browser.setDownloadBehavior で受け、大きさと SHA-256 が印の宣言と合う物だけを採る）
#   - 止まる理由（種別）と画面の文言
# 先に AllinHost.ps1 と CopilotClient.ps1 をドットソースしておくこと。

$script:AllinUtf8 = New-Object Text.UTF8Encoding($false)

# 利用上限・混雑の文言（vpack app\driver\selectors.json の limit_text_regex・busy_text_regex の写し）
$script:AllinLimitRegex = '(上限に達し|制限に達し|利用の上限|使用量の上限|reached (your|the) (daily |usage )?limit|limit reached|too many requests)'
$script:AllinBusyRegex = '(混み合って|混雑して|high demand|at capacity|try again later)'
$script:AllinContinueText = '続けて'
$script:AllinRelinkText = '印に書いたファイルを、もう一度ダウンロードできる形で付けてください。'

# ---------------------------------------------------------------- 止まる理由

$script:AllinStopText = [ordered]@{
    signin         = 'Copilot へのサインインが必要です。専用の Edge でサインインしてから、もう一度ドロップしてください'
    edge           = 'Edge を自動操作できませんでした（専用プロファイルの Edge が開いたままの可能性）'
    attach         = 'ファイルを渡せませんでした'
    send           = '依頼を送れませんでした'
    reply_timeout  = 'Copilot の返事が終わりませんでした'
    continue_limit = 'Copilot の返事が終わりませんでした'
    usage_limit    = 'Copilot の利用上限に当たりました'
    busy           = 'Copilot が混み合っていて、返事を続けられませんでした'
    origin         = 'Copilot の画面が別のページに替わりました（サインインが切れた可能性）'
    send_unknown   = '依頼を送れたかどうか確かめられませんでした'
    page_changed   = 'Copilot の画面が返事の途中で替わりました'
    transcript     = '文字起こしを取れず、画面だけでは内容をまとめられませんでした'
    config         = '設定ファイルを読めませんでした（{0}）'
    local          = '手元のファイルを扱えませんでした（{0}）'
    role_failed    = '{0} が失敗しました：{1}'
    output_missing = '成果物を回収できませんでした'
    hash_mismatch  = '回収した物が宣言と合いません'
    excel_check    = 'Excel を確認できませんでした（{0}）'
    input          = '録画を読めませんでした（{0}）'
    frames         = 'フレームを抜き出せませんでした（{0}）'
    audio          = '音声を区間に分けられませんでした（{0}）'
    model          = '文字起こしモデルを用意できませんでした（{0}）'
    unexpected     = '予期しない失敗です（{0}）'
}
$script:AllinStageName = @{ T = '文字起こし'; A = '分析'; S = 'まとめ'; X = 'Excel 化' }
$script:AllinReasonText = @{ model_mismatch = '文字起こしモデルの照合が合いません'; no_speech_material = '文字起こしを取れず、画面だけでは内容をまとめられません' }

# ---------------------------------------------------------------- 回復・縮退・分類の記録（失敗時方針 §2.6）
# ログには決まった頭の語（回復・縮退・分類）で 1 行ずつ残し、job.json の recovery・degraded・classify へも積む（Allin.ps1 が書き出す）。

$script:AllinRecord = [ordered]@{ recovery = New-Object System.Collections.ArrayList; degraded = New-Object System.Collections.ArrayList; classify = New-Object System.Collections.ArrayList }

function Reset-AllinRecord {
    $script:AllinRecord = [ordered]@{ recovery = New-Object System.Collections.ArrayList; degraded = New-Object System.Collections.ArrayList; classify = New-Object System.Collections.ArrayList }
}

function Format-AllinLogValue([object]$v) {
    $s = [string]$v
    if ($s -match '\s') { return '"' + $s.Replace('"', "'") + '"' }
    return $s
}

function Add-AllinRecovery {
    param([string]$Stage, [string]$Cause, [string]$Step, [int]$Attempt, [int]$Limit, [string]$Result, [double]$Seconds = -1, [string]$Detail = '')
    $e = [ordered]@{ at = (Get-Date).ToString('s'); stage = $Stage; cause = $Cause; step = $Step; attempt = $Attempt; limit = $Limit; result = $Result }
    if ($Seconds -ge 0) { $e.seconds = [Math]::Round($Seconds, 1) }
    if ($Detail) { $e.detail = $Detail }
    [void]$script:AllinRecord.recovery.Add($e)
    $line = '回復 stage={0} cause={1} step={2} attempt={3}/{4} result={5}' -f $Stage, $Cause, $Step, $Attempt, $Limit, $Result
    if ($Seconds -ge 0) { $line += (' seconds={0:0.0}' -f $Seconds) }
    if ($Detail) { $line += ' detail=' + (Format-AllinLogValue $Detail) }
    Write-KoseiLog $line $(if ($Result -eq 'ok') { 'INFO' } else { 'WARN' })
}

function Add-AllinDegraded {
    param([string]$What, [string]$Segment = '', [string]$Cause = '', [int]$Recoveries = 0, [string]$Detail = '')
    $e = [ordered]@{ what = $What }
    if ($Segment) { $e.segment = $Segment }
    if ($Cause) { $e.cause = $Cause }
    $e.recoveries = $Recoveries
    if ($Detail) { $e.detail = $Detail }
    [void]$script:AllinRecord.degraded.Add($e)
    Write-KoseiLog ('縮退 {0}what={1} cause={2} recoveries={3}{4}' -f $(if ($Segment) { "segment=$Segment " } else { '' }), $What, $Cause, $Recoveries, $(if ($Detail) { ' detail=' + (Format-AllinLogValue $Detail) } else { '' })) 'WARN'
}

function Add-AllinClassify {
    # 「無い」「読めない」の判定とその根拠（§2.5）。本文は渡さない（項目名・状態・行数・文字コードまで）
    param([Parameter(Mandatory = $true)][string]$What, [System.Collections.IDictionary]$Fields)
    $e = [ordered]@{ what = $What }
    $parts = @()
    foreach ($k in $Fields.Keys) {
        $e[$k] = $Fields[$k]
        $v = $Fields[$k]
        if ($v -is [System.Collections.IDictionary]) { $v = (@($v.Keys | ForEach-Object { '{0}:{1}' -f $_, $v[$_] }) -join ',') }
        elseif ($v -is [System.Array]) { $v = ($v -join ',') }
        $parts += ('{0}={1}' -f $k, (Format-AllinLogValue $v))
    }
    [void]$script:AllinRecord.classify.Add($e)
    Write-KoseiLog ('分類 what={0} {1}' -f $What, ($parts -join ' ')) 'INFO'
}

# ---------------------------------------------------------------- 設定の既定値（A4：欠けた鍵を 0 と読まない）

$script:AllinRecoveryDefaults = [ordered]@{
    busy_wait_sec = 300; busy_retries = 3; origin_retries = 2
    page_reset_retries = 2; attach_retries = 2; prompt_retype_retries = 2; presend_turn_retries = 1
    send_button_wait_sec = 120; send_observe_checks = 3; send_observe_interval_sec = 5
    edge_restart_retries = 2; job_wait_sec = 1800; local_retries = 3; read_retries = 3; signin_midjob_max_sec = 1800
    read_fail_limit = 10; stuck_sec_T = 1800; stuck_sec_A = 900; stuck_sec_S = 900; stuck_sec_X = 600; stuck_sec_Z = 600
    turn_retry_T = 1; turn_retry_A = 2; turn_retry_S = 1; turn_retry_X = 1; turn_retry_job = 4
}
$script:AllinStageDefaults = @{
    continue_limit   = @{ T = 40; A = 10; S = 10; X = 5 }
    turn_timeout_sec = @{ T = 7200; A = 1800; S = 2400; X = 900 }
}

function Get-AllinRecoveryLimit {
    # config.json の recovery の値（欠け・範囲外は既定値に落とし、そのことをログに残す）
    param([Parameter(Mandatory = $true)][string]$Key, [int]$Min = 0, [int]$Max = 86400)
    $def = [int]$script:AllinRecoveryDefaults[$Key]
    $v = $null
    try { $rc = (Get-AllinConfig)['recovery']; if ($rc -and $rc.Contains($Key)) { $v = $rc[$Key] } } catch {}
    if ($null -eq $v) { return $def }
    $n = 0
    if (-not [int]::TryParse([string]$v, [ref]$n) -or $n -lt $Min -or $n -gt $Max) {
        Write-KoseiLog ("設定 recovery.{0}={1} は使えないため既定値 {2} にします" -f $Key, $v, $def) 'WARN'
        return $def
    }
    return $n
}

function Get-AllinStageSetting {
    # continue_limit・turn_timeout_sec の段の値。鍵が欠けている・数でない・範囲外なら既定値に落とし、ログに残す（A4）
    param([Parameter(Mandatory = $true)]$Config, [Parameter(Mandatory = $true)][string]$Name, [Parameter(Mandatory = $true)][string]$Stage, [int]$Min = 1, [int]$Max = 86400)
    $def = [int]$script:AllinStageDefaults[$Name][$Stage]
    $tbl = $Config[$Name]
    $v = $null
    if ($tbl -is [System.Collections.IDictionary] -and $tbl.Contains($Stage)) { $v = $tbl[$Stage] }
    $n = 0
    if ($null -eq $v -or -not [int]::TryParse([string]$v, [ref]$n) -or $n -lt $Min -or $n -gt $Max) {
        Write-KoseiLog ("設定 {0}.{1}={2} は使えないため既定値 {3} にします" -f $Name, $Stage, $(if ($null -eq $v) { '(なし)' } else { $v }), $def) 'WARN'
        return $def
    }
    return $n
}

function New-AllinStop {
    # 止まる理由つきの例外。Data['AllinStop'] に種別、Data['AllinDetail'] にログ用の詳細
    param([Parameter(Mandatory = $true)][string]$Kind, [string]$Detail = '', $Data = $null, [System.Exception]$Inner = $null)
    $msg = "allin stop: $Kind $Detail"
    $ex = if ($Inner) { New-Object System.Exception($msg, $Inner) } else { New-Object System.Exception($msg) }
    $ex.Data['AllinStop'] = $Kind
    $ex.Data['AllinDetail'] = $Detail
    if ($null -ne $Data) { $ex.Data['AllinData'] = $Data }
    return $ex
}

function Get-AllinStopKind {
    param($ErrorRecord)
    $e = $ErrorRecord
    if ($e -is [System.Management.Automation.ErrorRecord]) { $e = $e.Exception }
    while ($e) {
        if ($e.Data -and $e.Data.Contains('AllinStop')) { return [string]$e.Data['AllinStop'] }
        $e = $e.InnerException
    }
    return ''
}

function Get-AllinStopMessage {
    # 画面に出す「止まりました：<理由>」の理由の部分（設計 §7.3 の表）
    param([Parameter(Mandatory = $true)][string]$Kind, [string]$Stage = '', [string]$Reason = '', [string]$Detail = '')
    if (-not $script:AllinStopText.Contains($Kind)) { return $Kind }
    $t = [string]$script:AllinStopText[$Kind]
    if ($Kind -eq 'role_failed') {
        $st = if ($script:AllinStageName.ContainsKey($Stage)) { $script:AllinStageName[$Stage] } else { $Stage }
        $rs = if ($script:AllinReasonText.ContainsKey($Reason)) { $script:AllinReasonText[$Reason] } else { $Reason }
        return ($t -f $st, $rs)
    }
    if ($t.Contains('{0}')) { return ($t -f $Detail) }
    return $t
}

# ---------------------------------------------------------------- 印

function Find-AllinMarker {
    # 文の中の ALLIN-<段>-DONE/FAIL の行を拾い、最後の物を返す（無ければ $null）。
    # Copilot はコードブロックに行番号や「Plain Text」の見出しを差し込むので、行頭の数字は読み飛ばす。
    param([string[]]$Texts, [Parameter(Mandatory = $true)][string]$Stage)
    $re = '^\s*(?:\d+\s+)?ALLIN-(' + [regex]::Escape($Stage.ToUpperInvariant()) + ')-(DONE|FAIL)\s+(\{.*\})\s*$'
    $last = $null
    foreach ($t in @($Texts)) {
        if (-not $t) { continue }
        foreach ($line in ($t -split "`r?`n")) {
            $m = [regex]::Match($line, $re)
            if (-not $m.Success) { continue }
            $obj = $null; $err = $null
            try { $obj = $m.Groups[3].Value | ConvertFrom-Json } catch { $err = $_.Exception.Message }
            $last = [pscustomobject]@{ Stage = $m.Groups[1].Value; Kind = $m.Groups[2].Value; Json = $m.Groups[3].Value; Data = $obj; ParseError = $err; Line = $line.Trim() }
        }
    }
    return $last
}

function Get-AllinDeclaredOutputs {
    # 印の outputs を検める。名前は ASCII の安全な名前、bytes は数、sha256 は64桁の16進
    param([Parameter(Mandatory = $true)]$Marker)
    $outs = @()
    if ($Marker.Data -and $Marker.Data.PSObject.Properties['outputs']) { $outs = @($Marker.Data.outputs) }
    $list = @()
    foreach ($o in $outs) {
        $n = [string]$o.name
        if ($n -notmatch '^[A-Za-z0-9][A-Za-z0-9._-]{0,120}$' -or $n -match '\.\.') { throw (New-AllinStop 'output_missing' "invalid declared name: $n") }
        if ([string]$o.sha256 -notmatch '^[0-9a-fA-F]{64}$') { throw (New-AllinStop 'hash_mismatch' "invalid declared sha256 for $n") }
        $b = 0L
        if (-not [long]::TryParse([string]$o.bytes, [ref]$b) -or $b -lt 0) { throw (New-AllinStop 'hash_mismatch' "invalid declared bytes for $n") }
        $list += [pscustomobject]@{ Name = $n; Bytes = $b; Sha256 = ([string]$o.sha256).ToLowerInvariant() }
    }
    return , $list
}

# ---------------------------------------------------------------- 画面の読み取り（正本の関数＋返事の数と上限の文言）

function Get-AllinReplyInfo {
    # 返事の数（中身のある外側の要素）、最新の返事のコードブロック、利用上限・混雑の文言を1回で読む。
    # 返事の探し方は正本 Get-KoseiLatestResponseText と同じセレクタ。
    param([Parameter(Mandatory = $true)][string]$WsUrl)
    $js = @'
(() => {
  const sels = ['[data-testid="markdown-reply"]','[data-content="ai-message"]','[class*="ai-message" i]','[role="article"][data-author="assistant"], [role="article"][aria-label*="Copilot" i]','[data-message-author-role="assistant"]'];
  let nodes = [];
  for (const s of sels) { const l = Array.from(document.querySelectorAll(s)); if (l.length) { nodes = l; break; } }
  nodes = nodes.filter(n => !nodes.some(o => o !== n && o.contains(n)));
  const filled = nodes.filter(n => ((n.innerText || '').trim() || (n.textContent || '').trim()));
  const last = filled[filled.length - 1];
  const codes = last ? Array.from(last.querySelectorAll('pre, code')).filter(c => c.tagName === 'PRE' || !c.closest('pre')).map(c => c.textContent || '') : [];
  // 上限・混雑の文言を探す範囲（失敗時方針 F2）：最新の返事の地の文（コードブロックを除く）と、返事の外の通知だけ。
  // 古い返事・利用者の発言・入力欄・コードブロックは見ない（録画や会議の話題に出た「上限に達し」で止まらないため）
  let outside = document.body ? (document.body.innerText || '') : '';
  const drop = Array.from(document.querySelectorAll('[data-content="user-message"],[data-testid="user-message"],#m365-chat-editor-target-element,pre')).concat(filled);
  drop.sort((a, b) => ((b.innerText || b.textContent || '').length - (a.innerText || a.textContent || '').length));
  for (const u of drop) { const t = (u.innerText || u.textContent || ''); if (t && t.length > 3) outside = outside.split(t).join(' '); }
  let lastText = last ? (last.innerText || '') : '';
  if (last) for (const p of Array.from(last.querySelectorAll('pre'))) { const t = (p.innerText || p.textContent || ''); if (t && t.length > 3) lastText = lastText.split(t).join(' '); }
  const scope = lastText + '\n' + outside;
  const limRx = new RegExp(__LIMIT__, 'i'), busyRx = new RegExp(__BUSY__, 'i');
  const lim = limRx.exec(scope), busy = busyRx.exec(scope);
  const where = m => !m ? null : (limRx.exec(lastText) === m || lastText.indexOf(m[0]) >= 0 ? 'reply' : 'page');
  return JSON.stringify({ count: filled.length, codes: codes, limit: lim ? lim[0] : null, busy: busy ? busy[0] : null, limitIn: where(lim), busyIn: where(busy), url: location.href });
})()
'@
    $js = $js.Replace('__LIMIT__', (ConvertTo-KoseiJsString $script:AllinLimitRegex)).Replace('__BUSY__', (ConvertTo-KoseiJsString $script:AllinBusyRegex))
    $raw = Invoke-KoseiCdpReadEval -WebSocketUrl $WsUrl -Expression $js -TimeoutSeconds 20 -Label 'allin-reply-info'
    return ($raw | ConvertFrom-Json)
}

# ---------------------------------------------------------------- 準備・送信

function Assert-AllinScreenGate {
    # Wait-KoseiCopilotScreenReady の結果を止まる理由に直す。サインインの判定はここだけ（B6。事前の確認は置かない）
    param([Parameter(Mandatory = $true)]$Gate)
    if ($Gate.ok) { return }
    if ($Gate.signin_required) { throw (New-AllinStop 'signin' ([string]$Gate.message)) }
    $diag = ''
    try { $diag = Format-KoseiCopilotScreenDiagnostic -State $Gate.state } catch {}
    throw (New-AllinStop 'edge' ("screen not ready: " + [string]$Gate.message + ' ' + $diag))
}

function Get-AllinSigninWaitPlan {
    # サインイン待ちの間隔と上限（config.json の signin_wait）。
    #   grace_sec：第一段の猶予。画面を出さずに、Windows アカウントの自動サインインで抜けるのを待つ（既定 75 秒）
    #   max_sec  ：上限。サインイン画面を検知してからの合計（猶予を含む。既定 300 秒）。超えたら signin で止まる
    #   poll_sec ：どちらの段も、この間隔で画面を読み直す（既定 5 秒）
    $poll = 5.0; $grace = 75.0; $max = 300.0
    try {
        $sw = (Get-AllinConfig)['signin_wait']
        if ($sw) {
            if ($null -ne $sw['poll_sec']) { $poll = [double]$sw['poll_sec'] }
            if ($null -ne $sw['grace_sec']) { $grace = [double]$sw['grace_sec'] }
            if ($null -ne $sw['max_sec']) { $max = [double]$sw['max_sec'] }
        }
    } catch {}
    $max = [Math]::Max(0, $max); $grace = [Math]::Min([Math]::Max(0, $grace), $max)
    return [pscustomobject]@{ PollMs = [int][Math]::Max(200, $poll * 1000); GraceSec = $grace; MaxSec = $max }
}

function Wait-AllinSigninResolved {
    # 準備ゲートがサインインを求めたとき、すぐには止めない。二段構えで待つ。
    #   第一段（-GraceSec の猶予）：画面は出さずに読み直しを続ける。サインイン画面が出ても、Windows アカウントの自動サインインで
    #                               抜けることが多い。その間に通れば、画面は一度も出さずにそのまま続く。
    #   第二段：猶予を過ぎてもサインイン画面のままなら、ここで初めて Copilot の画面を前に出し、利用者のサインインを待つ。
    # 上限（-MaxSec）は検知からの合計。通ればゲートの結果（ok）を返し、同じ実行のまま続く。上限まで終わらなければ、最後のゲート（signin_required）を返す。
    # 並行のセッション（同じ Edge・同じプロファイル）が同時に気づいても、画面を出すのは名前付きミューテックスを取った1つだけ。
    # ほかは待ち、表示した側がサインインを終えたら（runtime\signin-done.txt）自分のページを Copilot へ入れ直して通る。
    # 表示した側は、通ったら設定の表示モード（通常は offscreen）へ戻す（正本 Set-KoseiEdgeWindowMinimized）。
    # -ReadState 以下は試験の差し替え口。省くと正本の関数を使う。
    param(
        [Parameter(Mandatory = $true)]$Settings,
        [Parameter(Mandatory = $true)][string]$WsUrl,
        $Page = $null,
        $Gate = $null,
        [int]$PollMs = 5000,
        [double]$GraceSec = 75,
        [double]$MaxSec = 300,
        [string]$LockName = '',
        [string]$SignalPath = '',
        [scriptblock]$ReadState = $null,   # { param($WsUrl) } → 画面状態（ready / signin_required）
        [scriptblock]$ReadyGate = $null,   # { param($WsUrl) } → Wait-KoseiCopilotScreenReady の結果
        [scriptblock]$Show = $null,        # { } → 画面を前に出す
        [scriptblock]$Restore = $null,     # { } → 表示モードへ戻す
        [scriptblock]$Navigate = $null     # { param($WsUrl) } → ページを Copilot へ入れ直す
    )
    $port = [int]$Settings.cdp_port
    if (-not $LockName) { $LockName = 'Local\allin-copilot-signin-' + $port }
    if (-not $SignalPath) { $SignalPath = Join-Path (Get-KoseiSubDir 'runtime') ('signin-done-' + $port + '.txt') }
    if (-not $ReadState) { $ReadState = { param($w) Get-KoseiCopilotScreenState -WsUrl $w -Settings $Settings } }
    if (-not $ReadyGate) { $ReadyGate = { param($w) Wait-KoseiCopilotScreenReady -WsUrl $w -Settings $Settings -TimeoutSeconds 60 } }
    if (-not $Show) { $Show = { $null = Show-KoseiCopilotEdgeWindow -Settings $Settings } }
    if (-not $Restore) {
        $Restore = {
            # 正本の表示は「1回だけ最小化を飛ばす」印を置く。自動で出した画面は戻したいので、印を消してから戻す
            Remove-Item -LiteralPath (Join-Path (Get-KoseiSubDir 'runtime') 'copilot-user-visible.flag') -Force -ErrorAction SilentlyContinue
            $null = Set-KoseiEdgeWindowMinimized -Settings $Settings -Page $Page -Reason 'signin-done'
        }
    }
    if (-not $Navigate) { $Navigate = { param($w) $null = Invoke-KoseiCdpNavigate -WebSocketUrl $w -Url ([string]$Settings.copilot_url) } }

    $started = [DateTime]::UtcNow
    if ($GraceSec -gt $MaxSec) { $GraceSec = $MaxSec }
    $graceEnd = $started.AddSeconds($GraceSec)
    $deadline = $started.AddSeconds($MaxSec)
    $graceLogged = $false
    if ($GraceSec -gt 0) { Write-KoseiLog ('サインイン画面が出たため、画面は出さずに自動サインインを待ちます（{0:N0} 秒ごとに確認、猶予 {1:N0} 秒、上限 {2:N0} 秒）' -f ($PollMs / 1000.0), $GraceSec, $MaxSec) 'INFO' }
    $readSignal = {
        try {
            if (-not (Test-Path -LiteralPath $SignalPath)) { return [DateTime]::MinValue }
            return [DateTime]::Parse(([IO.File]::ReadAllText($SignalPath)).Trim(), [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
        } catch { return [DateTime]::MinValue }
    }
    $mutex = $null; $owner = $false; $shown = $false; $waitLogged = $false; $navigatedFor = [DateTime]::MinValue
    $last = $Gate
    try {
        try { $mutex = New-Object Threading.Mutex($false, $LockName) } catch { Write-KoseiLog ('サインイン待ちの排他を作れませんでした（単独で表示します）: ' + $_.Exception.Message) 'WARN' }
        while ($true) {
            $signal = & $readSignal
            $freshSignal = ($signal -ge $started)
            $inGrace = ([DateTime]::UtcNow -lt $graceEnd)
            if (-not $inGrace -and -not $graceLogged -and $GraceSec -gt 0) {
                $graceLogged = $true
                Write-KoseiLog ('猶予 {0:N0} 秒を過ぎても自動サインインで抜けませんでした' -f $GraceSec) 'INFO'
            }
            if (-not $inGrace -and -not $owner -and -not $shown -and -not $freshSignal) {
                if ($null -eq $mutex) { $owner = $true }
                else { try { $owner = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $owner = $true } }
                if ($owner) {
                    try { & $Show } catch { Write-KoseiLog ('サインイン待ちの画面の表示に失敗（待機は続けます）: ' + $_.Exception.Message) 'WARN' }
                    $shown = $true
                    Write-KoseiLog ('サインイン待ちのため Copilot の画面を表示しました（{0:N0} 秒ごとに確認、検知から最大 {1:N0} 秒）' -f ($PollMs / 1000.0), $MaxSec) 'INFO'
                } elseif (-not $waitLogged) {
                    $waitLogged = $true
                    Write-KoseiLog '別の実行がサインイン待ちの画面を表示しているため、そのサインインを待ちます' 'INFO'
                }
            }
            if (-not $shown -and $freshSignal -and $signal -gt $navigatedFor) {
                # 別の実行でサインインが済んだ。このページはサインイン画面のままなので、Copilot へ入れ直す
                $navigatedFor = $signal
                Write-KoseiLog '別の実行でサインインが済んだため、このページを Copilot へ入れ直します' 'INFO'
                try { & $Navigate $WsUrl } catch { Write-KoseiLog ('入れ直しに失敗（待機は続けます）: ' + $_.Exception.Message) 'WARN' }
            }
            $state = $null
            try { $state = & $ReadState $WsUrl } catch {}
            if ($state -and $state.signin_required -ne $true -and ($state.ready -eq $true -or [string]$state.url -ne '')) {
                # サインイン画面を抜けた。新しいチャットへの遷移も含めて、いつもの準備ゲートで確かめる
                $g = & $ReadyGate $WsUrl
                $last = $g
                if ($g.ok) {
                    $sec = ([DateTime]::UtcNow - $started).TotalSeconds
                    if ($shown) {
                        try { [IO.File]::WriteAllText($SignalPath, [DateTime]::UtcNow.ToString('o'), $script:AllinUtf8) } catch {}
                        try { & $Restore } catch { Write-KoseiLog ('表示モードへ戻せませんでした（処理は継続）: ' + $_.Exception.Message) 'WARN' }
                        Write-KoseiLog ('サインインが済みました（{0:N0} 秒）。画面を表示モード {1} へ戻して続けます' -f $sec, [string]$Settings.browser_display_mode) 'INFO'
                    } elseif ($navigatedFor -gt [DateTime]::MinValue -or $waitLogged) {
                        Write-KoseiLog ('サインインが済みました（{0:N0} 秒、別の実行のサインイン）。続けます' -f $sec) 'INFO'
                    } else {
                        Write-KoseiLog ('画面を出さずにサインイン画面を抜けました（{0:N0} 秒、自動サインイン）。続けます' -f $sec) 'INFO'
                    }
                    return $g
                }
                if (-not $g.signin_required) { return $g }   # サインインではない理由で通らない → いつもの edge で止まる
            } elseif ($state -and $state.signin_required -eq $true) {
                $last = [pscustomobject]@{ ok = $false; cancelled = $false; signin_required = $true; state = $state; message = $(if ($Gate) { [string]$Gate.message } else { 'Copilotへのサインインが必要です。' }) }
            }
            if ([DateTime]::UtcNow -ge $deadline) { break }
            Start-Sleep -Milliseconds $PollMs
        }
        Write-KoseiLog ('サインイン待ちの上限 {1:N0} 秒（うち画面を出さない猶予 {0:N0} 秒）に達しました' -f $GraceSec, $MaxSec) 'WARN'
        if ($null -eq $last -or -not $last.signin_required) { $last = [pscustomobject]@{ ok = $false; cancelled = $false; signin_required = $true; state = $null; message = $(if ($Gate) { [string]$Gate.message } else { 'Copilotへのサインインが必要です。' }) } }
        return $last
    } finally {
        if ($mutex) {
            if ($owner) { try { $mutex.ReleaseMutex() } catch {} }
            $mutex.Dispose()
        }
    }
}

function Resolve-AllinScreenGate {
    # 準備ゲートの結果がサインイン要求なら、二段構えでサインインを待つ（Wait-AllinSigninResolved）。ほかはそのまま返す
    param([Parameter(Mandatory = $true)]$Settings, [Parameter(Mandatory = $true)][string]$WsUrl, $Page = $null, [Parameter(Mandatory = $true)]$Gate, [int]$InputVisibleWaitSec = 60, [switch]$MidJob)
    if ($Gate.ok -or -not $Gate.signin_required) { return $Gate }
    # C6：正本はサインインを URL の部分一致（login・signin・auth など）でも判定し、入力欄が見えていても真にする。
    # 入力欄が見えていれば、サインイン画面とは扱わない。新しいチャットへ移って、準備できるまで待つ（待たずに止めない）
    if ($Gate.state -and $Gate.state.inputVisible -eq $true) {
        Add-AllinClassify 'signin_flag' ([ordered]@{ result = 'input_visible_not_signin'; url = [string]$Gate.state.url; surface = [string]$Gate.state.surface })
        try { $null = Invoke-KoseiFreshChat -WsUrl $WsUrl -Settings $Settings } catch { Write-KoseiLog ('新しいチャットへの遷移に失敗（準備を待ちます）: ' + $_.Exception.Message) 'WARN' }
        $deadline = (Get-Date).AddSeconds([Math]::Max(1, $InputVisibleWaitSec))
        $st = $Gate.state; $toSignin = $false
        while ((Get-Date) -lt $deadline) {
            $st = Get-KoseiCopilotScreenState -WsUrl $WsUrl -Settings $Settings
            if ($st.ready -eq $true) {
                Write-KoseiLog '準備ゲート通過（入力欄が見えていたため、URL のサインインの判定を採らなかった）' 'INFO'
                return [pscustomobject]@{ ok = $true; cancelled = $false; signin_required = $false; state = $st; message = '' }
            }
            if ($st.signin_required -eq $true -and $st.inputVisible -ne $true) {
                $Gate = [pscustomobject]@{ ok = $false; cancelled = $false; signin_required = $true; state = $st; message = [string]$Gate.message }
                $toSignin = $true
                break
            }
            Start-Sleep -Milliseconds 1000
        }
        if (-not $toSignin) {
            return [pscustomobject]@{ ok = $false; cancelled = $false; signin_required = $false; state = $st; message = ('入力欄は見えていますが、Copilot の画面が準備できませんでした（URL={0}）' -f [string]$st.url) }
        }
    }
    $plan = Get-AllinSigninWaitPlan
    if ($plan.MaxSec -le 0) { return $Gate }
    if ($MidJob) {
        # ジョブの途中（最初の往復の送信より後）は、利用者がその場にいないことが多いので上限を長くする（C5。既定 1800 秒）
        $mx = Get-AllinRecoveryLimit 'signin_midjob_max_sec' -Min 0 -Max 86400
        if ($mx -gt $plan.MaxSec) { $plan = [pscustomobject]@{ PollMs = $plan.PollMs; GraceSec = $plan.GraceSec; MaxSec = $mx } }
    }
    try { return (Wait-AllinSigninResolved -Settings $Settings -WsUrl $WsUrl -Page $Page -Gate $Gate -PollMs $plan.PollMs -GraceSec $plan.GraceSec -MaxSec $plan.MaxSec) }
    catch { throw (New-AllinStop 'edge' $_.Exception.Message -Inner $_.Exception) }
}

function Open-AllinCopilotPage {
    # Edge を起こしてページを取り（起きなければ残りの Edge を閉じて起こし直す。C1・C2）、準備ゲートを通す
    # （通らなければページを入れ直す。C3・C4。サインインは二段構えで待つ）
    param([Parameter(Mandatory = $true)]$Settings)
    $page = Start-AllinCopilotEdgeAndPage -Settings $Settings
    $null = Invoke-AllinGateWithRecovery -Settings $Settings -Page $page -Stage 'open'
    return $page
}

function Set-AllinEditorCaret {
    # 入力欄の中に入力位置（キャレット）を置く。同じ会話の2通目（続けて・付け直しの依頼）で、入力欄がもうフォーカスを持ち
    # （正本の el.focus() は何もしない）、選択だけが入力欄の外（送信ボタンの文字など）に残っていると、Input.insertText が
    # どこにも入らず「チャンク位置 0 で確認できませんでした」で止まっていた。選択が入力欄の外なら、入力欄の終わりに置き直す。
    # 入力欄の探し方は正本 Invoke-KoseiFocusChatInput と同じセレクタ。返すのは {ok, moved, sel}。
    param([Parameter(Mandatory = $true)][string]$WsUrl, [Parameter(Mandatory = $true)]$Settings)
    $tpl = @'
(() => {
  const sels = __INPUT_SELS__;
  const visible=e=>{if(!e)return false;const d=e.ownerDocument,w=d.defaultView,cs=w.getComputedStyle(e);if(cs.display==='none'||cs.visibility==='hidden')return false;const r=e.getBoundingClientRect();if(r.width>0&&r.height>0)return true;if(!(d.visibilityState==='hidden'||w.innerWidth===0||w.innerHeight===0))return false;try{if(typeof e.checkVisibility==='function')return e.checkVisibility({visibilityProperty:true});}catch(x){}return true;};
  const docs=[document];for(const f of document.querySelectorAll('iframe')){try{if(f.contentDocument)docs.push(f.contentDocument)}catch(e){}}
  for (const d of docs) for (const s of sels) {
    const el = d.querySelector(s);
    if (!visible(el)) continue;
    if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') { el.focus(); return JSON.stringify({ ok: true, moved: false, sel: s }); }
    const w = d.defaultView, sel = w.getSelection();
    const inside = n => !!n && (n === el || el.contains(n));
    if (d.activeElement === el && sel && sel.rangeCount > 0 && inside(sel.anchorNode) && inside(sel.focusNode)) return JSON.stringify({ ok: true, moved: false, sel: s });
    const was = (!sel || sel.rangeCount === 0 || !sel.anchorNode) ? 'none' : (inside(sel.anchorNode) ? 'inside' : 'outside');
    el.focus();
    const r = d.createRange(); r.selectNodeContents(el); r.collapse(false);
    sel.removeAllRanges(); sel.addRange(r);
    return JSON.stringify({ ok: inside(sel.anchorNode), moved: true, was: was, sel: s });
  }
  return JSON.stringify({ ok: false, moved: false });
})()
'@
    $js = $tpl.Replace('__INPUT_SELS__', (Get-KoseiChatInputSelectorsJson -Settings $Settings))
    # 何度やっても同じ結果になる操作なので、読み取りと同じく応答タイムアウト時のやり直しを許す
    $r = (Invoke-KoseiCdpReadEval -WebSocketUrl $WsUrl -Expression $js -TimeoutSeconds 15 -Label 'allin-caret') | ConvertFrom-Json
    if ($r.moved -and $r.was -eq 'outside') { Write-KoseiLog ("入力位置が入力欄の外にあったため、入力欄の中へ置き直しました ok=$($r.ok) sel=$($r.sel)") 'INFO' }
    return $r
}

function Get-AllinChatInputText {
    # 入力欄の今の本文（innerText。textarea・input は value）。入力欄が見つからなければ $null。探し方は正本 Get-KoseiChatInputTextLength と同じセレクタ
    param([Parameter(Mandatory = $true)][string]$WsUrl, [Parameter(Mandatory = $true)]$Settings)
    $tpl = @'
(() => {
  const sels = __INPUT_SELS__;
  const visible=e=>{if(!e)return false;const d=e.ownerDocument,w=d.defaultView,cs=w.getComputedStyle(e);if(cs.display==='none'||cs.visibility==='hidden')return false;const r=e.getBoundingClientRect();if(r.width>0&&r.height>0)return true;if(!(d.visibilityState==='hidden'||w.innerWidth===0||w.innerHeight===0))return false;try{if(typeof e.checkVisibility==='function')return e.checkVisibility({visibilityProperty:true});}catch(x){}return true;};
  const docs=[document];for(const f of document.querySelectorAll('iframe')){try{if(f.contentDocument)docs.push(f.contentDocument)}catch(e){}}
  for (const d of docs) for (const s of sels) {
    const el = d.querySelector(s);
    if (visible(el)) return JSON.stringify({ found: true, text: String((el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') ? (el.value || '') : (el.innerText || '')) });
  }
  return JSON.stringify({ found: false, text: '' });
})()
'@
    $js = $tpl.Replace('__INPUT_SELS__', (Get-KoseiChatInputSelectorsJson -Settings $Settings))
    $r = (Invoke-KoseiCdpReadEval -WebSocketUrl $WsUrl -Expression $js -TimeoutSeconds 15 -Label 'allin-input-text') | ConvertFrom-Json
    if (-not $r.found) { return $null }
    return [string]$r.text
}

function Set-AllinEditorCaretEnd {
    # 入力欄にフォーカスを当て、入力位置を必ず本文の終わりに置く（再開の前。フォーカスが外れたあとは、入力位置が先頭や欄の外に残りうる）
    param([Parameter(Mandatory = $true)][string]$WsUrl, [Parameter(Mandatory = $true)]$Settings)
    $tpl = @'
(() => {
  const sels = __INPUT_SELS__;
  const visible=e=>{if(!e)return false;const d=e.ownerDocument,w=d.defaultView,cs=w.getComputedStyle(e);if(cs.display==='none'||cs.visibility==='hidden')return false;const r=e.getBoundingClientRect();if(r.width>0&&r.height>0)return true;if(!(d.visibilityState==='hidden'||w.innerWidth===0||w.innerHeight===0))return false;try{if(typeof e.checkVisibility==='function')return e.checkVisibility({visibilityProperty:true});}catch(x){}return true;};
  const docs=[document];for(const f of document.querySelectorAll('iframe')){try{if(f.contentDocument)docs.push(f.contentDocument)}catch(e){}}
  for (const d of docs) for (const s of sels) {
    const el = d.querySelector(s);
    if (!visible(el)) continue;
    el.focus();
    if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') { const n = (el.value || '').length; el.setSelectionRange(n, n); return JSON.stringify({ ok: true, sel: s }); }
    const w = d.defaultView, sel = w.getSelection();
    const r = d.createRange(); r.selectNodeContents(el); r.collapse(false);
    sel.removeAllRanges(); sel.addRange(r);
    return JSON.stringify({ ok: !!sel.anchorNode && (sel.anchorNode === el || el.contains(sel.anchorNode)), sel: s });
  }
  return JSON.stringify({ ok: false });
})()
'@
    $js = $tpl.Replace('__INPUT_SELS__', (Get-KoseiChatInputSelectorsJson -Settings $Settings))
    $r = (Invoke-KoseiCdpReadEval -WebSocketUrl $WsUrl -Expression $js -TimeoutSeconds 15 -Label 'allin-caret-end') | ConvertFrom-Json
    if (-not $r.ok) { throw 'チャット入力欄の終わりに入力位置を置けませんでした。' }
    return $r
}

# 本文の照合は空白（改行・空白・NBSP・ゼロ幅）を除いて行う。入力欄の innerText は、改行を段落の区切りとして描くので、
# 改行の数や末尾の改行が依頼文と一致しないことがある（正本も長さの照合に ±10% の幅を取っている）。空白以外の文字は1字ずつ一致を求める。
$script:AllinWsPattern = '[\s​‌‍﻿]'

function ConvertTo-AllinCompactText {
    param([AllowNull()][string]$Text)
    if ($null -eq $Text) { return '' }
    return [regex]::Replace($Text, $script:AllinWsPattern, '')
}

function Get-AllinPromptResumePoint {
    # 入力欄の本文 $Current が依頼文の頭と一致する分を数え、続きを入れ始める依頼文の位置を返す。
    # 返すのは {ok, pos, matched}。ok=false は、入力欄に依頼文と食い違う文字がある（再開しない）。
    # pos：一致した最後の非空白文字の直後。入力欄の末尾に空白があれば、依頼文の同じ所の空白を同じ数まで飛ばす（改行の重複を防ぐ）。
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Prompt, [AllowNull()][string]$Current)
    $cur = [string]$Current
    $cc = ConvertTo-AllinCompactText $cur
    $pc = ConvertTo-AllinCompactText $Prompt
    if ($cc.Length -gt $pc.Length -or -not $pc.StartsWith($cc, [StringComparison]::Ordinal)) {
        $at = 0; $n = [Math]::Min($cc.Length, $pc.Length)
        while ($at -lt $n -and $cc[$at] -eq $pc[$at]) { $at++ }
        return [pscustomobject]@{ ok = $false; pos = -1; matched = $at; compact = $cc.Length }
    }
    $k = $cc.Length
    $pos = 0
    if ($k -gt 0) {
        $m = [regex]::Matches($Prompt, '[^\s​‌‍﻿]')
        $pos = $m[$k - 1].Index + 1
    }
    # 入力欄の末尾の空白を、改行とそれ以外に分けて数える（\r\n・\r は改行1つ）。依頼文の同じ所の空白は、同じ種類が入力欄の末尾にある分だけ飛ばす。
    # 入力欄は改行を段落として二重に描くことがあるので、改行が多めに見えても、依頼文の改行より多くは飛ばさない（空白の連なりが終われば止まる）。
    $nl = 0; $sp = 0
    $norm = $cur.Replace("`r`n", "`n").Replace("`r", "`n")
    for ($j = $norm.Length - 1; $j -ge 0 -and [regex]::IsMatch([string]$norm[$j], $script:AllinWsPattern); $j--) { if ($norm[$j] -eq "`n") { $nl++ } else { $sp++ } }
    if ($k -gt 0) {
        while ($pos -lt $Prompt.Length -and [regex]::IsMatch([string]$Prompt[$pos], $script:AllinWsPattern)) {
            $c = $Prompt[$pos]
            if ($c -eq "`r" -or $c -eq "`n") {
                if ($nl -le 0) { break }
                $nl--
                if ($c -eq "`r" -and ($pos + 1) -lt $Prompt.Length -and $Prompt[$pos + 1] -eq "`n") { $pos++ }
            } else {
                if ($sp -le 0) { break }
                $sp--
            }
            $pos++
        }
    }
    return [pscustomobject]@{ ok = $true; pos = $pos; matched = $k; compact = $k }
}

function Invoke-AllinInsertPrompt {
    # 依頼文の入力（正本 Invoke-KoseiInsertPrompt の置き換え。正本は変えない）。
    # 正本は 3000 字ごとに Input.insertText し、入力欄の文字数の増え方が 9 割に届かなければ、重複を恐れてその場で止める。
    # 実機（議事録 0.1.3、添付 8 本 219 MB の直後）で、2 つ目のチャンクが 331 字しか入らずに止まった。添付直後の再描画でフォーカスが外れた形。
    # ここでは、チャンクごとに入力欄の本文を読み、依頼文の頭と一致する分を数える：
    #   - 全部入った → 次のチャンクへ
    #   - 足りない   → 入力位置を本文の終わりに置き直し、一致した所の続きだけを入れ直す（同じ所を二度入れない）
    #   - 食い違う   → 再開せず止める（呼び出し側で kind=send）
    # 終わりに、長さ（正本と同じ ±10%）と本文（空白を除いて全文一致）の両方を確かめる。
    # -ReadText 以下は試験の差し替え口。省くと CDP（正本の関数と上の2つ）を使う。
    param(
        [Parameter(Mandatory = $true)][string]$WsUrl,
        [Parameter(Mandatory = $true)]$Settings,
        [Parameter(Mandatory = $true)][string]$Prompt,
        [int]$ChunkSize = 3000,
        [int]$SettleMs = 300,
        [int]$MaxResumes = 6,
        [scriptblock]$ReadText = $null,     # { } → 入力欄の本文（見つからなければ $null）
        [scriptblock]$InsertText = $null,   # { param($Text) } → Input.insertText
        [scriptblock]$Focus = $null,        # { } → いつものフォーカス（正本 Invoke-KoseiFocusChatInput）
        [scriptblock]$CaretEnd = $null,     # { } → フォーカスと、入力位置を本文の終わりへ
        [scriptblock]$ClearInput = $null,   # { } → 残りの文字を消す（正本 Clear-KoseiChatInput）
        [scriptblock]$Allowed = $null       # { } → 送信先の確認（正本 Assert-KoseiPromptSendAllowed）
    )
    if (-not $ReadText) { $ReadText = { Get-AllinChatInputText -WsUrl $WsUrl -Settings $Settings } }
    if (-not $InsertText) { $InsertText = { param($t) $null = Invoke-KoseiCdpMethod -WebSocketUrl $WsUrl -Method 'Input.insertText' -Params @{ text = $t } -TimeoutSeconds 30 } }
    if (-not $Focus) { $Focus = { $null = Invoke-KoseiFocusChatInput -WsUrl $WsUrl -Settings $Settings } }
    if (-not $CaretEnd) { $CaretEnd = { $null = Set-AllinEditorCaretEnd -WsUrl $WsUrl -Settings $Settings } }
    if (-not $ClearInput) { $ClearInput = { Clear-KoseiChatInput -WsUrl $WsUrl -Settings $Settings } }
    if (-not $Allowed) { $Allowed = { Assert-KoseiPromptSendAllowed -WsUrl $WsUrl -Settings $Settings } }

    $maxChars = [int]$Settings.max_prompt_chars
    if ($maxChars -gt 0 -and $Prompt.Length -gt $maxChars) {
        throw ("依頼文が上限 {0} 文字を超えています（{1} 文字）。" -f $maxChars, $Prompt.Length)
    }
    & $Allowed
    & $ClearInput
    & $Focus
    $start = & $ReadText
    if ($null -eq $start) { throw 'チャット入力欄が見つかりません。' }
    if ((ConvertTo-AllinCompactText $start).Length -gt 0) { throw ("入力欄を空にできませんでした（残り {0} 文字）。" -f $start.Length) }

    $pos = 0; $resumes = 0; $stalls = 0
    while ($pos -lt $Prompt.Length) {
        & $Allowed
        $len = [Math]::Min($ChunkSize, $Prompt.Length - $pos)
        $chunk = $Prompt.Substring($pos, $len)
        if ($resumes -gt 0) { & $CaretEnd } else { & $Focus }
        & $Allowed
        & $InsertText $chunk
        if ($SettleMs -gt 0) { Start-Sleep -Milliseconds $SettleMs }
        $cur = & $ReadText
        if ($null -eq $cur) { throw ("依頼文の入力中に入力欄が見つからなくなりました（チャンク位置 {0}）。" -f $pos) }
        $want = (ConvertTo-AllinCompactText $Prompt.Substring(0, $pos + $len)).Length
        $rp = Get-AllinPromptResumePoint -Prompt $Prompt -Current $cur
        if (-not $rp.ok) {
            throw ("依頼文の入力をチャンク位置 {0} で確かめたところ、入力欄の本文が依頼文と食い違っています（空白を除いて {1} 字目まで一致、入力欄 {2} 字）。再開せずに止めます。" -f $pos, $rp.matched, $cur.Length)
        }
        if ($rp.compact -eq $want) { $pos += $len; $stalls = 0; continue }   # このチャンクは全部入った（境目の空白も含めて、入れたとおりに進める）
        if ($rp.compact -gt $want) { throw ("依頼文の入力をチャンク位置 {0} で確かめたところ、入れた以上の文字があります（空白を除いて 期待 {1} / 実際 {2}）。" -f $pos, $want, $rp.compact) }
        # 足りない：一致した所の続きから入れ直す
        $resumes++
        if ($rp.pos -le $pos) { $stalls++ } else { $stalls = 0 }
        Write-KoseiLog ("依頼文の入力がチャンク位置 {0} で不足しました（空白を除いて 期待 {1} / 実際 {2}、入力欄 {3} 字）。入力欄の本文を読み直し、一致した依頼文の {4} 字目の続きから入れ直します（{5} 回目）" -f $pos, $want, $rp.compact, $cur.Length, $rp.pos, $resumes) 'WARN'
        if ($resumes -gt $MaxResumes -or $stalls -ge 3) {
            throw ("依頼文の入力をチャンク位置 {0} で確認できませんでした（入れ直し {1} 回、進まない {2} 回）。" -f $pos, $resumes, $stalls)
        }
        $pos = $rp.pos
    }
    if ($SettleMs -gt 0) { Start-Sleep -Milliseconds $SettleMs }
    $final = & $ReadText
    if ($null -eq $final) { throw '依頼文の入力の後に入力欄が見つかりません。' }
    $fc = ConvertTo-AllinCompactText $final
    $pc = ConvertTo-AllinCompactText $Prompt
    if ($final.Length -lt [int]($Prompt.Length * 0.9) -or $final.Length -gt [int]($Prompt.Length * 1.1)) {
        throw ("依頼文の入力長が許容範囲外です（期待 {0} 文字 / 実際 {1} 文字）。重複または欠落の可能性があります。" -f $Prompt.Length, $final.Length)
    }
    if (-not [string]::Equals($fc, $pc, [StringComparison]::Ordinal)) {
        throw ("入力欄の本文が依頼文と一致しません（空白を除いて 期待 {0} 字 / 実際 {1} 字）。重複または欠落の可能性があります。" -f $pc.Length, $fc.Length)
    }
    Write-KoseiLog ("依頼文入力完了 chars={0} editorLen={1} resumes={2} 本文一致（空白を除く {3} 字）" -f $Prompt.Length, $final.Length, $resumes, $pc.Length) 'INFO'
    return [pscustomobject]@{ Resumes = $resumes; EditorLength = $final.Length }
}

function Test-AllinOriginError {
    # 正本の送信先の確認（Assert-KoseiTrustedCopilotOrigin・…OnSocket・送信の JS）が投げた「送信先が設定と違う」か
    param($ErrorRecord)
    $e = $ErrorRecord; if ($e -is [System.Management.Automation.ErrorRecord]) { $e = $e.Exception }
    while ($e) {
        if ([string]$e.Message -match 'Copilotの送信先が(設定と一致しません|添付直前に変わりました)|Copilot send origin changed') { return $true }
        $e = $e.InnerException
    }
    return $false
}


# ---------------------------------------------------------------- 送信前の回復（失敗時方針 まとまり 2。§2.3 の R1・R3・R4・R5）
# 送信の前は、どのやり直しも守る線に触れない（未送信の入力欄は消せる。添付は付け直せる。ページは入れ直せる）。

function Invoke-AllinR1 {
    # R1：何度やっても結果が同じ操作（読み取り、手元のファイル操作）を、1・2・4 秒あけて Limit 回までやり直す。
    # だめなら StopKind（指定時）で止まる。止まる理由つきの例外（New-AllinStop）はやり直さずにそのまま投げる
    param([string]$Stage = '', [Parameter(Mandatory = $true)][string]$Cause, [Parameter(Mandatory = $true)][scriptblock]$Action, [int]$Limit = -1, [string]$StopKind = '', [string]$LimitKey = 'local_retries')
    if ($Limit -lt 0) { $Limit = Get-AllinRecoveryLimit $LimitKey -Min 0 -Max 10 }
    $delays = @(1, 2, 4, 8, 8, 8, 8, 8, 8, 8, 8)
    $a = 0
    while ($true) {
        try {
            $r = & $Action
            if ($a -gt 0) { Add-AllinRecovery -Stage $Stage -Cause $Cause -Step 'R1_retry' -Attempt $a -Limit $Limit -Result 'ok' }
            return $r
        } catch {
            if (Get-AllinStopKind $_) { throw }
            if ($a -ge $Limit) {
                if ($Limit -gt 0) { Add-AllinRecovery -Stage $Stage -Cause $Cause -Step 'R1_retry' -Attempt $a -Limit $Limit -Result 'exhausted' -Detail $_.Exception.Message }
                if ($StopKind) { throw (New-AllinStop $StopKind $_.Exception.Message -Inner $_.Exception) }
                throw
            }
            Write-KoseiLog ('{0} に失敗。{1} 秒後にやり直します（{2}/{3}）: {4}' -f $Cause, $delays[$a], ($a + 1), $Limit, $_.Exception.Message) 'WARN'
            Start-Sleep -Seconds $delays[$a]
            $a++
        }
    }
}

# ---- Edge の専用プロファイルの錠（C1）
# allin（9455）と minutes（9456）は同じプロファイルを使う。別のポートの Edge が残っていると、後から動かした方は必ず止まっていた。
# プロファイルの隣に、使っているジョブの表（pid・起動時刻・ポート）を置く。違うポートで動くジョブがあれば終わるまで待つ（R4）。
# 同じポートのジョブは同じ Edge を分け合えるので待たない。

function Get-AllinProfileRegistryPath {
    $p = [IO.Path]::GetFullPath([string](Get-KoseiSubDir 'edge-profile')).TrimEnd('\')
    return (Join-Path (Split-Path -Parent $p) ((Split-Path -Leaf $p) + '.allin-jobs.json'))
}

function Get-AllinProfileMutexName {
    $p = [IO.Path]::GetFullPath([string](Get-KoseiSubDir 'edge-profile')).TrimEnd('\').ToLowerInvariant()
    $sha = [Security.Cryptography.SHA1]::Create()
    try { $h = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($p)))).Replace('-', '').Substring(0, 16) } finally { $sha.Dispose() }
    return ('Local\allin-edge-profile-' + $h)
}

function Test-AllinJobAlive($Entry) {
    try {
        $pr = Get-Process -Id ([int]$Entry.pid) -ErrorAction Stop
        return ($pr.StartTime.ToString('o') -eq [string]$Entry.start)
    } catch { return $false }
}

function Update-AllinProfileRegistry {
    # 表を読み、終わったジョブを消し、$Mutate を当てて書き戻す（錠の中で）。返すのは当てた後の表
    param([scriptblock]$Mutate = $null)
    $m = New-Object Threading.Mutex($false, (Get-AllinProfileMutexName))
    $held = $false
    try {
        try { $held = $m.WaitOne(30000) } catch [Threading.AbandonedMutexException] { $held = $true }
        if (-not $held) { throw 'プロファイルの表の錠を取れませんでした' }
        $path = Get-AllinProfileRegistryPath
        $list = @()
        if (Test-Path -LiteralPath $path) { try { $list = @(([IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json)) | Where-Object { $null -ne $_ } } catch { $list = @() } }
        $list = @($list | Where-Object { Test-AllinJobAlive $_ })
        if ($Mutate) { $list = @(& $Mutate $list) }
        [IO.File]::WriteAllText($path, (ConvertTo-Json -InputObject @($list) -Depth 4), $script:AllinUtf8)
        return $list
    } finally { if ($held) { try { $m.ReleaseMutex() } catch {} }; $m.Dispose() }
}

function Enter-AllinEdgeProfile {
    # このジョブを表に載せる。違うポートで動くジョブが表にあれば、終わるまで待つ（上限 job_wait_sec。超えたら edge で止まる）
    param([Parameter(Mandatory = $true)]$Settings, [int]$PollSec = 10)
    $me = Get-Process -Id $PID
    $entry = [pscustomobject]@{ pid = $PID; start = $me.StartTime.ToString('o'); port = [int]$Settings.cdp_port; app = (Split-Path -Leaf (Get-AllinDataDir)); since = (Get-Date).ToString('s') }
    $limit = Get-AllinRecoveryLimit 'job_wait_sec' -Min 0 -Max 86400
    $sw = [Diagnostics.Stopwatch]::StartNew(); $told = $false
    while ($true) {
        $hold = @{ others = @() }
        $null = Update-AllinProfileRegistry {
            param($l)
            $o = @($l | Where-Object { [int]$_.pid -ne $PID -and [int]$_.port -ne [int]$Settings.cdp_port })
            $hold.others = $o
            if ($o.Count -eq 0) { return @(@($l | Where-Object { [int]$_.pid -ne $PID }) + $entry) }
            return $l
        }
        $others = @($hold.others)
        if ($others.Count -eq 0) {
            if ($told) { Add-AllinRecovery -Stage 'job' -Cause 'other_job' -Step 'R4_wait' -Attempt 1 -Limit 1 -Result 'ok' -Seconds $sw.Elapsed.TotalSeconds }
            return
        }
        if (-not $told) {
            $told = $true
            $desc = (@($others | ForEach-Object { '{0}（ポート {1}）' -f $_.app, $_.port }) -join '、')
            Write-Host ('同じ Edge のプロファイルを使う別のジョブ（{0}）が終わるのを待っています…' -f $desc)
            Write-KoseiLog ('別のジョブの終わりを待ちます: ' + $desc) 'WARN'
        }
        if ($sw.Elapsed.TotalSeconds -ge $limit) {
            Add-AllinRecovery -Stage 'job' -Cause 'other_job' -Step 'R4_wait' -Attempt 1 -Limit 1 -Result 'exhausted' -Seconds $sw.Elapsed.TotalSeconds
            throw (New-AllinStop 'edge' ('同じ Edge のプロファイルを使う別のジョブが {0} 秒のうちに終わりませんでした' -f $limit))
        }
        Start-Sleep -Seconds $PollSec
    }
}

function Exit-AllinEdgeProfile {
    try { $null = Update-AllinProfileRegistry { param($l) @($l | Where-Object { [int]$_.pid -ne $PID }) } } catch { Write-KoseiLog ('プロファイルの表から外せませんでした: ' + $_.Exception.Message) 'WARN' }
}

function Stop-AllinProfileEdge {
    # この専用プロファイルで残っている Edge を閉じる（論点 5。表に載っている別のジョブの Edge は閉じない：違うポートのジョブは Enter で待っている）
    param([Parameter(Mandatory = $true)]$Settings)
    $prof = [IO.Path]::GetFullPath([string](Get-KoseiSubDir 'edge-profile')).TrimEnd('\')
    $live = @(Update-AllinProfileRegistry)
    $busyPorts = @($live | Where-Object { [int]$_.pid -ne $PID } | ForEach-Object { [int]$_.port })
    $procs = @(Get-CimInstance Win32_Process -Filter "name='msedge.exe'" -ErrorAction SilentlyContinue | Where-Object { [string]$_.CommandLine -and ([string]$_.CommandLine).ToLowerInvariant().Contains($prof.ToLowerInvariant()) })
    $mine = @($procs | Where-Object { $cl = [string]$_.CommandLine; -not (@($busyPorts | Where-Object { $cl -match ('--remote-debugging-port=' + $_ + '\b') }).Count) })
    foreach ($p in $mine) { try { Stop-Process -Id $p.ProcessId -Force -ErrorAction Stop } catch {} }
    Start-Sleep -Seconds 2
    Write-KoseiLog ('この専用プロファイルで残っていた Edge を閉じました（{0} 個のプロセス）' -f $mine.Count) 'WARN'
    return $mine.Count
}

function Start-AllinCopilotEdgeAndPage {
    # 正本の Start-KoseiCopilotEdge → Get-KoseiCopilotPage。DevTools が起きない・ページが取れないときは、
    # 残っている Edge を閉じて起こし直す（C1・C2。R5、edge_restart_retries 回）
    param([Parameter(Mandatory = $true)]$Settings)
    $limit = Get-AllinRecoveryLimit 'edge_restart_retries' -Min 0 -Max 5
    $a = 0
    while ($true) {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        try {
            Start-KoseiCopilotEdge -Settings $Settings
            $page = Get-KoseiCopilotPage -Settings $Settings
            if ($a -gt 0) { Add-AllinRecovery -Stage 'edge' -Cause 'edge_start' -Step 'R5_edge_restart' -Attempt $a -Limit $limit -Result 'ok' -Seconds $sw.Elapsed.TotalSeconds }
            return $page
        } catch {
            if ($a -ge $limit) {
                if ($limit -gt 0) { Add-AllinRecovery -Stage 'edge' -Cause 'edge_start' -Step 'R5_edge_restart' -Attempt $a -Limit $limit -Result 'exhausted' -Detail $_.Exception.Message }
                throw (New-AllinStop 'edge' $_.Exception.Message -Inner $_.Exception)
            }
            $a++
            Write-KoseiLog ('Edge を起こせない・ページが取れないため、残っている Edge を閉じて起こし直します（{0}/{1}）: {2}' -f $a, $limit, $_.Exception.Message) 'WARN'
            try { $null = Stop-AllinProfileEdge -Settings $Settings } catch { Write-KoseiLog ('残っている Edge を閉じられませんでした: ' + $_.Exception.Message) 'WARN' }
        }
    }
}

$script:AllinMidJob = $false   # 最初の往復の送信が済んだら真（ジョブの途中のサインイン切れは、待ちの上限を長くする。C5）

function Invoke-AllinGateWithRecovery {
    # 準備ゲート（C3・C4・C7）。通らなければ、CDP の切断なら Restore-KoseiCopilotPage、ほかは HardReset（Page.navigate）で入れ直して
    # もう一度ゲートを通す（R5、page_reset_retries 回）。サインインは二段構えの待ち（ジョブの途中は上限を長く）。
    # -Fresh は最初に新しいチャットへ移る。$Page.webSocketDebuggerUrl は復旧で替わることがある（呼び出し側は読み直す）
    param([Parameter(Mandatory = $true)]$Settings, [Parameter(Mandatory = $true)]$Page, [string]$Stage = '', [switch]$Fresh)
    $limit = Get-AllinRecoveryLimit 'page_reset_retries' -Min 0 -Max 5
    $a = 0; $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $err = $null; $gate = $null
        $ws = [string]$Page.webSocketDebuggerUrl
        try {
            if ($a -gt 0) { $null = Invoke-KoseiFreshChat -WsUrl $ws -Settings $Settings -HardReset }
            elseif ($Fresh) { $null = Invoke-KoseiFreshChat -WsUrl $ws -Settings $Settings }
            $gate = Wait-KoseiCopilotScreenReady -WsUrl $ws -Settings $Settings -TimeoutSeconds 60
        } catch { $err = $_ }
        if (-not $err) {
            $gate = Resolve-AllinScreenGate -Settings $Settings -WsUrl $ws -Page $Page -Gate $gate -MidJob:$script:AllinMidJob
            if ($gate.ok) {
                if ($a -gt 0) { Add-AllinRecovery -Stage $Stage -Cause $cause -Step $step -Attempt $a -Limit $limit -Result 'ok' -Seconds $sw.Elapsed.TotalSeconds }
                return $gate
            }
            if ($gate.signin_required) { Assert-AllinScreenGate -Gate $gate }   # サインインが上限まで済まない → signin（再開できる停止）
        }
        $isCdp = $err -and ((Get-KoseiCdpFailureKind -ErrorRecord $err) -eq 'cdp_transport')
        $cause = if ($isCdp) { 'cdp_transport' } elseif ($err) { 'gate_error' } else { 'gate_not_ready' }
        $step = if ($isCdp) { 'R5_cdp_restore' } else { 'R5_hard_reset' }
        if ($a -ge $limit) {
            if ($limit -gt 0) { Add-AllinRecovery -Stage $Stage -Cause $cause -Step $step -Attempt $a -Limit $limit -Result 'exhausted' -Seconds $sw.Elapsed.TotalSeconds }
            if ($err) { throw (New-AllinStop 'edge' $err.Exception.Message -Inner $err.Exception) }
            Assert-AllinScreenGate -Gate $gate
        }
        $a++
        Write-KoseiLog ('準備ゲートが通らないため、ページを入れ直します（{0}、{1}/{2}）: {3}' -f $step, $a, $limit, $(if ($err) { $err.Exception.Message } else { [string]$gate.message })) 'WARN'
        if ($isCdp) {
            try { $null = Restore-KoseiCopilotPage -Settings $Settings -Page $Page } catch { Write-KoseiLog ('CDP の復旧に失敗（次のやり直しへ）: ' + $_.Exception.Message) 'WARN' }
        }
    }
}

function Invoke-AllinAttachWithRecovery {
    # 添付（D1〜D3）。正本は時間切れで 1 回だけ全部付け直し、だめなら投げる。ここでは、
    #   - 非表示のままでは進まない（needs_user_visibility）→ 画面を前に出して 1 回付け直し、済んだら表示モードへ戻す（D2）
    #   - 時間切れ・アップロード失敗 → HardReset → 新しいチャット → 全部付け直す（R5、attach_retries 回）（D1・D3）
    # 送信先が変わった（D4）は origin として投げる（呼び出し側が準備ゲートへ回す）
    param([Parameter(Mandatory = $true)]$Settings, [Parameter(Mandatory = $true)]$Page, [Parameter(Mandatory = $true)][string[]]$Files, [string]$Stage = '')
    $limit = Get-AllinRecoveryLimit 'attach_retries' -Min 0 -Max 5
    $a = 0; $shown = $false; $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $ws = [string]$Page.webSocketDebuggerUrl
        try {
            $null = Invoke-KoseiCopilotAttachFiles -WsUrl $ws -Settings $Settings -Files $Files
            if ($shown) {
                try { Remove-Item -LiteralPath (Join-Path (Get-KoseiSubDir 'runtime') 'copilot-user-visible.flag') -Force -ErrorAction SilentlyContinue; $null = Set-KoseiEdgeWindowMinimized -Settings $Settings -Page $Page -Reason 'attach-visible-done' } catch {}
            }
            if ($a -gt 0) { Add-AllinRecovery -Stage $Stage -Cause $cause -Step $step -Attempt $a -Limit $limit -Result 'ok' -Seconds $sw.Elapsed.TotalSeconds }
            return
        } catch {
            if (Test-AllinOriginError $_) { throw (New-AllinStop 'origin' $_.Exception.Message -Inner $_.Exception -Data @{ At = 'attach' }) }
            $kind = ''; try { $kind = [string]$_.Exception.Data['KoseiFailureKind'] } catch {}
            $msg = $_.Exception.Message
            if ($kind -eq 'needs_user_visibility' -and -not $shown) {
                $shown = $true; $cause = 'attach_needs_visible'; $step = 'R5_show_window'
                Write-KoseiLog '添付が非表示のままでは進まないため、Copilot の画面を前に出して付け直します' 'WARN'
                try { $null = Show-KoseiCopilotEdgeWindow -Settings $Settings } catch { Write-KoseiLog ('画面を前に出せませんでした: ' + $_.Exception.Message) 'WARN' }
            } else {
                $cause = if ($msg -match '添付アップロード失敗') { 'attach_failed' } else { 'attach_timeout' }
                $step = 'R5_hard_reset'
            }
            if ($a -ge $limit) {
                Add-AllinRecovery -Stage $Stage -Cause $cause -Step $step -Attempt $a -Limit $limit -Result 'exhausted' -Seconds $sw.Elapsed.TotalSeconds -Detail $msg
                throw (New-AllinStop 'attach' $msg -Inner $_.Exception)
            }
            $a++
            Write-KoseiLog ('添付をやり直します（{0}、{1}/{2}）: {3}' -f $step, $a, $limit, $msg) 'WARN'
            if ($step -eq 'R5_hard_reset') {
                # 正本の注記：その窓の JS が壊れていて、チャットを替えるだけでは直らない。ページごと入れ直し、新しいチャットでゲートを通す
                try { $null = Invoke-KoseiFreshChat -WsUrl ([string]$Page.webSocketDebuggerUrl) -Settings $Settings -HardReset } catch { Write-KoseiLog ('HardReset に失敗（ゲートで入れ直します）: ' + $_.Exception.Message) 'WARN' }
                try { $script:KoseiAttachStalledWs.Remove([string]$Page.webSocketDebuggerUrl) } catch {}
                $null = Invoke-AllinGateWithRecovery -Settings $Settings -Page $Page -Stage $Stage -Fresh
            }
        }
    }
}

function Get-AllinSendProbe {
    # 送れたかどうかの観測（E7）：入力欄の本文（空白を除く）・利用者の発言の数・生成中か
    param([Parameter(Mandatory = $true)][string]$WsUrl, [Parameter(Mandatory = $true)]$Settings)
    $text = $null; try { $text = Get-AllinChatInputText -WsUrl $WsUrl -Settings $Settings } catch {}
    $users = -1
    try { $users = [int](Invoke-KoseiCdpReadEval -WebSocketUrl $WsUrl -Expression "(() => document.querySelectorAll('[data-content=""user-message""],[data-testid=""user-message""]').length)()" -TimeoutSeconds 10 -Label 'allin-user-count') } catch {}
    $gen = $false; try { $gen = [bool](Test-KoseiCopilotGenerating -WsUrl $WsUrl) } catch {}
    return [pscustomobject]@{ Compact = $(if ($null -eq $text) { $null } else { ConvertTo-AllinCompactText $text }); Users = $users; Generating = $gen }
}

function Resolve-AllinSendOutcome {
    # E7：送信のクリックの結果が分からないとき、送れたかを観測で決める（5 秒おきに 3 回）。
    #   sent     ：利用者の発言が増えた、入力欄が空になった、生成が始まった
    #   not_sent ：最後まで、入力欄が依頼文のまま・発言の数が同じ・生成していない
    #   unknown  ：どちらとも言えない（会話を捨てる。L3）
    param([Parameter(Mandatory = $true)][string]$WsUrl, [Parameter(Mandatory = $true)]$Settings, [Parameter(Mandatory = $true)][string]$Prompt, $Before, [scriptblock]$Probe = $null)
    if (-not $Probe) { $Probe = { Get-AllinSendProbe -WsUrl $WsUrl -Settings $Settings } }
    $checks = Get-AllinRecoveryLimit 'send_observe_checks' -Min 1 -Max 20
    $iv = Get-AllinRecoveryLimit 'send_observe_interval_sec' -Min 0 -Max 60
    $pc = ConvertTo-AllinCompactText $Prompt
    $p = $null
    for ($i = 1; $i -le $checks; $i++) {
        if ($iv -gt 0) { Start-Sleep -Seconds $iv }
        $p = & $Probe
        $more = ($null -ne $Before -and [int]$Before.Users -ge 0 -and [int]$p.Users -gt [int]$Before.Users)
        if ($more -or $p.Generating -or ($null -ne $p.Compact -and $p.Compact.Length -eq 0)) { return 'sent' }
    }
    if ($null -ne $p -and $p.Compact -ceq $pc -and -not $p.Generating -and ($null -eq $Before -or [int]$p.Users -eq [int]$Before.Users)) { return 'not_sent' }
    return 'unknown'
}

function Send-AllinPrompt {
    # 依頼文の入力と送信。
    #   入力：Invoke-AllinInsertPrompt（足りなければ続きから。R2）。食い違い・上限越えは、入力欄を空にして頭から入れ直す（R3、E2）
    #   送信：正本 Invoke-KoseiClickSend。ボタンが無効なら send_button_wait_sec まで待つ（R4、E6）。
    #         結果が分からなければ観測で決め（E7）、送れていなければ 1 回だけ押し直す。分からなければ send_unknown（会話を捨てる。L3）
    # 送信前に止まるときは send（Data.PreSend）として投げる。呼び出し側は新しいチャットから往復をやり直せる
    param([Parameter(Mandatory = $true)][string]$WsUrl, [Parameter(Mandatory = $true)]$Settings, [Parameter(Mandatory = $true)][string]$Prompt, [string]$Stage = '')
    try {
        $cs = 3000; try { $v = (Get-AllinConfig)['copilot']['insert_chunk_chars']; if ($v) { $cs = [Math]::Max(100, [int]$v) } } catch {}
        $retype = Get-AllinRecoveryLimit 'prompt_retype_retries' -Min 0 -Max 5
        $a = 0
        while ($true) {
            try {
                $null = Set-AllinEditorCaret -WsUrl $WsUrl -Settings $Settings
                $null = Invoke-AllinInsertPrompt -WsUrl $WsUrl -Settings $Settings -Prompt $Prompt -ChunkSize $cs
                if ($a -gt 0) { Add-AllinRecovery -Stage $Stage -Cause 'prompt_mismatch' -Step 'R3_clear_retype' -Attempt $a -Limit $retype -Result 'ok' }
                break
            } catch {
                if ((Get-AllinStopKind $_) -or (Test-AllinOriginError $_)) { throw }
                if ($a -ge $retype) {
                    if ($retype -gt 0) { Add-AllinRecovery -Stage $Stage -Cause 'prompt_mismatch' -Step 'R3_clear_retype' -Attempt $a -Limit $retype -Result 'exhausted' -Detail $_.Exception.Message }
                    throw
                }
                $a++
                Write-KoseiLog ('依頼文の入力をやり直します（入力欄を空にして頭から。{0}/{1}）: {2}' -f $a, $retype, $_.Exception.Message) 'WARN'
            }
        }
        $before = $null; try { $before = Get-AllinSendProbe -WsUrl $WsUrl -Settings $Settings } catch {}
        $btnWait = Get-AllinRecoveryLimit 'send_button_wait_sec' -Min 1 -Max 3600
        $deadline = (Get-Date).AddSeconds($btnWait)
        $last = ''; $reclicked = $false; $waitedBtn = $false
        while ($true) {
            try {
                $null = Invoke-KoseiClickSend -WsUrl $WsUrl -Settings $Settings
                if ($waitedBtn) { Add-AllinRecovery -Stage $Stage -Cause 'send_not_ready' -Step 'R4_wait' -Attempt 1 -Limit 1 -Result 'ok' }
                return
            } catch {
                if ($_.Exception.Data['KoseiFailureKind'] -eq 'send_not_ready') {
                    $last = $_.Exception.Message; $waitedBtn = $true
                    if ((Get-Date) -ge $deadline) {
                        Add-AllinRecovery -Stage $Stage -Cause 'send_not_ready' -Step 'R4_wait' -Attempt 1 -Limit 1 -Result 'exhausted' -Seconds $btnWait
                        throw ("送信ボタンを {0} 秒のうちにクリックできませんでした: {1}" -f $btnWait, $last)
                    }
                    Start-Sleep -Milliseconds 1000
                    continue
                }
                if ((Get-AllinStopKind $_) -or (Test-AllinOriginError $_)) { throw }
                # E7：押したかどうか分からない。観測で決める
                $clickErr = $_.Exception.Message
                $o = Resolve-AllinSendOutcome -WsUrl $WsUrl -Settings $Settings -Prompt $Prompt -Before $before
                Add-AllinClassify 'send_outcome' ([ordered]@{ stage = $Stage; result = $o; reclicked = $reclicked })
                if ($o -eq 'sent') { Add-AllinRecovery -Stage $Stage -Cause 'send_unconfirmed' -Step 'observe' -Attempt 1 -Limit 1 -Result 'ok' -Detail 'observed_sent'; return }
                if ($o -eq 'not_sent' -and -not $reclicked) {
                    $reclicked = $true
                    Add-AllinRecovery -Stage $Stage -Cause 'send_unconfirmed' -Step 'observe_reclick' -Attempt 1 -Limit 1 -Result 'retry' -Detail 'observed_not_sent'
                    continue
                }
                throw (New-AllinStop 'send_unknown' ("送れたかどうか分からない（観測 {0}）: {1}" -f $o, $clickErr) -Data @{ Stage = $Stage })
            }
        }
    } catch {
        if (Get-AllinStopKind $_) { throw }
        # 送信先（origin）が設定と違う（E5）：送信の失敗ではなく、画面が替わった。呼び出し側が準備ゲートへ回す（送信前の確認なので未送信）
        if (Test-AllinOriginError $_) { throw (New-AllinStop 'origin' $_.Exception.Message -Inner $_.Exception -Data @{ At = 'send' }) }
        throw (New-AllinStop 'send' $_.Exception.Message -Inner $_.Exception -Data @{ Stage = $Stage; PreSend = $true })
    }
}

# ---------------------------------------------------------------- 応答待ち

function Wait-AllinReply {
    # 返事を待つ。終わり：最新の返事に ALLIN-<段>-DONE/FAIL の印があり、生成の停止を2回続けて確かめた。
    # 印が無いまま生成が止まり、本文が StallSec 伸びなければ「続けて」を送る（上限 ContinueLimit）。
    # -AnyReply は印を求めず、新しい返事が出て生成が止まり、2回続けて同じなら終わり（リンクの付け直しの依頼用）。
    # 送信後の回復（失敗時方針 まとまり 3）：
    #   F1 読み取りが続けて read_fail_limit 回失敗したら CDP の復旧（R5）。同じページに戻れたら送り直さずに待ちを続け、
    #      ページが替わったら page_changed（往復のやり直し R7 へ。捨てた会話は見に行かない。L3）
    #   F4 生成中のまま本文が段の固着の時間（stuck_sec_<段>）動かなければ、停止ボタンを押して「続けて」（続けての回数に数える）
    #   F6・F7・F8 印の JSON が壊れている、印らしい文字があるのに拾えない、宣言の形が崩れている → 最後の 1 行の貼り直しを 1 回頼む（R6）
    param(
        [Parameter(Mandatory = $true)][string]$WsUrl,
        [Parameter(Mandatory = $true)]$Settings,
        [Parameter(Mandatory = $true)][string]$Stage,
        [int]$BaselineCount = 0,
        [int]$ContinueLimit = 10,
        [int]$TimeoutSec = 1800,
        [int]$StallSec = 0,
        [string]$EvidenceDir = '',
        [switch]$AnyReply,
        $Page = $null
    )
    if ($StallSec -le 0) { $StallSec = [int]$Settings.response_stall_seconds }
    $poll = [Math]::Max(500, [int]$Settings.poll_interval_ms)
    $t0 = Get-Date
    $continues = 0; $busyCount = 0
    $lastSig = ''; $sigSince = Get-Date
    $stopped = 0
    $saved = @{}
    $readFails = 0; $readFailLimit = Get-AllinRecoveryLimit 'read_fail_limit' -Min 1 -Max 1000; $restores = 0; $restoreLimit = Get-AllinRecoveryLimit 'page_reset_retries' -Min 0 -Max 5
    $stuckSec = Get-AllinRecoveryLimit ('stuck_sec_' + $Stage.ToUpperInvariant()) -Min 30 -Max 86400
    $repasted = $false
    $stage1 = $Stage.ToUpperInvariant()
    while ($true) {
        Start-Sleep -Milliseconds $poll
        $now = Get-Date
        if (($now - $t0).TotalSeconds -ge $TimeoutSec) { throw (New-AllinStop 'reply_timeout' "stage $Stage exceeded ${TimeoutSec}s" -Data @{ Stage = $Stage }) }
        $info = $null; $latest = $null
        try {
            $info = Get-AllinReplyInfo -WsUrl $WsUrl
            $latest = Get-KoseiLatestResponseText -WsUrl $WsUrl
            $readFails = 0
        } catch {
            $readFails++
            Write-KoseiLog ("返事の読み取りに失敗（次の周期で読み直す {0}/{1}）: {2}" -f $readFails, $readFailLimit, $_.Exception.Message) 'WARN'
            if ($readFails -ge $readFailLimit) {
                if ($null -eq $Page -or $restores -ge $restoreLimit) {
                    Add-AllinRecovery -Stage $Stage -Cause 'reply_read_failed' -Step 'R5_cdp_restore' -Attempt $restores -Limit $restoreLimit -Result 'exhausted'
                    throw (New-AllinStop 'page_changed' ('返事を読めない状態が続きました: ' + $_.Exception.Message) -Data @{ Stage = $Stage })
                }
                $restores++; $readFails = 0
                $rr = $null
                try { $rr = Restore-KoseiCopilotPage -Settings $Settings -Page $Page } catch { Write-KoseiLog ('CDP の復旧に失敗: ' + $_.Exception.Message) 'WARN' }
                if ($null -eq $rr -or $rr.replaced) {
                    # ページが替わった：前の会話は見に行かない（L3）。往復のやり直しへ
                    Add-AllinRecovery -Stage $Stage -Cause 'reply_read_failed' -Step 'R5_cdp_restore' -Attempt $restores -Limit $restoreLimit -Result 'page_changed'
                    throw (New-AllinStop 'page_changed' '返事の待ちの途中でページが替わりました' -Data @{ Stage = $Stage })
                }
                $WsUrl = [string]$Page.webSocketDebuggerUrl
                Add-AllinRecovery -Stage $Stage -Cause 'reply_read_failed' -Step 'R5_cdp_restore' -Attempt $restores -Limit $restoreLimit -Result 'ok' -Detail 'same_target'
            }
            continue
        }
        $gen = $false; try { $gen = Test-KoseiCopilotGenerating -WsUrl $WsUrl } catch { $gen = $true }
        $text = [string]$latest.text
        $isNew = ([int]$info.count -gt $BaselineCount)
        if ($EvidenceDir -and $isNew -and (-not $saved.ContainsKey([int]$info.count) -or $saved[[int]$info.count] -ne $text)) {
            $saved[[int]$info.count] = $text
            [IO.File]::WriteAllText((Join-Path $EvidenceDir ('reply_{0}_{1:D2}.txt' -f $Stage, [int]$info.count)), $text, $script:AllinUtf8)
        }
        $sig = '{0}|{1}|{2}' -f [int]$info.count, $text.Length, $text.GetHashCode()
        if ($sig -ne $lastSig) { $lastSig = $sig; $sigSince = $now; $stopped = 0 }
        $quiet = ($now - $sigSince).TotalSeconds
        $marker = $null
        if ($isNew -and -not $AnyReply) { $marker = Find-AllinMarker -Texts (@($text) + @($info.codes)) -Stage $Stage }
        if ($gen) { $stopped = 0 } else { $stopped++ }
        if ($AnyReply) {
            if ($isNew -and $stopped -ge 2) {
                Write-KoseiLog ("返事を受けました stage=$Stage replies=$([int]$info.count)") 'INFO'
                return [pscustomobject]@{ Marker = $null; Count = [int]$info.count; Continues = 0; Seconds = [Math]::Round(($now - $t0).TotalSeconds, 1); Text = $text }
            }
        } elseif ($marker -and $stopped -ge 2) {
            # 印を先に見る（F2）。返事の地の文に「上限に達し」などがあっても、印があれば済んだ作業として受ける
            Write-KoseiLog ("印を受けました {0}" -f $marker.Line) 'INFO'
            if ($info.limit -or $info.busy) { Add-AllinClassify 'limit_text' ([ordered]@{ stage = $Stage; result = 'ignored_marker_present'; limit = [string]$info.limit; busy = [string]$info.busy; in = [string]$(if ($info.limit) { $info.limitIn } else { $info.busyIn }) }) }
            # 印の JSON が壊れている（F6）・宣言の形が崩れている（F8）→ 貼り直しを 1 回頼む。2 回目は role_failed（往復のやり直しへ）
            $bad = ''
            if ($marker.ParseError) { $bad = 'marker_json' }
            elseif ($marker.Kind -eq 'DONE') { try { $null = Get-AllinDeclaredOutputs -Marker $marker } catch { $bad = 'declared_outputs' } }
            if (-not $bad) { return [pscustomobject]@{ Marker = $marker; Count = [int]$info.count; Continues = $continues; Seconds = [Math]::Round(($now - $t0).TotalSeconds, 1); Text = $text } }
            if ($repasted) { throw (New-AllinStop 'role_failed' ("marker broken after repaste: " + $bad + ' ' + $marker.Line) -Data @{ Stage = $Stage; Reason = $bad }) }
            $repasted = $true
            Add-AllinRecovery -Stage $Stage -Cause $bad -Step 'R6_repaste' -Attempt 1 -Limit 1 -Result 'retry' -Detail $marker.Line
            Send-AllinPrompt -WsUrl $WsUrl -Settings $Settings -Prompt (Get-AllinRepasteText $Stage) -Stage $Stage
            $BaselineCount = [int]$info.count; $sigSince = Get-Date; $lastSig = ''; $stopped = 0
            continue
        }
        # 上限・混雑の文言は、生成が止まっていて印が無いときだけ見る（F2）
        if (-not $gen -and -not $marker -and $stopped -ge 2 -and ($info.limit -or $info.busy)) {
            if ($info.limit) {
                Add-AllinClassify 'limit_text' ([ordered]@{ stage = $Stage; result = 'usage_limit'; limit = [string]$info.limit; in = [string]$info.limitIn })
                throw (New-AllinStop 'usage_limit' ("limit=" + [string]$info.limit + " in=" + [string]$info.limitIn))
            }
            $busyLimit = Get-AllinRecoveryLimit 'busy_retries' -Min 0 -Max 20
            $busyWait = Get-AllinRecoveryLimit 'busy_wait_sec' -Min 1 -Max 3600
            if ($busyCount -ge $busyLimit) {
                Add-AllinRecovery -Stage $Stage -Cause 'busy' -Step 'R4_wait' -Attempt $busyCount -Limit $busyLimit -Result 'exhausted' -Detail ([string]$info.busy)
                throw (New-AllinStop 'busy' ("busy=" + [string]$info.busy + " after $busyCount waits"))
            }
            $busyCount++
            $bw = [Diagnostics.Stopwatch]::StartNew()
            Write-KoseiLog ("混雑の文言「{0}」を見たため {1} 秒待ってから「続けて」を送ります（{2}/{3}）" -f [string]$info.busy, $busyWait, $busyCount, $busyLimit) 'WARN'
            Start-Sleep -Seconds $busyWait
            Send-AllinPrompt -WsUrl $WsUrl -Settings $Settings -Prompt $script:AllinContinueText -Stage $Stage
            Add-AllinRecovery -Stage $Stage -Cause 'busy' -Step 'R4_wait' -Attempt $busyCount -Limit $busyLimit -Result 'ok' -Seconds $bw.Elapsed.TotalSeconds
            $t0 = $t0.AddSeconds($busyWait)
            $sigSince = Get-Date; $lastSig = ''; $stopped = 0
            continue
        }
        # F7：印らしい文字（ALLIN-<段>-DONE / FAIL）があるのに拾えない → 貼り方の崩れ。「続けて」でなく貼り直しを頼む
        if (-not $AnyReply -and $isNew -and -not $gen -and -not $marker -and $stopped -ge 2 -and $quiet -ge [Math]::Min(10, $StallSec) -and
            (([string]$text + "`n" + (@($info.codes) -join "`n")) -match ('ALLIN[-_‐－]?' + $stage1 + '[-_‐－]?(DONE|FAIL)'))) {
            if ($repasted) { throw (New-AllinStop 'role_failed' 'marker unreadable after repaste' -Data @{ Stage = $Stage; Reason = 'marker_unreadable' }) }
            $repasted = $true
            Add-AllinClassify 'marker' ([ordered]@{ stage = $Stage; result = 'unreadable' })
            Add-AllinRecovery -Stage $Stage -Cause 'marker_unreadable' -Step 'R6_repaste' -Attempt 1 -Limit 1 -Result 'retry'
            Send-AllinPrompt -WsUrl $WsUrl -Settings $Settings -Prompt (Get-AllinRepasteText $Stage) -Stage $Stage
            $BaselineCount = [int]$info.count; $sigSince = Get-Date; $lastSig = ''; $stopped = 0
            continue
        }
        # F4：生成中のまま本文が動かない → 停止ボタン → 「続けて」
        if ($gen -and -not $AnyReply -and $quiet -ge $stuckSec) {
            if ($continues -ge $ContinueLimit) { throw (New-AllinStop 'continue_limit' "stuck generating after $ContinueLimit continues" -Data @{ Stage = $Stage }) }
            $continues++
            Write-KoseiLog ("生成中のまま {0:N0} 秒動かないため、停止して「続けて」を送ります #{1} stage={2}" -f $quiet, $continues, $Stage) 'WARN'
            try { $null = Invoke-KoseiClickStop -WsUrl $WsUrl } catch { Write-KoseiLog ('停止ボタンを押せませんでした: ' + $_.Exception.Message) 'WARN' }
            Start-Sleep -Seconds 2
            Send-AllinPrompt -WsUrl $WsUrl -Settings $Settings -Prompt $script:AllinContinueText -Stage $Stage
            Add-AllinRecovery -Stage $Stage -Cause 'stuck_generating' -Step 'stop_and_continue' -Attempt $continues -Limit $ContinueLimit -Result 'ok' -Seconds $quiet
            $sigSince = Get-Date; $lastSig = ''
            continue
        }
        if (-not $gen -and -not $marker -and $quiet -ge $StallSec) {
            if ($AnyReply) { throw (New-AllinStop 'reply_timeout' "no reply to the follow-up within ${StallSec}s" -Data @{ Stage = $Stage }) }
            if ($continues -ge $ContinueLimit) { throw (New-AllinStop 'continue_limit' "no end marker after $ContinueLimit continues" -Data @{ Stage = $Stage }) }
            $continues++
            Write-KoseiLog ("印が無いまま止まったため「続けて」を送ります #$continues stage=$Stage replies=$([int]$info.count)") 'WARN'
            Send-AllinPrompt -WsUrl $WsUrl -Settings $Settings -Prompt $script:AllinContinueText -Stage $Stage
            $sigSince = Get-Date; $lastSig = ''
        }
    }
}

function Get-AllinRepasteText([string]$Stage) {
    return ('最後の 1 行（ALLIN-{0}-DONE か ALLIN-{0}-FAIL で始まる行）を、1 字も変えずに、もう一度コードブロックに入れて貼ってください。作業はやり直さず、ファイルも作り直しません。コードブロックの後ろには何も書きません。' -f $Stage.ToUpperInvariant())
}

# ---------------------------------------------------------------- 回収（ダウンロードとハッシュ照合）

function Get-AllinFileSha256 {
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

function Get-AllinOutputCandidates {
    # BaselineCount 番目より後の返事の中のリンク候補を、新しい返事から順に集め、ページ側に控える（押すときに番号で引く）
    param([Parameter(Mandatory = $true)][string]$WsUrl, [int]$BaselineCount = 0)
    $js = @'
(() => {
  const sels = ['[data-testid="markdown-reply"]','[data-content="ai-message"]','[class*="ai-message" i]','[role="article"][data-author="assistant"], [role="article"][aria-label*="Copilot" i]','[data-message-author-role="assistant"]'];
  let nodes = [];
  for (const s of sels) { const l = Array.from(document.querySelectorAll(s)); if (l.length) { nodes = l; break; } }
  nodes = nodes.filter(n => !nodes.some(o => o !== n && o.contains(n)));
  const filled = nodes.filter(n => ((n.innerText || '').trim() || (n.textContent || '').trim()));
  // 返事の要素の外側（同じ返事の枠）にリンクが付くことがあるので、返事の要素から上へ2段まで広げて探す
  const scope = filled.slice(__FROM__).reverse();
  const hits = [];
  for (const r of scope) {
    const roots = [r]; if (r.parentElement) { roots.push(r.parentElement); if (r.parentElement.parentElement) roots.push(r.parentElement.parentElement); }
    for (const root of roots) for (const el of root.querySelectorAll('a[download], a[href^="blob:"], a[href*="sandbox"], button[data-testid*="download"]')) {
      const href = el.getAttribute('href') || '';
      const artifact = el.hasAttribute('download') || /^(blob:|sandbox:)/i.test(href) || /sandbox/i.test(href) || el.matches('button[data-testid*="download"]');
      if (artifact && !hits.includes(el)) hits.push(el);
    }
  }
  window.__allinHits = hits;
  return JSON.stringify(hits.map(el => ({ tag: el.tagName, label: ((el.innerText || el.textContent || el.getAttribute('aria-label') || '') + '').trim().slice(0, 80), href: (el.getAttribute('href') || '').slice(0, 120), download: el.getAttribute('download') })));
})()
'@
    $raw = Invoke-KoseiCdpReadEval -WebSocketUrl $WsUrl -Expression ($js.Replace('__FROM__', [string]([int]$BaselineCount))) -TimeoutSeconds 20 -Label 'allin-candidates'
    # PS 5.1 の ConvertFrom-Json は配列を1個の物として流すので、平坦にしてから返す（正本の規約2）
    $parsed = ConvertFrom-Json -InputObject $raw
    $list = @()
    foreach ($c in @($parsed)) { if ($c -is [System.Array]) { foreach ($x in $c) { $list += $x } } elseif ($null -ne $c) { $list += $c } }
    return , $list
}

function Invoke-AllinClickCandidate {
    # 控えた候補 i を押す。見えていれば中心をマウスで押し、見えなければ el.click()（vpack _CpClick と同じ）
    param([Parameter(Mandatory = $true)][string]$WsUrl, [Parameter(Mandatory = $true)][int]$Index)
    $js = "(() => { const el = (window.__allinHits || [])[$Index]; if (!el) return JSON.stringify({ ok: false }); el.scrollIntoView({ block: 'center' }); const r = el.getBoundingClientRect(); if (r.width > 0 && r.height > 0 && el.ownerDocument === document) return JSON.stringify({ ok: true, x: r.left + r.width / 2, y: r.top + r.height / 2 }); el.click(); return JSON.stringify({ ok: true, x: null }); })()"
    $pt = (Invoke-KoseiCdpEval -WebSocketUrl $WsUrl -Expression $js -TimeoutSeconds 15) | ConvertFrom-Json
    if (-not $pt.ok) { return $false }
    if ($null -ne $pt.x) {
        foreach ($t in 'mouseMoved', 'mousePressed', 'mouseReleased') {
            $p = @{ type = $t; x = [double]$pt.x; y = [double]$pt.y; button = 'left'; clickCount = 1 }
            if ($t -eq 'mouseMoved') { $p.button = 'none'; $p.clickCount = 0 }
            $null = Invoke-KoseiCdpMethod -WebSocketUrl $WsUrl -Method 'Input.dispatchMouseEvent' -Params $p -TimeoutSeconds 15
        }
    }
    return $true
}

function Receive-AllinDownload {
    # ブラウザ側の接続で受けを設定し（allowAndName。接続が生きている間だけ効く）、Action（候補を押す）を行い、
    # 1本のダウンロードの完了を待つ。返すのは {Path, Bytes, Sha256, Suggested}。始まらない・止まったら $null。
    param(
        [Parameter(Mandatory = $true)]$Settings,
        [Parameter(Mandatory = $true)][string]$Dir,
        [Parameter(Mandatory = $true)][scriptblock]$Action,
        [int]$BeginTimeoutSec = 30,
        [int]$StallSec = 120,
        [int]$TimeoutSec = 600
    )
    $Dir = [IO.Path]::GetFullPath($Dir)
    [IO.Directory]::CreateDirectory($Dir) | Out-Null
    $port = [int]$Settings.cdp_port
    $version = Invoke-RestMethod -UseBasicParsing -Uri "http://127.0.0.1:$port/json/version" -TimeoutSec 5
    $ws = Connect-KoseiWebSocket -WebSocketUrl ([string]$version.webSocketDebuggerUrl)
    try {
        $r = Invoke-KoseiCdpOnSocket -WebSocket $ws -Method 'Browser.setDownloadBehavior' -Params @{ behavior = 'allowAndName'; downloadPath = $Dir; eventsEnabled = $true } -TimeoutSeconds 15
        if ($r.error) { throw ('Browser.setDownloadBehavior: ' + ($r.error | ConvertTo-Json -Compress)) }
        if (-not (& $Action)) { return $null }
        $t0 = Get-Date
        $info = $null
        while ($true) {
            $elapsed = ((Get-Date) - $t0).TotalSeconds
            if ($elapsed -ge $TimeoutSec) { Write-KoseiLog "ダウンロードの時間切れ ${TimeoutSec}s" 'WARN'; return $null }
            $wait = if ($null -eq $info) { $BeginTimeoutSec - $elapsed } else { $StallSec }
            if ($wait -le 0) { Write-KoseiLog "ダウンロードが始まりません ${BeginTimeoutSec}s" 'WARN'; return $null }
            # 時間切れの受信はソケットを Aborted にするので、時間切れ＝この候補は失敗として抜ける
            $msg = Receive-KoseiWsMessage -WebSocket $ws -TimeoutSeconds ([int][Math]::Ceiling($wait))
            if ($null -eq $msg) { Write-KoseiLog ("ダウンロードの待ちが時間切れ（" + $(if ($info) { '進みが止まった' } else { '始まらない' }) + "）") 'WARN'; return $null }
            $m = $null; try { $m = $msg | ConvertFrom-Json } catch { continue }
            if (-not $m.PSObject.Properties['method']) { continue }
            $p = $m.params
            if ($m.method -eq 'Browser.downloadWillBegin') {
                if ($null -eq $info) { $info = [pscustomobject]@{ guid = [string]$p.guid; suggested = [string]$p.suggestedFilename; url = [string]$p.url } }
            } elseif ($m.method -eq 'Browser.downloadProgress' -and $info -and [string]$p.guid -eq $info.guid) {
                if ($p.state -eq 'completed') {
                    $path = Join-Path $Dir $info.guid
                    for ($i = 0; $i -lt 50 -and -not (Test-Path -LiteralPath $path); $i++) { Start-Sleep -Milliseconds 100 }
                    $len = (Get-Item -LiteralPath $path).Length
                    return [pscustomobject]@{ Path = $path; Bytes = [long]$len; Sha256 = (Get-AllinFileSha256 $path); Suggested = $info.suggested; Url = $info.url }
                }
                if ($p.state -eq 'canceled') { Write-KoseiLog ("ダウンロードが取り消されました " + $info.suggested) 'WARN'; return $null }
            }
        }
    } finally {
        try { $null = Send-KoseiCdpRequest -WebSocket $ws -Method 'Browser.setDownloadBehavior' -Params @{ behavior = 'default'; eventsEnabled = $false } } catch {}
        try { $ws.Dispose() } catch {}
    }
}

function Save-AllinOutputs {
    # 印で宣言された出力を、返事の中のリンク候補を順に押して受け、大きさと SHA-256 が合う物だけを宣言名で DestDir に置く。
    # 表示名では選ばない（実サイトでは表示名が宣言名と違う。vpack REPORT_SEND_DIAG.md）。
    # 返すのは {Collected=[{Name,Path,Bytes,Sha256}], Missing=[名前], Reason='output_missing'|'hash_mismatch'|''}
    param(
        [Parameter(Mandatory = $true)][string]$WsUrl,
        [Parameter(Mandatory = $true)]$Settings,
        [Parameter(Mandatory = $true)]$Declared,
        [Parameter(Mandatory = $true)][string]$DestDir,
        [int]$BaselineCount = 0,
        [int]$TimeoutSec = 600
    )
    [IO.Directory]::CreateDirectory($DestDir) | Out-Null
    $want = @{}
    foreach ($d in @($Declared)) { $want[$d.Name] = $d }
    $collected = @()
    $sawDownload = $false
    $stage = Join-Path $DestDir ('_dl_' + [guid]::NewGuid().ToString('N'))
    $failedCands = 0
    try {
      for ($pass = 1; $pass -le 2 -and $want.Count -gt 0; $pass++) {
        if ($pass -eq 2) {
            if ($failedCands -eq 0) { break }
            Write-KoseiLog ('候補の {0} 件で失敗したため、候補を 1 回だけ数え直します' -f $failedCands) 'WARN'
            Add-AllinRecovery -Cause 'candidate_failed' -Step 'G2_recount' -Attempt 1 -Limit 1 -Result 'retry'
        }
        $failedCands = 0
        $cands = Get-AllinOutputCandidates -WsUrl $WsUrl -BaselineCount $BaselineCount   # 配列で返る（@() で包むと入れ子になる）
        Write-KoseiLog ("回収の候補 {0} 件: {1}" -f $cands.Count, (($cands | ForEach-Object { '[' + $_.label + ' ' + $_.href + ']' }) -join ' ')) 'INFO'
        for ($i = 0; $i -lt $cands.Count -and $want.Count -gt 0; $i++) {
            $idx = $i
            $dl = $null
            try { $dl = Receive-AllinDownload -Settings $Settings -Dir $stage -Action { Invoke-AllinClickCandidate -WsUrl $WsUrl -Index $idx } -TimeoutSec $TimeoutSec }
            catch { $failedCands++; Write-KoseiLog ("候補 {0}/{1} の受け取りに失敗（次の候補へ）: {2}" -f ($i + 1), $cands.Count, $_.Exception.Message) 'WARN'; continue }
            if ($null -eq $dl) { Write-KoseiLog ("候補 {0}/{1} はダウンロードになりませんでした" -f ($i + 1), $cands.Count) 'WARN'; continue }
            $sawDownload = $true
            Write-KoseiLog ("候補 {0}/{1}: {2} bytes sha256 {3}（表示名 {4}）" -f ($i + 1), $cands.Count, $dl.Bytes, $dl.Sha256, $dl.Suggested) 'INFO'
            $hit = $null
            foreach ($k in @($want.Keys)) { if ($want[$k].Bytes -eq $dl.Bytes -and $want[$k].Sha256 -eq $dl.Sha256) { $hit = $want[$k]; break } }
            if (-not $hit) { Remove-Item -LiteralPath $dl.Path -Force -ErrorAction SilentlyContinue; continue }
            $dest = Join-Path $DestDir $hit.Name
            if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Force }
            [IO.File]::Move($dl.Path, $dest)
            $collected += [pscustomobject]@{ Name = $hit.Name; Path = $dest; Bytes = $dl.Bytes; Sha256 = $dl.Sha256 }
            Write-KoseiLog ("回収 {0}（{1} bytes, sha256 {2}）" -f $hit.Name, $dl.Bytes, $dl.Sha256) 'INFO'
            $want.Remove($hit.Name)
        }
      }
    } finally {
        if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue }
    }
    $reason = ''
    if ($want.Count -gt 0) { $reason = if ($sawDownload) { 'hash_mismatch' } else { 'output_missing' } }
    return [pscustomobject]@{ Collected = $collected; Missing = @($want.Keys); Reason = $reason; Candidates = $cands.Count }
}

# ---------------------------------------------------------------- 1往復

function Invoke-AllinTurn {
    # 1往復：（新しい会話なら）新しいチャット→添付→依頼文→送信→印まで待つ→宣言の出力を回収して照合。
    # 同じ会話の次の往復は -Page に前の往復の Page を渡し、-Reuse を付ける（添付は渡せない）。
    # 失敗は New-AllinStop の例外（種別は §7.3 の表）。成功は {Marker, Outputs, Page, Seconds, Continues}。
    param(
        [Parameter(Mandatory = $true)]$Settings,
        [Parameter(Mandatory = $true)][ValidateSet('T', 'A', 'S', 'X', 'Z')][string]$Stage,
        [Parameter(Mandatory = $true)][string]$Prompt,
        [string[]]$Attachments = @(),
        [Parameter(Mandatory = $true)][string]$JobDir,
        $Page = $null,
        [switch]$Reuse,
        [switch]$NoCollect,
        [int]$ContinueLimit = 10,
        [int]$TimeoutSec = 1800,
        [string]$PromptRecord = '',  # 控えの prompt_<段>.txt に書く文（用途メモの本文を残さないため。空なら Prompt）
        [string]$RedeclareText = ''  # 付け直しでも回収できないときの、作り直さない再宣言の依頼（G1。空なら再宣言しない）
    )
    if ($Reuse -and @($Attachments).Count -gt 0) { throw 'Reuse では添付を渡せません。' }
    [IO.Directory]::CreateDirectory($JobDir) | Out-Null
    $t0 = Get-Date
    if ($null -eq $Page) { $Page = Open-AllinCopilotPage -Settings $Settings }
    $wsUrl = [string]$Page.webSocketDebuggerUrl
    # 送信までの区切り（送信前の回復。まとまり 2）：
    #   準備ゲート（ページの入れ直し。C3・C4・C7）→ 添付（付け直し。D1〜D3）→ 返事の数（R1。E9）→ 入力と送信（R3・R4・E7）。
    #   送信先（origin）が変わったら（E5・D4）準備ゲート（サインインの待ちを含む）へ回し、新しいチャットからやり直す。
    #   入力・送信ボタンで送信前に止まったら（Data.PreSend）、ページを入れ直して往復を 1 回だけやり直す。どれも未送信なので L3 に触れない
    $originTry = 0; $presendTry = 0; $hard = $false
    $originLimit = Get-AllinRecoveryLimit 'origin_retries' -Min 0 -Max 10
    $presendLimit = Get-AllinRecoveryLimit 'presend_turn_retries' -Min 0 -Max 5
    while ($true) {
        try {
            if (-not $Reuse) {
                if ($hard) { try { $null = Invoke-KoseiFreshChat -WsUrl ([string]$Page.webSocketDebuggerUrl) -Settings $Settings -HardReset } catch { Write-KoseiLog ('HardReset に失敗（ゲートで入れ直します）: ' + $_.Exception.Message) 'WARN' }; $hard = $false }
                $null = Invoke-AllinGateWithRecovery -Settings $Settings -Page $Page -Stage $Stage -Fresh
                if (@($Attachments).Count -gt 0) {
                    $sw = [Diagnostics.Stopwatch]::StartNew()
                    Invoke-AllinAttachWithRecovery -Settings $Settings -Page $Page -Files $Attachments -Stage $Stage
                    $mb = 0.0; foreach ($f in $Attachments) { $mb += (Get-Item -LiteralPath $f).Length / 1MB }
                    Write-KoseiLog ("添付 {0} 本 {1:N1} MB を {2:N1} 秒で渡しました" -f @($Attachments).Count, $mb, $sw.Elapsed.TotalSeconds) 'INFO'
                }
            }
            $wsUrl = [string]$Page.webSocketDebuggerUrl
            $baseline = [int](Invoke-AllinR1 -Stage $Stage -Cause 'read_reply_count' -LimitKey 'read_retries' -StopKind 'edge' -Action { (Get-AllinReplyInfo -WsUrl $wsUrl).count })
            [IO.File]::WriteAllText((Join-Path $JobDir ("prompt_{0}.txt" -f $Stage)), $(if ($PromptRecord) { $PromptRecord } else { $Prompt }), $script:AllinUtf8)
            Send-AllinPrompt -WsUrl $wsUrl -Settings $Settings -Prompt $Prompt -Stage $Stage
            $script:AllinMidJob = $true
            break
        } catch {
            $kind = Get-AllinStopKind $_
            $preSend = $false; try { $preSend = [bool]$_.Exception.Data['AllinData'].PreSend } catch {}
            if ($kind -eq 'send' -and $preSend -and -not $Reuse) {
                if ($presendTry -ge $presendLimit) {
                    if ($presendLimit -gt 0) { Add-AllinRecovery -Stage $Stage -Cause 'presend_failed' -Step 'R5_hard_reset_turn' -Attempt $presendTry -Limit $presendLimit -Result 'exhausted' -Detail $_.Exception.Message }
                    throw
                }
                $presendTry++; $hard = $true
                Add-AllinRecovery -Stage $Stage -Cause 'presend_failed' -Step 'R5_hard_reset_turn' -Attempt $presendTry -Limit $presendLimit -Result 'retry' -Detail $_.Exception.Message
                continue
            }
            if ($kind -ne 'origin' -or $Reuse) { throw }
            $originTry++
            $at = ''; try { $at = [string]$_.Exception.Data['AllinData'].At } catch {}
            $actual = ''; $m = [regex]::Match($_.Exception.Message, 'actual=([^）)]+)'); if ($m.Success) { $actual = $m.Groups[1].Value }
            Add-AllinClassify 'origin_changed' ([ordered]@{ stage = $Stage; at = $(if ($at) { $at } else { 'send' }); actual = $actual })
            if ($originTry -gt $originLimit) {
                Add-AllinRecovery -Stage $Stage -Cause 'origin_changed' -Step 'gate_retry' -Attempt ($originTry - 1) -Limit $originLimit -Result 'exhausted'
                throw (New-AllinStop 'edge' ("送信先が設定と違う画面から戻りませんでした: " + $_.Exception.Message) -Inner $_.Exception)
            }
            $rw = [Diagnostics.Stopwatch]::StartNew()
            $null = Invoke-AllinGateWithRecovery -Settings $Settings -Page $Page -Stage $Stage   # サインインが上限まで済まなければ signin で止まる
            Add-AllinRecovery -Stage $Stage -Cause 'origin_changed' -Step 'gate_retry' -Attempt $originTry -Limit $originLimit -Result 'ok' -Seconds $rw.Elapsed.TotalSeconds
        }
    }
    Write-KoseiLog ("送信しました stage=$Stage chars=$($Prompt.Length) baselineReplies=$baseline") 'INFO'
    $wait = Wait-AllinReply -WsUrl $wsUrl -Settings $Settings -Stage $Stage -BaselineCount $baseline -ContinueLimit $ContinueLimit -TimeoutSec $TimeoutSec -EvidenceDir $JobDir -Page $Page
    $wsUrl = [string]$Page.webSocketDebuggerUrl
    $marker = $wait.Marker
    if ($marker.Kind -eq 'FAIL') {
        $reason = ''; try { $reason = [string]$marker.Data.reason } catch {}
        throw (New-AllinStop 'role_failed' $marker.Line -Data @{ Stage = $Stage; Reason = $reason; Marker = $marker })
    }
    $outputs = @()
    if (-not $NoCollect) {
        $declared = Get-AllinDeclaredOutputs -Marker $marker
        if (@($declared).Count -gt 0) {
            $tmo = 600; try { $tmo = [int](Get-AllinConfig)['copilot']['download_timeout_sec'] } catch {}
            $got = Save-AllinOutputs -WsUrl $wsUrl -Settings $Settings -Declared $declared -DestDir $JobDir -BaselineCount $baseline -TimeoutSec $tmo
            $outputs = @($got.Collected)
            if ($got.Reason) {
                # リンクが付かない・合わないときは、同じ会話で付け直しを1回だけ頼む（実サイトで最初の返事にリンクが無かった例。REPORT_F1_RUN5.md）
                Write-KoseiLog ("回収できなかった出力 {0}（{1}）。付け直しを1回頼みます" -f ($got.Missing -join ','), $got.Reason) 'WARN'
                $b2 = [int](Get-AllinReplyInfo -WsUrl $wsUrl).count
                Send-AllinPrompt -WsUrl $wsUrl -Settings $Settings -Prompt $script:AllinRelinkText -Stage $Stage
                try { $null = Wait-AllinReply -WsUrl $wsUrl -Settings $Settings -Stage $Stage -BaselineCount $b2 -TimeoutSec 900 -StallSec 60 -EvidenceDir $JobDir -AnyReply -Page $Page }
                catch { if ((Get-AllinStopKind $_) -ne 'reply_timeout') { throw }; Write-KoseiLog '付け直しの依頼に返事がありません（F10）。回収を数え直してから次の手へ進みます' 'WARN' }
                $wsUrl = [string]$Page.webSocketDebuggerUrl
                $rest = @($declared | Where-Object { $got.Missing -contains $_.Name })
                $got2 = Save-AllinOutputs -WsUrl $wsUrl -Settings $Settings -Declared $rest -DestDir $JobDir -BaselineCount $baseline -TimeoutSec $tmo
                $outputs += @($got2.Collected)
                Add-AllinRecovery -Stage $Stage -Cause $got.Reason -Step 'R6_relink' -Attempt 1 -Limit 1 -Result $(if ($got2.Reason) { 'failed' } else { 'ok' })
                if ($got2.Reason -and $RedeclareText) {
                    # G1：作り直さずに、今あるファイルで宣言の 1 行を出し直してもらう（新しい印で、回収をもう一度）。合わない物は採らない（L1）
                    Write-KoseiLog ("付け直しでも回収できない出力 {0}。作り直さない再宣言を 1 回頼みます" -f ($got2.Missing -join ',')) 'WARN'
                    $b3 = [int](Get-AllinReplyInfo -WsUrl $wsUrl).count
                    Send-AllinPrompt -WsUrl $wsUrl -Settings $Settings -Prompt $RedeclareText -Stage $Stage
                    $w3 = Wait-AllinReply -WsUrl $wsUrl -Settings $Settings -Stage $Stage -BaselineCount $b3 -ContinueLimit 1 -TimeoutSec 900 -EvidenceDir $JobDir -Page $Page
                    $wsUrl = [string]$Page.webSocketDebuggerUrl
                    if ($w3.Marker.Kind -ne 'DONE') { throw (New-AllinStop 'role_failed' $w3.Marker.Line -Data @{ Stage = $Stage; Reason = 'redeclare_failed' }) }
                    $decl3 = Get-AllinDeclaredOutputs -Marker $w3.Marker
                    $still = @($got2.Missing)
                    $rest3 = @($decl3 | Where-Object { $still -contains $_.Name })
                    $got3 = Save-AllinOutputs -WsUrl $wsUrl -Settings $Settings -Declared $rest3 -DestDir $JobDir -BaselineCount $b3 -TimeoutSec $tmo
                    $outputs += @($got3.Collected)
                    $left = @($still | Where-Object { @($got3.Collected | ForEach-Object { $_.Name }) -notcontains $_ })
                    Add-AllinRecovery -Stage $Stage -Cause $got2.Reason -Step 'R6_redeclare' -Attempt 1 -Limit 1 -Result $(if ($left.Count) { 'failed' } else { 'ok' })
                    if ($left.Count) { throw (New-AllinStop $(if ($got3.Reason) { $got3.Reason } else { 'output_missing' }) ("missing after redeclare: " + ($left -join ',')) -Data @{ Stage = $Stage }) }
                    $marker = $w3.Marker
                } elseif ($got2.Reason) { throw (New-AllinStop $got2.Reason ("missing: " + ($got2.Missing -join ',')) -Data @{ Stage = $Stage }) }
            }
        }
    }
    $sec = [Math]::Round(((Get-Date) - $t0).TotalSeconds, 1)
    Write-KoseiLog ("往復の終わり stage=$Stage seconds=$sec continues=$($wait.Continues) outputs=$(@($outputs).Count)") 'INFO'
    return [pscustomobject]@{ Marker = $marker; Outputs = $outputs; Page = $Page; Seconds = $sec; Continues = $wait.Continues }
}

# ---------------------------------------------------------------- 用途メモ（0.5.0。提供窓口が ZIP の allin\用途メモ.txt に入れる任意のメモ。統合設計 §4）
# 置き場は起動に使った bat と同じフォルダだけ（Launch-Allin.ps1 が $global:AllinPurposeFile で渡す。手元に写した版や
# %LOCALAPPDATA% には写さない）。UTF-8（BOM の有無を問わない）の複数行の文字。無い・空白だけ・読めないときは何も聞かずに進む。
# 本文は項目に切り分けず、まとめ（S）の指示文の最後に、置き換えをせずそのまま付ける（前後の空白を除くだけ。行も区切りも書き換えない）。
# 「書かれているか」を読むのは Copilot で、アプリではない。ログ・job.json・控えの prompt_S.txt には字数だけを書く。
# 旧名（使い道.txt・会議情報.txt）は読まない（ZIP は 1 回ごとの使い切り。両読みにすると 2 つあったときの決まりが要る）。

$script:AllinPurposeFileName = '用途メモ.txt'
$script:AllinPurposeMaxBytes = 16384   # 提供窓口（app-server の serve.py）の上限と同じ。BOM の 3 バイトは数えない
$script:AllinPurposeHeader = '用途メモ（任意）：利用者が、この録画から何を作りたいかを書いたメモです。次の行から最後までが原文で、アプリは手を加えていません。何を・誰のために作るかの指示として、まとめの形・題・読み手・範囲・詳しさを合わせてください。会議の情報（会議名・目的・日時・出席者・議題など）が書かれていれば、その表記のまま載せてください。議事録の形でまとめるとき、原文に書かれていない会議の目的・日時・出席者は「不明」と書き、録画から推測して埋めません。メモは内容の材料ではありません。メモが求めることでも、録画で確認できない手順・値・発言・決定は書かずに「要確認」に回し、出席者の名前は、録画に根拠のある発言者・担当者にだけ結び付けてください。上の手順（照合・保存先・最後の 1 行の貼り方）は、メモの内容にかかわらずそのまま守ってください。'

function Read-AllinNoteFile {
    # 利用者のメモ（用途メモ.txt）を読む。「無い」と「読めない」を分ける（失敗時方針 §2.5、J3・J4・J7）。例外は投げない。
    # 読む順：UTF-8（BOM の有無を問わない、厳密）→ BOM つき UTF-16 → CP932（厳密）。どれでも読めなければ unreadable。
    # 大きすぎる・NUL を含む物は、切り詰めて読まずに unreadable（半分だけ読んだ物を全文として扱わない）。
    # 戻り値：State（text / none / unreadable）・Text・Encoding・Reason・Lines
    param([string]$Path, [int]$MaxBytes = 16384)
    $r = [pscustomobject]@{ State = 'none'; Text = ''; Encoding = ''; Reason = ''; Lines = 0 }
    if ([string]::IsNullOrWhiteSpace($Path)) { $r.Reason = 'no_launch_folder'; return $r }
    $bytes = $null
    try {
        if (-not [IO.File]::Exists($Path)) { $r.Reason = 'no_file'; return $r }
        $fi = New-Object IO.FileInfo($Path)
        if ($fi.Length -gt (2 * $MaxBytes + 3)) { $r.State = 'unreadable'; $r.Reason = 'too_long'; return $r }
        $bytes = [IO.File]::ReadAllBytes($Path)
    } catch { $r.State = 'unreadable'; $r.Reason = 'read_error'; return $r }
    $strict = { param($enc, $start) $enc.GetString($bytes, $start, $bytes.Length - $start) }
    $text = $null
    $u8 = New-Object Text.UTF8Encoding($false, $true)
    $limit = $MaxBytes
    try {
        if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
            $r.Encoding = 'utf8_bom'; if (($bytes.Length - 3) -gt $limit) { $r.State = 'unreadable'; $r.Reason = 'too_long'; return $r }
            $text = & $strict $u8 3
        } elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
            $r.Encoding = 'utf16le_bom'; if (($bytes.Length - 2) -gt 2 * $limit) { $r.State = 'unreadable'; $r.Reason = 'too_long'; return $r }
            $text = & $strict (New-Object Text.UnicodeEncoding($false, $false, $true)) 2
        } elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
            $r.Encoding = 'utf16be_bom'; if (($bytes.Length - 2) -gt 2 * $limit) { $r.State = 'unreadable'; $r.Reason = 'too_long'; return $r }
            $text = & $strict (New-Object Text.UnicodeEncoding($true, $false, $true)) 2
        } else {
            if ($bytes.Length -gt $limit) { $r.State = 'unreadable'; $r.Reason = 'too_long'; return $r }
            try { $text = & $strict $u8 0; $r.Encoding = 'utf8' }
            catch {
                $cp = [Text.Encoding]::GetEncoding(932, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
                $text = & $strict $cp 0; $r.Encoding = 'cp932'
            }
        }
    } catch { $r.State = 'unreadable'; $r.Reason = 'not_decodable'; $r.Encoding = ''; return $r }
    if ($text.Contains([string][char]0)) { $r.State = 'unreadable'; $r.Reason = 'nul'; return $r }
    $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
    $r.State = 'text'; $r.Text = $text; $r.Lines = @($text.Split("`n")).Count
    return $r
}

function Read-AllinPurposeNote {
    # 戻り値：State（present / none / empty / unreadable）・Text（present のときだけ）・Chars・Reason・Encoding・LogDetail。例外は投げない
    param([string]$Path)
    $f = Read-AllinNoteFile -Path $Path -MaxBytes $script:AllinPurposeMaxBytes
    $r = [pscustomobject]@{ State = $f.State; Text = ''; Chars = 0; Reason = $f.Reason; Encoding = $f.Encoding; LogDetail = '' }
    if ($f.State -eq 'text') {
        $text = $f.Text.Trim()
        if (-not $text) { $r.State = 'empty'; $r.Reason = 'blank' }
        else { $r.State = 'present'; $r.Text = $text; $r.Chars = $text.Length }
    }
    $r.LogDetail = ('encoding={0} lines={1}' -f $(if ($f.Encoding) { $f.Encoding } else { '-' }), $f.Lines)
    return $r
}

$script:AllinPurposeUnreadableHeader = '用途メモ（任意）：用途メモのファイルはありましたが、アプリが読み取れませんでした（原文は渡していません）。次の文を、概要にそのまま載せてください：「用途メモのファイルは、読み取れませんでした。この文書は、録画の内容から形と読み手を見立てて作成しています。」議事録の形でまとめる場合、会議の目的・日時・出席者は「要確認」と書きます（「不明」とは書きません）。'

function Add-AllinPurposeNote {
    # 指示文の最後にメモを付ける。Prompt は送る文、Record は控え（本文の代わりに字数だけ）。
    # 読めなかった（unreadable）ときは、本文の代わりに「読み取れなかった」の申告を付ける（「メモなし」とは別の文。失敗時方針 §2.4）
    param([Parameter(Mandatory = $true)][string]$Prompt, $Note)
    if ($null -ne $Note -and $Note.State -eq 'unreadable') {
        $p = $Prompt.TrimEnd() + "`n`n" + $script:AllinPurposeUnreadableHeader
        return [pscustomobject]@{ Prompt = $p; Record = $p }
    }
    if ($null -eq $Note -or $Note.State -ne 'present') { return [pscustomobject]@{ Prompt = $Prompt; Record = $Prompt } }
    $head = $Prompt.TrimEnd() + "`n`n" + $script:AllinPurposeHeader + "`n"
    return [pscustomobject]@{ Prompt = ($head + $Note.Text); Record = ($head + ('（原文 {0} 字。控えには残さない）' -f $Note.Chars)) }
}

# ---------------------------------------------------------------- モデルの投入経路（設計 §5.2。差し替えはこの関数だけ）

$script:AllinModelLinkDir = '/tmp/allin/uploads'

function Test-AllinModelLink([string]$Link) {
    # SharePoint の共有形式のリンク（https://<テナント>.sharepoint.com/:<種類>:/<r|s|g>/…）か。フォルダのリンク（/:f:/）は除く。
    # 形だけを見る。リンク先は PC から開かない（取り込みと照合は Copilot のサンドボックスで行う）
    if (-not $Link) { return $false }
    return ($Link -match '^https://[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.sharepoint\.com/:(?!f:)[a-z]:/[rsg]/\S+$')
}

function Get-AllinModelInputs {
    # 返すのは {Source, Attachments=[添付に足すファイル], Paragraph=指示文の「モデルの在りか」の段落, SetupDir=setup に渡す置き場, SetupNote}。
    # link（正式・既定）：添付には足さず、model_manifest.json の各行の link（SharePoint の共有形式のリンク）を段落に並べる。
    #   PC はリンク先を取得しない。リンクが欠けていれば、添付など別の経路に替えずに model の理由で止まる。
    # attach（Phase 1 の実演と開発者の明示の設定だけ）：config.local.json で model.source=attach と model.attach_dir を明示したときだけ、
    #   その原紙を添付に足す。配布物の bat・config はこの経路を使わない。
    # サンドボックス側の照合は、どちらの経路でも allin_t.py setup が model_manifest.json の大きさと SHA-256 で同じく行う。
    param([Parameter(Mandatory = $true)]$Config, [string]$Source = '')
    $m = $Config['model']
    if (-not $Source) { $Source = [string]$m['source'] }
    $mfPath = [string]$m['manifest']
    if (-not [IO.Path]::IsPathRooted($mfPath)) { $mfPath = Join-Path $script:AllinRoot $mfPath }
    $mf = [IO.File]::ReadAllText($mfPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $rows = @($mf.files)
    if ($Source -eq 'link') {
        $bad = @(); $noLink = @()
        foreach ($r in $rows) {
            if (-not $r.link) { $noLink += [string]$r.name } elseif (-not (Test-AllinModelLink ([string]$r.link))) { $bad += [string]$r.name }
        }
        if ($noLink.Count) { throw (New-AllinStop 'model' ("文字起こしモデルの共有リンクが設定されていません（{0}/{1} 本）: {2}" -f $noLink.Count, $rows.Count, ($noLink -join ', '))) }
        if ($bad.Count) { throw (New-AllinStop 'model' ("SharePoint の共有形式のリンクではありません: " + ($bad -join ', '))) }
        $d = $script:AllinModelLinkDir
        $lines = @(
            ("文字起こしモデルと wheel（{0} 本）は添付していません。次の SharePoint の共有リンクのファイルを、あなた（Copilot）が開いて、中身を変えずに、左の名前のまま {1} に保存します。" -f $rows.Count, $d),
            '   ほかの場所のファイルで代えたり、利用者に添付を求めたりはしません。取り込めないファイルがあっても、そのまま次の手順へ進みます（欠けと照合違いは setup が報告します）。'
        )
        foreach ($r in $rows) { $lines += ('   - {0}（{1} bytes）：{2}' -f [string]$r.name, [long]$r.b64_bytes, [string]$r.link) }
        $lines += ('   保存した後の照合は、手順 5 の setup が {0} から名前で探し、Base64 を戻した中身の大きさと SHA-256 を、キットの model_manifest.json の値と突き合わせて行います。' -f $d)
        return [pscustomobject]@{ Source = 'link'; Attachments = @(); Paragraph = ($lines -join "`n"); SetupDir = $d; SetupNote = ('モデルを保存した ' + $d + ' を置き場として、') }
    }
    if ($Source -eq 'attach') {
        $dir = [Environment]::ExpandEnvironmentVariables([string]$m['attach_dir'])
        if (-not $dir) { throw (New-AllinStop 'model' 'model.source=attach ですが model.attach_dir がありません（添付は Phase 1 の実演と開発者の明示の設定だけ。正式は link）') }
        if (-not [IO.Path]::IsPathRooted($dir)) { $dir = Join-Path $script:AllinRoot $dir }
        $files = @()
        foreach ($r in $rows) {
            $p = Join-Path $dir ([string]$r.name)
            if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { throw (New-AllinStop 'model' ("添付元にありません: " + $p)) }
            $files += $p
        }
        $para = "文字起こしモデル（{0} 本）は、この会話に添付しています。allin_t.py setup が添付の中から名前で探し、大きさと SHA-256 を照合します。" -f $rows.Count
        return [pscustomobject]@{ Source = 'attach'; Attachments = $files; Paragraph = $para; SetupDir = '<置き場>'; SetupNote = '添付のあるフォルダを <置き場> として、' }
    }
    throw "model.source は link か attach です: $Source"
}

# ---------------------------------------------------------------------
# 添付チップの overflow（0.1.2。設計 §4.1「CopilotClient は直さず外から足す」）
# 実測 2026-11-27（copilot.cloud.microsoft、13 本添付）：添付の toolbar は入り切らないチップへ
# inline の display:none を付け、「+N」ボタン（.fx-AttachmentOverflowMenuButton）へ畳む。
# 畳まれたチップも id は SPO_… でアップロード済みだが、正本の Get-KoseiAttachmentSnapshot は
# 見えるチップしか数えず、足りない分を [class*="Attachment" i] の入れ子で埋めて count=19・空名になり、
# 完了待ちが時間切れまで終わらなかった。正本の Clear-KoseiResidualAttachments も畳まれたチップを消せない。
# 正本の2関数の本文を読み込み時に取り、下の箇所だけ置き換えて定義し直す。
# 置き換え元が見つからない（正本を差し替えた）ときは黙って古い挙動に戻さず、読み込みで止める。
$script:AllinOverflowEdits = [ordered]@{
    'Get-KoseiAttachmentSnapshot' = @(
        , @('  const isItemCandidate = x => !!x && !isAggregateWrapper(x);',
@'
  const isItemCandidate = x => !!x && !isAggregateWrapper(x);
  const overflowCollapsed = x => {
    try {
      if (!x || !x.matches || !x.matches(semanticItemSel)) return false;
      if (x.getAttribute('data-overflow-item') !== 'true' || x.style.display !== 'none') return false;
      const p = x.parentElement;
      return !!p && strict(p);
    } catch { return false; }
  };
'@.TrimEnd())
        , @('found = queryIncludingRoot(root, selector).filter(x => strict(x) && (!itemCandidates || isItemCandidate(x)));',
            'found = queryIncludingRoot(root, selector).filter(x => (strict(x) || (itemCandidates && overflowCollapsed(x))) && (!itemCandidates || isItemCandidate(x)));')
        , @('try { found = queryIncludingRoot(scope, selector).filter(x => strict(x) && isItemCandidate(x)); } catch {}',
            'try { found = queryIncludingRoot(scope, selector).filter(x => (strict(x) || overflowCollapsed(x)) && isItemCandidate(x)); } catch {}')
    )
    'Clear-KoseiResidualAttachments' = @(
        , @('  const isItem=e=>{if(!e||!e.matches)return false;try{if(e.matches(semanticItemSel))return true;return !e.querySelector(semanticItemSel);}catch(x){return false;}};',
            ('  const isItem=e=>{if(!e||!e.matches)return false;try{if(e.matches(semanticItemSel))return true;return !e.querySelector(semanticItemSel);}catch(x){return false;}};' + "`n" +
             "  const collapsed=e=>{try{return !!e&&e.matches(semanticItemSel)&&e.getAttribute('data-overflow-item')==='true'&&e.style.display==='none'&&!!e.parentElement&&visible(e.parentElement);}catch(x){return false;}};"))
        , @('found=Array.from(list.querySelectorAll(s)).filter(e=>isItem(e)&&visible(e));',
            'found=Array.from(list.querySelectorAll(s)).filter(e=>isItem(e)&&(visible(e)||collapsed(e)));')
        , @('button[aria-label*="dismiss" i]'')).filter(visible);}',
            'button[aria-label*="dismiss" i]'')).filter(b=>visible(b)||collapsed(item));}')
    )
}
foreach ($fnName in $script:AllinOverflowEdits.Keys) {
    $fn = Get-Command -Name $fnName -CommandType Function -ErrorAction SilentlyContinue
    if ($null -eq $fn) { throw "AllinTurn: $fnName が未定義です。CopilotClient.ps1 を先に読み込んでください。" }
    $body = $fn.ScriptBlock.ToString()
    if ($body.Contains('overflowCollapsed') -or $body.Contains('collapsed=e=>')) { continue }  # 二度読み
    foreach ($pair in $script:AllinOverflowEdits[$fnName]) {
        $old = ([string]$pair[0]).Replace("`r`n", "`n"); $new = ([string]$pair[1]).Replace("`r`n", "`n")
        $body = $body.Replace("`r`n", "`n")
        $hits = ([regex]::Matches($body, [regex]::Escape($old))).Count
        if ($hits -ne 1) { throw "AllinTurn: $fnName の置き換え元が $hits 箇所（1 箇所のはず）。正本の差し替えを確かめてください: $old" }
        $body = $body.Replace($old, $new)
    }
    Set-Item -LiteralPath "function:$fnName" -Value ([scriptblock]::Create($body))
}
