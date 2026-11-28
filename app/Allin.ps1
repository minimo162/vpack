# allin：通しの本体（設計 §3〜§7）。録画 → フレームと区間の音声 → T（文字起こし）→ A（区間の分析）→ S（まとめ）→ X（Excel 化）
# → 回収した HTML と Excel の確認 → 録画の隣の <録画名>_まとめ\ に置き、エクスプローラーで開く。
# 0.5.0（統合設計）：手順書・議事録の 2 アプリを 1 つにした。まとめの形はまとめ段（S）の Copilot が判断し、アプリはその判断で動きを変えない
# （出力名は中立の名前に固定、Excel 化は常に試みる。見立てた形は HTML の meta allin-form から記録にだけ残す）。
# 画面に出すのは進捗と結果と止まった理由だけ（B8）。ほかはすべてジョブのログ（%LOCALAPPDATA%\allin\jobs\<ジョブ>\driver.log）へ。
# 事前の検査や確認は置かない。ffmpeg・Edge・サインインも、使う場所で失敗したらその理由で止まる。
# PC 側で動くのは PowerShell・ffmpeg・Edge だけ（B9）。.py はすべて Copilot のサンドボックスへ渡す物。
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Paths = @())
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$app = $PSScriptRoot
# 部品の読み込み（A5）：正本への差し替えが合わないなど、読み込みで投げたときも理由を画面とログに出して止まる（入口の try の外で黙って落ちない）
try {
    . (Join-Path $app 'lib\AllinHost.ps1')
    . (Join-Path $app 'lib\CopilotClient.ps1')
    . (Join-Path $app 'lib\AllinTurn.ps1')
    . (Join-Path $app 'lib\Audio.ps1')
    . (Join-Path $app 'lib\pack.ps1')
    . (Join-Path $app 'lib\Verify.ps1')
} catch {
    $loadErr = $_.Exception.Message
    Write-Host ('止まりました：アプリの部品を読み込めませんでした（{0}）' -f $loadErr)
    try {
        $ld = Join-Path $(if ($env:ALLIN_DATA_DIR) { $env:ALLIN_DATA_DIR } else { Join-Path $env:LOCALAPPDATA 'allin' }) 'logs'
        [IO.Directory]::CreateDirectory($ld) | Out-Null
        [IO.File]::AppendAllText((Join-Path $ld 'driver.log'), ('{0} [ERROR] 止まりました kind=load detail={1}' -f (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss.fff'), $loadErr) + "`r`n", (New-Object Text.UTF8Encoding($false)))
        Write-Host ('ログ：{0}' -f (Join-Path $ld 'driver.log'))
    } catch {}
    exit 1
}
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = New-Object Text.UTF8Encoding($false)
$inv = [Globalization.CultureInfo]::InvariantCulture

function Format-AllinClock([double]$Sec) {
    $t = [int][Math]::Floor($Sec)
    return '{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($t / 3600), [int][Math]::Floor(($t % 3600) / 60), ($t % 60)
}
function Format-AllinElapsed([double]$Sec) {
    $t = [int][Math]::Round($Sec)
    if ($t -ge 3600) { return '{0}時間{1}分{2}秒' -f [int][Math]::Floor($t / 3600), [int][Math]::Floor(($t % 3600) / 60), ($t % 60) }
    return '{0}分{1}秒' -f [int][Math]::Floor($t / 60), ($t % 60)
}
function Get-AllinTemplate([string]$Name) { return [IO.File]::ReadAllText((Join-Path $app ('prompts\' + $Name + '.txt')), [Text.Encoding]::UTF8) }
function Expand-AllinTemplate([string]$Text, [hashtable]$Values) {
    foreach ($k in $Values.Keys) { $Text = $Text.Replace('{{' + $k + '}}', [string]$Values[$k]) }
    return $Text
}

function New-AllinKit {
    # 文字起こし役のキット：skill 一式の zip（model_manifest.json は config の model.manifest の物にする）を Base64 にする
    param([string]$SkillDir, [string]$ManifestPath, [string]$OutDir)
    $stage = Join-Path $OutDir '_kit'
    if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
    [IO.Directory]::CreateDirectory($stage) | Out-Null
    Get-ChildItem -LiteralPath $SkillDir -File | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $stage $_.Name) }
    Copy-Item -LiteralPath $ManifestPath -Destination (Join-Path $stage 'model_manifest.json') -Force
    $zip = Join-Path $OutDir 'allin_kit.zip'
    if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
    [IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip)
    $b64 = Join-Path $OutDir 'allin_kit.zip.b64.txt'
    [IO.File]::WriteAllText($b64, [Convert]::ToBase64String([IO.File]::ReadAllBytes($zip)), [Text.Encoding]::ASCII)
    $r = [pscustomobject]@{ Path = $b64; Name = 'allin_kit.zip.b64.txt'; Bytes = (Get-Item -LiteralPath $zip).Length; Sha256 = (Get-AllinFileSha256 $zip) }
    Remove-Item -LiteralPath $stage -Recurse -Force
    Remove-Item -LiteralPath $zip -Force
    return $r
}

$script:AllinOutDir = ''
$script:AllinNotices = New-Object System.Collections.ArrayList   # 注意_<録画名>.txt に書く行（まとめより後の欠け・置き場の変更）

function Test-AllinWritableDir([string]$Dir) {
    [IO.Directory]::CreateDirectory($Dir) | Out-Null
    $probe = Join-Path $Dir ('.allin_write_test_' + [guid]::NewGuid().ToString('N'))
    [IO.File]::WriteAllText($probe, 'x')
    Remove-Item -LiteralPath $probe -Force
}

function Resolve-AllinOutDir {
    # I1：ジョブの頭で出力フォルダを作って書けるか確かめる。書けなければ代わりの置き場（config の fallback_out_dir、
    # 無ければ ドキュメント\<アプリ名>）に決め、画面と記録に出す（全部できた後に置き場だけで全損にしない）
    param([Parameter(Mandatory = $true)][string]$Preferred)
    try { Invoke-AllinR1 -Cause 'out_dir_probe' -Limit 1 -Action { Test-AllinWritableDir $Preferred }; return $Preferred }
    catch {
        $why = $_.Exception.Message
        $fb = ''; try { $fb = [Environment]::ExpandEnvironmentVariables([string](Get-AllinConfig)['fallback_out_dir']) } catch {}
        if (-not $fb) { $fb = Join-Path ([Environment]::GetFolderPath('MyDocuments')) (Split-Path -Leaf (Get-AllinDataDir)) }
        $alt = Join-Path $fb (Split-Path -Leaf $Preferred)
        try { Test-AllinWritableDir $alt } catch { throw (New-AllinStop 'local' ('出力フォルダを作れません（{0}、代わりの {1} も: {2}）' -f $Preferred, $alt, $_.Exception.Message)) }
        Add-AllinDegraded -What 'out_dir_fallback' -Cause 'not_writable' -Detail $alt
        Write-Host ('録画の隣に出力フォルダを作れないため、代わりに {0} に置きます。' -f $alt)
        [void]$script:AllinNotices.Add(('録画の隣（{0}）に出力フォルダを作れなかったため、ここ（{1}）に置きました（{2}）。' -f $Preferred, $alt, $why))
        return $alt
    }
}

function Copy-AllinOutput {
    # I2・I3：回収物を出力フォルダに置く。上書きできない（前回の Excel を開いたまま等）ときは R1 → 別名（…_2.xlsx）で置き、
    # 注意に書く。置いた物が回収物と同じか SHA-256 で確かめ、違えば 1 回だけ置き直す。返すのは置いたパス
    param([Parameter(Mandatory = $true)][string]$Src, [Parameter(Mandatory = $true)][string]$Dest)
    $want = Get-AllinFileSha256 $Src
    $target = $Dest
    try { Invoke-AllinR1 -Cause 'place_output' -Action { Copy-Item -LiteralPath $Src -Destination $Dest -Force } }
    catch {
        $dir = Split-Path -Parent $Dest; $stem = [IO.Path]::GetFileNameWithoutExtension($Dest); $ext = [IO.Path]::GetExtension($Dest)
        $placed = $false
        for ($n = 2; $n -le 20 -and -not $placed; $n++) {
            $alt = Join-Path $dir ('{0}_{1}{2}' -f $stem, $n, $ext)
            if (Test-Path -LiteralPath $alt) { continue }
            try { Copy-Item -LiteralPath $Src -Destination $alt -Force; $target = $alt; $placed = $true } catch {}
        }
        if (-not $placed) { throw (New-AllinStop 'local' ('出力を置けませんでした: {0}（{1}）' -f $Dest, $_.Exception.Message)) }
        Add-AllinDegraded -What 'output_renamed' -Cause 'overwrite_failed' -Detail (Split-Path -Leaf $target)
        [void]$script:AllinNotices.Add(('{0} を上書きできなかったため（開いたままの可能性）、{1} という名前で置きました。' -f (Split-Path -Leaf $Dest), (Split-Path -Leaf $target)))
    }
    if ((Get-AllinFileSha256 $target) -ne $want) {
        Add-AllinRecovery -Cause 'placed_hash_mismatch' -Step 'R1_recopy' -Attempt 1 -Limit 1 -Result 'retry'
        Copy-Item -LiteralPath $Src -Destination $target -Force
        if ((Get-AllinFileSha256 $target) -ne $want) { throw (New-AllinStop 'output_missing' ("出力フォルダに置いた物が回収物と合いません: " + $target)) }
    }
    return $target
}

function Write-AllinNotice {
    # 注意_<録画名>.txt を出力フォルダに置く（アプリが書く。Copilot を経ない。用途メモの本文は書かない）
    param([Parameter(Mandatory = $true)][string]$OutDir, [Parameter(Mandatory = $true)][string]$Base, [Parameter(Mandatory = $true)][AllowEmptyString()][string[]]$Lines)
    try {
        [IO.Directory]::CreateDirectory($OutDir) | Out-Null
        $path = Join-Path $OutDir ('注意_{0}.txt' -f $Base)
        [IO.File]::WriteAllText($path, (($Lines -join "`r`n") + "`r`n"), (New-Object Text.UTF8Encoding($true)))
        Write-KoseiLog ('注意のファイルを置きました: ' + $path) 'INFO'
        return $path
    } catch { Write-KoseiLog ('注意のファイルを置けませんでした: ' + $_.Exception.Message) 'WARN'; return '' }
}

$script:AllinR7Count = 0
$script:AllinR7Retryable = @('reply_timeout', 'continue_limit', 'send_unknown', 'page_changed', 'output_missing', 'hash_mismatch', 'role_failed', 'unexpected_turn')

function Get-AllinRedeclareText {
    # G1 の再宣言の依頼（作り直さず、今あるファイルで印の 1 行を出し直す）。X は印の xlsx 照合値が要るので付け直しだけ（再宣言なし）
    param([string]$Stage, [string]$Seg = '')
    switch ($Stage) {
        'T' { return '作業はやり直さず、ファイルも作り直さずに、python3 /tmp/allin/kit/allin_t.py report をもう一度実行してください。出た 1 行（ALLIN-T-DONE か ALLIN-T-FAIL で始まる行）を、1 字も変えずに、返事の最後にコードブロックに入れて貼り、印に書かれたファイルをすべてダウンロードできる形で付けてください。' }
        'A' { return ('作業はやり直さず、analysis_{0}.md も書き直さずに、今あるファイルで python3 <作業>/allin/{0}/allin_out.py A analysis_{0}.md をもう一度実行してください（<作業> は前と同じ作業フォルダ）。出た 1 行（ALLIN-A-DONE で始まる行）を、1 字も変えずに、返事の最後にコードブロックに入れて貼り、analysis_{0}.md をダウンロードできる形で付けてください。' -f $Seg) }
        'S' { return '作業はやり直さず、summary.html も書き直さずに、今あるファイルで python3 <作業>/allin/all/allin_out.py S <作業>/allin/summary.html をもう一度実行してください（<作業> は前と同じ作業フォルダ）。出た 1 行（ALLIN-S-DONE で始まる行）を、1 字も変えずに、返事の最後にコードブロックに入れて貼り、summary.html をダウンロードできる形で付けてください。' }
        default { return '' }
    }
}

function Invoke-AllinTurnWithRetry {
    # R7（往復のやり直し）：会話を捨て、新しい会話で添付からやり直す（同じ会話に依頼文を入れ直さない。L3。捨てた会話は見に行かない）。
    # 段の上限（turn_retry_<段>。T 1・A 2・S 1）とジョブ全体の上限（turn_retry_job。既定 4）の内で。
    # 文字起こしモデルの照合違い（model_mismatch）は 1 回だけやり直し、同じ結果なら model で止まる（配布物の欠け。T3）。
    # 往復の中の分類できない例外も R7 に回す（§2.6）。X（まとめの会話を使う）はここではやり直さない（独立の経路はまとまり 4）
    param([Parameter(Mandatory = $true)][string]$Key, [Parameter(Mandatory = $true)][string]$Stage, [switch]$Reuse, [Parameter(Mandatory = $true)][scriptblock]$Invoke)
    $limit = if ($Reuse) { 0 } else { Get-AllinRecoveryLimit ('turn_retry_' + $Stage) -Min 0 -Max 5 }
    $jobLimit = Get-AllinRecoveryLimit 'turn_retry_job' -Min 0 -Max 20
    $tries = 0
    while ($true) {
        try {
            $r = & $Invoke
            if ($tries -gt 0) { Add-AllinRecovery -Stage $Key -Cause $lastKind -Step 'R7_turn_retry' -Attempt $tries -Limit $limit -Result 'ok' }
            return $r
        } catch {
            $kind = Get-AllinStopKind $_
            $err = $_
            if (-not $kind) { $kind = 'unexpected_turn' }
            $reason = ''; try { $reason = [string]$err.Exception.Data['AllinData'].Reason } catch {}
            if (-not $reason) { $e2 = $err.Exception; while ($e2) { if ($e2.Data -and $e2.Data.Contains('AllinData')) { try { $reason = [string]$e2.Data['AllinData'].Reason } catch {}; break }; $e2 = $e2.InnerException } }
            $lastKind = $(if ($kind -eq 'role_failed' -and $reason) { 'role_failed:' + $reason } else { $kind })
            if ($kind -eq 'role_failed' -and $reason -eq 'no_speech_material') {
                # 統合設計 §3.5：まとめ役が「文字起こしが無く、画面だけでは内容が成り立たない」と判断した。やり直さず（R7 をせず）、
                # 文字起こしの理由で止まる。止まるまでに済んだ分析は再開の控えに残る（再ドロップで文字起こしからやり直す）
                Add-AllinClassify 'summary_refused' ([ordered]@{ stage = $Key; reason = $reason; transcripts = $(if ($script:AllinTranscriptCount -gt 0) { 'some' } else { 'none' }) })
                throw (New-AllinStop 'transcript' $err.Exception.Message -Inner $err.Exception -Data @{ Stage = 'S'; Reason = 'no_speech_material' })
            }
            $can =($script:AllinR7Retryable -contains $kind) -and ($tries -lt $limit) -and ($script:AllinR7Count -lt $jobLimit)
            if (-not $can) {
                if ($tries -gt 0 -or $script:AllinR7Retryable -contains $kind) { Add-AllinRecovery -Stage $Key -Cause $lastKind -Step 'R7_turn_retry' -Attempt $tries -Limit $limit -Result 'exhausted' -Detail $err.Exception.Message }
                if ($kind -eq 'role_failed' -and $reason -eq 'model_mismatch' -and $tries -gt 0) {
                    throw (New-AllinStop 'model' ('やり直しても文字起こしモデルの照合が合いません（配布物のリンク先の中身を確かめてください）: ' + $err.Exception.Message) -Inner $err.Exception)
                }
                if ($kind -eq 'unexpected_turn') { throw (New-AllinStop 'unexpected' $err.Exception.Message -Inner $err.Exception) }
                throw $err
            }
            $tries++; $script:AllinR7Count++
            Add-AllinRecovery -Stage $Key -Cause $lastKind -Step 'R7_turn_retry' -Attempt $tries -Limit $limit -Result 'retry' -Detail $err.Exception.Message
            Write-Host ('  （{0} をやり直しています。新しい会話で、{1} 回目）' -f $(if ($script:AllinStageName.ContainsKey($Stage)) { $script:AllinStageName[$Stage] } else { $Stage }), ($tries + 1))
        }
    }
}


# ---------------------------------------------------------------- 縮退（失敗時方針 まとまり 4。§2.4）
# 欠けの申告は 2 通りを必ず両方行う：まとめの指示文の最後に決まった文を足す（Copilot が HTML に載せる）／注意_<録画名>.txt に書く（アプリが書く）

$script:AllinDeficits = New-Object System.Collections.ArrayList       # まとめより前に分かった欠け（申告の文）
$script:AllinLateDeficits = New-Object System.Collections.ArrayList   # まとめより後の欠け（Excel）。注意のファイルと画面だけ
$script:AllinSegRanges = @{}

function Format-AllinSegRange([string]$Seg) {
    $r = $script:AllinSegRanges[$Seg]
    if ($null -eq $r) { return $Seg }
    return ('{0}（{1}〜{2}）' -f $Seg, (Format-AllinClock $r.Start), (Format-AllinClock $r.End))
}

function Add-AllinDeficit {
    # 決まった文で欠けを積む（同じ文は 1 回だけ）
    param([Parameter(Mandatory = $true)][string]$Kind, [string]$Seg = '', [string]$Until = '')
    $s = Format-AllinSegRange $Seg
    $t = switch ($Kind) {
        'transcript_failed' { '区間 {0}は、文字起こしの取得に失敗しました。この区間は画面だけから作成しています。' -f $s }
        'audio_missing' { '区間 {0}は、音声を取り出せませんでした。この区間は画面だけから作成しています。' -f $s }
        'audio_short' { '区間 {0}の音声は、{1} までしか取り出せませんでした。それより後は画面だけから作成しています。' -f $s, $Until }
        'transcript_partial' { '区間 {0}の文字起こしは、途中までしか取得できませんでした。それより後は画面だけから作成しています。' -f $s }
        'transcript_empty' { '区間 {0}は、発話を認識できなかったか、無音でした。' -f $s }
        'analysis_missing' { '区間 {0}は、区間の分析を経ずに作成しています。' -f $s }
        'no_frames' { '区間 {0}は、画面を取り出せなかったため、区間の分析をしていません。' -f $s }
        'frames_truncated' { '録画の {0} より後は、画面を取り出せませんでした。この文書は {0} までの内容です。' -f $Until }
        default { $Kind }
    }
    if (-not $script:AllinDeficits.Contains($t)) {
        [void]$script:AllinDeficits.Add($t)
        Write-KoseiLog ('欠けの申告 kind={0} segment={1} text={2}' -f $Kind, $Seg, $t) 'WARN'
    }
}

function Add-AllinDeficitParagraph {
    # まとめの指示文の最後に「欠けの申告」の段落を足す。見出しの文は config の deficit_header（アプリごとに config で替える）
    param([Parameter(Mandatory = $true)][string]$Prompt, $Config)
    if ($script:AllinDeficits.Count -eq 0) { return $Prompt }
    $h = ''; try { $h = [string]$Config['deficit_header'] } catch {}
    if (-not $h) { $h = '欠けの申告：次の文を、成果物の冒頭の概要に、そのまま載せてください。欠けた区間の内容は推測で埋めず、要確認に回してください。' }
    return ($Prompt.TrimEnd() + "`n`n" + $h + "`n" + ((@($script:AllinDeficits) | ForEach-Object { '- ' + $_ }) -join "`n"))
}

function Test-AllinNoticeInHtml {
    # 申告の文が回収した HTML に入っているかを文字列で確かめ、ログに残す（入っていなくても注意のファイルで欠けは伝わる）
    param([string]$HtmlPath)
    if ($script:AllinDeficits.Count -eq 0 -or -not $HtmlPath -or -not (Test-Path -LiteralPath $HtmlPath)) { return }
    $h = [Net.WebUtility]::HtmlDecode(([regex]::Replace([IO.File]::ReadAllText($HtmlPath, [Text.Encoding]::UTF8), '<[^>]+>', '')))
    $hc = [regex]::Replace($h, '\s', '')
    $missing = @($script:AllinDeficits | Where-Object { -not $hc.Contains([regex]::Replace($_, '\s', '')) })
    Write-KoseiLog ('notice_in_html={0} declared={1} missing={2}' -f ($missing.Count -eq 0).ToString().ToLowerInvariant(), $script:AllinDeficits.Count, $missing.Count) $(if ($missing.Count) { 'WARN' } else { 'INFO' })
}

function Test-AllinSummaryHtml {
    # S2：0 バイト、</html> が無い、h1 が無い HTML は、まとめの失敗として往復をやり直す（照合は通っても、途中で切れた物を採らない）
    param($Outputs)
    $o = @($Outputs | Where-Object { $_.Name -eq 'summary.html' }) | Select-Object -First 1
    if (-not $o) { return }
    $t = ''; try { $t = [IO.File]::ReadAllText($o.Path, [Text.Encoding]::UTF8) } catch {}
    $why = if ($t.Length -eq 0) { '0 バイト' } elseif ($t -notmatch '(?i)</html\s*>') { '</html> が無い' } elseif ($t -notmatch '(?i)<h1\b') { 'h1 が無い' } else { '' }
    if ($why) { throw (New-AllinStop 'output_missing' ('summary.html の中身が欠けています（{0}）' -f $why) -Data @{ Stage = 'S'; Reason = 'summary_invalid' }) }
}

$script:AllinForms = @('procedure', 'minutes', 'topics', 'mixed')

function Get-AllinSummaryForm {
    # まとめの HTML の <meta name="allin-form" content="…"> を読む（統合設計 §3.3）。値は procedure・minutes・topics・mixed。
    # 無い・読めない・4 つ以外・2 つ以上で食い違うときは unknown。アプリはこの値で動きを変えない（記録だけ）
    param([string]$HtmlPath)
    if (-not $HtmlPath -or -not (Test-Path -LiteralPath $HtmlPath)) { return 'unknown' }
    $t = ''; try { $t = [IO.File]::ReadAllText($HtmlPath, [Text.Encoding]::UTF8) } catch { return 'unknown' }
    $vals = @()
    foreach ($m in [regex]::Matches($t, '(?is)<meta\b[^>]*>')) {
        $tag = $m.Value
        if ($tag -notmatch '(?i)\bname\s*=\s*["'']?allin-form["''\s/>]') { continue }
        $c = [regex]::Match($tag, '(?i)\bcontent\s*=\s*(?:"([^"]*)"|''([^'']*)''|([^\s>]+))')
        if ($c.Success) { $vals += (($c.Groups[1].Value + $c.Groups[2].Value + $c.Groups[3].Value).Trim().ToLowerInvariant()) }
    }
    $vals = @($vals | Select-Object -Unique)
    if ($vals.Count -ne 1 -or $script:AllinForms -notcontains $vals[0]) { return 'unknown' }
    return $vals[0]
}

function Test-AllinDegradable {
    # 欠けたまま進んでよい止まり方か（往復の回復を上限まで試した後）。環境の止まり方（上限・サインイン・Edge・設定）と配布物の欠けは進まない
    param([string]$Kind, [string]$Reason = '')
    if ($Kind -eq 'role_failed' -and $Reason -eq 'model_mismatch') { return $false }
    if ($Reason -eq 'no_speech_material') { return $false }   # まとめ役が作らないと判断した（統合設計 §3.5）。欠けたまま進めない
    return ($Kind -in @('reply_timeout', 'continue_limit', 'send_unknown', 'page_changed', 'output_missing', 'hash_mismatch', 'role_failed', 'attach', 'unexpected', 'unexpected_turn', 'send', ''))
}

function Restore-AllinXlsx {
    # X の印の照合値と Base64 の写しから procedure.xlsx を戻す。返すのは {Path, Reason}
    param($Marker, [string]$B64Path, [Parameter(Mandatory = $true)][string]$TurnDir)
    $xd = $null; try { $xd = $Marker.Data.xlsx } catch {}
    if ($null -eq $xd -or [string]$xd.name -ne 'procedure.xlsx') { return [pscustomobject]@{ Path = ''; Reason = '印に procedure.xlsx の照合値がありません' } }
    if (-not $B64Path) { return [pscustomobject]@{ Path = ''; Reason = 'procedure.xlsx.b64.txt を回収できませんでした' } }
    $xlsxGot = Join-Path $TurnDir 'procedure.xlsx'
    try { [IO.File]::WriteAllBytes($xlsxGot, [Convert]::FromBase64String(([IO.File]::ReadAllText($B64Path, [Text.Encoding]::ASCII)).Trim())) }
    catch { return [pscustomobject]@{ Path = ''; Reason = ('procedure.xlsx.b64.txt を戻せません: ' + $_.Exception.Message) } }
    $xb = (Get-Item -LiteralPath $xlsxGot).Length; $xs = Get-AllinFileSha256 $xlsxGot
    Write-KoseiLog ("Excel を写しから戻しました {0} bytes sha256 {1}（宣言 {2} bytes {3}）" -f $xb, $xs, $xd.bytes, $xd.sha256) 'INFO'
    if ($xb -ne [long]$xd.bytes -or $xs -ne [string]$xd.sha256) { Remove-Item -LiteralPath $xlsxGot -Force; return [pscustomobject]@{ Path = ''; Reason = '戻した Excel が印の照合値と合いません' } }
    return [pscustomobject]@{ Path = $xlsxGot; Reason = '' }
}

function Invoke-AllinXIndependent {
    # X-1（論点 7）：まとめの会話から独立した新しい会話に、summary.html とキットを添付し、html2xlsx.py だけを実行してもらう（1 回だけ）
    param($Settings, $Page, [Parameter(Mandatory = $true)][string]$JobDir, [Parameter(Mandatory = $true)][string]$SummaryHtml, $Kit, [string]$SkillDir, $Cfg, [int]$ContinueLimit = 5, [int]$TimeoutSec = 900)
    $dir = Join-Path $JobDir 'turn_X1'
    [IO.Directory]::CreateDirectory($dir) | Out-Null
    Write-Host '  （Excel 化を、新しい会話でやり直しています）'
    Add-AllinRecovery -Stage 'X' -Cause 'x_failed' -Step 'X1_independent' -Attempt 1 -Limit 1 -Result 'retry'
    try {
        if ($null -eq $Kit) { $Kit = Invoke-AllinR1 -Stage 'X' -Cause 'kit' -StopKind 'local' -Action { New-AllinKit -SkillDir $SkillDir -ManifestPath (Join-Path $SkillDir 'model_manifest.json') -OutDir (Join-Path $JobDir 'kit') } }
        $sumTxt = Join-Path $dir 'summary.html.txt'
        Copy-Item -LiteralPath $SummaryHtml -Destination $sumTxt -Force
        $prompt = Expand-AllinTemplate (Get-AllinTemplate 'X1') @{ KIT = $Kit.Name; KIT_BYTES = $Kit.Bytes; KIT_SHA256 = $Kit.Sha256; SUMMARY = 'summary.html.txt'; SUMMARY_BYTES = (Get-Item -LiteralPath $SummaryHtml).Length; SUMMARY_SHA256 = (Get-AllinFileSha256 $SummaryHtml) }
        $r = Invoke-AllinTurn -Settings $Settings -Stage 'X' -Prompt $prompt -Attachments @($Kit.Path, $sumTxt) -JobDir $dir -Page $Page -ContinueLimit $ContinueLimit -TimeoutSec $TimeoutSec
        $b64 = @($r.Outputs | Where-Object { $_.Name -eq 'procedure.xlsx.b64.txt' } | ForEach-Object { $_.Path }) | Select-Object -First 1
        $xr = Restore-AllinXlsx -Marker $r.Marker -B64Path $b64 -TurnDir $dir
        Add-AllinRecovery -Stage 'X' -Cause 'x_failed' -Step 'X1_independent' -Attempt 1 -Limit 1 -Result $(if ($xr.Path) { 'ok' } else { 'failed' }) -Detail $xr.Reason
        return $xr
    } catch {
        $k = Get-AllinStopKind $_
        if ($k -in 'usage_limit', 'signin', 'busy') { throw }
        Add-AllinRecovery -Stage 'X' -Cause 'x_failed' -Step 'X1_independent' -Attempt 1 -Limit 1 -Result 'failed' -Detail $_.Exception.Message
        return [pscustomobject]@{ Path = ''; Reason = (Get-AllinStopMessage -Kind $(if ($k) { $k } else { 'unexpected' }) -Stage 'X' -Detail $_.Exception.Message) }
    }
}

function Get-AllinFrameCheck {
    # B2：保険フレームの枚数（期待は ⌊秒/30⌋+1）で、録画の後半を読めたか確かめる。返すのは {Ok, CoveredSec, Ratio}
    param($FrameSet, [int]$IntervalSec = 30)
    $expect = [int][Math]::Floor($FrameSet.Seconds / $IntervalSec) + 1
    $covered = [Math]::Max(0, ($FrameSet.BaseCount - 1) * $IntervalSec)
    $ratio = if ($FrameSet.Seconds -gt 0) { [Math]::Min(1.0, ($covered + $IntervalSec) / $FrameSet.Seconds) } else { 0 }
    return [pscustomobject]@{ Ok = ($FrameSet.BaseCount -ge ($expect - 1)); Expect = $expect; CoveredSec = $covered; Ratio = $ratio }
}

function Measure-AllinDurationByDecode {
    # B1：長さの欄が無い録画（ブラウザで録った webm など）は、全編を空の出力へ復号して末尾の時刻で測り直す
    param([string]$Ffmpeg, [string]$Source)
    $prev = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    # 同梱の ffmpeg は最小構成で、null の既定の符号器（wrapped_avframe）が無い。小さく縮めた rawvideo で null へ出す
    try { $out = & $Ffmpeg -hide_banner -nostdin -i $Source -an -vf 'scale=32:-2' -c:v rawvideo -f null - 2>&1 | Out-String } finally { $ErrorActionPreference = $prev }
    $m = [regex]::Matches($out, 'time=(\d+):(\d+):(\d+(?:\.\d+)?)')
    if ($m.Count -eq 0) { return 0.0 }
    $g = $m[$m.Count - 1].Groups
    return ([int]$g[1].Value * 3600 + [int]$g[2].Value * 60 + [double]::Parse($g[3].Value, [Globalization.CultureInfo]::InvariantCulture))
}


# ---------------------------------------------------------------- 再開（失敗時方針 まとまり 5。論点 3）
# 同じ録画をもう一度ドロップしたら、前回止まったジョブの、照合済みの文字起こしと分析を使い、済んだ段を飛ばす。まとめと Excel は必ずやり直す。
# 同じ録画とみなすのは、パス・大きさ・更新時刻・アプリの版・区間の割り（芯と重なり）がすべて同じとき。使う物は SHA-256 で確かめ直す。

$script:AllinVersion = ''

function Get-AllinResumeKey {
    param([Parameter(Mandatory = $true)]$Item, [double]$CoreMin, [double]$OverlapSec)
    return [ordered]@{ video = $Item.FullName; bytes = [long]$Item.Length; mtime = $Item.LastWriteTimeUtc.ToString('o'); version = $script:AllinVersion
        core_min = $CoreMin; overlap_sec = $OverlapSec }
}

function Test-AllinResumeKeyEqual($A, $B) {
    if ($null -eq $A -or $null -eq $B) { return $false }
    foreach ($k in 'video', 'bytes', 'mtime', 'version', 'core_min', 'overlap_sec') { if ([string]$A[$k] -ne [string]$B.$k) { return $false } }
    return $true
}

function Find-AllinResumeOutputs {
    # 前回止まったジョブ（result=stopped）を新しい順に探し、鍵と区間の割りが同じなら、照合し直した文字起こし・分析を返す（名前 → パス）。
    # TState（名前 → 作ったときのその区間の文字起こしの状態。統合設計 §3.5）も返す。状態の無い控えの分析は使わない（状態が分からない）
    param([Parameter(Mandatory = $true)]$Key, [Parameter(Mandatory = $true)][string]$PlanSig, [Parameter(Mandatory = $true)][string]$JobsDir, [string]$Exclude = '')
    $found = [ordered]@{}; $from = ''; $tst = @{}
    foreach ($d in @(Get-ChildItem -LiteralPath $JobsDir -Directory -ErrorAction SilentlyContinue | Sort-Object Name -Descending)) {
        if ($Exclude -and $d.FullName -eq $Exclude) { continue }
        $jp = Join-Path $d.FullName 'job.json'
        if (-not (Test-Path -LiteralPath $jp)) { continue }
        $j = $null; try { $j = [IO.File]::ReadAllText($jp, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { continue }
        if (-not (Test-AllinResumeKeyEqual $Key $j.resume_key)) { continue }
        if ([string]$j.result -ne 'stopped') { break }   # 一番新しい同じ録画のジョブが止まっていないなら、再開しない
        if ([string]$j.plan_sig -ne $PlanSig) { break }
        foreach ($p in @($j.resume_outputs.PSObject.Properties)) {
            $path = [string]$p.Value.path; $want = [string]$p.Value.sha256
            $ts = ''; try { $ts = [string]$p.Value.t_state } catch {}
            if ($p.Name -like 'analysis_*' -and -not $ts) { Write-KoseiLog ('再開：前回の {0} は文字起こしの状態の控えが無いので使いません' -f $p.Name) 'WARN'; continue }
            if ($path -and (Test-Path -LiteralPath $path) -and (Get-AllinFileSha256 $path) -eq $want) { $found[$p.Name] = $path; if ($ts) { $tst[$p.Name] = $ts } }
            else { Write-KoseiLog ('再開：前回の {0} は照合が合わない・見つからないので使いません' -f $p.Name) 'WARN' }
        }
        $from = $d.Name
        break
    }
    return [pscustomobject]@{ Outputs = $found; From = $from; TState = $tst }
}

function Save-AllinJobResult {
    # job.json に結果（complete / degraded / stopped）と、回復・縮退・分類の記録、止まった理由を書き足す（§2.6）
    param([Parameter(Mandatory = $true)][string]$JobDir, [Parameter(Mandatory = $true)][string]$Result, $Stop = $null)
    try {
        $jp = Join-Path $JobDir 'job.json'
        $j = [ordered]@{}
        if (Test-Path -LiteralPath $jp) { $j = ConvertTo-AllinHashtable ([IO.File]::ReadAllText($jp, [Text.Encoding]::UTF8) | ConvertFrom-Json) }
        $j['result'] = $Result
        $j['recovery'] = @($script:AllinRecord.recovery); $j['degraded'] = @($script:AllinRecord.degraded); $j['classify'] = @($script:AllinRecord.classify)
        if ($null -ne $Stop) { $j['stop'] = $Stop }
        [IO.File]::WriteAllText($jp, ($j | ConvertTo-Json -Depth 8), $utf8)
    } catch { Write-KoseiLog ('job.json に結果を書けませんでした: ' + $_.Exception.Message) 'WARN' }
}

function Invoke-AllinJob {
    # 録画1本の通し。成功で出力フォルダを返す。止まるときは New-AllinStop の例外を投げる
    param([Parameter(Mandatory = $true)][string]$Video, [Parameter(Mandatory = $true)][string]$JobDir, [Parameter(Mandatory = $true)]$Times, $Purpose = $null)
    $cfg = Get-AllinConfig
    $settings = Get-KoseiSettings
    $item = $null
    try { $item = Get-Item -LiteralPath $Video -ErrorAction Stop } catch { throw (New-AllinStop 'input' $_.Exception.Message) }
    if ($item.PSIsContainer) { throw (New-AllinStop 'input' 'フォルダではなく録画のファイルをドロップしてください') }
    $base = [IO.Path]::GetFileNameWithoutExtension($item.Name)
    # 出力の名前は形に依らず固定（統合設計 §3.1。形で名前を変えると、アプリが Copilot の判断に依存する）
    $outDir = Join-Path $item.DirectoryName ($base + '_まとめ')
    $outDir = Resolve-AllinOutDir -Preferred $outDir
    $script:AllinOutDir = $outDir
    $htmlOut = Join-Path $outDir ('まとめ_{0}.html' -f $base)
    $xlsxOut = Join-Path $outDir ('まとめ_{0}.xlsx' -f $base)
    $ffmpeg = $null
    try { $ffmpeg = Get-FfmpegPath } catch { throw (New-AllinStop 'frames' $_.Exception.Message) }
    $job = [ordered]@{ video = $item.FullName; bytes = $item.Length; started = (Get-Date).ToString('s'); stages = [ordered]@{} }
    # 用途メモは有無と字数だけを控える（本文は S の指示文にだけ入る）
    if ($Purpose) {
        $job.purpose = [ordered]@{ state = $Purpose.State; chars = $Purpose.Chars; reason = $Purpose.Reason; encoding = $Purpose.Encoding }
    }
    $mark = { param($k, $sw) $job.stages[$k] = [Math]::Round($sw.Elapsed.TotalSeconds, 1); $Times[$k] = $job.stages[$k] }
    $saveJob = {
        $job.recovery = @($script:AllinRecord.recovery); $job.degraded = @($script:AllinRecord.degraded); $job.classify = @($script:AllinRecord.classify)
        [IO.File]::WriteAllText((Join-Path $JobDir 'job.json'), ($job | ConvertTo-Json -Depth 8), $utf8)
    }
    # 段ごとの上限（A4：鍵が欠けていたら 0 ではなく既定値。範囲も検める）
    $tlimit = @{}; $climit = @{}
    foreach ($st in 'T', 'A', 'S', 'X') {
        $tlimit[$st] = Get-AllinStageSetting -Config $cfg -Name 'turn_timeout_sec' -Stage $st -Min 60 -Max 86400
        $climit[$st] = Get-AllinStageSetting -Config $cfg -Name 'continue_limit' -Stage $st -Min 0 -Max 200
    }

    # ---- 音声の有無とモデルのリンク（T1。フレームの前に検める）
    $hasAudio = $false
    try { $hasAudio = Test-AllinHasAudio -Ffmpeg $ffmpeg -Source $item.FullName } catch { throw (New-AllinStop 'audio' $_.Exception.Message) }
    $mi = $null
    if ($hasAudio) { $mi = Get-AllinModelInputs -Config $cfg }   # リンクの欠け・形の違いは、ここで model で止まる

    # ---- フレーム（録画全体から1回だけ。簡易フローと同一の一式。B2）
    Write-Host 'フレームを抜き出しています…'
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $fs = $null
    try { $fs = New-AllinFrameSet -Source $item.FullName -FrameDir (Join-Path $JobDir 'frames') -Ffmpeg $ffmpeg }
    catch { throw (New-AllinStop 'frames' $_.Exception.Message -Inner $_.Exception) }
    if ($fs.Seconds -le 0) {
        # B1：長さの欄が無い録画は、全編を復号して末尾の時刻で測り直す（1 回）。それでも 0 なら止まる
        $msr = Measure-AllinDurationByDecode -Ffmpeg $ffmpeg -Source $item.FullName
        Add-AllinClassify 'duration' ([ordered]@{ result = $(if ($msr -gt 0) { 'measured_by_decode' } else { 'unknown' }); seconds = [Math]::Round($msr, 3) })
        if ($msr -le 0) { throw (New-AllinStop 'input' '録画の長さが分かりません') }
        $fs.Seconds = $msr
        $h = [int][Math]::Floor($msr / 3600); $m = [int][Math]::Floor(($msr % 3600) / 60); $sx = [int][Math]::Floor($msr % 60)
        $fs.DurationText = $(if ($h -gt 0) { '{0}時間{1}分{2}秒' -f $h, $m, $sx } else { '{0}分{1}秒' -f $m, $sx })
        Add-AllinRecovery -Stage 'frames' -Cause 'no_duration' -Step 'R1_decode_measure' -Attempt 1 -Limit 1 -Result 'ok'
    }
    # B2：ffmpeg が途中で失敗しても出た分だけで進むので、保険フレームの枚数で後半を読めたか確かめる。足りなければ 1 回やり直し、
    # なお足りなければ、読めた範囲が半分以上なら欠けを申告して進む。半分未満は止まる
    $fc = Get-AllinFrameCheck -FrameSet $fs
    if (-not $fc.Ok) {
        Add-AllinRecovery -Stage 'frames' -Cause 'frames_short' -Step 'R1_reextract' -Attempt 1 -Limit 1 -Result 'retry' -Detail ('保険 {0} 枚（期待 {1}）' -f $fs.BaseCount, $fc.Expect)
        $keepSec = $fs.Seconds; $keepText = $fs.DurationText
        try { Remove-Item -LiteralPath (Join-Path $JobDir 'frames') -Recurse -Force -ErrorAction SilentlyContinue; $fs = New-AllinFrameSet -Source $item.FullName -FrameDir (Join-Path $JobDir 'frames') -Ffmpeg $ffmpeg } catch { throw (New-AllinStop 'frames' $_.Exception.Message -Inner $_.Exception) }
        if ($fs.Seconds -le 0) { $fs.Seconds = $keepSec; $fs.DurationText = $keepText }
        $fc = Get-AllinFrameCheck -FrameSet $fs
        if (-not $fc.Ok) {
            if ($fc.Ratio -lt 0.5) { throw (New-AllinStop 'frames' ('録画の {0} までしか画面を取り出せませんでした（長さ {1}）' -f (Format-AllinClock $fc.CoveredSec), $fs.DurationText)) }
            Add-AllinDegraded -What 'frames_truncated' -Cause 'frames_short' -Recoveries 1 -Detail ('{0} まで' -f (Format-AllinClock $fc.CoveredSec))
            Add-AllinDeficit -Kind 'frames_truncated' -Until (Format-AllinClock $fc.CoveredSec)
        }
    }
    & $mark 'frames' $sw
    $job.material = [ordered]@{ duration = $fs.DurationText; seconds = $fs.Seconds; width = $fs.Width; height = $fs.Height; state = $fs.StateCount; base = $fs.BaseCount; sheet = $fs.SheetCount }
    Write-KoseiLog ("フレーム 状態 {0} 保険 {1} シート {2}（{3:N1} 秒）" -f $fs.StateCount, $fs.BaseCount, $fs.SheetCount, $sw.Elapsed.TotalSeconds) 'INFO'

    # ---- 音声の区間（隣と重なりを持たせる）
    $core = [double]$cfg['segment_core_min']; $ov = [double]$cfg['segment_overlap_sec']
    $plan = Get-AllinSegmentPlan -Seconds $fs.Seconds -CoreMin $core -OverlapSec $ov
    $script:AllinSegRanges = @{}; foreach ($sg in $plan) { $script:AllinSegRanges[$sg.Id] = $sg }
    $job.resume_key = Get-AllinResumeKey -Item $item -CoreMin $core -OverlapSec $ov
    $job.plan_sig = (@($plan | ForEach-Object { '{0}:{1}-{2}' -f $_.Id, $_.Start.ToString('0.###', $inv), $_.End.ToString('0.###', $inv) }) -join ',')
    $job.resume_outputs = [ordered]@{}
    $script:AllinResumable = 0
    $prevRun = Find-AllinResumeOutputs -Key $job.resume_key -PlanSig $job.plan_sig -JobsDir (Split-Path -Parent $JobDir) -Exclude $JobDir
    $reused = $prevRun.Outputs
    if ($reused.Count) {
        Write-Host ('前回止まったところから続けます（前回の結果：{0}。分析は、文字起こしの状態が前回と同じ区間だけ使います）。まとめと Excel は作り直します。' -f (@($reused.Keys) -join '、'))
        Add-AllinClassify 'resume' ([ordered]@{ from = $prevRun.From; reused = @($reused.Keys) })
        $job.resumed_from = $prevRun.From
    }
    # 再開の控えには、その区間の文字起こしの状態（t_state）も残す（統合設計 §3.5）。分析は、作ったときと今とで状態が違えば使わない
    # （画面だけで作った分析を、文字起こしが取れた再ドロップで使い回さない）
    $recordOut = {
        param([string]$Name, [string]$Path, [string]$TState = '')
        $ent = [ordered]@{ path = $Path; sha256 = (Get-AllinFileSha256 $Path) }
        if ($TState) { $ent.t_state = $TState }
        $job.resume_outputs[$Name] = $ent
        $script:AllinResumable = $job.resume_outputs.Count
    }
    $segTState = { param([string]$Sid) if (-not $hasAudio) { 'no_audio' } elseif ($tState.ContainsKey($Sid)) { [string]$tState[$Sid] } else { 'failed' } }
    $sw.Restart()
    $audio = @(); $audioMissing = @()
    if ($hasAudio) {
        Write-Host ('音声を区間に分けています…（{0} 区間）' -f $plan.Count)
        try { $audio = Split-AllinAudio -Ffmpeg $ffmpeg -Source $item.FullName -Seconds $fs.Seconds -OutDir (Join-Path $JobDir 'audio') -CoreMin $core -OverlapSec $ov }   # 配列で返る（@() で包むと入れ子になる）
        catch { throw (New-AllinStop 'audio' $_.Exception.Message -Inner $_.Exception) }
        foreach ($a in $audio) { Remove-Item -LiteralPath $a.Wav -Force -ErrorAction SilentlyContinue }
        # B5：切り出せなかった区間は、その区間だけ文字起こしなしで進む。B6：音声が区間の長さより大幅に短ければ、どこまでかを申告する
        $audioMissing = @($plan | Where-Object { $id = $_.Id; -not @($audio | Where-Object { $_.Id -eq $id }).Count } | ForEach-Object { $_.Id })
        foreach ($id in $audioMissing) { Add-AllinDeficit -Kind 'audio_missing' -Seg $id }
        foreach ($a in $audio) { if ($a.PSObject.Properties['ShortUntil'] -and $a.ShortUntil -gt 0) { Add-AllinDeficit -Kind 'audio_short' -Seg $a.Id -Until (Format-AllinClock $a.ShortUntil) } }
        if ($audio.Count -eq 0) { Write-Host '音声を取り出せませんでした。画面だけで進めます…' }
    } else {
        Write-Host ('音声トラックがありません。画面だけで進めます…（{0} 区間）' -f $plan.Count)
    }
    & $mark 'audio' $sw

    # ---- pack：全体（まとめ役）と区間ごと（分析役）。区間の pack は全体の一式の部分集合＋segment.txt
    $sw.Restart()
    $skillDir = Join-Path $app 'skill'
    $packAll = Invoke-AllinR1 -Stage 'pack' -Cause 'pack_all' -StopKind 'local' -Action { New-AllinPackFromFrames -FrameDir $fs.FrameDir -OutDir (Join-Path $JobDir 'pack_all') -SkillDir $skillDir }
    $segPacks = @{}
    foreach ($seg in $plan) {
        $segTxt = Join-Path $JobDir ('segment_{0}.txt' -f $seg.Id)
        $lines = @(
            ('segment: {0}' -f $seg.Id),
            ('range: {0}-{1} ({2}-{3} s)' -f (Format-AllinClock $seg.Start), (Format-AllinClock $seg.End), $seg.Start.ToString('0.000', $inv), $seg.End.ToString('0.000', $inv)),
            ('core: {0}-{1} ({2}-{3} s)' -f (Format-AllinClock $seg.CoreStart), (Format-AllinClock $seg.CoreEnd), $seg.CoreStart.ToString('0.000', $inv), $seg.CoreEnd.ToString('0.000', $inv)),
            ('overlap_sec: {0}' -f $seg.OverlapSec),
            ('segments: {0}' -f $plan.Count)
        )
        $segDir = Join-Path $JobDir ('pack_' + $seg.Id)
        [IO.Directory]::CreateDirectory($segDir) | Out-Null
        $segFile = Join-Path $segDir 'segment.txt'
        [IO.File]::WriteAllText($segFile, ($lines -join "`n") + "`n", $utf8)
        $names = Select-AllinSegmentFrames -FrameSet $fs -Start $seg.Start -End $seg.End
        $pk = Invoke-AllinR1 -Stage 'pack' -Cause ('pack_' + $seg.Id) -StopKind 'local' -Action { New-AllinPackFromFrames -FrameDir $fs.FrameDir -Names $names -OutDir $segDir -SkillDir $skillDir -Extra @($segFile) -Prefix ('pack_' + $seg.Id) }
        $counts = @{ state = 0; base = 0; sheet = 0 }
        foreach ($n in $names) { if ($n -like 'state_*') { $counts.state++ } elseif ($n -like 'base_*') { $counts.base++ } else { $counts.sheet++ } }
        $segPacks[$seg.Id] = [pscustomobject]@{ Pack = $pk; Counts = $counts }
        Remove-Item -LiteralPath $segTxt -Force -ErrorAction SilentlyContinue
    }
    & $mark 'pack' $sw

    # ---- ジョブ表（段・区間・添付・期待する出力）。Phase 1 は上から1つずつ。Phase 2 はこの表を最大4に配る
    $table = @()
    if ($hasAudio -and $audio.Count) { $table += [pscustomobject]@{ Stage = 'T'; Seg = ''; Expect = @($audio | ForEach-Object { 'transcript_{0}.txt' -f $_.Id }) } }
    foreach ($seg in $plan) { $table += [pscustomobject]@{ Stage = 'A'; Seg = $seg.Id; Expect = @('analysis_{0}.md' -f $seg.Id) } }
    $table += [pscustomobject]@{ Stage = 'S'; Seg = ''; Expect = @('summary.html') }
    $table += [pscustomobject]@{ Stage = 'X'; Seg = ''; Expect = @('procedure.xlsx.b64.txt') }
    $job.table = @($table | ForEach-Object { '{0}{1} -> {2}' -f $_.Stage, $(if ($_.Seg) { ':' + $_.Seg } else { '' }), ($_.Expect -join ',') })
    $job.attach = [ordered]@{}
    & $saveJob

    $page = $null
    $got = @{}      # 宣言名 → 回収したパス
    $sPage = $null
    $nA = 0
    $tState = @{}   # 区間 → ok / partial / failed / empty / no_audio（文字起こしの状態。T8・T9）
    $aMissing = @()
    $xReason = ''
    $script:AllinTranscriptCount = 0
    $segOf = @{}; foreach ($sg in $plan) { $segOf[$sg.Id] = $sg }
    foreach ($a in $audioMissing) { $tState[$a] = 'failed' }
    foreach ($e in $table) {
        $turnDir = Join-Path $JobDir ('turn_' + $e.Stage + $(if ($e.Seg) { '_' + $e.Seg } else { '' }))
        $sw.Restart()
        $attach = @(); $prompt = ''; $record = ''; $reuse = $false; $usePage = $page; $skipTurn = $false
        $key = $e.Stage + $(if ($e.Seg) { '_' + $e.Seg } else { '' })
        if ($e.Stage -eq 'A' -and $segPacks[$e.Seg].Counts.state -eq 0 -and $segPacks[$e.Seg].Counts.base -eq 0) {
            # B8：区間のフレームが 0 枚。空の材料から「操作なし」の分析を作らせない
            Add-AllinDeficit -Kind 'no_frames' -Seg $e.Seg
            $aMissing += $e.Seg
            continue
        }
        switch ($e.Stage) {
            'T' {
                $tAudio = @($audio | Where-Object { -not $reused.Contains(('transcript_{0}.txt' -f $_.Id)) })
                foreach ($a in $audio) {
                    $n = 'transcript_{0}.txt' -f $a.Id
                    if ($reused.Contains($n)) {
                        $rts = [string]$prevRun.TState[$n]; if ($rts -notin 'ok', 'empty') { $rts = 'ok' }
                        $tState[$a.Id] = $rts; $got[$n] = $reused[$n]; & $recordOut $n $reused[$n] $rts
                    }
                }
                if ($tAudio.Count -eq 0) {
                    Write-Host '文字起こしは、前回の結果を使います。'
                    foreach ($a in $audio) { if ($tState[$a.Id] -eq 'empty') { Add-AllinDeficit -Kind 'transcript_empty' -Seg $a.Id } }
                    $skipTurn = $true; break   # switch の中の continue は foreach に効かないので、印を立てて switch を抜ける
                }
                Write-Host ('文字起こしをしています…（{0} 区間）' -f $tAudio.Count)
                $kit = Invoke-AllinR1 -Stage 'T' -Cause 'kit' -StopKind 'local' -Action { New-AllinKit -SkillDir $skillDir -ManifestPath $(if ([IO.Path]::IsPathRooted([string]$cfg['model']['manifest'])) { [string]$cfg['model']['manifest'] } else { Join-Path $app ([string]$cfg['model']['manifest']) }) -OutDir (Join-Path $JobDir 'kit') }
                $tPrompt = { param($aud) Expand-AllinTemplate (Get-AllinTemplate 'T') @{
                    KIT = $kit.Name; KIT_BYTES = $kit.Bytes; KIT_SHA256 = $kit.Sha256; MODEL_PARAGRAPH = $mi.Paragraph; SETUP_NOTE = $mi.SetupNote; SETUP_DIR = $mi.SetupDir
                    AUDIO_COUNT = @($aud).Count; AUDIO_LIST = ((@($aud) | ForEach-Object { Split-Path -Leaf $_.Attachment }) -join '、'); OVERLAP = $ov; EXPECT = ((@($aud) | ForEach-Object { $_.Id }) -join ',')
                } }
                $attach = @($kit.Path) + @($mi.Attachments) + @($tAudio | ForEach-Object { $_.Attachment })
                $prompt = & $tPrompt $tAudio
            }
            'A' {
                $nA++
                $an = 'analysis_{0}.md' -f $e.Seg
                $nowTs = & $segTState $e.Seg
                if ($reused.Contains($an)) {
                    $prevTs = [string]$prevRun.TState[$an]
                    if ($prevTs -eq $nowTs) {
                        Write-Host ('分析 {0}/{1}（前回の結果を使います）' -f $nA, $plan.Count)
                        $got[$an] = $reused[$an]; & $recordOut $an $reused[$an] $nowTs
                        $skipTurn = $true; break
                    }
                    Add-AllinClassify 'resume_skip' ([ordered]@{ name = $an; reason = 'transcript_state_changed'; before = $prevTs; now = $nowTs })
                }
                Write-Host ('分析 {0}/{1}' -f $nA, $plan.Count)
                $seg = $segOf[$e.Seg]
                $sp = $segPacks[$e.Seg]
                $attach = @($sp.Pack.PartPaths)
                $trName = 'transcript_{0}.txt' -f $e.Seg
                if ($got.ContainsKey($trName)) {
                    $attach += $got[$trName]; $trText = $trName + '（録画の先頭からの時刻。先頭の1行に区間の範囲と重なり）'
                    if ($tState[$e.Seg] -eq 'partial') { $trText += '。この区間の文字起こしは途中までです（先頭の行に、どこまでかを書いています）。それより後は画面の内容だけで進め、発話に頼る内容は要確認に回してください' }
                    if ($tState[$e.Seg] -eq 'empty') { $trText += '。この区間は、発話を認識できなかったか、無音でした（発話が無かったと決めつけない）' }
                }
                elseif (-not $hasAudio) { $trText = 'なし（音声トラックの無い録画です。画面の内容だけで進めてください）' }
                else { $trText = 'なし（この区間の文字起こしは取得に失敗しました。発話が無かったという意味ではありません。画面の内容だけで進め、発話に頼る内容は要確認に回してください）' }
                $prompt = Expand-AllinTemplate (Get-AllinTemplate 'A') @{
                    SEG = $e.Seg; PARTS = (($sp.Pack.Parts | ForEach-Object { '- ' + $_ }) -join "`r`n"); BYTES = $sp.Pack.ZipBytes.ToString('N0', $inv); SHA256 = $sp.Pack.Sha256
                    TRANSCRIPT = $trText; VIDEO_NAME = $item.Name; DURATION = $fs.DurationText
                    RANGE = ('{0}〜{1}' -f (Format-AllinClock $seg.Start), (Format-AllinClock $seg.End)); CORE = ('{0}〜{1}' -f (Format-AllinClock $seg.CoreStart), (Format-AllinClock $seg.CoreEnd)); OVERLAP = $seg.OverlapSec
                    STATE_COUNT = $sp.Counts.state; BASE_COUNT = $sp.Counts.base; SHEET_COUNT = $sp.Counts.sheet
                }
            }
            'S' {
                # AN1：全区間で分析が欠けたら止める（どこかが根本から壊れている）
                if ($plan.Count -gt 0 -and $aMissing.Count -ge $plan.Count) { throw (New-AllinStop 'role_failed' '全区間の分析が欠けました' -Data @{ Stage = 'A'; Reason = 'all_analysis_missing' }) }
                Write-Host 'まとめを作っています…'
                $attach = @($packAll.PartPaths)
                $anaNames = @(); $trNames = @()
                foreach ($seg in $plan) {
                    # 分析は .md だが、添付はすべて .txt にそろえる（file_input_fallback は text/plain。設計 §4.1）
                    $src = $got[('analysis_{0}.md' -f $seg.Id)]
                    if ($src) {
                        $dst = Join-Path $turnDir ('analysis_{0}.md.txt' -f $seg.Id)
                        [IO.Directory]::CreateDirectory($turnDir) | Out-Null
                        Invoke-AllinR1 -Stage 'S' -Cause 'copy_analysis' -StopKind 'local' -Action { Copy-Item -LiteralPath $src -Destination $dst -Force }
                        $attach += $dst; $anaNames += (Split-Path -Leaf $dst)
                    }
                    $tn = 'transcript_{0}.txt' -f $seg.Id
                    if ($got.ContainsKey($tn)) { $attach += $got[$tn]; $trNames += $tn }
                }
                $script:AllinTranscriptCount = $trNames.Count
                $segLines = @($plan | ForEach-Object { '  - {0}：{1}〜{2}（芯 {3}〜{4}、重なり {5} 秒）' -f $_.Id, (Format-AllinClock $_.Start), (Format-AllinClock $_.End), (Format-AllinClock $_.CoreStart), (Format-AllinClock $_.CoreEnd), $_.OverlapSec })
                $prompt = Expand-AllinTemplate (Get-AllinTemplate 'S') @{
                    PARTS = (($packAll.Parts | ForEach-Object { '- ' + $_ }) -join "`r`n"); BYTES = $packAll.ZipBytes.ToString('N0', $inv); SHA256 = $packAll.Sha256
                    ANALYSES = $(if ($anaNames.Count) { ($anaNames -join '、') + $(if ($aMissing.Count) { '（区間 ' + ($aMissing -join '・') + ' の分析はありません。その区間は、梱包のフレームと文字起こしから直接読んでください）' } else { '' }) } else { 'なし' })
                    # 文字起こしが全区間取れなかったとき（統合設計 §3.5）：画面だけで作れるかは、まとめ役が判断する。成り立たなければ no_speech_material で止まる
                    TRANSCRIPTS = $(if ($trNames.Count) { ($trNames -join '、') + '（録画の先頭からの時刻）' } elseif (-not $hasAudio) { 'なし（音声トラックの無い録画です。画面の内容だけで作り、その旨を概要に書いてください）' } else { 'なし（文字起こしの取得に失敗しました。発話が無かったという意味ではありません。フレームと分析から、内容の骨格（操作の順序、表示された資料の内容）が確認できるなら、画面の内容だけで作り、その旨を概要に書いてください。話し合いが中心で、画面だけでは内容が成り立たないなら、作らずに python3 <作業>/allin/all/allin_out.py S --fail no_speech_material の 1 行を貼ってください）' })
                    VIDEO_NAME = $item.Name; DURATION = $fs.DurationText; STATE_COUNT = $fs.StateCount; BASE_COUNT = $fs.BaseCount; SHEET_COUNT = $fs.SheetCount
                    SEGMENTS = ($segLines -join "`r`n"); BASENAME = $base
                }
                # 欠けの申告（§2.4）：まとめより前に分かった欠けを、決まった文で指示文の最後（用途メモの前）に足す
                $prompt = Add-AllinDeficitParagraph -Prompt $prompt -Config $cfg
                # 用途メモ（任意）：置き換えの後に、本文をそのまま最後へ付ける（メモの中の {{…}} などは置き換えない）
                $pn = Add-AllinPurposeNote -Prompt $prompt -Note $Purpose
                $prompt = $pn.Prompt; $record = $pn.Record
            }
            'X' {
                Write-Host 'Excel にしています…'
                $prompt = Get-AllinTemplate 'X'
                $reuse = $true; $usePage = $sPage
            }
        }
        if ($skipTurn) { & $saveJob; continue }
        $mb = 0.0; foreach ($f in $attach) { $mb += (Get-Item -LiteralPath $f).Length / 1MB }
        $script:AllinCurrentStage = $e.Stage
        $job.attach[$key] = [ordered]@{ files = $attach.Count; mb = [Math]::Round($mb, 1) }
        & $saveJob
        Write-KoseiLog ("段 {0} 開始 添付 {1} 本 {2:N1} MB" -f $key, $attach.Count, $mb) 'INFO'
        $r = $null
        try {
            $redeclare = Get-AllinRedeclareText -Stage $e.Stage -Seg $e.Seg
            $r = Invoke-AllinTurnWithRetry -Key $key -Stage $e.Stage -Reuse:$reuse -Invoke {
                $tr = Invoke-AllinTurn -Settings $settings -Stage $e.Stage -Prompt $prompt -Attachments $attach -JobDir $turnDir -Page $usePage -Reuse:$reuse -ContinueLimit $climit[$e.Stage] -TimeoutSec $tlimit[$e.Stage] -PromptRecord $record -RedeclareText $redeclare
                if ($e.Stage -eq 'S') { Test-AllinSummaryHtml -Outputs $tr.Outputs }   # S2：途中で切れた HTML は、まとめの失敗として往復をやり直す
                $miss = @($e.Expect | Where-Object { $n = $_; -not @($tr.Outputs | Where-Object { $_.Name -eq $n }).Count })
                if ($miss.Count -and $e.Stage -ne 'T') { throw (New-AllinStop 'output_missing' ("{0}: 期待した出力が宣言にありません: {1}" -f $key, ($miss -join ',')) -Data @{ Stage = $e.Stage }) }
                $tr
            }
        } catch {
            $sk = Get-AllinStopKind $_
            $rs = ''; try { $rs = [string]$_.Exception.Data['AllinData'].Reason } catch {}
            $degradable = (Test-AllinDegradable -Kind $sk -Reason $rs)
            & $mark $key $sw; & $saveJob
            if ($degradable -and $e.Stage -eq 'T') {
                # T7：文字起こしが 1 区間も取れない → 画面だけで分析まで進む。画面だけで成り立つかは、まとめ役が判断する（統合設計 §3.5）
                Add-AllinDegraded -What 'transcript_all_failed' -Cause $(if ($sk) { $sk } else { 'unexpected' }) -Recoveries $script:AllinRecord.recovery.Count -Detail $_.Exception.Message
                foreach ($a in $audio) { $tn = 'transcript_{0}.txt' -f $a.Id; if (-not $got.ContainsKey($tn)) { $tState[$a.Id] = 'failed'; Add-AllinDeficit -Kind 'transcript_failed' -Seg $a.Id } }
                continue
            }
            if ($degradable -and $e.Stage -eq 'A') {
                # AN1：その区間は分析なしで進む（まとめ役が全体の梱包のフレームと文字起こしから直接読む）
                Add-AllinDegraded -What 'analysis_missing' -Segment $e.Seg -Cause $sk -Recoveries $script:AllinRecord.recovery.Count -Detail $_.Exception.Message
                $aMissing += $e.Seg; Add-AllinDeficit -Kind 'analysis_missing' -Seg $e.Seg
                continue
            }
            if ($degradable -and $e.Stage -eq 'X') { $xReason = Get-AllinStopMessage -Kind $sk -Stage 'X' -Reason $rs; continue }
            throw
        }
        if ($e.Stage -ne 'X') { $page = $r.Page }
        if ($e.Stage -eq 'S') { $sPage = $r.Page }
        foreach ($o in @($r.Outputs)) { $got[$o.Name] = $o.Path }
        if ($e.Stage -eq 'T') {
            # T5・T6・T8：取れた分で進む。欠けた区間は、その区間だけの文字起こしを 1 回やり直す（R7 の枠の内）。それでも欠ければ申告
            $md = $r.Marker.Data
            # 文字起こしの実測（0.5.0 の実機確認で DeNA 版と Haas を比べるため。§ 報告書「モデルの比べ方」）：driver.log と job.json に残す
            try {
                $asr = [ordered]@{ model = [string]$md.model; segmenter = [string]$md.segmenter; sherpa_onnx = [string]$md.sherpa_onnx; load_s = $md.load_s; rtf = $md.rtf; decode_s = $md.decode_s; audio_s = $md.audio_s; vm_hwm_kb = $md.vm_hwm_kb; pieces = $md.pieces; turn_s = [Math]::Round($sw.Elapsed.TotalSeconds, 1) }
                $job.asr = $asr
                Add-AllinClassify 'asr' $asr
            } catch { Write-KoseiLog ('文字起こしの実測を記録できませんでした: ' + $_.Exception.Message) 'WARN' }
            $partial = @(); $zero = @()
            try { $partial = @($md.partial) | Where-Object { $_ } } catch {}
            try { foreach ($pr in $md.segment_stats.PSObject.Properties) { if ([int]$pr.Value.chars -eq 0) { $zero += $pr.Name } } } catch {}
            foreach ($a in $audio) {
                $n = 'transcript_{0}.txt' -f $a.Id
                if (-not $got.ContainsKey($n)) { $tState[$a.Id] = 'failed' }
                elseif ($partial -contains $a.Id) { $tState[$a.Id] = 'partial' }
                elseif ($zero -contains $a.Id) { $tState[$a.Id] = 'empty' }
                else { $tState[$a.Id] = 'ok' }
                # 前回の結果を使った区間は、前回の状態のまま（この往復の印には載らない）
                if ($reused.Contains($n) -and $got[$n] -eq $reused[$n]) { $rts = [string]$prevRun.TState[$n]; $tState[$a.Id] = $(if ($rts -in 'ok', 'empty') { $rts } else { 'ok' }) }
            }
            $lack =@($audio | Where-Object { $tState[$_.Id] -eq 'failed' })
            if ($lack.Count -and $script:AllinR7Count -lt (Get-AllinRecoveryLimit 'turn_retry_job' -Min 0 -Max 20)) {
                $script:AllinR7Count++
                Write-Host ('  （文字起こしが取れなかった区間 {0} を、その区間だけでやり直しています）' -f (($lack | ForEach-Object { $_.Id }) -join '・'))
                Add-AllinRecovery -Stage 'T' -Cause 'transcript_missing' -Step 'R7_turn_retry_missing' -Attempt 1 -Limit 1 -Result 'retry' -Detail (($lack | ForEach-Object { $_.Id }) -join ',')
                try {
                    $r2 = Invoke-AllinTurn -Settings $settings -Stage 'T' -Prompt (& $tPrompt $lack) -Attachments (@($kit.Path) + @($mi.Attachments) + @($lack | ForEach-Object { $_.Attachment })) -JobDir (Join-Path $JobDir 'turn_T_retry') -Page $page -ContinueLimit $climit['T'] -TimeoutSec $tlimit['T'] -RedeclareText $redeclare
                    $page = $r2.Page
                    foreach ($o in @($r2.Outputs)) { $got[$o.Name] = $o.Path }
                } catch { Write-KoseiLog ('欠けた区間の文字起こしのやり直しに失敗: ' + $_.Exception.Message) 'WARN' }
                foreach ($a in $lack) { if ($got.ContainsKey(('transcript_{0}.txt' -f $a.Id))) { $tState[$a.Id] = 'ok' } }
            }
            foreach ($a in $audio) {
                switch ($tState[$a.Id]) {
                    'failed' { Add-AllinDeficit -Kind 'transcript_failed' -Seg $a.Id; Add-AllinDegraded -What 'transcript_missing' -Segment $a.Id -Cause 'missing' }
                    'partial' { Add-AllinDeficit -Kind 'transcript_partial' -Seg $a.Id; Add-AllinDegraded -What 'transcript_partial' -Segment $a.Id -Cause 'run_failed' }
                    'empty' { Add-AllinDeficit -Kind 'transcript_empty' -Seg $a.Id }
                }
            }
        }
        if ($e.Stage -eq 'T') { foreach ($a in $audio) { $n = 'transcript_{0}.txt' -f $a.Id; if ($got.ContainsKey($n) -and $tState[$a.Id] -in 'ok', 'empty' -and -not $job.resume_outputs.Contains($n)) { & $recordOut $n $got[$n] ([string]$tState[$a.Id]) } } }
        if ($e.Stage -eq 'A') { $an = 'analysis_{0}.md' -f $e.Seg; if ($got.ContainsKey($an)) { & $recordOut $an $got[$an] (& $segTState $e.Seg) } }
        if ($e.Stage -eq 'S') {
            Test-AllinNoticeInHtml -HtmlPath $got['summary.html']
            # 見立てた形（統合設計 §3.3）：記録にだけ残す。無い・不正でも止めず、やり直さず、画面にも出さない
            $form = Get-AllinSummaryForm -HtmlPath $got['summary.html']
            $job.form = $form
            Add-AllinClassify 'form' ([ordered]@{ value = $form })
        }
        if ($e.Stage -eq 'X') {
            # Copilot はダウンロードで Office の docProps/core.xml を書き換える（実測 2026-11-27）ので、Excel は
            # Base64 の写しで受ける。写しは宣言と照合済み。戻した中身を印の xlsx の大きさと SHA-256 で照合する。
            $xr = Restore-AllinXlsx -Marker $r.Marker -B64Path $got['procedure.xlsx.b64.txt'] -TurnDir $turnDir
            if ($xr.Path) { $got['procedure.xlsx'] = $xr.Path } else { $xReason = $xr.Reason }
        }
        & $mark $key $sw
        & $saveJob
    }

    # ---- X-1：Excel 化が失敗したら、まとめの会話から独立した新しい会話で 1 回だけやり直す（論点 7）
    if (-not $got.ContainsKey('procedure.xlsx') -and $got.ContainsKey('summary.html')) {
        if (-not $xReason) { $xReason = 'Excel を回収できませんでした' }
        $x1 = Invoke-AllinXIndependent -Settings $settings -Page $page -JobDir $JobDir -SummaryHtml $got['summary.html'] -Kit $(if ($kit) { $kit } else { $null }) -SkillDir $skillDir -Cfg $cfg -ContinueLimit $climit['X'] -TimeoutSec $tlimit['X']
        if ($x1.Path) { $got['procedure.xlsx'] = $x1.Path; $xReason = '' } else { $xReason = $xReason + $(if ($x1.Reason) { '／独立の会話でも：' + $x1.Reason } else { '' }) }
    }

    # ---- 回収した Excel の確認（開ける・画像の枚数が HTML の図と同じ・目盛線なし）。合わない Excel は出さない（X2）
    $htmlOut = Copy-AllinOutput -Src $got['summary.html'] -Dest $htmlOut
    $xlsxPlaced = ''
    if ($got.ContainsKey('procedure.xlsx')) {
        $v = Test-AllinXlsx -XlsxPath $got['procedure.xlsx'] -HtmlPath $got['summary.html']
        $job.verify = $v
        Write-KoseiLog ("Excel の確認 ok={0} pictures={1} figures={2} gridOff={3} reason={4}" -f $v.Ok, $v.Pictures, $v.Figures, $v.GridOff, $v.Reason) 'INFO'
        if ($v.Ok) { $xlsxPlaced = Copy-AllinOutput -Src $got['procedure.xlsx'] -Dest $xlsxOut }
        else { $xReason = Get-AllinStopMessage -Kind 'excel_check' -Detail $v.Reason }
    }
    if (-not $xlsxPlaced) {
        Add-AllinDegraded -What 'excel_missing' -Cause 'x_failed' -Recoveries $script:AllinRecord.recovery.Count -Detail $xReason
        [void]$script:AllinLateDeficits.Add(('Excel を作れませんでした（{0}）。まとめ（HTML）だけを置きました。' -f $xReason))
    }
    $job.output = [ordered]@{ dir = $outDir; html = $htmlOut; xlsx = $xlsxPlaced }
    & $saveJob
    return [pscustomobject]@{ Dir = $outDir; Degraded = (($script:AllinDeficits.Count + $script:AllinLateDeficits.Count) -gt 0) }
}

# ---------------------------------------------------------------- 入口
$Paths = @($Paths | Where-Object { $_ })
if ($Paths.Count -eq 0) {
    Write-Host '録画のファイルを「ここに録画をドロップ.bat」にドロップしてください。'
    exit 2
}
# 用途メモ：起動に使った bat の隣の 用途メモ.txt（Launch-Allin.ps1 が場所を渡す）。受け取ったら変数は消し、録画ごとに同じメモを使う
$purposeFile = ''
$pv = Get-Variable -Name AllinPurposeFile -Scope Global -ErrorAction SilentlyContinue
if ($pv) { $purposeFile = [string]$pv.Value; Remove-Variable -Name AllinPurposeFile -Scope Global -ErrorAction SilentlyContinue }
$purpose = Read-AllinPurposeNote -Path $purposeFile
$exitCode = 0
$stopAll = ''; $notStarted = @()
foreach ($video in $Paths) {
    # A6：利用上限で止まったら、残りの録画は始めない（同じ上限に当たるだけなので、フレーム・音声・梱包もしない）
    if ($stopAll) { $notStarted += $video; continue }
    Reset-AllinRecord
    $t0 = Get-Date
    $name = Split-Path -Leaf $video
    $safe = ([IO.Path]::GetFileNameWithoutExtension($name) -replace '[^\w\-]', '_')
    if ($safe.Length -gt 40) { $safe = $safe.Substring(0, 40) }
    $jobDir = Join-Path (Get-KoseiSubDir 'jobs') ((Get-Date).ToString('yyyyMMdd_HHmmss') + '_' + $safe)
    [IO.Directory]::CreateDirectory($jobDir) | Out-Null
    $log = Join-Path $jobDir 'driver.log'
    Set-AllinLogPath $log
    $ver = ''; try { $ver = ([IO.File]::ReadAllText((Join-Path $app 'VERSION'))).Trim() } catch {}
    Write-KoseiLog ("ジョブ開始 video={0} app={1} version={2}" -f $video, $app, $ver) 'INFO'
    $script:AllinVersion = $ver; $script:AllinResumable = 0
    Write-KoseiLog ("分類 what=purpose_note state={0} chars={1} reason={2} {3}" -f $purpose.State, $purpose.Chars, $(if ($purpose.Reason) { $purpose.Reason } else { '-' }), $purpose.LogDetail) 'INFO'
    Write-Host ''
    Write-Host ('「{0}」を受け付けました。' -f $name)
    if ($purpose.State -eq 'unreadable') { Write-Host '用途メモ.txt を読み取れませんでした。メモなしで、読み取れなかったことをまとめに書いて進めます。' }
    $times = [ordered]@{}
    $script:AllinOutDir = ''; $script:AllinNotices.Clear(); $script:AllinMidJob = $false; $script:AllinCurrentStage = ''; $script:AllinR7Count = 0
    $script:AllinDeficits.Clear(); $script:AllinLateDeficits.Clear()
    $entered = $false
    try {
        # C1：同じ Edge のプロファイルを違うポートで使う別のジョブがあれば、終わるまで待つ
        Enter-AllinEdgeProfile -Settings (Get-KoseiSettings); $entered = $true
        $res = Invoke-AllinJob -Video $video -JobDir $jobDir -Times $times -Purpose $purpose
        $outDir = $res.Dir
        Save-AllinJobResult -JobDir $jobDir -Result $(if ($res.Degraded) { 'degraded' } else { 'complete' })
        $items = @($script:AllinDeficits) + @($script:AllinLateDeficits)
        $oldNotice = Join-Path $outDir ('注意_{0}.txt' -f [IO.Path]::GetFileNameWithoutExtension($name))
        if (-not ($items.Count -or $script:AllinNotices.Count) -and (Test-Path -LiteralPath $oldNotice)) {
            # 前回止まったときの注意のファイルが残っていれば消す（今回は欠けなく完了した。古い停止の知らせを残さない）
            Remove-Item -LiteralPath $oldNotice -Force -ErrorAction SilentlyContinue
            Write-KoseiLog ('前回の注意のファイルを消しました: ' + $oldNotice) 'INFO'
        }
        if ($items.Count -or $script:AllinNotices.Count) {
            $head = if ($items.Count) { '「{0}」は、一部が欠けたまま作成しました。欠けた所は次のとおりです（成果物の中にも同じ文を載せるよう指示しています）。' -f $name } else { '「{0}」の処理で、次のことがありました。' -f $name }
            $null = Write-AllinNotice -OutDir $outDir -Base ([IO.Path]::GetFileNameWithoutExtension($name)) -Lines (@($head, '') + @($items | ForEach-Object { '・' + $_ }) + @($script:AllinNotices | ForEach-Object { '・' + $_ }) + @('', ('ログ：' + $log)))
        }
        $sec = ((Get-Date) - $t0).TotalSeconds
        Write-KoseiLog ("ジョブ完了 result={3} seconds={0:N1} out={1} stages={2}" -f $sec, $outDir, (($times.Keys | ForEach-Object { '{0}={1}' -f $_, $times[$_] }) -join ' '), $(if ($res.Degraded) { 'degraded' } else { 'complete' })) 'INFO'
        if ($res.Degraded) {
            Write-Host ('できました（一部欠けあり）：{0}（所要 {1}）' -f $outDir, (Format-AllinElapsed $sec))
            foreach ($it in $items) { Write-Host ('  ・' + $it) }
            if ($exitCode -eq 0) { $exitCode = 3 }   # 0 完了／1 停止／2 引数なし／3 一部欠けて完了
        } else {
            Write-Host ('できました：{0}（所要 {1}）' -f $outDir, (Format-AllinElapsed $sec))
        }
        try {
            $ep = Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $outDir) -PassThru
            Write-KoseiLog ("出力フォルダを開きました pid={0} {1}" -f $ep.Id, $outDir) 'INFO'
        } catch { Write-KoseiLog ("エクスプローラーを開けませんでした: " + $_.Exception.Message) 'WARN' }
    } catch {
        $exitCode = 1
        $kind = Get-AllinStopKind $_
        $ex = $_.Exception
        $detail = ''; $data = $null
        $e2 = $ex
        while ($e2) { if ($e2.Data -and $e2.Data.Contains('AllinStop')) { $detail = [string]$e2.Data['AllinDetail']; $data = $e2.Data['AllinData']; break }; $e2 = $e2.InnerException }
        if (-not $kind) { $kind = 'unexpected'; $detail = $ex.Message }
        $stage = ''; $reason = ''
        if ($data) { try { $stage = [string]$data.Stage; $reason = [string]$data.Reason } catch {} }
        if (-not $stage -and $script:AllinCurrentStage) { $stage = $script:AllinCurrentStage }
        $msg = Get-AllinStopMessage -Kind $kind -Stage $stage -Reason $reason -Detail $detail
        $nrec = $script:AllinRecord.recovery.Count
        Write-KoseiLog ("止まりました kind={0} stage={1} reason={2} recoveries={6} detail={3} error={4} at={5}" -f $kind, $stage, $reason, $detail, $ex.Message, $_.ScriptStackTrace, $nrec) 'ERROR'
        Save-AllinJobResult -JobDir $jobDir -Result 'stopped' -Stop ([ordered]@{ kind = $kind; stage = $stage; reason = $reason; detail = $detail; recoveries = $nrec; resumable = ($script:AllinResumable -gt 0) })
        Write-Host ('止まりました：{0}' -f $msg)
        # no_speech_material（統合設計 §3.5）：分析は画面だけで作った物なので、文字起こしが取れれば作り直す
        $againText = $(if ($reason -eq 'no_speech_material') { 'もう一度ドロップすると、文字起こしからやり直します（文字起こしが取れた区間は、分析も作り直します）。' } elseif ($script:AllinResumable -gt 0) { 'もう一度ドロップすると、文字起こしと分析は済んだ所から続けます（まとめと Excel は作り直します）。' } else { 'もう一度ドロップすると、最初からやり直します。' })
        if ($script:AllinResumable -gt 0 -or $reason -eq 'no_speech_material') { Write-Host ('  ' + $againText) }
        Write-Host ('ログ：{0}' -f $log)
        # 止まったときも、録画の隣（または代わりの置き場）に注意のファイルを置く。窓は終了と同時に閉じるので、後から見られるのはここだけ
        if ($script:AllinOutDir) {
            $steps = @($script:AllinRecord.recovery | ForEach-Object { '{0} {1} {2}/{3} {4}' -f $_['cause'], $_['step'], $_['attempt'], $_['limit'], $_['result'] })
            $lines = @(('「{0}」の処理は、途中で止まりました。' -f $name), '', ('止まった理由：{0}' -f $msg))
            if ($stage) { $lines += ('止まった段：{0}' -f $(if ($script:AllinStageName.ContainsKey($stage)) { $script:AllinStageName[$stage] } else { $stage })) }
            $tot = 0; foreach ($rv in $script:AllinRecord.recovery) { $tot += [int]$rv['attempt'] }
            $lines += ('やり直した回数：{0} 回' -f $tot)
            if ($steps.Count) { $lines += @($steps | ForEach-Object { '  ・' + $_ }) }
            if ($script:AllinNotices.Count) { $lines += ''; $lines += @($script:AllinNotices | ForEach-Object { '・' + $_ }) }
            $lines += ''; $lines += $againText; $lines += ('ログ：' + $log)
            $null = Write-AllinNotice -OutDir $script:AllinOutDir -Base ([IO.Path]::GetFileNameWithoutExtension($name)) -Lines $lines
        }
        if ($kind -eq 'usage_limit') { $stopAll = $kind }
    } finally {
        if ($entered) { Exit-AllinEdgeProfile }
    }
}
if ($notStarted.Count) {
    Write-Host ''
    Write-Host ('利用上限に当たったため、残りの {0} 本は始めませんでした（未着手）：' -f $notStarted.Count)
    foreach ($v in $notStarted) { Write-Host ('  ・' + (Split-Path -Leaf $v)) }
    Write-KoseiLog ("未着手 reason={0} count={1} videos={2}" -f $stopAll, $notStarted.Count, (($notStarted | ForEach-Object { Split-Path -Leaf $_ }) -join '|')) 'WARN'
}
exit $exitCode
