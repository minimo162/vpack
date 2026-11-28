# allin：音声を区間に分ける（設計 §3 の 2）。区間は隣と重なりを持たせる。
# 区間 k は [k×芯 − 重なり, (k+1)×芯 + 重なり] を録画の長さで切り詰めた範囲。芯より短い録画は1区間。
# wav（16 kHz・モノラル・s16）にするのは、サンドボックス側が標準ライブラリだけで読めるため。
# 添付の名前は audio_Pnn_<開始秒>.wav.b64.txt（allin_t.py がこの名前から開始秒を取る）。

function Get-AllinSegmentPlan {
    param([Parameter(Mandatory = $true)][double]$Seconds, [double]$CoreMin = 12, [double]$OverlapSec = 30)
    if ($Seconds -le 0) { throw '録画の長さが分かりません。' }
    $core = $CoreMin * 60.0
    $n = [int][Math]::Max(1, [Math]::Ceiling($Seconds / $core))
    $list = @()
    for ($k = 0; $k -lt $n; $k++) {
        $s = [Math]::Max(0.0, $k * $core - $OverlapSec)
        $e = [Math]::Min($Seconds, ($k + 1) * $core + $OverlapSec)
        if ($n -eq 1) { $s = 0.0; $e = $Seconds }
        $list += [pscustomobject]@{
            Index      = $k + 1
            Id         = 'P{0:D2}' -f ($k + 1)
            Start      = [Math]::Round($s, 3)
            End        = [Math]::Round($e, 3)
            CoreStart  = [Math]::Round($k * $core, 3)
            CoreEnd    = [Math]::Round([Math]::Min($Seconds, ($k + 1) * $core), 3)
            OverlapSec = $OverlapSec
        }
    }
    return , $list
}

function Test-AllinHasAudio {
    param([Parameter(Mandatory = $true)][string]$Ffmpeg, [Parameter(Mandatory = $true)][string]$Source)
    $prev = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { $info = & $Ffmpeg -hide_banner -i $Source 2>&1 | Out-String } finally { $ErrorActionPreference = $prev }
    $has = ($info -match 'Stream #\d+:\d+.*: Audio:')
    # 判定の根拠（読んだ Stream の行）を残す（失敗時方針 B4・§2.5）
    $streams = @(($info -split "`r?`n") | Where-Object { $_ -match 'Stream #\d+:\d+' } | ForEach-Object { $_.Trim() })
    if (Get-Command Add-AllinClassify -ErrorAction SilentlyContinue) {
        Add-AllinClassify 'audio' ([ordered]@{ result = $(if ($has) { 'present' } else { 'none' }); streams = $streams.Count; evidence = $(if ($streams.Count) { ($streams -join ' | ') } else { '(Stream の行なし)' }) })
    }
    return $has
}

function Format-AllinSeconds {
    # 開始秒を名前に入れる形（整数ならそのまま、端数があれば小数点を p にする）
    param([double]$Seconds)
    $r = [Math]::Round($Seconds, 3)
    if ($r -eq [Math]::Floor($r)) { return ([long]$r).ToString() }
    return ($r.ToString('0.###', [Globalization.CultureInfo]::InvariantCulture)).Replace('.', 'p')
}

function Get-AllinWavSamples {
    # wav の data チャンクの大きさからサンプル数を出す（16 bit モノラル前提。ffmpeg は LIST チャンクを足すことがある）
    param([Parameter(Mandatory = $true)][byte[]]$Bytes)
    $pos = 12
    while ($pos + 8 -le $Bytes.Length) {
        $id = [Text.Encoding]::ASCII.GetString($Bytes, $pos, 4)
        $size = [BitConverter]::ToUInt32($Bytes, $pos + 4)
        if ($id -eq 'data') { return [long]([Math]::Min([long]$size, [long]($Bytes.Length - $pos - 8)) / 2) }
        $pos += 8 + $size + ($size % 2)
    }
    return -1L
}

function Split-AllinAudio {
    # 録画から区間ごとの wav を作り、Base64 の添付（audio_Pnn_<開始秒>.wav.b64.txt）にする。
    # 返すのは区間ごとの {Id, Start, End, Wav, Attachment, Samples}。音声トラックが無ければ空の配列。
    param(
        [Parameter(Mandatory = $true)][string]$Ffmpeg,
        [Parameter(Mandatory = $true)][string]$Source,
        [Parameter(Mandatory = $true)][double]$Seconds,
        [Parameter(Mandatory = $true)][string]$OutDir,
        [double]$CoreMin = 12,
        [double]$OverlapSec = 30
    )
    [IO.Directory]::CreateDirectory($OutDir) | Out-Null
    if (-not (Test-AllinHasAudio -Ffmpeg $Ffmpeg -Source $Source)) { return , @() }
    $plan = Get-AllinSegmentPlan -Seconds $Seconds -CoreMin $CoreMin -OverlapSec $OverlapSec
    $out = @()
    foreach ($seg in $plan) {
        $startName = Format-AllinSeconds $seg.Start
        $wav = Join-Path $OutDir ('audio_{0}_{1}.wav' -f $seg.Id, $startName)
        $ss = $seg.Start.ToString('0.###', [Globalization.CultureInfo]::InvariantCulture)
        $tt = ($seg.End - $seg.Start).ToString('0.###', [Globalization.CultureInfo]::InvariantCulture)
        # B5：区間ごとに 1 回やり直す。だめなら、その区間だけ欠けとして進む（ほかの区間まで捨てない）
        $okSeg = $false
        for ($try = 1; $try -le 2 -and -not $okSeg; $try++) {
            Remove-Item -LiteralPath $wav -Force -ErrorAction SilentlyContinue
            & $Ffmpeg -y -v error -i $Source -ss $ss -t $tt -vn -ac 1 -ar 16000 -c:a pcm_s16le $wav
            $okSeg = ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $wav) -and (Get-Item -LiteralPath $wav).Length -gt 44)
        }
        if (-not $okSeg) {
            if (Get-Command Add-AllinDegraded -ErrorAction SilentlyContinue) { Add-AllinDegraded -What 'audio_missing' -Segment $seg.Id -Cause 'ffmpeg_failed' -Recoveries 1 }
            continue
        }
        $bytes = [IO.File]::ReadAllBytes($wav)
        $att = $wav + '.b64.txt'
        [IO.File]::WriteAllText($att, [Convert]::ToBase64String($bytes), [Text.Encoding]::ASCII)
        $samples = Get-AllinWavSamples -Bytes $bytes
        # B6：期待のサンプル数の 8 割未満なら、途中で切れた音声。「その先は無音」と扱わず、どこまでかを残す
        $want = [long][Math]::Round(($seg.End - $seg.Start) * 16000)
        $shortUntil = 0.0
        if ($want -gt 0 -and $samples -ge 0 -and $samples -lt 0.8 * $want) {
            $shortUntil = $seg.Start + $samples / 16000.0
            if (Get-Command Add-AllinClassify -ErrorAction SilentlyContinue) { Add-AllinClassify 'audio_short' ([ordered]@{ segment = $seg.Id; samples = $samples; expected = $want; until_sec = [Math]::Round($shortUntil, 1) }) }
        }
        $out += [pscustomobject]@{
            Id = $seg.Id; Index = $seg.Index; Start = $seg.Start; End = $seg.End; CoreStart = $seg.CoreStart; CoreEnd = $seg.CoreEnd
            OverlapSec = $seg.OverlapSec; Wav = $wav; Attachment = $att; Samples = $samples; ShortUntil = $shortUntil
        }
    }
    return , $out
}
