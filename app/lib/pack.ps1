# allin：フレーム抽出と pack（受け入れ条件 B2）
# 簡易フロー（simple-flow-app\simple-flow.ps1）の現行方式をそのまま移したもの。
# 状態フレーム・保険フレーム・シート・manifest.txt を作り、zip + Base64 にまとめる。
# 抜き方の定数と各関数の中身は簡易フローと同一に保つ。変えたのは呼び出しの形だけで、
#   - 出力先を呼び出し側が決める（簡易フローは録画の隣の _copilot フォルダ）
#   - 梱包に入れるスキルのフォルダを引数で受ける（省略時はスキルを入れない）
#   - 結果（分割ファイル名、SHA-256、枚数など）を返す。指示文の差し込みは呼び出し側が行う
# 使い方: . (Join-Path $PSScriptRoot 'lib\pack.ps1'); $r = New-AllinPack -Source ... -OutDir ...

$script:PartCapChars = 390000000  # Copilot の1ファイル上限 (500MB) に余裕を持たせた分割単位
$script:BaseIntervalSec = 30      # 保険フレームの間隔 (秒)
$script:StateSampleSec = 2        # 状態フレームの採取間隔 (秒)。この間隔で抜いて類似を落とす
$script:StateMaxCount = 600       # 状態フレームの上限。超えたら4秒未満の近接を間引く

function Get-FfmpegPath {
    # アプリ直下の ffmpeg\ffmpeg.exe を優先し、なければ PATH から探す
    $root = Split-Path -Parent $PSScriptRoot
    $bundled = Join-Path $root 'ffmpeg\ffmpeg.exe'
    if (Test-Path -LiteralPath $bundled) { return $bundled }
    $cmd = Get-Command ffmpeg -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    throw 'ffmpeg が見つかりません。ffmpeg フォルダごと配置されているか確認してください。'
}

function Get-VideoInfo {
    param([string]$Ffmpeg, [string]$Source)
    # ffmpeg は情報を標準エラーに書くので、止まらないよう一時的に緩める
    $prev = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { $info = & $Ffmpeg -i $Source 2>&1 | Out-String } finally { $ErrorActionPreference = $prev }
    $result = @{ Seconds = 0.0; DurationText = '不明'; Width = 0; Height = 0 }
    if ($info -match 'Duration: (\d+):(\d+):(\d+\.?\d*)') {
        $sec = [int]$Matches[1] * 3600 + [int]$Matches[2] * 60 + [double]$Matches[3]
        $result.Seconds = $sec
        $h = [int]($sec / 3600); $m = [int](($sec % 3600) / 60); $s = [int]($sec % 60)
        if ($h -gt 0) { $result.DurationText = '{0}時間{1}分{2}秒' -f $h, $m, $s }
        else { $result.DurationText = '{0}分{1}秒' -f $m, $s }
    }
    if ($info -match 'Video:.*?(\d{3,5})x(\d{3,5})') {
        $result.Width = [int]$Matches[1]; $result.Height = [int]$Matches[2]
    }
    return $result
}

function Format-TimeName {
    param([double]$Seconds)
    $t = [int][math]::Floor($Seconds)
    $h = [int][math]::Floor($t / 3600)
    $m = [int][math]::Floor(($t % 3600) / 60)
    return '{0:00}-{1:00}-{2:00}' -f $h, $m, ($t % 60)
}

function Write-Base64Parts {
    param([string]$Source, [string]$OutDir, [long]$CapChars)
    $len = (Get-Item -LiteralPath $Source).Length
    $totalChars = 4 * [math]::Ceiling($len / 3)
    $partCount = [math]::Max(1, [math]::Ceiling($totalChars / $CapChars))
    $names = @()
    $fs = [IO.File]::OpenRead($Source)
    try {
        $buffer = New-Object byte[] 3145728  # 3 の倍数 (3MiB)
        $writer = $null
        $charsInPart = 0L
        $partIdx = 0
        while ($true) {
            $read = $fs.Read($buffer, 0, $buffer.Length)
            if ($read -le 0) { break }
            if ($read -lt $buffer.Length) {
                $chunk = New-Object byte[] $read
                [Array]::Copy($buffer, $chunk, $read)
            } else {
                $chunk = $buffer
            }
            $s = [Convert]::ToBase64String($chunk)
            if (($null -eq $writer) -or (($charsInPart + $s.Length) -gt $CapChars)) {
                if ($null -ne $writer) { $writer.Close() }
                $partIdx++
                $name = if ($partCount -eq 1) { 'pack.b64.txt' } else { 'pack_part{0}of{1}.b64.txt' -f $partIdx, $partCount }
                $names += $name
                $writer = New-Object IO.StreamWriter((Join-Path $OutDir $name), $false, [Text.Encoding]::ASCII)
                $charsInPart = 0L
            }
            $writer.Write($s)
            $charsInPart += $s.Length
        }
        if ($null -ne $writer) { $writer.Close() }
    } finally {
        $fs.Close()
    }
    return $names
}

function Get-FrameSignature {
    # 画像を 16x9 に縮めて、各マスの明るさを並べた「指紋」を返す。似た画面どうしの比較に使う
    param([string]$Path)
    $bmp = [System.Drawing.Bitmap]::FromFile($Path)
    try {
        $small = New-Object System.Drawing.Bitmap(16, 9)
        $g = [System.Drawing.Graphics]::FromImage($small)
        try { $g.DrawImage($bmp, 0, 0, 16, 9) } finally { $g.Dispose() }
        try {
            $sig = New-Object double[] 144
            for ($y = 0; $y -lt 9; $y++) {
                for ($x = 0; $x -lt 16; $x++) {
                    $c = $small.GetPixel($x, $y)
                    $sig[$y * 16 + $x] = 0.299 * $c.R + 0.587 * $c.G + 0.114 * $c.B
                }
            }
            return $sig
        } finally { $small.Dispose() }
    } finally { $bmp.Dispose() }
}

function Invoke-StateFrames {
    # 密に小さく抜いて指紋を比べ、直前に残した画面と違うものだけを原寸で抜き直す
    param([string]$Ffmpeg, [string]$Source, [string]$OutDir)
    $tmp = Join-Path $OutDir '_state_tmp'
    [IO.Directory]::CreateDirectory($tmp) | Out-Null
    & $Ffmpeg -y -v error -i $Source -vf "fps=1/$script:StateSampleSec,scale=320:-2" -q:v 5 (Join-Path $tmp 'f%05d.jpg')
    $files = @(Get-ChildItem -LiteralPath $tmp -Filter 'f*.jpg' | Sort-Object Name)
    $states = @()
    $thinned = $false
    if ($files.Count -gt 0) {
        Add-Type -AssemblyName System.Drawing
        $keepTimes = @()
        $lastSig = $null
        for ($i = 0; $i -lt $files.Count; $i++) {
            $sig = Get-FrameSignature -Path $files[$i].FullName
            $keep = $false
            if ($null -eq $lastSig) {
                $keep = $true
            } else {
                $sum = 0.0; $max = 0.0
                for ($k = 0; $k -lt 144; $k++) {
                    $d = [math]::Abs($sig[$k] - $lastSig[$k])
                    $sum += $d
                    if ($d -gt $max) { $max = $d }
                }
                # 全体の変化が一定以上、または一部のマスだけでも大きく変わっていれば残す
                if (($sum / 144.0) -gt 2.0 -or $max -gt 40.0) { $keep = $true }
            }
            if ($keep) {
                $keepTimes += [double]($i * $script:StateSampleSec)
                $lastSig = $sig
            }
        }
        # 上限を超えたら、4秒未満の近接を間引く
        if ($keepTimes.Count -gt $script:StateMaxCount) {
            $spaced = @()
            $last = -100.0
            foreach ($t in $keepTimes) {
                if (($t - $last) -lt 4.0 -and $spaced.Count -gt 0) { $thinned = $true; continue }
                $spaced += $t
                $last = $t
            }
            $keepTimes = $spaced
        }
        foreach ($t in $keepTimes) {
            $name = 'state_{0}.jpg' -f (Format-TimeName $t)
            $dest = Join-Path $OutDir $name
            if (Test-Path -LiteralPath $dest) { $name = 'state_{0}_b.jpg' -f (Format-TimeName $t); $dest = Join-Path $OutDir $name }
            & $Ffmpeg -y -v error -ss $t -i $Source -frames:v 1 -q:v 3 $dest
            if (Test-Path -LiteralPath $dest) { $states += @{ Name = $name; Time = $t } }
        }
    }
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    return @{ States = $states; Thinned = $thinned }
}

function Invoke-IntervalFrames {
    # 固定間隔の保険フレーム。時刻は間隔から計算できる
    param([string]$Ffmpeg, [string]$Source, [string]$OutDir, [int]$IntervalSec, [string]$Prefix, [int]$Width, [int]$Quality)
    $tmp = Join-Path $OutDir ('_' + $Prefix + '_tmp')
    [IO.Directory]::CreateDirectory($tmp) | Out-Null
    $vf = "fps=1/$IntervalSec,scale=${Width}:-2"
    & $Ffmpeg -y -v error -i $Source -vf $vf -q:v $Quality (Join-Path $tmp 'f%05d.jpg')
    $files = @(Get-ChildItem -LiteralPath $tmp -Filter 'f*.jpg' | Sort-Object Name)
    $names = @()
    for ($i = 0; $i -lt $files.Count; $i++) {
        $name = '{0}_{1}.jpg' -f $Prefix, (Format-TimeName ($i * $IntervalSec))
        Move-Item -LiteralPath $files[$i].FullName -Destination (Join-Path $OutDir $name) -Force
        $names += $name
    }
    Remove-Item -LiteralPath $tmp -Recurse -Force
    return $names
}

function Invoke-Sheets {
    # 保険フレームを小さく並べたシート。位置と時刻の対応は manifest に書く
    param([string]$Ffmpeg, [string]$Source, [string]$OutDir, [int]$IntervalSec)
    $tmp = Join-Path $OutDir '_sheet_tmp'
    [IO.Directory]::CreateDirectory($tmp) | Out-Null
    & $Ffmpeg -y -v error -i $Source -vf "fps=1/$IntervalSec,scale=640:-2,tile=3x3:margin=4:padding=4" -q:v 4 (Join-Path $tmp 's%03d.jpg')
    $files = @(Get-ChildItem -LiteralPath $tmp -Filter 's*.jpg' | Sort-Object Name)
    $names = @()
    for ($i = 0; $i -lt $files.Count; $i++) {
        $name = 'sheet_{0:00}.jpg' -f ($i + 1)
        Move-Item -LiteralPath $files[$i].FullName -Destination (Join-Path $OutDir $name) -Force
        $names += $name
    }
    Remove-Item -LiteralPath $tmp -Recurse -Force
    return $names
}

function New-FrameManifest {
    # manifest.txt の本文（簡易フロー simple-flow.ps1 260〜285 行と1字も変えない）
    param($Item, $Info, $StateResult, [string[]]$BaseNames, [string[]]$SheetNames)
    $lines = @()
    $lines += 'フレーム対応表 (manifest)'
    $lines += '録画: {0}' -f $Item.Name
    $lines += '長さ: {0} ({1:N0} 秒)' -f $Info.DurationText, $Info.Seconds
    if ($Info.Width -gt 0) { $lines += '解像度: {0}x{1}' -f $Info.Width, $Info.Height }
    $lines += ''
    $lines += '抜き方:'
    $lines += '  状態フレーム (state_*.jpg): {0} 秒ごとに抜き、直前とほぼ同じものを落とした残り。原寸。ファイル名が時刻 (時-分-秒)' -f $script:StateSampleSec
    $lines += '  保険フレーム (base_*.jpg): {0} 秒間隔、幅 1280 に縮小。ファイル名が時刻 (時-分-秒)' -f $script:BaseIntervalSec
    $lines += '  シート (sheet_*.jpg): 保険フレームを 3x3 に並べたもの。左上から右へ、段を下りて読む。1 枚で保険フレーム 9 枚分'
    $lines += ''
    $lines += '状態フレーム: {0} 枚' -f $StateResult.States.Count
    foreach ($s in $StateResult.States) {
        $lines += '  {0}  {1:N1} 秒' -f $s.Name, $s.Time
    }
    if ($StateResult.Thinned) { $lines += '  (枚数が上限を超えたため、4 秒未満の近接を間引きました)' }
    $lines += ''
    $lines += '保険フレーム: {0} 枚 ({1} 秒間隔。base_00-00-00.jpg が 0 秒、以後ファイル名の時刻どおり)' -f $BaseNames.Count, $script:BaseIntervalSec
    $lines += ''
    $lines += 'シート: {0} 枚' -f $SheetNames.Count
    for ($i = 0; $i -lt $SheetNames.Count; $i++) {
        $from = $i * 9 * $script:BaseIntervalSec
        $to = [math]::Min((($i + 1) * 9 - 1) * $script:BaseIntervalSec, $Info.Seconds)
        $lines += '  {0}: {1} から {2} まで' -f $SheetNames[$i], (Format-TimeName $from), (Format-TimeName $to)
    }
    return ($lines -join "`r`n")
}

function New-AllinFrameSet {
    # 録画全体から、簡易フローと同じフレーム一式と manifest.txt を $FrameDir に1回だけ作る（B2 の比較対象）。
    # 返す物には、区間の pack を選ぶための各フレームの時刻と、シートの範囲を含める。
    param(
        [Parameter(Mandatory = $true)][string]$Source,
        [Parameter(Mandatory = $true)][string]$FrameDir,
        [string]$Ffmpeg = ''
    )
    $ErrorActionPreference = 'Stop'
    if (-not $Ffmpeg) { $Ffmpeg = Get-FfmpegPath }
    $item = Get-Item -LiteralPath $Source -ErrorAction Stop
    [IO.Directory]::CreateDirectory($FrameDir) | Out-Null
    $info = Get-VideoInfo -Ffmpeg $Ffmpeg -Source $item.FullName
    $stateResult = Invoke-StateFrames -Ffmpeg $Ffmpeg -Source $item.FullName -OutDir $FrameDir
    $baseNames = @(Invoke-IntervalFrames -Ffmpeg $Ffmpeg -Source $item.FullName -OutDir $FrameDir -IntervalSec $script:BaseIntervalSec -Prefix 'base' -Width 1280 -Quality 4)
    $sheetNames = @(Invoke-Sheets -Ffmpeg $Ffmpeg -Source $item.FullName -OutDir $FrameDir -IntervalSec $script:BaseIntervalSec)
    $manifest = New-FrameManifest -Item $item -Info $info -StateResult $stateResult -BaseNames $baseNames -SheetNames $sheetNames
    [IO.File]::WriteAllText((Join-Path $FrameDir 'manifest.txt'), $manifest, (New-Object Text.UTF8Encoding($true)))
    $frames = @()
    foreach ($s in $stateResult.States) { $frames += [pscustomobject]@{ Name = $s.Name; Kind = 'state'; From = [double]$s.Time; To = [double]$s.Time } }
    for ($i = 0; $i -lt $baseNames.Count; $i++) { $t = [double]($i * $script:BaseIntervalSec); $frames += [pscustomobject]@{ Name = $baseNames[$i]; Kind = 'base'; From = $t; To = $t } }
    for ($i = 0; $i -lt $sheetNames.Count; $i++) {
        $from = [double]($i * 9 * $script:BaseIntervalSec)
        $to = [double][math]::Min((($i + 1) * 9 - 1) * $script:BaseIntervalSec, $info.Seconds)
        $frames += [pscustomobject]@{ Name = $sheetNames[$i]; Kind = 'sheet'; From = $from; To = $to }
    }
    return [pscustomobject]@{
        VideoName    = $item.Name
        BaseName     = [IO.Path]::GetFileNameWithoutExtension($item.Name)
        Seconds      = $info.Seconds
        DurationText = $info.DurationText
        Width        = $info.Width
        Height       = $info.Height
        StateCount   = $stateResult.States.Count
        BaseCount    = $baseNames.Count
        SheetCount   = $sheetNames.Count
        Thinned      = $stateResult.Thinned
        FrameDir     = $FrameDir
        Frames       = $frames
    }
}

function Select-AllinSegmentFrames {
    # 区間の範囲 [Start, End] に時刻が入る状態・保険フレームと、範囲に掛かるシートの名前（設計 §3 の 3）
    param([Parameter(Mandatory = $true)]$FrameSet, [Parameter(Mandatory = $true)][double]$Start, [Parameter(Mandatory = $true)][double]$End)
    $names = @()
    foreach ($f in $FrameSet.Frames) {
        if ($f.Kind -eq 'sheet') { if ($f.To -ge $Start -and $f.From -le $End) { $names += $f.Name } }
        elseif ($f.From -ge $Start -and $f.From -le $End) { $names += $f.Name }
    }
    return , $names
}

function New-AllinPackFromFrames {
    # フレーム一式（$FrameDir）から $Names のフレーム（省略時は全部）と manifest.txt を選び、$SkillDir の直下のファイルと
    # $Extra を足して、zip + Base64（Write-Base64Parts をそのまま使う）にする。
    # $Prefix を渡すと、分割ファイルの名前の頭 pack を替える（ジョブのフォルダで区間ごとに見分けるため）。
    param(
        [Parameter(Mandatory = $true)][string]$FrameDir,
        $Names = $null,
        [Parameter(Mandatory = $true)][string]$OutDir,
        [string]$SkillDir = '',
        [string[]]$Extra = @(),
        [string]$Prefix = 'pack'
    )
    [IO.Directory]::CreateDirectory($OutDir) | Out-Null
    $packDir = Join-Path $OutDir '_pack'
    if (Test-Path -LiteralPath $packDir) { Remove-Item -LiteralPath $packDir -Recurse -Force }
    [IO.Directory]::CreateDirectory($packDir) | Out-Null
    if ($null -eq $Names) { $Names = @(Get-ChildItem -LiteralPath $FrameDir -File -Filter '*.jpg' | ForEach-Object { $_.Name }) }
    foreach ($n in (@($Names) + @('manifest.txt'))) { Copy-Item -LiteralPath (Join-Path $FrameDir $n) -Destination (Join-Path $packDir $n) -Force }
    if ($SkillDir -and (Test-Path -LiteralPath $SkillDir)) {
        Get-ChildItem -LiteralPath $SkillDir -File | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $packDir $_.Name) -Force }
    }
    foreach ($x in @($Extra)) { if ($x) { Copy-Item -LiteralPath $x -Destination (Join-Path $packDir (Split-Path -Leaf $x)) -Force } }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zipPath = Join-Path $OutDir 'frames_pack.zip'
    if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
    [IO.Compression.ZipFile]::CreateFromDirectory($packDir, $zipPath)
    $zipBytes = (Get-Item -LiteralPath $zipPath).Length
    $sha = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
    $parts = @(Write-Base64Parts -Source $zipPath -OutDir $OutDir -CapChars $script:PartCapChars)
    if ($Prefix -ne 'pack') {
        $renamed = @()
        foreach ($p in $parts) {
            $nn = $Prefix + $p.Substring(4)
            Move-Item -LiteralPath (Join-Path $OutDir $p) -Destination (Join-Path $OutDir $nn) -Force
            $renamed += $nn
        }
        $parts = $renamed
    }
    Remove-Item -LiteralPath $packDir -Recurse -Force
    Remove-Item -LiteralPath $zipPath -Force
    return [pscustomobject]@{
        Parts     = $parts
        PartPaths = @($parts | ForEach-Object { Join-Path $OutDir $_ })
        Sha256    = $sha
        ZipBytes  = $zipBytes
        Count     = @($Names).Count
    }
}

function New-AllinPack {
    # 録画からフレーム一式と manifest を作り、zip + Base64 (大きい場合は分割) にして $OutDir に置く。
    # $SkillDir を渡すと、その直下のファイルも梱包に入れる (簡易フローと同じ扱い)。B2 の比較はこの関数で行う。
    param(
        [Parameter(Mandatory = $true)][string]$Source,
        [Parameter(Mandatory = $true)][string]$OutDir,
        [string]$SkillDir = '',
        [string]$Ffmpeg = ''
    )
    $ErrorActionPreference = 'Stop'
    $frameDir = Join-Path $OutDir '_frames'
    $fs = New-AllinFrameSet -Source $Source -FrameDir $frameDir -Ffmpeg $Ffmpeg
    $pk = New-AllinPackFromFrames -FrameDir $frameDir -OutDir $OutDir -SkillDir $SkillDir
    Remove-Item -LiteralPath $frameDir -Recurse -Force
    return [pscustomobject]@{
        VideoName    = $fs.VideoName
        BaseName     = $fs.BaseName
        Seconds      = $fs.Seconds
        DurationText = $fs.DurationText
        Width        = $fs.Width
        Height       = $fs.Height
        StateCount   = $fs.StateCount
        BaseCount    = $fs.BaseCount
        SheetCount   = $fs.SheetCount
        Thinned      = $fs.Thinned
        Parts        = $pk.Parts
        Sha256       = $pk.Sha256
        ZipBytes     = $pk.ZipBytes
    }
}
