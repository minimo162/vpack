# allin：展開したフォルダの app\ を、その場で起動する（0.1.4〜。本人の決定 2026-11-27）。
# 利用者は提供窓口から受け取った最新の ZIP を展開し、展開した allin\ の bat に録画をドロップする。bat は %~dp0app\Launch-Allin.ps1 を呼び、
# ここは同じ展開の中の app\Allin.ps1 をそのまま動かす。アプリを別の場所へ写さない。
# 共有フォルダからの配布、手元（%LOCALAPPDATA%\allin\versions）への写し、版の比べ合わせと同期、共有の控え（source.txt・current）、
# 旧版の整理は行わない（0.1.3 までの仕組みは廃止）。0.1.3 までが %LOCALAPPDATA%\allin に残した版や控えは、読まず、消さず、そのまま置く。
#   - 用途メモ：bat と同じフォルダ（この app\ の親）の 用途メモ.txt の場所を、起動のたびに $global:AllinPurposeFile で Allin.ps1 に渡す。
#     中身はここでは読まない（読むのは Allin.ps1 で、起動のたびに読み直す）。launch.log には写さない
# 画面には何も出さない（B8）。記録は %LOCALAPPDATA%\allin\launch.log（試験では ALLIN_DATA_DIR で差し替える）。
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Paths = @())
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$appRoot = $PSScriptRoot
$dataDir = if ($env:ALLIN_DATA_DIR) { $env:ALLIN_DATA_DIR } else { Join-Path $env:LOCALAPPDATA 'allin' }
try { [IO.Directory]::CreateDirectory($dataDir) | Out-Null } catch {}

function Write-AllinLauncherLog([string]$Message) {
    $line = '{0} {1}' -f (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss.fff'), $Message
    try { [IO.File]::AppendAllText((Join-Path $dataDir 'launch.log'), $line + "`r`n", (New-Object Text.UTF8Encoding($false))) } catch {}
}

$ver = ''; try { $ver = ([IO.File]::ReadAllText((Join-Path $appRoot 'VERSION'))).Trim() } catch {}
Write-AllinLauncherLog ('launch version={0} root={1} reason=in-place（展開した app\ をその場で起動）' -f $ver, $appRoot)
# 起動のたびに決め直す（前の値を持ち越さない）
$global:AllinPurposeFile = Join-Path (Split-Path -Parent $appRoot) '用途メモ.txt'
& (Join-Path $appRoot 'Allin.ps1') @Paths
exit $LASTEXITCODE
