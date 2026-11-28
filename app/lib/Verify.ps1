# allin：回収した Excel の機械的な確認（設計 §6.3、概念メモ「開けることと画像の枚数が HTML の図と合うことだけ」）。
# xlsx を zip として開き、次の3点だけを見る。Excel 本体での開封は機械では確かめない（実演で人が1回開く）。
#   1. 開けること：zip として開け、xl/workbook.xml とシートの XML が XML として読める
#   2. 画像の枚数：xl/drawings/drawing*.xml の pic 要素（spreadsheetDrawing の名前空間。Excel では <xdr:pic）の数が、
#      回収した HTML の <img の数と同じ
#   3. 目盛線：シートの XML に showGridLines="0" がある

function Get-AllinHtmlImageCount {
    # 回収した HTML の <img の数。数え方は html2xlsx.py（Python の html.parser）にそろえる（失敗時方針 X3）：
    # コメントの中と、script・style の中（html.parser は中身を文字として読み、タグとして数えない）は数えない
    param([Parameter(Mandatory = $true)][string]$HtmlPath)
    $html = [IO.File]::ReadAllText($HtmlPath, [Text.Encoding]::UTF8)
    $opt = [Text.RegularExpressions.RegexOptions]::Singleline -bor [Text.RegularExpressions.RegexOptions]::IgnoreCase
    $html = [regex]::Replace($html, '<!--.*?-->', '', $opt)
    $html = [regex]::Replace($html, '<(script|style)\b[^>]*>.*?</\1\s*>', '', $opt)
    return ([regex]::Matches($html, '<img\b', [Text.RegularExpressions.RegexOptions]::IgnoreCase)).Count
}

function Test-AllinXlsx {
    # 返すのは {Ok, Reason, Pictures, Figures, Sheets, GridOff}。Reason は画面の「Excel を確認できませんでした（…）」の括弧の中
    param([Parameter(Mandatory = $true)][string]$XlsxPath, [Parameter(Mandatory = $true)][string]$HtmlPath)
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $figures = Get-AllinHtmlImageCount -HtmlPath $HtmlPath
    $res = [ordered]@{ Ok = $false; Reason = ''; Pictures = 0; Figures = $figures; Sheets = 0; GridOff = $false }
    $zip = $null
    try {
        try { $zip = [IO.Compression.ZipFile]::OpenRead($XlsxPath) } catch { $res.Reason = '開けない'; return [pscustomobject]$res }
        $readXml = {
            param($entry)
            $sr = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            try { $text = $sr.ReadToEnd() } finally { $sr.Dispose() }
            $doc = New-Object Xml.XmlDocument
            $doc.LoadXml($text)
            return $text
        }
        $wb = $zip.GetEntry('xl/workbook.xml')
        if ($null -eq $wb) { $res.Reason = '開けない'; return [pscustomobject]$res }
        try { $null = & $readXml $wb } catch { $res.Reason = '開けない'; return [pscustomobject]$res }
        $sheets = @($zip.Entries | Where-Object { $_.FullName -match '^xl/worksheets/sheet\d+\.xml$' })
        if ($sheets.Count -eq 0) { $res.Reason = '開けない'; return [pscustomobject]$res }
        $grid = $true
        foreach ($s in $sheets) {
            $t = $null
            try { $t = & $readXml $s } catch { $res.Reason = '開けない'; return [pscustomobject]$res }
            if ($t -notmatch 'showGridLines="(0|false)"') { $grid = $false }
        }
        $res.Sheets = $sheets.Count
        $res.GridOff = $grid
        $pics = 0
        foreach ($d in @($zip.Entries | Where-Object { $_.FullName -match '^xl/drawings/drawing\d+\.xml$' })) {
            $t = $null
            try { $t = & $readXml $d } catch { $res.Reason = '開けない'; return [pscustomobject]$res }
            # 接頭辞は書き手で違う（Excel は xdr:pic、openpyxl は既定の名前空間で pic）。名前空間で数える
            $doc = New-Object Xml.XmlDocument
            $doc.LoadXml($t)
            $pics += $doc.GetElementsByTagName('pic', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing').Count
        }
        $res.Pictures = $pics
        if ($pics -ne $figures) { $res.Reason = ('画像 {0} 枚、HTML の図 {1} 枚' -f $pics, $figures); return [pscustomobject]$res }
        if (-not $grid) { $res.Reason = '目盛線が消えていない'; return [pscustomobject]$res }
        $res.Ok = $true
        return [pscustomobject]$res
    } finally {
        if ($zip) { $zip.Dispose() }
    }
}
