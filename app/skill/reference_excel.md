# reference：Excel 化

まとめの Excel は、まとめの HTML をなぞって作る。作るのは同梱の html2xlsx.py で、自分では Excel を組み立てない。

## 手順

1. 書き上げたまとめの HTML（summary.html）に対して、html2xlsx.py を1回だけ実行する
   `python3 <スキルのフォルダ>/html2xlsx.py summary.html`
2. 出た1行（ALLIN-X-DONE または ALLIN-X-FAIL で始まる行）を、そのまま1字も変えずに、返事の最後にコードブロックで貼る。コードブロックの後ろには何も書かない
3. ALLIN-X-DONE のときは、印の outputs に書かれた procedure.xlsx.b64.txt（html2xlsx.py が Excel と並べて書き出す Base64 の写し）をダウンロードできる形で付ける。Excel のファイルそのものは付けない。受け取り側で戻して照合する

## 決まり

- html2xlsx.py を書き換えない。別のやり方を試さない。ALLIN-X-FAIL が出たら、そのまま貼って終わる
- Excel の中身（見出し・本文・箇条書き・画面の並び）は HTML の順で決まる。Excel のために HTML を書き直さない
- 外への通信と pip は使わない
