# OfficePDF — Excel・Word・PowerPoint を一括PDF化（完全ローカル）

**▶ スマホ版（そのまま使えます）: https://swim-swim.github.io/officepdf/**

- シート数・スライド数・ページ数を自動で読み取り、**全シート・全スライド**をPDFにします
- 🔒 **ファイルはどこにも送信されません**。変換はすべて自分の端末の中で行います

| | スマホ版（Web） | PC版（`desktop/`） |
|---|---|---|
| 使う場所 | iPhone / Android / PCのブラウザ | Mac / Windows |
| インストール | 不要（ホーム画面に追加も可） | Python ＋ LibreOffice（WindowsはOfficeでも可） |
| 見た目の再現度 | 簡易（表・文字・画像・図形・基本的なグラフ） | 高い（Office / LibreOffice本体で変換） |
| 対応形式 | .xlsx .xlsm .docx .docm .pptx .pptm .ppsx | 上記＋ .xls .doc .ppt .odt など |

## スマホ版の使い方
1. 上のURLを Safari / Chrome で開く（ホーム画面に追加しておくと便利）
2. 「＋ ファイルを選ぶ」で複数選択 → シート数／スライド数（非表示の数も）が表示されます
3. 「まとめて1つのPDFにする」または各ファイルの「PDF」ボタン → 端末の中でPDFファイルが作られます
   - **iPhone**：「💾 保存・共有」→「"ファイル"に保存」（ホーム画面のアプリでも使えます）
   - **Android / PC**：自動でダウンロードされます

> この方法で作るPDFは各ページを画像にしたものです（文字の選択・検索はできません）。
> 文字を選択できるPDFが必要なときは「印刷画面から保存する」を使ってください（Safari / Chrome / PC。ホーム画面のアプリでは使えません）。

### オプション
- 非表示のシート／スライドも含める
- Excel：1シートを1ページにする（標準でオン。オフにすると改ページ設定どおり） ／ 印刷範囲を無視 ／ シート名を表示
- 用紙サイズ（A4・A3・B5・レター）、Excel/Wordの用紙の向き

### 本当に送信していない？
- ページに **Content-Security-Policy `connect-src 'none'`** を設定しており、ブラウザが外部への送信を禁止します
- 外部ライブラリ・広告・解析タグは一切ありません（コードはこのリポジトリの `js/` がすべて）
- 一度開けば**機内モードでも動きます**（オフライン対応）

### スマホ版の制限
ブラウザだけで描画する簡易版のため、次のものは再現されないか、簡略表示になります。
- Excel：条件付き書式、ヘッダー/フッター、複雑なグラフは非対応。横に長い表は（Excelのように横に分割せず）縮小して1ページ幅に収めます
  - 対応済み：列幅（日本語フォント基準）、セルのはみ出し／切り取り、折り返し、手動改ページ、拡大縮小率、印刷タイトル（毎ページ見出し）、枠線の印刷、ページ中央寄せ、セル内の部分書式、マイナスの赤字
- Word：ヘッダー/フッター、脚注、段組み、改ページ位置はOfficeと異なることがあります
- PowerPoint：アニメーション、一部の特殊な図形、3Dや特殊なグラフ
- パスワード付きファイル、古い形式（.xls/.doc/.ppt）は非対応 → PC版をお使いください

## PC版
`desktop/` フォルダを参照（詳しい手順は [desktop/README.md](desktop/README.md)）。
Windows で Microsoft Office が入っていればOffice本体で変換するので、見た目が最も正確です。

## 構成（開発メモ）
```
index.html          画面（CSPで通信禁止）
style.css           画面と印刷用のスタイル
sw.js               オフライン用キャッシュ
js/core.js          ZIP展開・XML・色・フォント・グラフ描画
js/xlsx.js          Excel → HTML
js/docx.js          Word → HTML
js/pptx.js          PowerPoint → HTML
js/app.js           ファイル選択・プレビュー・印刷（PDF保存）
desktop/officepdf.py PC版（LibreOffice / MS Office で変換）
```
