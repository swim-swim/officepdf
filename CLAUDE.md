# CLAUDE.md — このリポジトリでの作業メモ

- ユーザーへの返答は日本語。
- 目的：Excel/Word/PowerPoint を全シート・全スライドPDF化。**情報漏洩防止が最優先**（外部送信・外部CDN・解析タグは追加しない）。
- スマホ版（GitHub Pages、ルート直下）：外部ライブラリなしの素のJS。`index.html` のCSP（`connect-src 'none'`, `script-src 'self'`）を緩めないこと。
  - 流れ：`unzip()`（DecompressionStream）→ 各形式を HTML に描画 → `.page` ごとに zoom で用紙に合わせる → `js/pdf.js` がDOMを canvas に描き直し JPEG 化して自前でPDFを組み立て → iPhoneは共有シート、他はダウンロード。
  - iPhoneのホーム画面アプリでは `window.print()` が動かないため、印刷は補助機能（「印刷画面から保存する」）扱い。
  - 各レンダラは `{ css, sections:[{html, orient, fit:'page'|'width', flow?}], notes }` を返す。
  - JSを変えたら `sw.js` の `CACHE` のバージョンを上げる。
- PC版：`desktop/officepdf.py`（Python標準ライブラリのみ。LibreOffice headless、Windowsは PowerShell 経由で MS Office COM）。
- テスト：Playwright（Chrome、iPhone 13 エミュレーション）でファイルを読み込み `page.pdf()` で出力を確認するのが手早い。
