#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
OfficePDF — Excel / Word / PowerPoint を一括でPDF化する完全ローカルアプリ

・シート数／スライド数／ページ数を自動で読み取り、全シート・全スライドをPDF化
・ネットワーク通信は一切しません（このファイルは通信系モジュールを使っていません）
・変換エンジン:
    - Windows で Microsoft Office が入っている場合 → Office 本体で変換（見た目が最も正確）
    - それ以外（Mac / Office なし）            → LibreOffice（無料）で変換
・元ファイルは一切変更しません（一時コピーから変換します）

使い方:
    GUI : python3 officepdf.py
    CLI : python3 officepdf.py ファイルやフォルダ ... [--out 出力先] [-r] [--hidden] [--no-fit] [--ignore-print-area]
"""

import argparse
import os
import platform
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

APP_NAME = "OfficePDF"
VERSION = "1.0"

EXCEL_EXT = {".xlsx", ".xlsm", ".xls", ".xlsb", ".ods"}
WORD_EXT = {".docx", ".docm", ".doc", ".odt", ".rtf"}
PPT_EXT = {".pptx", ".pptm", ".ppt", ".ppsx", ".pps", ".odp"}
ALL_EXT = EXCEL_EXT | WORD_EXT | PPT_EXT

KIND_LABEL = {"excel": "Excel", "word": "Word", "ppt": "PowerPoint"}
IS_WIN = platform.system() == "Windows"
IS_MAC = platform.system() == "Darwin"

NS = {
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
}


# --------------------------------------------------------------------------
# 1. ファイルの中身を読む（シート数・スライド数・ページ数）
# --------------------------------------------------------------------------
def kind_of(path):
    ext = Path(path).suffix.lower()
    if ext in EXCEL_EXT:
        return "excel"
    if ext in WORD_EXT:
        return "word"
    if ext in PPT_EXT:
        return "ppt"
    return None


def inspect_file(path):
    """戻り値: dict(kind, total, hidden, names, note)
    total=None は「変換前には数えられない形式（.xls/.doc/.ppt など）」"""
    kind = kind_of(path)
    info = {"kind": kind, "total": None, "hidden": 0, "names": [], "note": ""}
    ext = Path(path).suffix.lower()
    try:
        if kind == "excel" and ext in (".xlsx", ".xlsm"):
            with zipfile.ZipFile(path) as z:
                root = ET.fromstring(z.read("xl/workbook.xml"))
            sheets = root.findall("s:sheets/s:sheet", NS)
            info["total"] = len(sheets)
            info["names"] = [s.get("name", "") for s in sheets]
            info["hidden"] = sum(1 for s in sheets if s.get("state") in ("hidden", "veryHidden"))
        elif kind == "ppt" and ext in (".pptx", ".pptm", ".ppsx"):
            with zipfile.ZipFile(path) as z:
                pres = ET.fromstring(z.read("ppt/presentation.xml"))
                rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
                rmap = {r.get("Id"): r.get("Target") for r in rels.findall("rel:Relationship", NS)}
                ids = pres.findall("p:sldIdLst/p:sldId", NS)
                info["total"] = len(ids)
                hidden = 0
                for sid in ids:
                    target = rmap.get(sid.get("{%s}id" % NS["r"]), "")
                    target = target.lstrip("/")
                    if not target.startswith("ppt/"):
                        target = "ppt/" + target
                    try:
                        sld = ET.fromstring(z.read(target))
                        if sld.get("show") in ("0", "false"):
                            hidden += 1
                    except KeyError:
                        pass
                info["hidden"] = hidden
        elif kind == "word" and ext in (".docx", ".docm"):
            with zipfile.ZipFile(path) as z:
                try:
                    app = ET.fromstring(z.read("docProps/app.xml"))
                    pages = app.find("ep:Pages", NS)
                    if pages is not None and pages.text and pages.text.isdigit():
                        info["total"] = int(pages.text)
                        info["note"] = "Word最終保存時の値"
                except KeyError:
                    pass
    except zipfile.BadZipFile:
        info["note"] = "パスワード付き or 破損の可能性"
        info["suspect"] = True
    except Exception as e:  # 読めなくても変換は試す
        info["note"] = "読み取り不可: %s" % e.__class__.__name__
    return info


def describe(info):
    k = info["kind"]
    if info["total"] is None:
        return "変換後に判明"
    unit = {"excel": "シート", "ppt": "スライド", "word": "ページ"}[k]
    s = "%d%s" % (info["total"], unit)
    if info["hidden"]:
        s += "（非表示%d）" % info["hidden"]
    return s


def pdf_page_count(path):
    """PDFのページ数（外部ライブラリなしで数える。pypdfが入っていればそちらを使う）"""
    try:
        import pypdf  # 任意
        return len(pypdf.PdfReader(str(path)).pages)
    except Exception:
        pass
    try:
        data = Path(path).read_bytes()
        n = len(re.findall(rb"/Type\s*/Page(?![a-zA-Z])", data))
        if n:
            return n
        counts = [int(m) for m in re.findall(rb"/Count\s+(\d+)", data)]
        return max(counts) if counts else None
    except Exception:
        return None


# --------------------------------------------------------------------------
# 2. 変換エンジン
# --------------------------------------------------------------------------
class ConvertError(Exception):
    pass


def find_soffice():
    cands = []
    env = os.environ.get("SOFFICE_PATH")
    if env:
        cands.append(env)
    if IS_MAC:
        cands += ["/Applications/LibreOffice.app/Contents/MacOS/soffice",
                  str(Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice")]
    if IS_WIN:
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            cands.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    for name in ("soffice", "libreoffice"):
        w = shutil.which(name)
        if w:
            cands.append(w)
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return None


def has_ms_office():
    if not IS_WIN:
        return False
    try:
        import winreg
        for prog in ("Excel.Application", "Word.Application", "PowerPoint.Application"):
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog))
        return True
    except Exception:
        return False


def _no_window_flags():
    return {"creationflags": 0x08000000} if IS_WIN else {}  # CREATE_NO_WINDOW


class LibreOfficeEngine:
    name = "LibreOffice"

    def __init__(self, soffice):
        self.soffice = soffice
        self.profile = Path(tempfile.mkdtemp(prefix="officepdf_lo_"))

    def close(self):
        shutil.rmtree(self.profile, ignore_errors=True)

    @staticmethod
    def _drop_hidden_sheets(text):
        """「1ページに収める」モードのLibreOfficeは非表示シートも出力してしまうため、
        一時コピーから非表示シートの登録を外す（元ファイルは触らない）"""
        sheets = re.findall(r"<(?:\w+:)?sheet\s[^>]*/>", text)
        hidden_idx = [i for i, s in enumerate(sheets) if re.search(r'state="(hidden|veryHidden)"', s)]
        if not hidden_idx or len(hidden_idx) == len(sheets):
            return text
        for i in hidden_idx:
            text = text.replace(sheets[i], "", 1)
        keep = [i for i in range(len(sheets)) if i not in hidden_idx]
        remap = {old: new for new, old in enumerate(keep)}

        def fix(m):
            old = int(m.group(1))
            if old not in remap:
                return ""
            return m.group(0).replace('localSheetId="%d"' % old, 'localSheetId="%d"' % remap[old], 1)
        text = re.sub(r'<(?:\w+:)?definedName\b(?=[^>]*localSheetId="(\d+)")[^>]*>.*?</(?:\w+:)?definedName>',
                      fix, text, flags=re.S)
        # activeTab が範囲外にならないようリセット
        text = re.sub(r'\sactiveTab="\d+"', "", text)
        text = re.sub(r'\sfirstSheet="\d+"', "", text)
        return text

    @staticmethod
    def _fit_one_page(text):
        """シートの印刷設定を「1ページ（横1×縦1）に合わせる」に書き換え、手動改ページを外す。
        用紙の向きが未設定なら、表の形に合わせて縦／横を選ぶ。（一時コピーだけを書き換える）"""
        p = r"(?:\w+:)?"
        m = re.match(r"(?s)(.*?<%sworksheet\b[^>]*>)" % p, text)
        if not m:
            return text
        # 手動改ページを削除
        text = re.sub(r"(?s)<%s(rowBreaks|colBreaks)\b.*?</%s\1>" % (p, p), "", text)
        text = re.sub(r"<%s(rowBreaks|colBreaks)\b[^>]*/>" % p, "", text)
        # sheetPr > pageSetUpPr fitToPage="1"
        sp = re.search(r"<(%s)sheetPr\b([^>]*?)(/?)>" % p, text)
        if sp:
            pre = sp.group(1)
            if re.search(r"<%spageSetUpPr\b" % p, text):
                text = re.sub(r"<(%spageSetUpPr)\b([^>]*?)(/?)>" % p,
                              lambda k: "<%s%s fitToPage=\"1\"%s>" % (k.group(1), re.sub(r'\sfitToPage="[^"]*"', "", k.group(2)), k.group(3)), text, count=1)
            elif sp.group(3):  # <sheetPr .../>
                text = text.replace(sp.group(0), "<%ssheetPr%s><%spageSetUpPr fitToPage=\"1\"/></%ssheetPr>" % (pre, sp.group(2), pre, pre), 1)
            else:
                text = re.sub(r"</%ssheetPr>" % re.escape(pre), "<%spageSetUpPr fitToPage=\"1\"/></%ssheetPr>" % (pre, pre), text, count=1)
        else:
            pre = re.search(r"<(%s)worksheet\b" % p, text).group(1)
            head = m.group(1)
            text = head + "<%ssheetPr><%spageSetUpPr fitToPage=\"1\"/></%ssheetPr>" % (pre, pre, pre) + text[len(head):]
        # 用紙の向き：未設定なら表の縦横比で決める
        orient = None
        if not re.search(r"<%spageSetup\b[^>]*\sorientation=" % p, text):
            try:
                dim = re.search(r'<%sdimension\b[^>]*ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"' % p, text)
                if dim and dim.group(3):
                    def cn(c):
                        n = 0
                        for ch in c:
                            n = n * 26 + ord(ch) - 64
                        return n
                    c1, c2, r1, r2 = cn(dim.group(1)), cn(dim.group(3)), int(dim.group(2)), int(dim.group(4))
                    widths = {}
                    for cm in re.finditer(r'<%scol\b[^>]*\smin="(\d+)"[^>]*\smax="(\d+)"[^>]*\swidth="([\d.]+)"' % p, text):
                        for i in range(int(cm.group(1)), min(int(cm.group(2)), c2) + 1):
                            widths[i] = float(cm.group(3))
                    w = sum(widths.get(i, 9.0) * 7 for i in range(c1, c2 + 1))
                    h = (r2 - r1 + 1) * 20.0
                    port = min(718 / w, 1047 / h)
                    land = min(1047 / w, 718 / h)
                    orient = "landscape" if land > port * 1.05 else None
            except Exception:
                orient = None
        # pageSetup に fitToWidth/fitToHeight=1
        ps = re.search(r"<(%s)pageSetup\b([^>]*?)/?>" % p, text)
        if ps:
            attrs = re.sub(r'\s(fitToWidth|fitToHeight|scale)="[^"]*"', "", ps.group(2))
            if orient:
                attrs += ' orientation="%s"' % orient
            new = "<%spageSetup%s fitToWidth=\"1\" fitToHeight=\"1\"/>" % (ps.group(1), attrs)
            if ps.group(0).endswith("/>"):
                text = text.replace(ps.group(0), new, 1)
            else:  # <pageSetup ...>...</pageSetup>（まれ）
                text = text.replace(ps.group(0), new[:-2] + ">", 1)
        else:
            pre = re.search(r"<(%s)worksheet\b" % p, text).group(1)
            tag = "<%spageSetup fitToWidth=\"1\" fitToHeight=\"1\"%s/>" % (pre, ' orientation="%s"' % orient if orient else "")
            pm = re.search(r"<%spageMargins\b[^>]*/>" % p, text)
            if pm:
                text = text[:pm.end()] + tag + text[pm.end():]
            else:
                nxt = re.search(r"<%s(headerFooter|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b" % p, text)
                end = re.search(r"</%sworksheet>" % p, text)
                pos = nxt.start() if nxt else end.start()
                text = text[:pos] + tag + text[pos:]
        return text

    @staticmethod
    def _prepare_excel(src, dst, unhide, drop_print_area, drop_hidden=False, fit=False):
        """xlsx/xlsm の一時コピーを作り、非表示解除・印刷範囲削除・1ページ化を行う（元ファイルは触らない）"""
        with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if fit and re.match(r"xl/worksheets/[^/]+\.xml$", item.filename):
                    data = LibreOfficeEngine._fit_one_page(data.decode("utf-8")).encode("utf-8")
                if item.filename == "xl/workbook.xml":
                    text = data.decode("utf-8")
                    if drop_hidden and not unhide:
                        text = LibreOfficeEngine._drop_hidden_sheets(text)
                    if unhide:
                        text = re.sub(r'\sstate="(hidden|veryHidden)"', "", text)
                    if drop_print_area:
                        text = re.sub(r'<definedName[^>]*name="_xlnm\.Print_Area"[^>]*>.*?</definedName>',
                                      "", text, flags=re.S)
                    data = text.encode("utf-8")
                zout.writestr(item, data)

    def convert(self, src, out_pdf, kind, opt):
        src = Path(src)
        work = Path(tempfile.mkdtemp(prefix="officepdf_job_"))
        try:
            tmp_in = work / ("input" + src.suffix.lower())
            ext = src.suffix.lower()
            prepared = False
            if kind == "excel" and ext in (".xlsx", ".xlsm") and (opt["hidden"] or opt["ignore_print_area"] or opt["fit"]):
                try:
                    self._prepare_excel(src, tmp_in, opt["hidden"], opt["ignore_print_area"], fit=opt["fit"])
                    prepared = opt["fit"]
                except Exception:
                    shutil.copy2(src, tmp_in)
            else:
                shutil.copy2(src, tmp_in)

            if kind == "excel":
                filt, o = "calc_pdf_Export", {}
                if opt["fit"] and not prepared:
                    # .xls/.ods など書き換えできない形式：シート全体を1ページにする最終手段
                    o["SinglePageSheets"] = True
            elif kind == "ppt":
                filt, o = "impress_pdf_Export", {"ExportHiddenSlides": bool(opt["hidden"])}
            else:
                filt, o = "writer_pdf_Export", {}
            o["ExportNotes"] = False
            js = ",".join('"%s":{"type":"boolean","value":"%s"}' % (k, str(v).lower()) for k, v in o.items())
            targets = ["pdf:%s:{%s}" % (filt, js), "pdf:%s" % filt]  # 古いLibreOffice向けに予備

            outdir = work / "out"
            outdir.mkdir()
            produced = outdir / "input.pdf"
            last_err = ""
            for target in targets:
                cmd = [self.soffice, "--headless", "--norestore", "--nolockcheck", "--nodefault",
                       "-env:UserInstallation=" + self.profile.as_uri(),
                       "--convert-to", target, "--outdir", str(outdir), str(tmp_in)]
                try:
                    r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                       timeout=opt.get("timeout", 600), **_no_window_flags())
                    last_err = (r.stderr or b"").decode("utf-8", "replace").strip()
                except subprocess.TimeoutExpired:
                    raise ConvertError("時間切れ（ファイルが大きすぎる/応答なし）")
                if produced.exists() and produced.stat().st_size > 0:
                    break
            if not produced.exists():
                raise ConvertError("LibreOfficeで変換できませんでした " + last_err[-200:])
            Path(out_pdf).parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(produced), str(out_pdf))
        finally:
            shutil.rmtree(work, ignore_errors=True)


PS_SCRIPT = r"""
param([string]$Kind, [string]$InPath, [string]$OutPath, [int]$Hidden, [int]$IgnorePrint, [int]$Fit)
$ErrorActionPreference = 'Stop'
$app = $null
try {
  if ($Kind -eq 'excel') {
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false; $app.DisplayAlerts = $false; $app.ScreenUpdating = $false
    try { $app.AskToUpdateLinks = $false; $app.EnableEvents = $false } catch {}
    $wb = $app.Workbooks.Open($InPath, 0, $true)
    if ($Hidden -eq 1) { foreach ($s in $wb.Sheets) { try { if ($s.Visible -ne -1) { $s.Visible = -1 } } catch {} } }
    if ($Fit -eq 1) {
      foreach ($s in $wb.Worksheets) {
        try { if ($s.Visible -eq -1) { $s.ResetAllPageBreaks(); $s.PageSetup.Zoom = $false; $s.PageSetup.FitToPagesWide = 1; $s.PageSetup.FitToPagesTall = 1 } } catch {}
      }
    }
    $wb.ExportAsFixedFormat(0, $OutPath, 0, $true, [bool]$IgnorePrint)
    $wb.Close($false)
  } elseif ($Kind -eq 'word') {
    $app = New-Object -ComObject Word.Application
    $app.Visible = $false; $app.DisplayAlerts = 0
    $doc = $app.Documents.Open($InPath, $false, $true, $false)
    $doc.ExportAsFixedFormat($OutPath, 17)
    $doc.Close(0)
  } elseif ($Kind -eq 'ppt') {
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Open($InPath, -1, 0, 0)
    if ($Hidden -eq 1) { foreach ($sl in $pres.Slides) { try { $sl.SlideShowTransition.Hidden = 0 } catch {} } }
    $pres.SaveAs($OutPath, 32)
    $pres.Close()
  }
} catch {
  [Console]::Error.WriteLine($_.Exception.Message)
  exit 1
} finally {
  if ($app -ne $null) {
    try { $app.Quit() } catch {}
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  }
}
exit 0
"""


class MSOfficeEngine:
    """Windows の Microsoft Office 本体を使って変換（PowerShell経由・追加ライブラリ不要）"""
    name = "Microsoft Office"

    def __init__(self):
        self.dir = Path(tempfile.mkdtemp(prefix="officepdf_ms_"))
        self.ps1 = self.dir / "convert.ps1"
        self.ps1.write_text(PS_SCRIPT, encoding="utf-8-sig")

    def close(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def convert(self, src, out_pdf, kind, opt):
        src = Path(src)
        work = Path(tempfile.mkdtemp(prefix="officepdf_job_", dir=str(self.dir)))
        try:
            tmp_in = work / ("input" + src.suffix.lower())
            shutil.copy2(src, tmp_in)
            tmp_out = work / "output.pdf"
            cmd = ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                   "-File", str(self.ps1), "-Kind", kind, "-InPath", str(tmp_in), "-OutPath", str(tmp_out),
                   "-Hidden", str(int(opt["hidden"])), "-IgnorePrint", str(int(opt["ignore_print_area"])),
                   "-Fit", str(int(opt["fit"]))]
            try:
                r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                   timeout=opt.get("timeout", 600), **_no_window_flags())
            except subprocess.TimeoutExpired:
                raise ConvertError("時間切れ（Officeが応答しません）")
            if r.returncode != 0 or not tmp_out.exists():
                raw = r.stderr or b""
                try:
                    msg = raw.decode("cp932")
                except Exception:
                    msg = raw.decode("utf-8", "replace")
                raise ConvertError("Officeで変換できませんでした " + msg.strip()[-200:])
            Path(out_pdf).parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(tmp_out), str(out_pdf))
        finally:
            shutil.rmtree(work, ignore_errors=True)


def make_engines(choice="auto"):
    """優先順に並んだエンジンのリストを返す（先頭で失敗したら次で再挑戦）"""
    engines = []
    so = find_soffice()
    ms = has_ms_office()
    if choice in ("auto", "office") and ms:
        engines.append(MSOfficeEngine())
    if choice in ("auto", "libreoffice") and so:
        engines.append(LibreOfficeEngine(so))
    if choice == "office" and not ms:
        raise ConvertError("Microsoft Office（Windows版）が見つかりません")
    if not engines:
        raise ConvertError(
            "変換エンジンが見つかりません。\n"
            "LibreOffice（無料）をインストールしてください: https://ja.libreoffice.org/\n"
            "（インストール後はネット接続なしで動きます）")
    return engines


# --------------------------------------------------------------------------
# 3. ファイル収集・出力先の決定・一括変換
# --------------------------------------------------------------------------
def collect(paths, recursive):
    """(ファイル, 基準フォルダ) のリスト"""
    out, seen = [], set()
    for p in paths:
        p = Path(p).expanduser()
        if p.is_dir():
            it = p.rglob("*") if recursive else p.glob("*")
            for f in sorted(it):
                if f.is_file() and f.suffix.lower() in ALL_EXT and not f.name.startswith(("~$", ".~lock")):
                    key = str(f.resolve())
                    if key not in seen:
                        seen.add(key)
                        out.append((f, p))
        elif p.is_file() and p.suffix.lower() in ALL_EXT:
            key = str(p.resolve())
            if key not in seen:
                seen.add(key)
                out.append((p, p.parent))
    return out


def output_path(src, base, out_dir, overwrite):
    src = Path(src)
    if out_dir:
        try:
            rel = src.parent.relative_to(base)
        except ValueError:
            rel = Path()
        folder = Path(out_dir) / rel
    else:
        folder = src.parent
    name = src.stem + ".pdf"
    # 同名で拡張子違い（例: 資料.docx と 資料.xlsx）がある場合の衝突も避ける
    target = folder / name
    if not overwrite:
        i = 1
        while target.exists():
            target = folder / ("%s (%d).pdf" % (src.stem, i))
            i += 1
    return target


def expected_pages(info, opt):
    """PDFに最低限出るはずのページ数（チェック用）"""
    if info["total"] is None:
        return None
    if info["kind"] == "excel":
        n = info["total"] - (0 if opt["hidden"] else info["hidden"])
        return n  # 1シート1ページ以上（空シートは0ページになることがある）
    if info["kind"] == "ppt":
        return info["total"] - (0 if opt["hidden"] else info["hidden"])
    return None  # Wordは環境（フォント）でページ数が変わるため厳密比較しない


def convert_one(engines, src, dst, info, opt):
    errors = []
    for eng in engines:
        try:
            eng.convert(src, dst, info["kind"], opt)
            pages = pdf_page_count(dst)
            warn = ""
            exp = expected_pages(info, opt)
            if exp is not None and pages is not None:
                if info["kind"] == "ppt" and pages != exp:
                    warn = "スライド%d枚に対しPDF%dページ" % (exp, pages)
                elif info["kind"] == "excel" and pages < exp:
                    warn = "空のシートがある可能性（%dシート→%dページ）" % (exp, pages)
                elif info["kind"] == "excel" and opt["fit"] and pages > exp:
                    warn = "1ページに収まらないシートがあります（%dシート→%dページ）" % (exp, pages)
            if info.get("suspect"):
                warn = "パスワード付き/破損ファイルの可能性。PDFの中身を確認してください"
            return {"ok": True, "pages": pages, "engine": eng.name, "warn": warn}
        except Exception as e:
            errors.append("%s: %s" % (eng.name, e))
    return {"ok": False, "error": " / ".join(errors)}


# --------------------------------------------------------------------------
# 4. CLI
# --------------------------------------------------------------------------
def run_cli(args):
    opt = {"hidden": args.hidden, "fit": args.fit, "ignore_print_area": args.ignore_print_area}
    items = collect(args.paths, args.recursive)
    if not items:
        print("対象ファイル（Excel/Word/PowerPoint）が見つかりませんでした。")
        return 1
    try:
        engines = make_engines(args.engine)
    except ConvertError as e:
        print(e)
        return 2
    print("エンジン: %s ／ 対象: %d件\n" % (" → ".join(e.name for e in engines), len(items)))
    ok = 0
    try:
        for i, (src, base) in enumerate(items, 1):
            info = inspect_file(src)
            dst = output_path(src, base, args.out, args.overwrite)
            print("[%d/%d] %s（%s, %s）" % (i, len(items), src.name, KIND_LABEL[info["kind"]], describe(info)))
            t = time.time()
            r = convert_one(engines, src, dst, info, opt)
            if r["ok"]:
                ok += 1
                print("    ✔ %sページ → %s（%.1f秒）%s" % (r["pages"], dst, time.time() - t,
                                                    ("  ⚠ " + r["warn"]) if r["warn"] else ""))
            else:
                print("    ✖ 失敗: " + r["error"])
    finally:
        for e in engines:
            e.close()
    print("\n完了: %d/%d 件成功" % (ok, len(items)))
    return 0 if ok == len(items) else 3


# --------------------------------------------------------------------------
# 5. GUI（tkinter・Python標準）
# --------------------------------------------------------------------------
def run_gui(initial_paths=()):
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.title("%s %s — Office → PDF 一括変換（完全ローカル）" % (APP_NAME, VERSION))
    root.geometry("940x600")
    root.minsize(760, 480)

    items = []          # dict(src, base, info, iid)
    q = queue.Queue()
    state = {"running": False, "last_out": None}

    # --- 上部ボタン ---
    top = ttk.Frame(root, padding=(10, 10, 10, 0))
    top.pack(fill="x")

    v_recursive = tk.BooleanVar(value=True)

    def add_paths(paths, recursive_base=None):
        known = {str(Path(it["src"]).resolve()) for it in items}
        for src, base in collect(paths, v_recursive.get()):
            if str(src.resolve()) in known:
                continue
            info = inspect_file(src)
            shown = str(src.relative_to(base)) if base != src.parent else src.name
            iid = tree.insert("", "end", values=(shown, KIND_LABEL[info["kind"]], describe(info), "", "待機中"))
            items.append({"src": src, "base": base, "info": info, "iid": iid})
        update_summary()

    def on_add_files():
        fs = filedialog.askopenfilenames(
            title="変換するファイルを選択",
            filetypes=[("Office ファイル", " ".join("*" + e for e in sorted(ALL_EXT))), ("すべて", "*.*")])
        if fs:
            add_paths(fs)

    def on_add_folder():
        d = filedialog.askdirectory(title="フォルダを選択（中のOfficeファイルをすべて追加）")
        if d:
            add_paths([d])

    def on_clear():
        if state["running"]:
            return
        tree.delete(*tree.get_children())
        items.clear()
        update_summary()

    def on_remove():
        if state["running"]:
            return
        sel = set(tree.selection())
        for it in [x for x in items if x["iid"] in sel]:
            tree.delete(it["iid"])
            items.remove(it)
        update_summary()

    ttk.Button(top, text="＋ ファイルを追加", command=on_add_files).pack(side="left")
    ttk.Button(top, text="＋ フォルダを追加", command=on_add_folder).pack(side="left", padx=6)
    ttk.Checkbutton(top, text="サブフォルダも含める", variable=v_recursive).pack(side="left", padx=6)
    ttk.Button(top, text="選択を削除", command=on_remove).pack(side="right")
    ttk.Button(top, text="すべてクリア", command=on_clear).pack(side="right", padx=6)

    # --- 一覧 ---
    mid = ttk.Frame(root, padding=10)
    mid.pack(fill="both", expand=True)
    cols = ("name", "kind", "count", "pages", "status")
    tree = ttk.Treeview(mid, columns=cols, show="headings", selectmode="extended")
    for c, label, w, anchor in [("name", "ファイル", 360, "w"), ("kind", "種類", 90, "center"),
                                ("count", "シート/スライド/ページ数", 170, "center"),
                                ("pages", "PDFページ数", 90, "center"), ("status", "状態", 200, "w")]:
        tree.heading(c, text=label)
        tree.column(c, width=w, anchor=anchor, stretch=(c in ("name", "status")))
    sb = ttk.Scrollbar(mid, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    tree.tag_configure("ok", foreground="#1a7f37")
    tree.tag_configure("warn", foreground="#9a6700")
    tree.tag_configure("ng", foreground="#cf222e")

    # --- オプション ---
    optf = ttk.LabelFrame(root, text="オプション", padding=10)
    optf.pack(fill="x", padx=10)

    v_hidden = tk.BooleanVar(value=False)
    v_fit = tk.BooleanVar(value=True)
    v_ignore = tk.BooleanVar(value=False)
    v_overwrite = tk.BooleanVar(value=False)
    v_outmode = tk.StringVar(value="same")
    v_outdir = tk.StringVar(value="")
    v_engine = tk.StringVar(value="auto")

    r1 = ttk.Frame(optf); r1.pack(fill="x")
    ttk.Checkbutton(r1, text="非表示のシート／スライドも含める", variable=v_hidden).pack(side="left")
    ttk.Checkbutton(r1, text="Excel: 1シートを1ページにする（おすすめ）", variable=v_fit).pack(side="left", padx=12)
    ttk.Checkbutton(r1, text="Excel: 印刷範囲を無視（シート全体）", variable=v_ignore).pack(side="left")

    r2 = ttk.Frame(optf); r2.pack(fill="x", pady=(8, 0))
    ttk.Label(r2, text="保存先:").pack(side="left")
    ttk.Radiobutton(r2, text="元ファイルと同じ場所", value="same", variable=v_outmode).pack(side="left", padx=4)
    ttk.Radiobutton(r2, text="指定フォルダ", value="dir", variable=v_outmode).pack(side="left")
    ent = ttk.Entry(r2, textvariable=v_outdir, width=34)
    ent.pack(side="left", padx=4)

    def pick_out():
        d = filedialog.askdirectory(title="PDFの保存先")
        if d:
            v_outdir.set(d)
            v_outmode.set("dir")
    ttk.Button(r2, text="参照…", command=pick_out).pack(side="left")
    ttk.Checkbutton(r2, text="同名PDFを上書き", variable=v_overwrite).pack(side="left", padx=12)

    r3 = ttk.Frame(optf); r3.pack(fill="x", pady=(8, 0))
    ttk.Label(r3, text="変換エンジン:").pack(side="left")
    ttk.Combobox(r3, textvariable=v_engine, width=14, state="readonly",
                 values=("auto", "office", "libreoffice")).pack(side="left", padx=4)
    so, ms = find_soffice(), has_ms_office()
    env_txt = "検出: %s ／ %s" % ("MS Office あり" if ms else "MS Office なし（またはMac）",
                                  "LibreOffice あり" if so else "LibreOffice なし")
    ttk.Label(r3, text=env_txt, foreground="#57606a").pack(side="left", padx=8)
    ttk.Label(r3, text="🔒 通信なし・完全ローカル処理", foreground="#1a7f37").pack(side="right")

    # --- 下部 ---
    bottom = ttk.Frame(root, padding=10)
    bottom.pack(fill="x")
    summary = ttk.Label(bottom, text="")
    summary.pack(side="left")
    pb = ttk.Progressbar(bottom, length=220, mode="determinate")
    pb.pack(side="left", padx=12)

    def open_folder():
        p = state["last_out"]
        if not p:
            return
        if IS_WIN:
            os.startfile(p)  # noqa
        elif IS_MAC:
            subprocess.Popen(["open", p])
        else:
            subprocess.Popen(["xdg-open", p])

    btn_open = ttk.Button(bottom, text="保存先を開く", command=open_folder, state="disabled")
    btn_open.pack(side="right")
    btn_go = ttk.Button(bottom, text="▶ PDFに変換", command=lambda: start())
    btn_go.pack(side="right", padx=6)

    def update_summary():
        n = len(items)
        by = {}
        for it in items:
            by[it["info"]["kind"]] = by.get(it["info"]["kind"], 0) + 1
        detail = "、".join("%s %d" % (KIND_LABEL[k], v) for k, v in by.items())
        summary.config(text="%d件%s" % (n, ("（" + detail + "）") if detail else ""))

    def set_row(iid, **kw):
        vals = list(tree.item(iid, "values"))
        for k, v in kw.items():
            if k in cols:
                vals[cols.index(k)] = v
        tree.item(iid, values=vals, tags=(kw.get("tag"),) if kw.get("tag") else ())

    def start():
        if state["running"] or not items:
            if not items:
                messagebox.showinfo(APP_NAME, "まずファイルかフォルダを追加してください。")
            return
        if v_outmode.get() == "dir" and not v_outdir.get().strip():
            messagebox.showwarning(APP_NAME, "保存先フォルダを指定してください。")
            return
        try:
            engines = make_engines(v_engine.get())
        except ConvertError as e:
            messagebox.showerror(APP_NAME, str(e))
            return
        opt = {"hidden": v_hidden.get(), "fit": v_fit.get(), "ignore_print_area": v_ignore.get()}
        out_dir = v_outdir.get().strip() if v_outmode.get() == "dir" else None
        state["running"] = True
        btn_go.config(state="disabled")
        pb.config(maximum=len(items), value=0)
        for it in items:
            set_row(it["iid"], pages="", status="待機中")
        jobs = [(it["iid"], it["src"], it["base"], it["info"]) for it in items]
        threading.Thread(target=worker, args=(jobs, engines, opt, out_dir, v_overwrite.get()),
                         daemon=True).start()

    def worker(jobs, engines, opt, out_dir, overwrite):
        ok = 0
        try:
            for iid, src, base, info in jobs:
                q.put(("row", iid, {"status": "変換中…"}))
                try:
                    dst = output_path(src, base, out_dir, overwrite)
                    r = convert_one(engines, src, dst, info, opt)
                except Exception as e:
                    r = {"ok": False, "error": str(e)}
                if r["ok"]:
                    ok += 1
                    st = ("⚠ " + r["warn"]) if r["warn"] else "✔ 完了（%s）" % r["engine"]
                    q.put(("row", iid, {"pages": r["pages"] if r["pages"] is not None else "?",
                                        "status": st, "tag": "warn" if r["warn"] else "ok"}))
                    q.put(("out", str(dst.parent)))
                else:
                    q.put(("row", iid, {"status": "✖ " + r["error"], "tag": "ng"}))
                q.put(("step",))
        finally:
            for e in engines:
                e.close()
            q.put(("done", ok, len(jobs)))

    def poll():
        try:
            while True:
                msg = q.get_nowait()
                if msg[0] == "row":
                    set_row(msg[1], **msg[2])
                elif msg[0] == "step":
                    pb.step(1)
                elif msg[0] == "out":
                    state["last_out"] = msg[1]
                    btn_open.config(state="normal")
                elif msg[0] == "done":
                    state["running"] = False
                    btn_go.config(state="normal")
                    messagebox.showinfo(APP_NAME, "完了: %d / %d 件を変換しました。" % (msg[1], msg[2]))
        except queue.Empty:
            pass
        root.after(150, poll)

    # ファイルをアイコンにドロップして起動した場合
    if initial_paths:
        root.after(200, lambda: add_paths(list(initial_paths)))

    update_summary()
    poll()
    root.mainloop()


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Office → PDF 一括変換（完全ローカル）")
    ap.add_argument("paths", nargs="*", help="ファイルまたはフォルダ")
    ap.add_argument("--cli", action="store_true", help="画面を出さずに変換")
    ap.add_argument("--out", help="保存先フォルダ（省略時は元ファイルと同じ場所）")
    ap.add_argument("-r", "--recursive", action="store_true", help="サブフォルダも含める")
    ap.add_argument("--hidden", action="store_true", help="非表示のシート/スライドも含める")
    ap.add_argument("--fit", dest="fit", action="store_true", default=True, help="Excelの1シートを1ページにする（標準）")
    ap.add_argument("--no-fit", dest="fit", action="store_false", help="Excelの改ページ設定どおりに出力（1シートが複数ページになることがある）")
    ap.add_argument("--ignore-print-area", action="store_true", help="Excelの印刷範囲を無視")
    ap.add_argument("--overwrite", action="store_true", help="同名PDFを上書き")
    ap.add_argument("--engine", choices=("auto", "office", "libreoffice"), default="auto")
    args = ap.parse_args()

    if args.cli:
        sys.exit(run_cli(args))
    try:
        import tkinter  # noqa
    except ImportError:
        if args.paths:
            sys.exit(run_cli(args))
        print("画面表示用の tkinter がありません。python.org 版の Python を入れるか、\n"
              "  python3 officepdf.py --cli 変換したいフォルダ\nのようにコマンドで使ってください。")
        sys.exit(1)
    run_gui(args.paths)


if __name__ == "__main__":
    main()
