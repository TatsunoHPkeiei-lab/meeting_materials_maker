#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
リーダーカンファレンス次第作成アプリ
たつの市民病院
"""

import os
import sys
import json
import re
import threading
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# ─── 依存パッケージ チェック ───────────────────────────────────────────────
DEPS: dict[str, bool] = {}

try:
    import pdfplumber
    DEPS["pdfplumber"] = True
except ImportError:
    DEPS["pdfplumber"] = False

try:
    from docx import Document as DocxDoc
    DEPS["docx"] = True
except ImportError:
    DEPS["docx"] = False

try:
    from pptx import Presentation as PptxPrs
    DEPS["pptx"] = True
except ImportError:
    DEPS["pptx"] = False

try:
    import openpyxl
    DEPS["openpyxl"] = True
except ImportError:
    DEPS["openpyxl"] = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.enums import TA_CENTER, TA_RIGHT
    DEPS["reportlab"] = True
except ImportError:
    DEPS["reportlab"] = False

try:
    from anthropic import Anthropic
    ai_client = Anthropic()
    DEPS["anthropic"] = True
except ImportError:
    DEPS["anthropic"] = False

try:
    from pypdf import PdfWriter, PdfReader
    DEPS["pypdf"] = True
except ImportError:
    try:
        from PyPDF2 import PdfWriter, PdfReader  # type: ignore[no-redef]
        DEPS["pypdf"] = True
    except ImportError:
        DEPS["pypdf"] = False

# ─── 定数 ───────────────────────────────────────────────────────────────────
DEPARTMENTS = [
    ("01", "診療部"),
    ("02", "医療技術部"),
    ("03", "看護部"),
    ("04", "地域連携室"),
    ("05", "医療安全対策室"),
    ("06", "感染対策室"),
    ("07", "在宅支援事業所"),
    ("08", "医事課"),
    ("09", "診療情報管理室"),
    ("10", "事務局"),
]
DEPT_MAP = {code: name for code, name in DEPARTMENTS}

SUPPORTED_EXTS = {".pdf", ".docx", ".doc", ".pptx", ".ppt", ".xlsx", ".xls", ".txt"}
TEMPLATE_NAME = "リーダーカンファレンス次第.pdf"

WIN_FONTS = [
    ("C:/Windows/Fonts/yugothb.ttc", 0),
    ("C:/Windows/Fonts/meiryo.ttc", 0),
    ("C:/Windows/Fonts/msgothic.ttc", 0),
    ("C:/Windows/Fonts/msmincho.ttc", 0),
]

_registered_font: str | None = None


def get_jp_font() -> str:
    """日本語フォントをreportlabに登録し、フォント名を返す。"""
    global _registered_font
    if _registered_font:
        return _registered_font
    if not DEPS["reportlab"]:
        return "Helvetica"
    for path, idx in WIN_FONTS:
        if not os.path.exists(path):
            continue
        fname = f"JpFont_{os.path.basename(path).split('.')[0]}"
        try:
            pdfmetrics.registerFont(TTFont(fname, path, subfontIndex=idx))
            _registered_font = fname
            return fname
        except Exception:
            try:
                pdfmetrics.registerFont(TTFont(fname, path))
                _registered_font = fname
                return fname
            except Exception:
                continue
    _registered_font = "Helvetica"
    return "Helvetica"


# ─── ファイル テキスト抽出 ──────────────────────────────────────────────────
def extract_text(filepath: Path) -> tuple[str | None, str | None]:
    """
    ファイルからテキストを抽出する。
    Returns: (text, error_message)
    """
    ext = filepath.suffix.lower()
    try:
        if ext == ".pdf":
            if not DEPS["pdfplumber"]:
                return None, "pdfplumber未インストール"
            with pdfplumber.open(str(filepath)) as pdf:
                parts = [p.extract_text() or "" for p in pdf.pages[:5]]
            text = "\n".join(parts)
            return (text.strip() or None), None

        elif ext in (".docx", ".doc"):
            if not DEPS["docx"]:
                return None, "python-docx未インストール"
            doc = DocxDoc(str(filepath))
            text = "\n".join(p.text for p in doc.paragraphs)
            return (text.strip() or None), None

        elif ext in (".pptx", ".ppt"):
            if not DEPS["pptx"]:
                return None, "python-pptx未インストール"
            prs = PptxPrs(str(filepath))
            parts = []
            for slide in list(prs.slides)[:10]:
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        parts.append(shape.text.strip())
            return ("\n".join(parts).strip() or None), None

        elif ext in (".xlsx", ".xls"):
            if not DEPS["openpyxl"]:
                return None, "openpyxl未インストール"
            wb = openpyxl.load_workbook(str(filepath), read_only=True, data_only=True)
            parts = []
            for ws in list(wb.worksheets)[:3]:
                for i, row in enumerate(ws.iter_rows(values_only=True)):
                    if i >= 50:
                        break
                    row_text = " ".join(str(v) for v in row if v is not None)
                    if row_text.strip():
                        parts.append(row_text)
            return ("\n".join(parts).strip() or None), None

        elif ext == ".txt":
            with open(str(filepath), "r", encoding="utf-8", errors="ignore") as f:
                text = f.read(5000)
            return (text.strip() or None), None

        else:
            return None, f"未対応の形式: {ext}"

    except Exception as e:
        return None, f"{type(e).__name__}: {e}"


# ─── AI解析 ────────────────────────────────────────────────────────────────
def ai_analyze(filename: str, text: str) -> tuple[str, str | None, str]:
    """
    Claude API でタイトルと部署コードを判定する。
    Returns: (title, dept_code_or_None, confidence)
    """
    if not DEPS["anthropic"]:
        return _kw_analyze(filename, text)

    dept_list = "\n".join(f"  {code}: {name}" for code, name in DEPARTMENTS)
    prompt = f"""病院のリーダーカンファレンス用資料を分析してください。

ファイル名: {filename}

テキスト内容（先頭）:
{text[:3000]}

【部署コード一覧】
{dept_list}

【この病院固有のルール】
- 外来は看護部（03）に属します（診療部ではありません）

以下のJSON形式のみで回答してください（説明文不要）:
{{
  "title": "このファイルのタイトルまたは要約（30文字以内）",
  "dept_code": "部署コード01〜10（判断できない場合はnull）",
  "confidence": "high / medium / low"
}}"""

    try:
        response = ai_client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=400,
            messages=[{"role": "user", "content": prompt}],
        )
        raw = response.content[0].text.strip()
        m = re.search(r"\{[^{}]*\}", raw, re.DOTALL)
        if m:
            data = json.loads(m.group())
            title = (data.get("title") or Path(filename).stem).strip()
            dept_code = data.get("dept_code")
            if dept_code not in DEPT_MAP:
                dept_code = None
            confidence = data.get("confidence", "low")
            return title, dept_code, confidence
    except Exception:
        pass

    return _kw_analyze(filename, text)


def _kw_analyze(filename: str, text: str) -> tuple[str, str | None, str]:
    """キーワードマッチングによるフォールバック解析。"""
    kw_map = {
        "01": ["診療部", "医師", "内科", "外科", "医局"],
        "02": ["医療技術部", "検査科", "放射線", "薬剤科", "リハビリ", "臨床検査"],
        "03": ["看護部", "看護師", "看護長", "病棟", "ナース", "外来"],
        "04": ["地域連携室", "地域連携", "退院支援", "相談員"],
        "05": ["医療安全対策室", "医療安全", "インシデント", "アクシデント", "KYT"],
        "06": ["感染対策室", "感染対策", "感染管理", "ICT", "手指衛生"],
        "07": ["在宅支援事業所", "在宅支援", "訪問看護", "訪問介護", "居宅"],
        "08": ["医事課", "医事", "診療報酬", "レセプト", "保険請求"],
        "09": ["診療情報管理室", "診療情報", "診療録", "DPC", "ICD"],
        "10": ["事務局", "事務", "総務", "庶務", "人事"],
    }
    combined = filename + "\n" + (text or "")
    best_code, best_score = None, 0
    for code, kws in kw_map.items():
        score = sum(1 for kw in kws if kw in combined)
        if score > best_score:
            best_score = score
            best_code = code
    title = Path(filename).stem
    if best_score > 0:
        return title, best_code, "medium"
    return title, None, "low"


# ─── 看護部 カスタムソート ──────────────────────────────────────────────────
# 順序: 部署全体告知 > 外来 > 3F急性期 > 4F地域包括ケア > 5F回復期リハビリ
_NURSING_ORDER = [
    (0, ["全体", "部署全体", "告知"]),
    (1, ["外来"]),
    (2, ["3f", "3階", "３f", "３階", "3f", "急性期"]),
    (3, ["4f", "4階", "４f", "４階", "地域包括", "地ケア", "地域包括ケア"]),
    (4, ["5f", "5階", "５f", "５階", "回復期", "回リハ", "リハビリテーション病棟", "回復期リハ"]),
]


def _nursing_sort_key(entry: "FileEntry") -> tuple:
    """看護部ファイルの並び順キーを返す。"""
    combined = (entry.filename + " " + entry.title).lower()
    for priority, keywords in _NURSING_ORDER:
        if any(kw.lower() in combined for kw in keywords):
            return (priority, entry.filename)
    return (99, entry.filename)  # 該当なし → 末尾にファイル名順


_PREFIX_RE = re.compile(r"^\d{4}_")


def _strip_prefix(text: str) -> str:
    """次第表示用: 先頭の「部署番号2桁＋連番2桁＋_」を除去する。"""
    return _PREFIX_RE.sub("", text)


def _sort_group(code: str, group: list) -> list:
    """部署コードに応じたソート済みリストを返す。"""
    if code == "03":
        return sorted(group, key=_nursing_sort_key)
    return sorted(group, key=lambda e: e.filename)


# ─── データクラス ───────────────────────────────────────────────────────────
class FileEntry:
    _counter = 0

    def __init__(self, path: Path):
        FileEntry._counter += 1
        self.id: int = FileEntry._counter
        self.path: Path = path
        self.text: str | None = None
        self.extract_error: str | None = None
        self.title: str = path.stem
        self.dept_code: str | None = None
        self.confidence: str = "low"
        self.status: str = "pending"   # pending / confirmed / hold
        self.seq_override: int | None = None  # None = 自動連番
        self.new_name: str = ""

    @property
    def filename(self) -> str:
        return self.path.name

    @property
    def dept_name(self) -> str:
        return DEPT_MAP.get(self.dept_code or "", "（未設定）")


# ─── メインアプリ ────────────────────────────────────────────────────────────
class AgendaApp(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("リーダーカンファレンス次第作成アプリ")
        self.geometry("1180x800")
        self.minsize(950, 650)

        self.entries: list[FileEntry] = []
        self._entry_by_id: dict[int, FileEntry] = {}

        # 設定変数
        self.var_input_dir = tk.StringVar()
        self.var_output_dir = tk.StringVar()
        self.var_conf_title = tk.StringVar(value="令和8年度 第1回 リーダーカンファレンス")
        self.var_date = tk.StringVar(value="令和8年4月13日（月）")
        self.var_time = tk.StringVar(value="15:00〜　2階大会議室")
        self.var_secretary = tk.StringVar(value="大塚課長")
        self.var_next_date = tk.StringVar(value="未定")
        self.var_next_sec = tk.StringVar(value="未定")

        # 設定変更時にプレビューを自動更新
        for var in (self.var_conf_title, self.var_date, self.var_time,
                    self.var_secretary, self.var_next_date, self.var_next_sec):
            var.trace_add("write", lambda *_: self.after(0, self._refresh_preview))

        self._build_ui()
        self._check_deps()

    # ── UI構築 ─────────────────────────────────────────────────────────────
    def _build_ui(self):
        # ヘッダー
        hdr = tk.Frame(self, bg="#1a4b8c", padx=12, pady=9)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="リーダーカンファレンス次第作成アプリ",
                 font=("メイリオ", 14, "bold"), fg="white", bg="#1a4b8c").pack(side=tk.LEFT)
        tk.Label(hdr, text="たつの市民病院", font=("メイリオ", 10),
                 fg="#aaccff", bg="#1a4b8c").pack(side=tk.RIGHT)

        # メインペイン
        pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        pane.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        left = ttk.Frame(pane)
        right = ttk.Frame(pane)
        pane.add(left, weight=3)
        pane.add(right, weight=2)

        self._build_left(left)
        self._build_right(right)

    def _build_left(self, parent):
        # ── 次第設定 ──
        sf = ttk.LabelFrame(parent, text="次第設定", padding=6)
        sf.pack(fill=tk.X, padx=4, pady=4)
        rows = [
            ("タイトル:", self.var_conf_title, 48),
            ("日付:", self.var_date, 24),
            ("時間・場所:", self.var_time, 24),
            ("書記:", self.var_secretary, 18),
            ("次回開催日:", self.var_next_date, 18),
            ("次回書記:", self.var_next_sec, 18),
        ]
        for r, (lbl, var, w) in enumerate(rows):
            ttk.Label(sf, text=lbl).grid(row=r, column=0, sticky=tk.W, padx=4, pady=2)
            ttk.Entry(sf, textvariable=var, width=w).grid(row=r, column=1, sticky=tk.EW, padx=4, pady=2)
        sf.columnconfigure(1, weight=1)

        # ── フォルダ設定 ──
        df = ttk.LabelFrame(parent, text="フォルダ設定", padding=6)
        df.pack(fill=tk.X, padx=4, pady=4)
        ttk.Label(df, text="入力フォルダ:").grid(row=0, column=0, sticky=tk.W, padx=4)
        ttk.Entry(df, textvariable=self.var_input_dir, width=46).grid(row=0, column=1, sticky=tk.EW, padx=4)
        ttk.Button(df, text="参照", command=self._browse_input).grid(row=0, column=2, padx=4)
        ttk.Label(df, text="出力フォルダ:").grid(row=1, column=0, sticky=tk.W, padx=4, pady=5)
        ttk.Entry(df, textvariable=self.var_output_dir, width=46).grid(row=1, column=1, sticky=tk.EW, padx=4)
        ttk.Button(df, text="参照", command=self._browse_output).grid(row=1, column=2, padx=4)
        df.columnconfigure(1, weight=1)

        # ── アクションボタン ──
        bf = ttk.Frame(parent)
        bf.pack(fill=tk.X, padx=4, pady=4)
        ttk.Button(bf, text="▶ ファイル読込・解析",
                   command=self._start_analysis).pack(side=tk.LEFT, padx=4)
        ttk.Button(bf, text="PDF 次第作成",
                   command=self._generate_pdf).pack(side=tk.LEFT, padx=4)
        ttk.Button(bf, text="ファイルリネーム",
                   command=self._rename_files).pack(side=tk.LEFT, padx=4)
        ttk.Button(bf, text="PDF 結合",
                   command=self._merge_pdfs).pack(side=tk.LEFT, padx=4)
        ttk.Button(bf, text="プレビュー更新",
                   command=self._refresh_preview).pack(side=tk.LEFT, padx=4)

        # ── ファイル一覧 ──
        lf = ttk.LabelFrame(parent, text="ファイル一覧  (ダブルクリック: 編集)", padding=4)
        lf.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        cols = [
            ("id",       "ID",       40,  tk.CENTER),
            ("filename", "ファイル名", 175, tk.W),
            ("title",    "タイトル",  195, tk.W),
            ("dept",     "部署",      115, tk.W),
            ("seq",      "連番",       52, tk.CENTER),
            ("status",   "状態",       55, tk.CENTER),
        ]
        self.tree = ttk.Treeview(lf, columns=[c[0] for c in cols],
                                  show="headings", height=13)
        for cid, chead, cw, ca in cols:
            self.tree.heading(cid, text=chead)
            self.tree.column(cid, width=cw, anchor=ca)

        vsb = ttk.Scrollbar(lf, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.tag_configure("confirmed", foreground="#005500")
        self.tree.tag_configure("hold",      foreground="#bb0000", background="#fff0f0")
        self.tree.tag_configure("pending",   foreground="#886600")

        self.tree.bind("<Double-1>", lambda _: self._edit_selected())
        self.tree.bind("<Button-3>", self._show_context_menu)

        ebf = ttk.Frame(parent)
        ebf.pack(fill=tk.X, padx=4, pady=2)
        ttk.Button(ebf, text="編集",    command=self._edit_selected).pack(side=tk.LEFT, padx=4)
        ttk.Button(ebf, text="確定",    command=self._set_confirmed).pack(side=tk.LEFT, padx=4)
        ttk.Button(ebf, text="保留",    command=self._set_hold).pack(side=tk.LEFT, padx=4)

    def _build_right(self, parent):
        pf = ttk.LabelFrame(parent, text="次第プレビュー  ✏ 直接編集できます（PDF はこの内容で出力）", padding=4)
        pf.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)
        self.preview_text = scrolledtext.ScrolledText(pf, width=44, font=("メイリオ", 10))
        self.preview_text.pack(fill=tk.BOTH, expand=True)

        lf = ttk.LabelFrame(parent, text="処理ログ", padding=4)
        lf.pack(fill=tk.X, padx=4, pady=4)
        self.log_text = scrolledtext.ScrolledText(lf, height=8, font=("Consolas", 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)

    # ── ユーティリティ ──────────────────────────────────────────────────────
    def _log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{ts}] {msg}\n")
        self.log_text.see(tk.END)
        self.update_idletasks()

    def _check_deps(self):
        missing = [k for k, v in DEPS.items() if not v]
        if missing:
            self._log(f"未インストール: {', '.join(missing)}")
            self._log("  → pip install -r requirements.txt を実行してください")

    def _browse_input(self):
        d = filedialog.askdirectory(title="入力フォルダを選択")
        if d:
            self.var_input_dir.set(d)
            if not self.var_output_dir.get():
                self.var_output_dir.set(d)

    def _browse_output(self):
        d = filedialog.askdirectory(title="出力フォルダを選択")
        if d:
            self.var_output_dir.set(d)

    def _get_selected_entry(self) -> "FileEntry | None":
        sel = self.tree.selection()
        if not sel:
            return None
        return self._entry_by_id.get(int(sel[0]))

    # ── 解析 ───────────────────────────────────────────────────────────────
    def _start_analysis(self):
        input_dir = self.var_input_dir.get()
        if not input_dir or not os.path.isdir(input_dir):
            messagebox.showerror("エラー", "入力フォルダを選択してください")
            return

        self.entries.clear()
        self._entry_by_id.clear()
        self.tree.delete(*self.tree.get_children())
        FileEntry._counter = 0

        threading.Thread(target=self._analyze_thread,
                         args=(input_dir,), daemon=True).start()

    def _analyze_thread(self, input_dir: str):
        files = sorted([
            f for f in Path(input_dir).iterdir()
            if f.is_file()
            and f.suffix.lower() in SUPPORTED_EXTS
            and f.name != TEMPLATE_NAME
        ])

        if not files:
            self.after(0, lambda: messagebox.showinfo("情報", "対象ファイルが見つかりませんでした"))
            return

        self.after(0, lambda: self._log(f"{len(files)} 件のファイルを検出"))

        hold_list: list[FileEntry] = []

        for fp in files:
            self.after(0, lambda n=fp.name: self._log(f"解析中: {n}"))
            entry = FileEntry(fp)

            text, err = extract_text(fp)
            entry.text = text
            entry.extract_error = err

            if not text:
                entry.status = "hold"
                hold_list.append(entry)
                self.after(0, lambda e=err: self._log(f"  ⚠ テキスト抽出失敗 → 保留  ({e})"))
            else:
                title, dept_code, confidence = ai_analyze(fp.name, text)
                entry.title = title
                entry.dept_code = dept_code
                entry.confidence = confidence

                if not dept_code or confidence == "low":
                    entry.status = "hold"
                    hold_list.append(entry)
                    self.after(0, lambda t=title: self._log(f"  ⚠ 部署特定不可 → 保留  [{t}]"))
                else:
                    entry.status = "confirmed"
                    self.after(0, lambda d=dept_code, t=title:
                               self._log(f"  ✓ {DEPT_MAP.get(d,'?')}: {t}"))

            self.entries.append(entry)
            self._entry_by_id[entry.id] = entry

        self.after(0, self._refresh_tree)
        self.after(0, self._refresh_preview)

        if hold_list:
            self.after(200, lambda: self._process_holds(hold_list))
        else:
            self.after(0, lambda: self._log(f"解析完了 (確定: {len(self.entries)} 件)"))

    # ── 保留処理 ────────────────────────────────────────────────────────────
    def _process_holds(self, holds: list):
        if not holds:
            self._log("保留ファイルの確認が完了しました")
            self._refresh_tree()
            self._refresh_preview()
            return
        self._show_hold_dialog(holds[0], callback=lambda: self._process_holds(holds[1:]))

    def _show_hold_dialog(self, entry: "FileEntry", callback=None):
        dlg = tk.Toplevel(self)
        dlg.title(f"保留ファイル確認: {entry.filename}")
        dlg.geometry("720x660")
        dlg.resizable(True, True)
        dlg.grab_set()
        dlg.focus_set()

        # ファイル情報
        info = ttk.LabelFrame(dlg, text="ファイル情報", padding=6)
        info.pack(fill=tk.X, padx=10, pady=6)
        ttk.Label(info, text=f"ファイル名: {entry.filename}",
                  font=("メイリオ", 10, "bold")).pack(anchor=tk.W)
        if entry.extract_error:
            ttk.Label(info, text=f"エラー: {entry.extract_error}",
                      foreground="red").pack(anchor=tk.W)

        # テキストプレビュー
        if entry.text:
            tf = ttk.LabelFrame(dlg, text="テキスト内容（先頭）", padding=4)
            tf.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)
            tb = scrolledtext.ScrolledText(tf, height=7, font=("メイリオ", 9))
            tb.insert("1.0", entry.text[:1500])
            tb.config(state=tk.DISABLED)
            tb.pack(fill=tk.BOTH, expand=True)

        # 入力フォーム
        form = ttk.LabelFrame(dlg, text="分類設定", padding=8)
        form.pack(fill=tk.X, padx=10, pady=6)

        # タイトル
        ttk.Label(form, text="タイトル:").grid(row=0, column=0, sticky=tk.W, padx=4, pady=3)
        var_title = tk.StringVar(value=entry.title)
        ttk.Entry(form, textvariable=var_title, width=60).grid(
            row=0, column=1, sticky=tk.EW, padx=4, pady=3)

        # ── ラジオボタン エリア（第１引数・第２引数）横並び ──────────
        radio_area = ttk.Frame(form)
        radio_area.grid(row=1, column=0, columnspan=2, sticky=tk.NSEW, padx=0, pady=3)

        # ── 第１引数：部署 ─────────────────────────────────────────
        dept_lf = ttk.LabelFrame(radio_area, text="部署（第１引数）", padding=6)
        dept_lf.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4)

        var_dept_code = tk.StringVar(value=entry.dept_code or "")
        for code, name in DEPARTMENTS:
            ttk.Radiobutton(dept_lf, text=f"{code}：{name}",
                            variable=var_dept_code, value=code).pack(anchor=tk.W, pady=1)

        # ── 第２引数：連番 ─────────────────────────────────────────
        seq_lf = ttk.LabelFrame(radio_area, text="連番（第２引数）", padding=6)
        seq_lf.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4)

        # 現在値から初期ラジオ選択を決定
        if entry.seq_override is None:
            _init_sel = "auto"
        elif 1 <= entry.seq_override <= 5:
            _init_sel = f"{entry.seq_override:02d}"
        else:
            _init_sel = "manual"

        var_seq_radio  = tk.StringVar(value=_init_sel)
        var_seq_manual = tk.StringVar(
            value="" if (entry.seq_override is None or entry.seq_override <= 5)
            else str(entry.seq_override)
        )

        ttk.Radiobutton(seq_lf, text="自動（並び順から自動付番）",
                        variable=var_seq_radio, value="auto").pack(anchor=tk.W, pady=1)
        for opt in ["01", "02", "03", "04", "05"]:
            ttk.Radiobutton(seq_lf, text=opt,
                            variable=var_seq_radio, value=opt).pack(anchor=tk.W, pady=1)

        manual_row = ttk.Frame(seq_lf)
        manual_row.pack(anchor=tk.W, pady=1)
        ttk.Radiobutton(manual_row, text="手動入力：",
                        variable=var_seq_radio, value="manual").pack(side=tk.LEFT)
        ttk.Entry(manual_row, textvariable=var_seq_manual, width=5).pack(side=tk.LEFT, padx=4)
        ttk.Label(manual_row, text="（06〜99）", foreground="gray").pack(side=tk.LEFT)

        form.columnconfigure(1, weight=1)

        # ボタン
        bf = ttk.Frame(dlg)
        bf.pack(fill=tk.X, padx=10, pady=10)

        def do_confirm():
            entry.title = var_title.get().strip() or entry.path.stem
            code = var_dept_code.get().strip()
            if code in DEPT_MAP:
                entry.dept_code = code
                entry.status = "confirmed"
            else:
                entry.status = "hold"
            # 連番オーバーライド
            seq_sel = var_seq_radio.get()
            if seq_sel == "auto":
                entry.seq_override = None
            elif seq_sel == "manual":
                try:
                    entry.seq_override = max(1, int(var_seq_manual.get()))
                except (ValueError, tk.TclError):
                    entry.seq_override = None
            else:
                try:
                    entry.seq_override = int(seq_sel)
                except ValueError:
                    entry.seq_override = None
            dlg.destroy()
            if callback:
                callback()

        def do_skip():
            entry.status = "hold"
            dlg.destroy()
            if callback:
                callback()

        ttk.Button(bf, text="確定", command=do_confirm).pack(side=tk.LEFT, padx=6)
        ttk.Button(bf, text="保留のまま", command=do_skip).pack(side=tk.LEFT, padx=6)
        ttk.Label(bf, text="※ 後から「編集」ボタンでも設定できます",
                  foreground="gray").pack(side=tk.RIGHT, padx=6)

        dlg.wait_window()

    # ── ツリー / プレビュー 更新 ────────────────────────────────────────────
    def _display_order(self) -> list:
        confirmed = sorted(
            [e for e in self.entries if e.status == "confirmed"],
            key=lambda e: (e.dept_code or "99", e.filename),
        )
        holds   = [e for e in self.entries if e.status == "hold"]
        pending = [e for e in self.entries if e.status == "pending"]
        return confirmed + holds + pending

    def _refresh_tree(self):
        self._compute_new_names()
        self.tree.delete(*self.tree.get_children())
        for entry in self._display_order():
            dept_str = entry.dept_name if entry.dept_code else "（未設定）"
            # 連番表示: 手動設定は "*数字" で区別
            if entry.seq_override is not None:
                seq_str = f"*{entry.seq_override:02d}"
            elif entry.new_name:
                # new_name から連番部分を取り出す (DDSS_...)
                seq_str = entry.new_name[2:4]
            else:
                seq_str = "-"
            self.tree.insert("", tk.END, iid=str(entry.id),
                             values=(entry.id, entry.filename,
                                     entry.title, dept_str, seq_str, entry.status),
                             tags=(entry.status,))

    def _compute_new_names(self):
        """各部署内に連番を付与し new_name を更新する。
        seq_override が設定されているエントリはその番号を使用し、
        残りには重複しない番号を自動で割り当てる。
        """
        dept_groups: dict[str, list[FileEntry]] = {}
        for e in self.entries:
            if e.status == "confirmed" and e.dept_code:
                dept_groups.setdefault(e.dept_code, []).append(e)

        for code, group in dept_groups.items():
            sorted_group = _sort_group(code, group)
            used = {e.seq_override for e in sorted_group if e.seq_override is not None}
            auto_seq = 1
            for e in sorted_group:
                if e.seq_override is not None:
                    seq = e.seq_override
                else:
                    while auto_seq in used:
                        auto_seq += 1
                    seq = auto_seq
                    used.add(seq)
                    auto_seq += 1
                e.new_name = f"{code}{seq:02d}_{e.filename}"

        for e in self.entries:
            if e.status != "confirmed":
                e.new_name = ""

    def _refresh_preview(self):
        self._compute_new_names()
        lines = [
            'たつの市民病院は、"こころある医療"を通して地域に貢献する',
            "",
            f"　　{self.var_conf_title.get()}　次第",
            "",
            f"日時：{self.var_date.get()}",
            f"　　　{self.var_time.get()}",
            f"書記：{self.var_secretary.get()}",
            "",
            "１．連絡事項",
            "",
        ]

        dept_groups: dict[str, list[FileEntry]] = {}
        for e in self.entries:
            if e.status == "confirmed" and e.dept_code:
                dept_groups.setdefault(e.dept_code, []).append(e)

        for i, (code, name) in enumerate(DEPARTMENTS, 1):
            group = _sort_group(code, dept_groups.get(code, []))
            lines.append(f"    {i}. {name}")
            for e in group:
                lines.append(f"       ・{_strip_prefix(e.title)}")
            if not group:
                lines.append("       （資料なし）")

        lines += [
            "",
            "２．その他",
            f"    ● 次回開催日　{self.var_next_date.get()}",
            f"    ● 書記　{self.var_next_sec.get()}",
        ]

        holds = [e for e in self.entries if e.status == "hold"]
        if holds:
            lines += ["", "【保留ファイル（次第未記載）】"]
            lines += [f"    - {e.filename}" for e in holds]

        self.preview_text.delete("1.0", tk.END)
        self.preview_text.insert("1.0", "\n".join(lines))

    # ── 編集 / 確定 / 保留 ─────────────────────────────────────────────────
    def _edit_selected(self):
        entry = self._get_selected_entry()
        if not entry:
            messagebox.showwarning("警告", "ファイルを選択してください")
            return
        self._show_hold_dialog(entry)
        self._refresh_tree()
        self._refresh_preview()

    def _set_confirmed(self):
        entry = self._get_selected_entry()
        if not entry:
            return
        if not entry.dept_code:
            messagebox.showwarning("警告", "部署が未設定です。先に「編集」で部署を設定してください。")
            return
        entry.status = "confirmed"
        self._refresh_tree()
        self._refresh_preview()

    def _set_hold(self):
        entry = self._get_selected_entry()
        if entry:
            entry.status = "hold"
            self._refresh_tree()
            self._refresh_preview()

    # ── 右クリック コンテキストメニュー ────────────────────────────────────
    def _show_context_menu(self, event):
        # クリック位置の行を選択状態にする
        row = self.tree.identify_row(event.y)
        if not row:
            return
        self.tree.selection_set(row)

        entry = self._get_selected_entry()
        if not entry:
            return

        menu = tk.Menu(self, tearoff=0)

        # 部署変更サブメニュー
        dept_menu = tk.Menu(menu, tearoff=0)
        for code, name in DEPARTMENTS:
            label = f"{'✓ ' if entry.dept_code == code else '　'}{name}"
            dept_menu.add_command(
                label=label,
                command=lambda c=code: self._change_dept(c),
            )
        menu.add_cascade(label="部署を変更", menu=dept_menu)
        menu.add_separator()
        menu.add_command(label="詳細編集（タイトル・連番）", command=self._edit_selected)
        menu.add_separator()
        menu.add_command(label="確定", command=self._set_confirmed)
        menu.add_command(label="保留", command=self._set_hold)

        menu.tk_popup(event.x_root, event.y_root)

    def _change_dept(self, code: str):
        entry = self._get_selected_entry()
        if not entry:
            return
        entry.dept_code = code
        entry.status = "confirmed"
        self._refresh_tree()
        self._refresh_preview()
        self._log(f"部署変更: {entry.filename} → {DEPT_MAP[code]}")

    # ── PDF生成 ─────────────────────────────────────────────────────────────
    def _generate_pdf(self):
        if not DEPS["reportlab"]:
            messagebox.showerror("エラー",
                                 "reportlab が未インストールです。\npip install reportlab")
            return
        out_dir = self.var_output_dir.get()
        if not out_dir:
            messagebox.showerror("エラー", "出力フォルダを設定してください")
            return

        holds = [e for e in self.entries if e.status == "hold"]
        if holds:
            if not messagebox.askyesno(
                "確認",
                f"保留ファイルが {len(holds)} 件あります。\n"
                "次第から除外して作成しますか？"
            ):
                return

        self._compute_new_names()
        out_path = os.path.join(out_dir, "次第.pdf")

        try:
            self._build_pdf_from_preview(out_path)
            messagebox.showinfo("完了", f"次第PDFを作成しました:\n{out_path}")
            self._log(f"PDF作成完了: {out_path}")
        except Exception as e:
            messagebox.showerror("エラー", f"PDF作成エラー:\n{e}")
            import traceback
            self._log(f"PDF作成エラー:\n{traceback.format_exc()}")

    def _build_pdf_from_preview(self, output_path: str):
        """プレビューテキストを行ごとに解析してPDFを生成する。
        インデント深さと行頭文字でスタイルを自動判定する。
        【保留ファイル】セクション以降は出力しない。
        """
        font = get_jp_font()
        doc = SimpleDocTemplate(
            output_path, pagesize=A4,
            leftMargin=25*mm, rightMargin=25*mm,
            topMargin=20*mm, bottomMargin=20*mm,
        )

        def S(name, **kw):
            return ParagraphStyle(name, fontName=font, **kw)

        st = {
            "hospital": S("hospital", fontSize=11, alignment=TA_CENTER, spaceAfter=3*mm),
            "title":    S("title",    fontSize=16, alignment=TA_CENTER,
                          spaceAfter=5*mm, spaceBefore=4*mm),
            "info":     S("info",     fontSize=10, alignment=TA_RIGHT,  spaceAfter=2*mm),
            "h1":       S("h1",       fontSize=11, spaceAfter=3*mm, spaceBefore=5*mm),
            "dept":     S("dept",     fontSize=10, leftIndent=12*mm, spaceAfter=2*mm),
            "item":     S("item",     fontSize=9,  leftIndent=24*mm, spaceAfter=1.5*mm),
            "other":    S("other",    fontSize=10, leftIndent=12*mm, spaceAfter=2*mm),
            "normal":   S("normal",   fontSize=10, spaceAfter=2*mm),
        }

        raw   = self.preview_text.get("1.0", tk.END)
        lines = raw.split("\n")

        story: list = []
        prev_empty = False

        for raw_line in lines:
            line = raw_line.rstrip()

            # 保留セクション以降は PDF に出力しない
            if line.lstrip().startswith("【保留ファイル"):
                break

            # 空行 → スペーサー（連続は1つにまとめる）
            if not line.strip():
                if not prev_empty and story:
                    story.append(Spacer(1, 3*mm))
                prev_empty = True
                continue
            prev_empty = False

            stripped = line.strip()
            # 半角スペースのインデント量で階層を判定
            leading = len(line) - len(line.lstrip(" "))

            if leading >= 7:
                # 項目行（・タイトル）
                story.append(Paragraph(stripped, st["item"]))

            elif leading >= 4:
                # 部署名 or その他箇条書き（●）
                sty = st["other"] if stripped.startswith("●") else st["dept"]
                story.append(Paragraph(stripped, sty))

            else:
                # トップレベル行：内容で種別を判定
                if "市民病院" in stripped:
                    story.append(Paragraph(stripped, st["hospital"]))
                elif "次第" in stripped and re.search(r"(令和|年度)", stripped):
                    story.append(Paragraph(stripped, st["title"]))
                elif re.match(r"^(日時：|書記：|　　　)", stripped):
                    story.append(Paragraph(stripped, st["info"]))
                elif re.match(r"^[１２３４５６７８９０]+．", stripped):
                    story.append(Paragraph(stripped, st["h1"]))
                else:
                    story.append(Paragraph(stripped, st["normal"]))

        doc.build(story)

    def _build_pdf(self, output_path: str):
        font = get_jp_font()

        doc = SimpleDocTemplate(
            output_path, pagesize=A4,
            leftMargin=25*mm, rightMargin=25*mm,
            topMargin=20*mm, bottomMargin=20*mm,
        )

        def S(name, **kw):
            return ParagraphStyle(name, fontName=font, **kw)

        st = {
            "hospital": S("hospital", fontSize=11, alignment=TA_CENTER, spaceAfter=3*mm),
            "title":    S("title",    fontSize=16, alignment=TA_CENTER,
                          spaceAfter=5*mm, spaceBefore=4*mm),
            "info":     S("info",     fontSize=10, alignment=TA_RIGHT,  spaceAfter=2*mm),
            "h1":       S("h1",       fontSize=11, spaceAfter=3*mm, spaceBefore=5*mm),
            "dept":     S("dept",     fontSize=10, leftIndent=12*mm, spaceAfter=2*mm),
            "item":     S("item",     fontSize=9,  leftIndent=24*mm, spaceAfter=1.5*mm),
            "other":    S("other",    fontSize=10, leftIndent=12*mm, spaceAfter=2*mm),
        }

        story = [
            Paragraph('たつの市民病院は、"こころある医療"を通して地域に貢献する',
                      st["hospital"]),
            Spacer(1, 4*mm),
            Paragraph(f"{self.var_conf_title.get()}　次第", st["title"]),
            Spacer(1, 3*mm),
            Paragraph(f"日時：{self.var_date.get()}", st["info"]),
            Paragraph(f"　　　{self.var_time.get()}", st["info"]),
            Paragraph(f"書記：{self.var_secretary.get()}", st["info"]),
            Spacer(1, 6*mm),
            Paragraph("１．連絡事項", st["h1"]),
            Spacer(1, 2*mm),
        ]

        dept_groups: dict[str, list[FileEntry]] = {}
        for e in self.entries:
            if e.status == "confirmed" and e.dept_code:
                dept_groups.setdefault(e.dept_code, []).append(e)

        for i, (code, name) in enumerate(DEPARTMENTS, 1):
            group = _sort_group(code, dept_groups.get(code, []))
            story.append(Paragraph(f"{i}．{name}", st["dept"]))
            for e in group:
                story.append(Paragraph(f"・{_strip_prefix(e.title)}", st["item"]))

        story += [
            Spacer(1, 6*mm),
            Paragraph("２．その他", st["h1"]),
            Paragraph(f"●　次回開催日　{self.var_next_date.get()}", st["other"]),
            Paragraph(f"●　書記　{self.var_next_sec.get()}", st["other"]),
        ]

        doc.build(story)

    # ── ファイルリネーム ────────────────────────────────────────────────────
    def _rename_files(self):
        self._compute_new_names()

        to_rename = [
            (e, e.new_name) for e in self.entries
            if e.status == "confirmed" and e.new_name and e.new_name != e.filename
        ]
        if not to_rename:
            messagebox.showinfo("情報", "リネーム対象のファイルがありません")
            return

        preview = "\n".join(
            f"  {e.filename}\n  → {nn}" for e, nn in to_rename[:8]
        )
        if len(to_rename) > 8:
            preview += f"\n  ... 他 {len(to_rename) - 8} 件"

        if not messagebox.askyesno(
            "ファイルリネーム確認",
            f"{len(to_rename)} 件をリネームします:\n\n{preview}\n\n実行しますか？"
        ):
            return

        ok, errs = 0, []
        for entry, new_name in to_rename:
            new_path = entry.path.parent / new_name
            try:
                entry.path.rename(new_path)
                self._log(f"✓ {entry.filename} → {new_name}")
                entry.path = new_path
                ok += 1
            except Exception as e:
                errs.append(f"{entry.filename}: {e}")

        msg = f"{ok} 件リネームしました。"
        if errs:
            msg += "\n\nエラー:\n" + "\n".join(errs[:5])
        messagebox.showinfo("完了", msg)
        self._refresh_tree()
        self._refresh_preview()

    # ── PDF結合 ─────────────────────────────────────────────────────────────
    def _merge_pdfs(self):
        if not DEPS["pypdf"]:
            messagebox.showerror("エラー",
                                 "pypdf が未インストールです。\npip install pypdf")
            return

        out_dir = self.var_output_dir.get()
        if not out_dir:
            messagebox.showerror("エラー", "出力フォルダを設定してください")
            return

        # ── 次第.pdf の確認 ──────────────────────────────────────────────
        agenda_pdf_path = os.path.join(out_dir, "次第.pdf")
        use_agenda = os.path.exists(agenda_pdf_path)
        if not use_agenda:
            if not messagebox.askyesno(
                "確認",
                "出力フォルダに「次第.pdf」が見つかりません。\n"
                "次第なしで資料のみ結合しますか？"
            ):
                return

        # ── 確定済みPDFを new_name の先頭4桁で昇順ソート ────────────────
        self._compute_new_names()
        confirmed_pdfs = sorted(
            [
                e for e in self.entries
                if e.status == "confirmed"
                and e.path.suffix.lower() == ".pdf"
                and e.new_name
            ],
            key=lambda e: e.new_name[:4],
        )

        if not use_agenda and not confirmed_pdfs:
            messagebox.showinfo("情報", "結合対象のPDFがありません")
            return

        # ── 出力ファイル名 ────────────────────────────────────────────────
        title = self.var_conf_title.get().strip()
        safe_title = re.sub(r'[\\/:*?"<>|]', "_", title)
        out_name = f"{safe_title}資料一式.pdf"
        out_path = os.path.join(out_dir, out_name)

        # ── 結合実行 ──────────────────────────────────────────────────────
        writer = PdfWriter()
        merged_count = 0
        skipped: list[str] = []

        if use_agenda:
            try:
                reader = PdfReader(agenda_pdf_path)
                for page in reader.pages:
                    writer.add_page(page)
                merged_count += 1
                self._log(f"追加: 次第.pdf ({len(reader.pages)}ページ)")
            except Exception as e:
                self._log(f"⚠ 次第.pdf 読込エラー: {e}")

        for entry in confirmed_pdfs:
            try:
                reader = PdfReader(str(entry.path))
                for page in reader.pages:
                    writer.add_page(page)
                merged_count += 1
                self._log(f"追加: {entry.new_name} ({len(reader.pages)}ページ)")
            except Exception as e:
                skipped.append(entry.filename)
                self._log(f"⚠ {entry.filename} 読込エラー: {e}")

        if merged_count == 0:
            messagebox.showinfo("情報", "結合できるPDFがありませんでした")
            return

        try:
            with open(out_path, "wb") as f:
                writer.write(f)
        except Exception as e:
            messagebox.showerror("エラー", f"PDF書き込みエラー:\n{e}")
            self._log(f"PDF結合エラー: {e}")
            return

        msg = f"PDF結合が完了しました。\n\n出力先: {out_path}\n結合ファイル数: {merged_count}"
        if skipped:
            msg += f"\n\n⚠ 読込エラーでスキップ ({len(skipped)}件):\n" + "\n".join(skipped[:5])
        messagebox.showinfo("完了", msg)
        self._log(f"PDF結合完了: {out_path}")


# ─── エントリポイント ──────────────────────────────────────────────────────
def main():
    app = AgendaApp()
    app.mainloop()


if __name__ == "__main__":
    main()
