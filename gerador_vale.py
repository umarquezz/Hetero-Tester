import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import openpyxl
import zipfile
import shutil
import copy
import os
import io
import random
import datetime
from lxml import etree
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

TEMPLATE_PATH_OLD = r"C:\Users\USER_6551\Desktop\PLanilhas VIVO\MODELO DE DANO AO PATRIMONIO VIVO.docx"
EXCEL_PATH        = r"C:\Users\USER_6551\Desktop\PLanilhas VIVO\REGIONAL PREÇOS VIVO.xlsx"
LOGO_SOURCE       = TEMPLATE_PATH_OLD   # logo extracted from here (image2.jpeg)

REGIONAIS = {
    "SP - São Paulo": "V140 - SÃO PAULO",
    "Planilha Geral": "Planilha1",
}

W        = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# ─────────────────────────── Excel ───────────────────────────────────────────
def load_prices(sheet_name):
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    ws = wb[sheet_name]
    items = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        sku, desc, valor = row[0], row[1], row[2]
        if sku and desc and valor:
            try:
                items[str(sku).strip()] = {"desc": str(desc).strip(), "valor": float(valor)}
            except (ValueError, TypeError):
                pass
    return items

# ─────────────────────────── Logo helper ─────────────────────────────────────
def _get_logo_bytes():
    try:
        with zipfile.ZipFile(LOGO_SOURCE, "r") as z:
            return z.read("word/media/image2.jpeg")
    except Exception:
        return None

# ─────────────────────────── Shared helpers ──────────────────────────────────
def _fmt_valor(v: float) -> str:
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def _fmt_num(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

# ═══════════════════════════════════════════════════════════════════════════════
#  MODELO ANTIGO — Dano ao Patrimônio (XML zip manipulation)
# ═══════════════════════════════════════════════════════════════════════════════
def _set_run_text(r_el, text):
    for t in r_el.findall(f"{{{W}}}t"):
        r_el.remove(t)
    t = etree.SubElement(r_el, f"{{{W}}}t")
    t.text = text
    if text and (text[0] == " " or text[-1] == " "):
        t.set(XML_SPACE, "preserve")

def _para_text(p_el):
    return "".join(
        (t.text or "") for r in p_el.iter(f"{{{W}}}r") for t in r.iter(f"{{{W}}}t")
    )

def _clear_runs(p_el):
    for tag in (f"{{{W}}}r", f"{{{W}}}proofErr", f"{{{W}}}bookmarkStart", f"{{{W}}}bookmarkEnd"):
        for child in p_el.findall(tag):
            p_el.remove(child)

def _clone_desc_para(tpl, text):
    new_p = copy.deepcopy(tpl)
    _clear_runs(new_p)
    orig_r = tpl.findall(f"{{{W}}}r")
    r = copy.deepcopy(orig_r[0]) if orig_r else etree.SubElement(new_p, f"{{{W}}}r")
    _set_run_text(r, text)
    new_p.append(r)
    return new_p

def _clone_sv_para(tpl, serial, valor_str):
    new_p = copy.deepcopy(tpl)
    _clear_runs(new_p)
    orig_r = tpl.findall(f"{{{W}}}r")
    r0 = copy.deepcopy(orig_r[0])
    _set_run_text(r0, serial)
    new_p.append(r0)
    r1 = copy.deepcopy(orig_r[min(2, len(orig_r)-1)])
    _set_run_text(r1, f"    {valor_str}")
    new_p.append(r1)
    return new_p

def _build_document_old(matricula, nome, data, representante, items, out_path):
    shutil.copy(TEMPLATE_PATH_OLD, out_path)
    with zipfile.ZipFile(out_path, "r") as z:
        xml_bytes = z.read("word/document.xml")

    tree = etree.fromstring(xml_bytes)
    body = tree.find(f"{{{W}}}body")
    all_p = body.findall(f"{{{W}}}p")

    # 1. Matrícula / Nome  [8]
    p8 = all_p[8]
    orig_r = p8.findall(f"{{{W}}}r")
    _clear_runs(p8)
    r = copy.deepcopy(orig_r[0])
    _set_run_text(r, f"{matricula} / {nome}")
    p8.append(r)

    # 2. Save item templates
    tpl_desc  = copy.deepcopy(all_p[10])
    tpl_empty = copy.deepcopy(all_p[11])
    tpl_sv    = copy.deepcopy(all_p[12])

    # 3. Remove example items [10]–[17]
    for p_el in all_p[10:18]:
        body.remove(p_el)

    # 4. Insert new items before TOTAL
    all_p = body.findall(f"{{{W}}}p")
    total_p = all_p[10]

    for item in items:
        val_str   = _fmt_valor(item["valor"])
        desc_text = f"{item['sku']} / {item['desc']}"
        desc   = _clone_desc_para(tpl_desc, desc_text)
        empty1 = copy.deepcopy(tpl_empty)
        sv     = _clone_sv_para(tpl_sv, item["serial"], val_str)
        empty2 = copy.deepcopy(tpl_empty)
        total_p.addprevious(desc)
        total_p.addprevious(empty1)
        total_p.addprevious(sv)
        total_p.addprevious(empty2)

    # 5. Update TOTAL
    total = sum(i["valor"] for i in items)
    total_runs = total_p.findall(f"{{{W}}}r")
    if len(total_runs) >= 4:
        _set_run_text(total_runs[3], f" {_fmt_valor(total)}")
        for extra in total_runs[4:]:
            total_p.remove(extra)

    # 6. Update date (paragraph containing "Paulo" + year)
    for p_el in body.findall(f"{{{W}}}p"):
        txt = _para_text(p_el)
        if "Paulo" in txt and "202" in txt:
            orig_r = p_el.findall(f"{{{W}}}r")
            _clear_runs(p_el)
            r = copy.deepcopy(orig_r[0]) if orig_r else etree.SubElement(p_el, f"{{{W}}}r")
            _set_run_text(r, f"São Paulo, {data}")
            p_el.append(r)
            break

    # 7. Update representative name (paragraph with "Diego")
    if representante:
        for p_el in body.findall(f"{{{W}}}p"):
            txt = _para_text(p_el)
            if "Diego" in txt or "_________ " in txt:
                orig_r = p_el.findall(f"{{{W}}}r")
                if orig_r:
                    _clear_runs(p_el)
                    # Rebuild: underscores + name + underscores using same formatting
                    r0 = copy.deepcopy(orig_r[0])
                    _set_run_text(r0, "_________ ")
                    p_el.append(r0)
                    r1 = copy.deepcopy(orig_r[min(2, len(orig_r)-1)])
                    _set_run_text(r1, representante)
                    p_el.append(r1)
                    r2 = copy.deepcopy(orig_r[min(4, len(orig_r)-1)])
                    _set_run_text(r2, " ______________")
                    p_el.append(r2)
                break

    # 8. Write back
    new_xml = etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = out_path + ".tmp"
    with zipfile.ZipFile(out_path, "r") as zin:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                zout.writestr(info, new_xml if info.filename == "word/document.xml"
                              else zin.read(info.filename))
    os.replace(tmp, out_path)


# ═══════════════════════════════════════════════════════════════════════════════
#  MODELO NOVO — Vale de Material Perdido (python-docx from scratch)
# ═══════════════════════════════════════════════════════════════════════════════
def _cell(row, col, text="", bold=False, size=8, align=WD_ALIGN_PARAGRAPH.LEFT,
          bg=None, italic=False):
    cell = row.cells[col]
    cell.vertical_alignment = 1   # center
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    run = p.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if bg:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"),   "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"),  bg)
        tcPr.append(shd)
    return cell

def _set_col_width(table, col_idx, width_cm):
    for row in table.rows:
        row.cells[col_idx].width = Cm(width_cm)

def _build_document_new(matricula, nome, data, representante,
                        contrato, projeto, ccusto, doc_num,
                        items, out_path):
    doc = Document()

    # Page margins
    for sec in doc.sections:
        sec.left_margin   = Cm(1.8)
        sec.right_margin  = Cm(1.8)
        sec.top_margin    = Cm(1.5)
        sec.bottom_margin = Cm(1.5)

    def add_para(text="", bold=False, size=10, align=WD_ALIGN_PARAGRAPH.LEFT,
                 space_before=0, space_after=4, italic=False, color=None):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after  = Pt(space_after)
        if text:
            run = p.add_run(text)
            run.bold   = bold
            run.italic = italic
            run.font.size = Pt(size)
            run.font.name = "Calibri"
            if color:
                run.font.color.rgb = RGBColor(*color)
        return p

    # ── Header row: logo left | title center ─────────────────────────────────
    hdr_table = doc.add_table(rows=1, cols=2)
    hdr_table.style = "Table Grid"
    # Remove borders
    from docx.oxml import OxmlElement as Ox
    tbl = hdr_table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = Ox("w:tblPr"); tbl.insert(0, tblPr)
    tblBorders = Ox("w:tblBorders")
    for side in ("top","left","bottom","right","insideH","insideV"):
        b = Ox(f"w:{side}")
        b.set(qn("w:val"),   "none")
        b.set(qn("w:sz"),    "0")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "auto")
        tblBorders.append(b)
    tblPr.append(tblBorders)

    logo_cell = hdr_table.rows[0].cells[0]
    logo_cell.width = Cm(4)
    logo_bytes = _get_logo_bytes()
    if logo_bytes:
        lp = logo_cell.paragraphs[0]
        run = lp.add_run()
        run.add_picture(io.BytesIO(logo_bytes), width=Cm(3.0))

    title_cell = hdr_table.rows[0].cells[1]
    title_cell.width = Cm(13.4)
    tp = title_cell.paragraphs[0]
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp.paragraph_format.space_before = Pt(10)
    tr = tp.add_run("Vale de Material Perdido")
    tr.bold = True
    tr.font.size = Pt(14)
    tr.font.name = "Calibri"

    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # ── Print datetime ────────────────────────────────────────────────────────
    now = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    add_para(f"Impresso em: {now}", size=8, space_after=4)

    # ── Info block ────────────────────────────────────────────────────────────
    def info_line(label, value, extra_label="", extra_value=""):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(1)
        def _r(txt, bold=False):
            run = p.add_run(txt)
            run.bold = bold
            run.font.size = Pt(9)
            run.font.name = "Calibri"
        _r(label, bold=True)
        _r(value)
        if extra_label:
            _r(f"    {extra_label}", bold=True)
            _r(extra_value)

    info_line("Contrato: ", contrato, "Projeto: ", projeto)
    info_line("Equipe: ", f"{matricula}/{matricula}/{nome.upper()}")
    info_line("C.Custo: ", ccusto)
    info_line("Data: ", data, "Doc. Criado por: ", matricula)

    p_doc = doc.add_paragraph()
    p_doc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_doc.paragraph_format.space_before = Pt(2)
    p_doc.paragraph_format.space_after  = Pt(6)
    rd = p_doc.add_run(f"Doc.:{doc_num}")
    rd.bold = True
    rd.font.size = Pt(10)
    rd.font.name = "Calibri"

    # ── Items table ───────────────────────────────────────────────────────────
    HDR_BG = "D9D9D9"
    COL_W  = [2.0, 4.4, 0.85, 2.2, 1.0, 1.5, 1.5, 1.0, 1.5, 1.35]
    HEADERS = ["Código","Descrição","Unid.","Cód. Comple","Qtde\nSolic.",
               "Classificação","Valor Unit.\n(R$)","Qtde.\nDesc.",
               "Valor Unit.\nDesc.","Total (R$)"]

    tbl = doc.add_table(rows=1, cols=10)
    tbl.style = "Table Grid"
    hrow = tbl.rows[0]
    for ci, (h, w) in enumerate(zip(HEADERS, COL_W)):
        _cell(hrow, ci, h, bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HDR_BG)
        hrow.cells[ci].width = Cm(w)

    for item in items:
        row = tbl.add_row()
        qty   = item.get("qty", 1)
        serial = item.get("serial", "-") or "-"
        valor = item["valor"]
        total_item = valor * qty
        _cell(row, 0,  item["sku"],              size=8)
        _cell(row, 1,  item["desc"],             size=8)
        _cell(row, 2,  item.get("unid","UN"),    size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(row, 3,  serial,                   size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(row, 4,  _fmt_num(qty),            size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 5,  "Perdido",                size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(row, 6,  _fmt_num(valor),          size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 7,  _fmt_num(qty),            size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 8,  _fmt_num(valor),          size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 9,  _fmt_num(total_item),     size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)

    # ── Total row ─────────────────────────────────────────────────────────────
    total = sum(i["valor"] * i.get("qty", 1) for i in items)
    tot_row = tbl.add_row()
    # Merge cells 0-8 for label
    tot_row.cells[0].merge(tot_row.cells[8])
    p_tot = tot_row.cells[0].paragraphs[0]
    p_tot.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rt = p_tot.add_run("Total (R$):")
    rt.bold = True
    rt.font.size = Pt(9)
    rt.font.name = "Calibri"
    _cell(tot_row, 9, _fmt_num(total), bold=True, size=9, align=WD_ALIGN_PARAGRAPH.RIGHT)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # ── Authorization text ────────────────────────────────────────────────────
    auth = (
        f"Eu, {nome.upper()}, matrícula: {matricula}, nesta data {data}, "
        f"autorizo o desconto dos produtos que constam nesse documento, por motivo de "
        f"PERDA/DEFEITO, conforme artigo 462 parágrafo primeiro da CLT "
        f"(Consolidação das Leis Trabalhistas)."
    )
    add_para(auth, size=9, space_before=6, space_after=20)

    # ── Signature lines ───────────────────────────────────────────────────────
    sig_tbl = doc.add_table(rows=2, cols=4)
    sig_tbl.style = "Table Grid"
    # Remove borders
    st = sig_tbl._tbl
    stPr = st.find(qn("w:tblPr"))
    if stPr is None:
        stPr = Ox("w:tblPr"); st.insert(0, stPr)
    stBorders = Ox("w:tblBorders")
    for side in ("top","left","bottom","right","insideH","insideV"):
        b = Ox(f"w:{side}")
        b.set(qn("w:val"),   "none")
        b.set(qn("w:sz"),    "0")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "auto")
        stBorders.append(b)
    stPr.append(stBorders)

    labels = ["Requisitante", "Supervisor", "Almoxarifado", "Gerente"]
    for ci, lbl in enumerate(labels):
        _cell(sig_tbl.rows[0], ci, "____________________________",
              size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(sig_tbl.rows[1], ci, lbl,
              size=8, align=WD_ALIGN_PARAGRAPH.CENTER)

    # ── Representative note (if provided) ────────────────────────────────────
    if representante:
        add_para(f"\nResponsável Logística: {representante}", size=9,
                 space_before=8, space_after=0)

    doc.save(out_path)


# ═══════════════════════════════════════════════════════════════════════════════
#  SPLASH SCREEN — Matrix rain
AUDIO_PATH = (
    r"C:\Users\USER_6551\Downloads"
    r"\yooooooooooo (Japanese_Chinese Funny Scream) - Sound Effect for Editing"
    r" - Sound Library (youtube).mp3"
)

# ── MCI audio helpers (Windows built-in, no extra libs) ──────────────────────
import ctypes
_winmm = ctypes.windll.winmm

def _audio_play(path):
    try:
        _winmm.mciSendStringW(f'open "{path}" type mpegvideo alias _splash_snd',
                              None, 0, None)
        _winmm.mciSendStringW('play _splash_snd repeat', None, 0, None)
    except Exception:
        pass

def _audio_stop():
    try:
        _winmm.mciSendStringW('stop _splash_snd',  None, 0, None)
        _winmm.mciSendStringW('close _splash_snd', None, 0, None)
    except Exception:
        pass

# ═══════════════════════════════════════════════════════════════════════════════
_MATRIX_CHARS = (
    "アイウエオカキクケコサシスセソタチツテトナニヌネノ"
    "ハヒフヘホマミムメモヤユヨラリルレロワヲン"
    "木本水火土金山川日月竹林風雷雨雪花草石田"
    "0123456789"
    "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    "αβγδζηθλμπσφψ"
    "╔╗╚╝║═╠╣╦╩╬"
)

def _load_splash_bg(w, h):
    """Load matrix_face.png/jpg from the same folder as this script.
    Returns a PIL-backed PhotoImage or None if unavailable."""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    for name in ["matrix_face.png", "matrix_face.jpg", "matrix_face.jpeg",
                 "splash.png", "splash.jpg"]:
        path = os.path.join(script_dir, name)
        if os.path.exists(path):
            try:
                from PIL import Image, ImageTk, ImageEnhance
                img = Image.open(path).convert("RGBA").resize((w, h), Image.LANCZOS)
                # Darken slightly so the rain characters stay readable on top
                img_rgb = Image.new("RGB", img.size, (0, 0, 0))
                img_rgb.paste(img, mask=img.split()[3] if img.mode == "RGBA" else None)
                img_rgb = ImageEnhance.Brightness(img_rgb).enhance(0.85)
                return ImageTk.PhotoImage(img_rgb)
            except Exception:
                pass
    return None


class SplashScreen(tk.Toplevel):
    W, H     = 700, 480
    FS       = 14                   # character grid size (px)
    TRAIL    = [                    # lead → fade colours
        "#ffffff",                  # lead: white flash
        "#00ff41",                  # bright Matrix green
        "#00dd38",
        "#00bb2f",
        "#009924",
        "#007719",
        "#00550f",
        "#003308",
        "#001503",
    ]
    def __init__(self, parent):
        super().__init__(parent)
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{self.W}x{self.H}+{(sw-self.W)//2}+{(sh-self.H)//2}")
        self.configure(bg="black")

        # Modelo escolhido pelo usuário (retornado ao App)
        self.selected_model = None

        self.cv = tk.Canvas(self, bg="black", width=self.W, height=self.H,
                            highlightthickness=0)
        self.cv.pack(fill="both", expand=True)

        # ── Background image ──────────────────────────────────────────────────
        self._bg_photo = _load_splash_bg(self.W, self.H)
        if self._bg_photo:
            self.cv.create_image(0, 0, image=self._bg_photo,
                                 anchor="nw", tags="bg")

        self.n_cols = self.W // self.FS
        self.n_rows = self.H // self.FS
        self.drops  = [random.randint(-self.n_rows, -1) for _ in range(self.n_cols)]
        self.speed  = [random.choice([1, 1, 1, 2])      for _ in range(self.n_cols)]
        self._tick  = 0
        self._alive = True

        self._draw_overlay()
        self._animate()

        # ── Áudio em loop — chamada direta (MCI é assíncrono) ────────────────
        _audio_play(AUDIO_PATH)

    # ── static overlay ────────────────────────────────────────────────────────
    def _draw_overlay(self):
        cx, cy = self.W // 2, self.H // 2

        def _shadow(x, y, text, fill, font, **kw):
            for dx, dy in [(-1,-1),(1,-1),(-1,1),(1,1),(0,2),(2,0),(-2,0),(0,-2)]:
                self.cv.create_text(x+dx, y+dy, text=text, fill="#000000",
                                    font=font, tags="overlay", **kw)
            self.cv.create_text(x, y, text=text, fill=fill, font=font,
                                tags="overlay", **kw)

        # Título no topo
        _shadow(cx, 36, "GERADOR DE COMPROVANTE",
                "#00ff41", ("Courier New", 17, "bold"))
        _shadow(cx, 64, "VIVO  ·  FFA  INFRAESTRUTURA",
                "#00ee33", ("Courier New", 11))
        self.cv.create_line(cx-200, 80, cx+200, 80,
                             fill="#00ff41", width=1, tags="overlay")

        # ── Botões de seleção de modelo (rodapé) ─────────────────────────────
        btn_style = dict(
            font=("Courier New", 12, "bold"),
            fg="#00ff41", bg="#001a00",
            activeforeground="#ffffff", activebackground="#004400",
            relief="flat", cursor="hand2", bd=0,
            padx=18, pady=10,
        )

        btn_antigo = tk.Button(
            self,
            text="📄  Dano ao Patrimônio",
            **btn_style,
            command=lambda: self._select("antigo"),
        )
        btn_novo = tk.Button(
            self,
            text="📋  Vale de Material Perdido",
            **btn_style,
            command=lambda: self._select("novo"),
        )

        # Borda verde nos botões via highlight
        for btn in (btn_antigo, btn_novo):
            btn.config(highlightbackground="#00ff41", highlightthickness=1,
                       highlightcolor="#00ff41")

        self.cv.create_window(cx - 140, self.H - 55,
                               window=btn_antigo, tags="overlay")
        self.cv.create_window(cx + 140, self.H - 55,
                               window=btn_novo,   tags="overlay")

        # Instrução
        _shadow(cx, self.H - 20,
                "▲  selecione o modelo para continuar  ▲",
                "#007722", ("Courier New", 8))

    # ── animation loop ────────────────────────────────────────────────────────
    def _animate(self):
        if not self._alive:
            return
        self._tick += 1
        self.cv.delete("rain")

        for i in range(self.n_cols):
            # Advance this column only on its speed tick
            if self._tick % self.speed[i] != 0:
                continue

            drop = self.drops[i]
            x    = i * self.FS + self.FS // 2

            for j, color in enumerate(self.TRAIL):
                row = drop - j
                if 0 <= row < self.n_rows:
                    y  = row * self.FS
                    ch = random.choice(_MATRIX_CHARS)
                    self.cv.create_text(
                        x, y,
                        text=ch,
                        fill=color,
                        font=("Courier New", self.FS - 2),
                        tags="rain",
                    )

            self.drops[i] += 1
            if self.drops[i] > self.n_rows + len(self.TRAIL):
                # Reset with random gap so columns restart at different times
                self.drops[i] = random.randint(-self.n_rows, -4)

        # Layer order: bg (bottom) → rain → overlay → status (top)
        if self._bg_photo:
            self.cv.tag_lower("bg")
        self.cv.tag_raise("overlay")
        self.cv.tag_raise("status")


        self.after(45, self._animate)

    def _select(self, model):
        """Chamado quando o usuário clica num dos botões de modelo."""
        self.selected_model = model
        self._alive = False
        _audio_stop()
        self.after(80, self.destroy)   # pequeno delay para MCI fechar antes


# ═══════════════════════════════════════════════════════════════════════════════
#  UI
# ═══════════════════════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()                      # hide main window during splash

        splash = SplashScreen(self)
        self.wait_window(splash)             # block until splash closes

        selected = getattr(splash, "selected_model", "antigo") or "antigo"

        self.title("Gerador de Comprovante - VIVO / FFA")
        self.resizable(False, False)
        self.configure(bg="#f0f0f0")
        self.prices = {}
        self.items_list = []
        self._build_ui()
        self._load_region()

        # Aplica o modelo escolhido na tela de entrada
        self.modelo_doc.set(selected)
        self._on_doc_model_change()

        self.deiconify()

    # ── Paleta de cores ───────────────────────────────────────────────────────
    C = dict(
        bg      = "#F2EEF8",   # fundo geral — lilás muito claro
        card    = "#FFFFFF",   # fundo dos cards
        primary = "#660099",   # roxo VIVO
        pdk     = "#4A006E",   # roxo escuro (hover/active)
        plt     = "#EDE0F7",   # roxo pálido (highlight)
        text    = "#1A1A1A",
        text2   = "#666666",
        border  = "#C9B3E0",
        sep     = "#D8CCE5",
        green   = "#1B6B3A",
        red     = "#B71C1C",
    )

    def _build_ui(self):
        C = self.C
        self.configure(bg=C["bg"])

        # ── ttk Style ────────────────────────────────────────────────────────
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".",
            background=C["bg"], foreground=C["text"],
            font=("Segoe UI", 9))
        st.configure("TFrame",      background=C["bg"])
        st.configure("TLabel",      background=C["bg"], foreground=C["text"])
        st.configure("TRadiobutton",background=C["bg"], foreground=C["text"],
                     font=("Segoe UI", 10))
        st.map("TRadiobutton", background=[("active", C["bg"])])
        st.configure("TCombobox",   fieldbackground="white",
                     selectbackground=C["primary"], selectforeground="white")
        st.configure("TSpinbox",    fieldbackground="white")
        st.configure("Treeview",
            background="white", foreground=C["text"],
            rowheight=24, fieldbackground="white",
            font=("Segoe UI", 9))
        st.configure("Treeview.Heading",
            background=C["primary"], foreground="white",
            font=("Segoe UI", 9, "bold"), relief="flat")
        st.map("Treeview.Heading",
            background=[("active", C["pdk"])])
        st.map("Treeview",
            background=[("selected", C["plt"])],
            foreground=[("selected", C["pdk"])])
        st.configure("Vertical.TScrollbar",
            background=C["border"], troughcolor=C["bg"],
            arrowcolor=C["primary"])

        def lbl(parent, text, bold=False, color=None):
            return tk.Label(parent, text=text, bg=C["card"],
                            fg=color or C["text"],
                            font=("Segoe UI", 9, "bold" if bold else "normal"))

        def entry(parent, var, width):
            e = tk.Entry(parent, textvariable=var, width=width,
                         relief="solid", bd=1, bg="white",
                         highlightbackground=C["border"],
                         highlightthickness=1,
                         font=("Segoe UI", 9))
            return e

        def card(parent, title, icon="", row=0, padx=12, pady=(6,2)):
            """Cria um card branco com barra roxa no topo e título."""
            outer = tk.Frame(parent, bg=C["card"],
                             highlightbackground=C["border"],
                             highlightthickness=1)
            outer.grid(row=row, column=0, sticky="ew", padx=padx, pady=pady)
            # Barra roxa fina no topo
            tk.Frame(outer, bg=C["primary"], height=3).pack(fill="x")
            # Título
            tk.Label(outer, text=f"  {icon}  {title}",
                     bg=C["card"], fg=C["primary"],
                     font=("Segoe UI", 10, "bold"),
                     anchor="w").pack(fill="x", padx=4, pady=(4,0))
            # Separador
            tk.Frame(outer, bg=C["sep"], height=1).pack(fill="x", padx=8, pady=(2,4))
            # Área de conteúdo
            inner = tk.Frame(outer, bg=C["card"])
            inner.pack(fill="both", padx=10, pady=(0,10))
            return outer, inner

        def btn(parent, text, command, bg=None, fg="white",
                font_size=10, padx=14, pady=7):
            b = tk.Button(parent, text=text, command=command,
                          bg=bg or C["primary"], fg=fg,
                          activebackground=C["pdk"], activeforeground="white",
                          font=("Segoe UI", font_size, "bold"),
                          relief="flat", cursor="hand2", bd=0,
                          padx=padx, pady=pady)
            b.bind("<Enter>", lambda e: b.config(bg=C["pdk"]))
            b.bind("<Leave>", lambda e: b.config(bg=bg or C["primary"]))
            return b

        # ════════════════════════════════════════════════════════════════════
        # HEADER
        # ════════════════════════════════════════════════════════════════════
        hdr = tk.Frame(self, bg=C["primary"])
        hdr.grid(row=0, column=0, sticky="ew")
        tk.Label(hdr, text="⚡", bg=C["primary"], fg="white",
                 font=("Segoe UI", 18), padx=10, pady=8).pack(side="left")
        tk.Label(hdr, text="Gerador de Comprovante",
                 bg=C["primary"], fg="white",
                 font=("Segoe UI", 14, "bold"), pady=8).pack(side="left")
        tk.Label(hdr, text="VIVO · FFA Infraestrutura",
                 bg=C["primary"], fg="#D9AEFF",
                 font=("Segoe UI", 9), padx=14).pack(side="right", pady=8)

        # ════════════════════════════════════════════════════════════════════
        # MODELO DO DOCUMENTO
        # ════════════════════════════════════════════════════════════════════
        _, f_sel = card(self, "Modelo do documento", "📋", row=1)
        self.modelo_doc = tk.StringVar(value="antigo")
        for val, txt, ico in [
            ("antigo", "Dano ao Patrimônio (Antigo)",      "📄"),
            ("novo",   "Vale de Material Perdido (Novo)",  "📊"),
        ]:
            rb = ttk.Radiobutton(f_sel, text=f"{ico}  {txt}",
                                  variable=self.modelo_doc, value=val,
                                  command=self._on_doc_model_change)
            rb.pack(side="left", padx=(0, 30))

        # ════════════════════════════════════════════════════════════════════
        # DADOS DO TÉCNICO
        # ════════════════════════════════════════════════════════════════════
        _, f_tec = card(self, "Dados do Técnico", "👤", row=2)

        # Row 0
        lbl(f_tec, "Matrícula:").grid(row=0, column=0, sticky="w", pady=(0,6))
        self.matricula = entry(f_tec, tk.StringVar(), 15)
        self.matricula.grid(row=0, column=1, sticky="w", padx=(4,20), pady=(0,6))

        lbl(f_tec, "Nome completo:").grid(row=0, column=2, sticky="w", pady=(0,6))
        self.nome = entry(f_tec, tk.StringVar(), 34)
        self.nome.grid(row=0, column=3, columnspan=3, sticky="w", padx=4, pady=(0,6))

        # Row 1
        lbl(f_tec, "Regional:").grid(row=1, column=0, sticky="w", pady=(0,6))
        self.regional_var = tk.StringVar()
        self.regional_cb = ttk.Combobox(f_tec, textvariable=self.regional_var,
                                         values=list(REGIONAIS.keys()),
                                         state="readonly", width=24,
                                         font=("Segoe UI", 9))
        self.regional_cb.grid(row=1, column=1, columnspan=2, sticky="w",
                               padx=(4,20), pady=(0,6))
        self.regional_cb.set(list(REGIONAIS.keys())[0])
        self.regional_cb.bind("<<ComboboxSelected>>", lambda _: self._load_region())

        lbl(f_tec, "Data:").grid(row=1, column=3, sticky="w", pady=(0,6))
        self.data_var = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        entry(f_tec, self.data_var, 13).grid(row=1, column=4, sticky="w",
                                              padx=4, pady=(0,6))

        # Row 2
        lbl(f_tec, "Representante:").grid(row=2, column=0, sticky="w")
        self.representante_var = tk.StringVar()
        entry(f_tec, self.representante_var, 50).grid(row=2, column=1,
              columnspan=5, sticky="w", padx=4)

        # ════════════════════════════════════════════════════════════════════
        # CAMPOS EXTRAS (modelo novo)
        # ════════════════════════════════════════════════════════════════════
        self.frame_novo_outer, f_novo = card(self, "Campos adicionais — Vale de Material", "🗂", row=3)
        self.frame_novo_outer.grid_remove()

        lbl(f_novo, "Contrato:").grid(row=0, column=0, sticky="w", pady=(0,6))
        self.contrato_var = tk.StringVar(value="32")
        entry(f_novo, self.contrato_var, 7).grid(row=0, column=1, sticky="w",
                                                  padx=(4,20), pady=(0,6))
        lbl(f_novo, "Projeto:").grid(row=0, column=2, sticky="w", pady=(0,6))
        self.projeto_var = tk.StringVar(value="INSTALAÇÃO GPON SP")
        entry(f_novo, self.projeto_var, 30).grid(row=0, column=3, sticky="w",
                                                   padx=4, pady=(0,6))
        lbl(f_novo, "C.Custo:").grid(row=1, column=0, sticky="w")
        self.ccusto_var = tk.StringVar(value="126/IHS SP- INSTALAÇÃO")
        entry(f_novo, self.ccusto_var, 32).grid(row=1, column=1, columnspan=3,
                                                  sticky="w", padx=(4,0))
        lbl(f_novo, "Doc.:").grid(row=1, column=4, sticky="w", padx=(16,0))
        self.docnum_var = tk.StringVar()
        entry(f_novo, self.docnum_var, 16).grid(row=1, column=5, sticky="w", padx=4)

        # ════════════════════════════════════════════════════════════════════
        # ADICIONAR ITEM
        # ════════════════════════════════════════════════════════════════════
        _, f_add = card(self, "Adicionar Item", "➕", row=4)

        lbl(f_add, "Equipamento / Modelo:").grid(row=0, column=0, sticky="w",
                                                    columnspan=2, pady=(0,6))
        self.modelo_var = tk.StringVar()
        self.modelo_cb  = ttk.Combobox(f_add, textvariable=self.modelo_var,
                                        state="readonly", width=58,
                                        font=("Segoe UI", 9))
        self.modelo_cb.grid(row=0, column=2, columnspan=6, sticky="w",
                             padx=(4,0), pady=(0,6))
        self.modelo_cb.bind("<<ComboboxSelected>>", self._on_model_select)

        fields = [
            ("Serial:",    "serial_var",  tk.StringVar(),  20),
            ("Valor R$:",  "valor_var",   tk.StringVar(),  11),
        ]
        for ci, (lbl_txt, attr, var, w) in enumerate(fields):
            lbl(f_add, lbl_txt).grid(row=1, column=ci*2, sticky="w", padx=(0 if ci==0 else 10, 0))
            e = entry(f_add, var, w)
            e.grid(row=1, column=ci*2+1, sticky="w", padx=(4, 6))
            setattr(self, attr, var)
            if attr == "serial_var":
                e.config(textvariable=self.serial_var)
            else:
                e.config(textvariable=self.valor_var)

        lbl(f_add, "Qtde:").grid(row=1, column=4, sticky="w", padx=(10,0))
        self.qty_var = tk.IntVar(value=1)
        ttk.Spinbox(f_add, from_=1, to=999, textvariable=self.qty_var,
                    width=5, font=("Segoe UI", 9)).grid(row=1, column=5,
                    sticky="w", padx=(4,6))

        lbl(f_add, "Unid.:").grid(row=1, column=6, sticky="w", padx=(10,0))
        self.unid_var = tk.StringVar(value="UN")
        ttk.Combobox(f_add, textvariable=self.unid_var,
                     values=["UN","UND","PÇ","RL","UNI"],
                     state="readonly", width=5,
                     font=("Segoe UI", 9)).grid(row=1, column=7,
                     sticky="w", padx=(4,10))

        btn(f_add, "➕  Adicionar", self._add_item,
            padx=18, pady=7).grid(row=1, column=8)

        # ════════════════════════════════════════════════════════════════════
        # LISTA DE ITENS
        # ════════════════════════════════════════════════════════════════════
        _, f_list = card(self, "Itens adicionados", "📦", row=5)

        cols = ("sku","descricao","serial","qtde","valor","total")
        self.tree = ttk.Treeview(f_list, columns=cols, show="headings", height=6)
        widths = [("SKU",110),("Descrição",310),("Serial",145),
                  ("Qtde",50),("Valor Unit.",90),("Total",90)]
        anchors = ["w","w","w","center","e","e"]
        for (head,w), col, anch in zip(widths, cols, anchors):
            self.tree.heading(col, text=head)
            self.tree.column(col,  width=w, anchor=anch)
        # Zebra striping tags
        self.tree.tag_configure("odd",  background="#F9F5FD")
        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(f_list, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)

        btn(f_list, "🗑  Remover item selecionado", self._remove_item,
            bg=C["red"], pady=5, padx=12,
            font_size=9).pack(pady=(8,0))

        # ════════════════════════════════════════════════════════════════════
        # RODAPÉ: TOTAL + GERAR
        # ════════════════════════════════════════════════════════════════════
        foot = tk.Frame(self, bg=C["bg"])
        foot.grid(row=6, column=0, sticky="ew", padx=12, pady=(4,12))

        total_box = tk.Frame(foot, bg=C["primary"],
                              highlightbackground=C["pdk"], highlightthickness=1)
        total_box.pack(side="left")
        tk.Label(total_box, text="  TOTAL  ", bg=C["primary"], fg="#D9AEFF",
                 font=("Segoe UI", 9)).pack(side="left", padx=(4,0))
        self.total_lbl = tk.Label(total_box, text="R$ 0,00",
                                   bg=C["primary"], fg="white",
                                   font=("Segoe UI", 14, "bold"), padx=10, pady=6)
        self.total_lbl.pack(side="left")

        btn(foot, "📄  Gerar Documento", self._generate,
            bg=C["green"], padx=20, pady=8).pack(side="right")

    def _on_doc_model_change(self):
        if self.modelo_doc.get() == "novo":
            self.frame_novo_outer.grid(row=3, column=0, sticky="ew", padx=12, pady=(4, 2))
        else:
            self.frame_novo_outer.grid_remove()

    def _load_region(self):
        sheet = REGIONAIS.get(self.regional_var.get(), "Planilha1")
        try:
            self.prices = load_prices(sheet)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível carregar a planilha:\n{e}")
            return
        labels = [f"{sku}  –  {v['desc']}" for sku, v in sorted(self.prices.items())]
        self.modelo_cb["values"] = labels
        if labels:
            self.modelo_cb.set(labels[0])
            self._on_model_select()

    def _on_model_select(self, *_):
        sel = self.modelo_var.get()
        if not sel:
            return
        sku = sel.split("  –  ")[0].strip()
        info = self.prices.get(sku)
        if info:
            self.valor_var.set(f"{info['valor']:.2f}".replace(".", ","))

    def _add_item(self):
        sel = self.modelo_var.get()
        serial = self.serial_var.get().strip()
        if not sel:
            messagebox.showwarning("Atenção", "Selecione um modelo.")
            return
        sku  = sel.split("  –  ")[0].strip()
        desc = self.prices[sku]["desc"] if sku in self.prices else sel.split("  –  ")[-1].strip()
        try:
            valor = float(self.valor_var.get().replace(",", "."))
        except ValueError:
            messagebox.showwarning("Atenção", "Valor inválido.")
            return
        try:
            qty = int(self.qty_var.get())
            if qty < 1:
                raise ValueError
        except (ValueError, tk.TclError):
            messagebox.showwarning("Atenção", "Quantidade inválida.")
            return
        # Serial obrigatório apenas para qty=1 no modelo antigo
        if not serial and qty == 1 and self.modelo_doc.get() == "antigo":
            messagebox.showwarning("Atenção", "Informe o número de serial.")
            return
        if not serial:
            serial = "-"
        unid  = self.unid_var.get()
        total = valor * qty

        self.items_list.append({"sku": sku, "desc": desc, "serial": serial,
                                 "valor": valor, "qty": qty, "unid": unid})
        tag = "odd" if len(self.items_list) % 2 else "even"
        self.tree.insert("", "end", tags=(tag,), values=(
            sku, desc, serial, qty,
            _fmt_valor(valor), _fmt_valor(total)
        ))
        self.serial_var.set("")
        self._update_total()

    def _remove_item(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        self.tree.delete(sel[0])
        self.items_list.pop(idx)
        self._update_total()

    def _update_total(self):
        total = sum(i["valor"] * i.get("qty", 1) for i in self.items_list)
        self.total_lbl.config(text=_fmt_valor(total))

    def _generate(self):
        mat  = self.matricula.get().strip()
        nome = self.nome.get().strip()
        data = self.data_var.get().strip()
        rep  = self.representante_var.get().strip()

        if not mat or not nome:
            messagebox.showwarning("Atenção", "Preencha matrícula e nome.")
            return
        if not self.items_list:
            messagebox.showwarning("Atenção", "Adicione ao menos um item.")
            return

        modelo = self.modelo_doc.get()
        sugestao = f"Comprovante_{mat}_{nome.split()[0]}.docx" if modelo == "antigo" \
                   else f"Vale_Material_{mat}_{nome.split()[0]}.docx"

        out_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
            initialfile=sugestao,
            title="Salvar documento como…",
        )
        if not out_path:
            return

        try:
            if modelo == "antigo":
                _build_document_old(mat, nome, data, rep, self.items_list, out_path)
            else:
                _build_document_new(
                    mat, nome, data, rep,
                    self.contrato_var.get().strip(),
                    self.projeto_var.get().strip(),
                    self.ccusto_var.get().strip(),
                    self.docnum_var.get().strip(),
                    self.items_list, out_path
                )
            messagebox.showinfo("Sucesso", f"Documento gerado:\n{out_path}")
            os.startfile(out_path)
        except Exception as e:
            messagebox.showerror("Erro ao gerar documento", str(e))


if __name__ == "__main__":
    app = App()
    app.mainloop()
