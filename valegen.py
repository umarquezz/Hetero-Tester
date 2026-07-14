"""
ValeGen — Gerador de Comprovantes VIVO · FFA Infraestrutura
Versão 1.0
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import openpyxl
import zipfile
import shutil
import copy
import os
import io
import json
import datetime
from lxml import etree
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

APP_NAME    = "ValeGen"
APP_VERSION = "1.0"
APP_SUB     = "Gerador de Comprovantes · VIVO / FFA Infraestrutura"

# ─────────────────────────── Config persistente ──────────────────────────────
# Suporte a PyInstaller (sys.frozen) e execução normal
import sys as _sys
if getattr(_sys, "frozen", False):
    _EXE_DIR    = os.path.dirname(_sys.executable)   # pasta onde o .exe está
    _BUNDLE_DIR = getattr(_sys, "_MEIPASS", _EXE_DIR) # pasta temporária com os dados embutidos
    _BASE_DIR   = _EXE_DIR
else:
    _EXE_DIR    = os.path.dirname(os.path.abspath(__file__))
    _BUNDLE_DIR = _EXE_DIR
    _BASE_DIR   = _EXE_DIR

CONFIG_FILE = os.path.join(_BASE_DIR, "valegen_config.json")

# Nomes padrão dos arquivos — buscados primeiro na mesma pasta do executável
_TEMPLATE_NAME = "MODELO DE DANO AO PATRIMONIO VIVO.docx"
_EXCEL_NAME    = "REGIONAL PREÇOS VIVO.xlsx"

_LEGACY_DEFAULTS = {
    "template_path": r"C:\Users\USER_6551\Desktop\PLanilhas VIVO\MODELO DE DANO AO PATRIMONIO VIVO.docx",
    "excel_path":    r"C:\Users\USER_6551\Desktop\PLanilhas VIVO\REGIONAL PREÇOS VIVO.xlsx",
}

def _find_bundled(filename):
    """Procura arquivo em: pasta do .exe → pasta _MEIPASS → legado hardcoded."""
    for folder in (_EXE_DIR, _BUNDLE_DIR):
        p = os.path.join(folder, filename)
        if os.path.exists(p):
            return p
    return None

def _load_config():
    # 1ª prioridade: arquivos embutidos / na mesma pasta do executável
    tpl_found   = _find_bundled(_TEMPLATE_NAME)
    excel_found = _find_bundled(_EXCEL_NAME)
    cfg = {
        "template_path": tpl_found   or _LEGACY_DEFAULTS["template_path"],
        "excel_path":    excel_found or _LEGACY_DEFAULTS["excel_path"],
    }
    # 2ª prioridade: config.json salvo (só aplica se arquivo ainda existir)
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                for key in ("template_path", "excel_path"):
                    if key in saved and os.path.exists(saved[key]):
                        cfg[key] = saved[key]
        except Exception:
            pass
    return cfg

def _save_config(cfg):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

CFG = _load_config()

def _get_template():  return CFG["template_path"]
def _get_excel():     return CFG["excel_path"]

# ─────────────────────────── Constantes Word ─────────────────────────────────
REGIONAIS = {
    "SP - São Paulo": "V140 - SÃO PAULO",
    "Planilha Geral": "Planilha1",
}

W         = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# ─────────────────────────── Excel ───────────────────────────────────────────
def load_prices(sheet_name):
    wb = openpyxl.load_workbook(_get_excel(), data_only=True)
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
        with zipfile.ZipFile(_get_template(), "r") as z:
            return z.read("word/media/image2.jpeg")
    except Exception:
        return None

# ─────────────────────────── Formatação ──────────────────────────────────────
def _fmt_valor(v: float) -> str:
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def _fmt_num(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

# ═══════════════════════════════════════════════════════════════════════════════
#  MODELO ANTIGO — Dano ao Patrimônio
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
    for tag in (f"{{{W}}}r", f"{{{W}}}proofErr",
                f"{{{W}}}bookmarkStart", f"{{{W}}}bookmarkEnd"):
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
    shutil.copy(_get_template(), out_path)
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

    # 2. Salva templates
    tpl_desc  = copy.deepcopy(all_p[10])
    tpl_empty = copy.deepcopy(all_p[11])
    tpl_sv    = copy.deepcopy(all_p[12])

    # 3. Remove exemplos [10]–[17]
    for p_el in all_p[10:18]:
        body.remove(p_el)

    # 4. Insere novos itens antes do TOTAL
    all_p   = body.findall(f"{{{W}}}p")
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

    # 5. Atualiza TOTAL
    total = sum(i["valor"] for i in items)
    total_runs = total_p.findall(f"{{{W}}}r")
    if len(total_runs) >= 4:
        _set_run_text(total_runs[3], f" {_fmt_valor(total)}")
        for extra in total_runs[4:]:
            total_p.remove(extra)

    # 6. Atualiza data
    for p_el in body.findall(f"{{{W}}}p"):
        txt = _para_text(p_el)
        if "Paulo" in txt and "202" in txt:
            orig_r = p_el.findall(f"{{{W}}}r")
            _clear_runs(p_el)
            r = copy.deepcopy(orig_r[0]) if orig_r else etree.SubElement(p_el, f"{{{W}}}r")
            _set_run_text(r, f"São Paulo, {data}")
            p_el.append(r)
            break

    # 7. Atualiza representante
    if representante:
        for p_el in body.findall(f"{{{W}}}p"):
            txt = _para_text(p_el)
            if "Diego" in txt or "_________ " in txt:
                orig_r = p_el.findall(f"{{{W}}}r")
                if orig_r:
                    _clear_runs(p_el)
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

    # 8. Escreve de volta
    new_xml = etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = out_path + ".tmp"
    with zipfile.ZipFile(out_path, "r") as zin:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                zout.writestr(info, new_xml if info.filename == "word/document.xml"
                              else zin.read(info.filename))
    os.replace(tmp, out_path)


# ═══════════════════════════════════════════════════════════════════════════════
#  MODELO NOVO — Vale de Material Perdido
# ═══════════════════════════════════════════════════════════════════════════════
def _cell(row, col, text="", bold=False, size=8, align=WD_ALIGN_PARAGRAPH.LEFT,
          bg=None, italic=False):
    from docx.oxml import OxmlElement as Ox
    cell = row.cells[col]
    cell.vertical_alignment = 1
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    run = p.add_run(text)
    run.bold      = bold
    run.italic    = italic
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if bg:
        tc   = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd  = OxmlElement("w:shd")
        shd.set(qn("w:val"),   "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"),  bg)
        tcPr.append(shd)
    return cell

def _build_document_new(matricula, nome, data, representante,
                        contrato, projeto, ccusto, doc_num,
                        items, out_path):
    from docx.oxml import OxmlElement as Ox

    doc = Document()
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
            run.bold      = bold
            run.italic    = italic
            run.font.size = Pt(size)
            run.font.name = "Calibri"
            if color:
                run.font.color.rgb = RGBColor(*color)
        return p

    # Cabeçalho: logo | título
    hdr_table = doc.add_table(rows=1, cols=2)
    hdr_table.style = "Table Grid"
    tbl   = hdr_table._tbl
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
        lp  = logo_cell.paragraphs[0]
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

    now = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    add_para(f"Impresso em: {now}", size=8, space_after=4)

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

    HDR_BG  = "D9D9D9"
    COL_W   = [2.0, 4.4, 0.85, 2.2, 1.0, 1.5, 1.5, 1.0, 1.5, 1.35]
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
        row        = tbl.add_row()
        qty        = item.get("qty", 1)
        serial     = item.get("serial", "-") or "-"
        valor      = item["valor"]
        total_item = valor * qty
        _cell(row, 0, item["sku"],           size=8)
        _cell(row, 1, item["desc"],          size=8)
        _cell(row, 2, item.get("unid","UN"), size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(row, 3, serial,                size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(row, 4, _fmt_num(qty),         size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 5, "Perdido",             size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(row, 6, _fmt_num(valor),       size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 7, _fmt_num(qty),         size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 8, _fmt_num(valor),       size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)
        _cell(row, 9, _fmt_num(total_item),  size=8, align=WD_ALIGN_PARAGRAPH.RIGHT)

    total   = sum(i["valor"] * i.get("qty", 1) for i in items)
    tot_row = tbl.add_row()
    tot_row.cells[0].merge(tot_row.cells[8])
    p_tot = tot_row.cells[0].paragraphs[0]
    p_tot.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rt = p_tot.add_run("Total (R$):")
    rt.bold = True; rt.font.size = Pt(9); rt.font.name = "Calibri"
    _cell(tot_row, 9, _fmt_num(total), bold=True, size=9, align=WD_ALIGN_PARAGRAPH.RIGHT)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    auth = (
        f"Eu, {nome.upper()}, matrícula: {matricula}, nesta data {data}, "
        f"autorizo o desconto dos produtos que constam nesse documento, por motivo de "
        f"PERDA/DEFEITO, conforme artigo 462 parágrafo primeiro da CLT "
        f"(Consolidação das Leis Trabalhistas)."
    )
    add_para(auth, size=9, space_before=6, space_after=20)

    sig_tbl = doc.add_table(rows=2, cols=4)
    sig_tbl.style = "Table Grid"
    st   = sig_tbl._tbl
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
    for ci, lbl_txt in enumerate(labels):
        _cell(sig_tbl.rows[0], ci, "____________________________",
              size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
        _cell(sig_tbl.rows[1], ci, lbl_txt,
              size=8, align=WD_ALIGN_PARAGRAPH.CENTER)

    if representante:
        add_para(f"\nResponsável Logística: {representante}", size=9,
                 space_before=8, space_after=0)

    doc.save(out_path)


# ═══════════════════════════════════════════════════════════════════════════════
#  TELA DE CONFIGURAÇÃO (primeiro uso)
# ═══════════════════════════════════════════════════════════════════════════════
class SetupDialog(tk.Toplevel):
    """Mostrada quando os arquivos configurados não são encontrados."""

    C = dict(
        bg="#F2EEF8", card="#FFFFFF", primary="#660099", pdk="#4A006E",
        text="#1A1A1A", border="#C9B3E0", sep="#D8CCE5",
    )

    def __init__(self, parent):
        super().__init__(parent)
        self.title("ValeGen — Configuração inicial")
        self.resizable(False, False)
        self.configure(bg=self.C["bg"])
        self.grab_set()
        C = self.C

        # Centraliza
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = 560, 300
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        # Header roxo
        hdr = tk.Frame(self, bg=C["primary"])
        hdr.pack(fill="x")
        tk.Label(hdr, text=f"⚙  Configuração — {APP_NAME}",
                 bg=C["primary"], fg="white",
                 font=("Segoe UI", 12, "bold"),
                 padx=16, pady=10).pack(side="left")

        body = tk.Frame(self, bg=C["card"])
        body.pack(fill="both", expand=True, padx=16, pady=12)

        tk.Label(body,
                 text="Selecione os arquivos necessários para o funcionamento do sistema.",
                 bg=C["card"], fg=C["text"],
                 font=("Segoe UI", 9), wraplength=500,
                 justify="left").grid(row=0, column=0, columnspan=3,
                                      sticky="w", pady=(0, 12))

        def _row(r, label, var, filetypes):
            tk.Label(body, text=label, bg=C["card"], fg=C["text"],
                     font=("Segoe UI", 9, "bold")).grid(row=r, column=0,
                     sticky="w", pady=4)
            e = tk.Entry(body, textvariable=var, width=46,
                         relief="solid", bd=1, font=("Segoe UI", 9))
            e.grid(row=r, column=1, sticky="ew", padx=(8,4), pady=4)
            tk.Button(body, text="…", command=lambda v=var, ft=filetypes: _browse(v, ft),
                      bg=C["primary"], fg="white",
                      activebackground=C["pdk"], activeforeground="white",
                      relief="flat", font=("Segoe UI", 9, "bold"),
                      padx=8, pady=3, cursor="hand2").grid(row=r, column=2, pady=4)

        def _browse(var, filetypes):
            p = filedialog.askopenfilename(filetypes=filetypes)
            if p:
                var.set(p)

        self.tpl_var   = tk.StringVar(value=CFG["template_path"])
        self.excel_var = tk.StringVar(value=CFG["excel_path"])

        _row(1, "Template Word (.docx):", self.tpl_var,
             [("Word Document","*.docx"),("Todos","*.*")])
        _row(2, "Planilha de preços (.xlsx):", self.excel_var,
             [("Excel","*.xlsx"),("Todos","*.*")])

        tk.Frame(body, bg=self.C["sep"], height=1).grid(
            row=3, column=0, columnspan=3, sticky="ew", pady=(12,8))

        tk.Button(body, text="  ✔  Salvar e continuar  ",
                  command=self._save,
                  bg=C["primary"], fg="white",
                  activebackground=C["pdk"], activeforeground="white",
                  relief="flat", font=("Segoe UI", 10, "bold"),
                  padx=14, pady=7, cursor="hand2").grid(
                  row=4, column=0, columnspan=3)

        self.ok = False

    def _save(self):
        tpl   = self.tpl_var.get().strip()
        excel = self.excel_var.get().strip()
        if not os.path.exists(tpl):
            messagebox.showerror("Arquivo não encontrado",
                                 f"Template não encontrado:\n{tpl}", parent=self)
            return
        if not os.path.exists(excel):
            messagebox.showerror("Arquivo não encontrado",
                                 f"Planilha não encontrada:\n{excel}", parent=self)
            return
        CFG["template_path"] = tpl
        CFG["excel_path"]    = excel
        _save_config(CFG)
        self.ok = True
        self.destroy()


# ═══════════════════════════════════════════════════════════════════════════════
#  SPLASH SCREEN — Profissional
# ═══════════════════════════════════════════════════════════════════════════════
class SplashScreen(tk.Toplevel):
    W, H = 500, 300

    C = dict(
        primary="#660099", pdk="#4A006E",
        light="#EDE0F7", bg="#F2EEF8",
        text="#1A1A1A", sub="#555555",
    )

    def __init__(self, parent):
        super().__init__(parent)
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{self.W}x{self.H}+{(sw-self.W)//2}+{(sh-self.H)//2}")
        self.configure(bg=self.C["bg"])

        self._build()
        self._progress = 0
        self._step()

    def _build(self):
        C = self.C

        # Barra roxa superior
        top = tk.Frame(self, bg=C["primary"], height=6)
        top.pack(fill="x")

        # Corpo central
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=0, pady=0)

        # Tenta carregar logo FFA da pasta do script
        logo_bytes = _get_logo_bytes()
        if logo_bytes:
            try:
                from PIL import Image, ImageTk
                img = Image.open(io.BytesIO(logo_bytes)).convert("RGBA")
                img.thumbnail((70, 70), Image.LANCZOS)
                self._logo_img = ImageTk.PhotoImage(img)
                tk.Label(body, image=self._logo_img,
                         bg=C["bg"]).pack(pady=(28, 6))
            except Exception:
                logo_bytes = None

        if not logo_bytes:
            tk.Label(body, text="⚡",
                     bg=C["bg"], fg=C["primary"],
                     font=("Segoe UI", 36)).pack(pady=(28, 6))

        # Nome do app
        tk.Label(body, text=APP_NAME,
                 bg=C["bg"], fg=C["primary"],
                 font=("Segoe UI", 28, "bold")).pack()

        # Subtítulo
        tk.Label(body, text=APP_SUB,
                 bg=C["bg"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(pady=(2, 0))

        # Linha divisória
        tk.Frame(body, bg=C["primary"], height=1).pack(
            fill="x", padx=40, pady=(16, 0))

        # Barra de progresso
        pb_frame = tk.Frame(body, bg=C["bg"])
        pb_frame.pack(fill="x", padx=40, pady=(8, 0))

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Splash.Horizontal.TProgressbar",
                        troughcolor=C["light"],
                        background=C["primary"],
                        bordercolor=C["bg"],
                        lightcolor=C["primary"],
                        darkcolor=C["pdk"],
                        thickness=8)

        self._pb = ttk.Progressbar(pb_frame, orient="horizontal",
                                   length=420, maximum=100,
                                   style="Splash.Horizontal.TProgressbar")
        self._pb.pack()

        # Status
        self._status_var = tk.StringVar(value="Iniciando…")
        tk.Label(body, textvariable=self._status_var,
                 bg=C["bg"], fg=C["sub"],
                 font=("Segoe UI", 8)).pack(pady=(4, 0))

        # Rodapé
        tk.Label(self,
                 text=f"v{APP_VERSION}  ·  VIVO / FFA Infraestrutura",
                 bg=C["bg"], fg="#AAAAAA",
                 font=("Segoe UI", 7)).pack(side="bottom", pady=6)

        # Barra roxa inferior
        tk.Frame(self, bg=C["primary"], height=3).pack(side="bottom", fill="x")

    _STEPS = [
        (20,  "Carregando configurações…"),
        (45,  "Acessando planilha de preços…"),
        (70,  "Preparando modelos de documento…"),
        (90,  "Finalizando…"),
        (100, "Pronto!"),
    ]
    _step_idx = 0

    def _step(self):
        if self._step_idx >= len(self._STEPS):
            self.after(300, self.destroy)
            return
        target, msg = self._STEPS[self._step_idx]
        self._step_idx += 1
        self._animate_to(target, msg)

    def _animate_to(self, target, msg, current=None):
        if current is None:
            current = int(self._pb["value"])
        if current < target:
            current += 2
            self._pb["value"] = current
            self.after(18, lambda: self._animate_to(target, msg, current))
        else:
            self._pb["value"] = target
            self._status_var.set(msg)
            self.after(280, self._step)


# ═══════════════════════════════════════════════════════════════════════════════
#  APLICAÇÃO PRINCIPAL
# ═══════════════════════════════════════════════════════════════════════════════
class App(tk.Tk):

    C = dict(
        bg      = "#F2EEF8",
        card    = "#FFFFFF",
        primary = "#660099",
        pdk     = "#4A006E",
        plt     = "#EDE0F7",
        text    = "#1A1A1A",
        text2   = "#666666",
        border  = "#C9B3E0",
        sep     = "#D8CCE5",
        green   = "#1B6B3A",
        red     = "#B71C1C",
    )

    def __init__(self):
        super().__init__()
        self.withdraw()

        # Splash de carregamento
        splash = SplashScreen(self)
        self.wait_window(splash)

        # Verifica configuração antes de mostrar a UI
        if not os.path.exists(_get_template()) or not os.path.exists(_get_excel()):
            setup = SetupDialog(self)
            self.wait_window(setup)
            if not setup.ok:
                self.destroy()
                return

        self.title(f"{APP_NAME} — Gerador de Comprovantes VIVO / FFA")
        self.resizable(False, False)
        self.prices     = {}
        self.items_list = []
        self._build_ui()
        self._load_region()
        self.deiconify()

    # ── Helpers de UI ─────────────────────────────────────────────────────────
    def _lbl(self, parent, text, bold=False, color=None):
        C = self.C
        return tk.Label(parent, text=text, bg=C["card"],
                        fg=color or C["text"],
                        font=("Segoe UI", 9, "bold" if bold else "normal"))

    def _entry(self, parent, var, width):
        C = self.C
        return tk.Entry(parent, textvariable=var, width=width,
                        relief="solid", bd=1, bg="white",
                        highlightbackground=C["border"],
                        highlightthickness=1,
                        font=("Segoe UI", 9))

    def _card(self, parent, title, icon="", row=0, padx=12, pady=(6,2)):
        C = self.C
        outer = tk.Frame(parent, bg=C["card"],
                         highlightbackground=C["border"],
                         highlightthickness=1)
        outer.grid(row=row, column=0, sticky="ew", padx=padx, pady=pady)
        tk.Frame(outer, bg=C["primary"], height=3).pack(fill="x")
        tk.Label(outer, text=f"  {icon}  {title}",
                 bg=C["card"], fg=C["primary"],
                 font=("Segoe UI", 10, "bold"),
                 anchor="w").pack(fill="x", padx=4, pady=(4,0))
        tk.Frame(outer, bg=C["sep"], height=1).pack(fill="x", padx=8, pady=(2,4))
        inner = tk.Frame(outer, bg=C["card"])
        inner.pack(fill="both", padx=10, pady=(0,10))
        return outer, inner

    def _btn(self, parent, text, command, bg=None, fg="white",
             font_size=10, padx=14, pady=7):
        C = self.C
        b = tk.Button(parent, text=text, command=command,
                      bg=bg or C["primary"], fg=fg,
                      activebackground=C["pdk"], activeforeground="white",
                      font=("Segoe UI", font_size, "bold"),
                      relief="flat", cursor="hand2", bd=0,
                      padx=padx, pady=pady)
        _bg = bg or C["primary"]
        b.bind("<Enter>", lambda e: b.config(bg=C["pdk"]))
        b.bind("<Leave>", lambda e: b.config(bg=_bg))
        return b

    # ── Build UI ──────────────────────────────────────────────────────────────
    def _build_ui(self):
        C = self.C
        self.configure(bg=C["bg"])

        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".",
            background=C["bg"], foreground=C["text"],
            font=("Segoe UI", 9))
        st.configure("TFrame",       background=C["bg"])
        st.configure("TLabel",       background=C["bg"], foreground=C["text"])
        st.configure("TRadiobutton", background=C["bg"], foreground=C["text"],
                     font=("Segoe UI", 10))
        st.map("TRadiobutton", background=[("active", C["bg"])])
        st.configure("TCombobox",
                     fieldbackground="white",
                     selectbackground=C["primary"],
                     selectforeground="white")
        st.configure("TSpinbox", fieldbackground="white")
        st.configure("Treeview",
            background="white", foreground=C["text"],
            rowheight=24, fieldbackground="white",
            font=("Segoe UI", 9))
        st.configure("Treeview.Heading",
            background=C["primary"], foreground="white",
            font=("Segoe UI", 9, "bold"), relief="flat")
        st.map("Treeview.Heading", background=[("active", C["pdk"])])
        st.map("Treeview",
            background=[("selected", C["plt"])],
            foreground=[("selected", C["pdk"])])
        st.configure("Vertical.TScrollbar",
            background=C["border"], troughcolor=C["bg"],
            arrowcolor=C["primary"])

        # ── Header ────────────────────────────────────────────────────────────
        hdr = tk.Frame(self, bg=C["primary"])
        hdr.grid(row=0, column=0, sticky="ew")
        tk.Label(hdr, text="⚡", bg=C["primary"], fg="white",
                 font=("Segoe UI", 18), padx=12, pady=8).pack(side="left")
        tk.Label(hdr, text=APP_NAME,
                 bg=C["primary"], fg="white",
                 font=("Segoe UI", 15, "bold"), pady=8).pack(side="left")
        tk.Label(hdr, text="Gerador de Comprovantes",
                 bg=C["primary"], fg="#D9AEFF",
                 font=("Segoe UI", 9), padx=6).pack(side="left", pady=8)
        tk.Label(hdr, text="VIVO · FFA Infraestrutura",
                 bg=C["primary"], fg="#D9AEFF",
                 font=("Segoe UI", 9), padx=14).pack(side="right", pady=8)

        # Link configurações
        cfg_btn = tk.Label(hdr, text="⚙ Configurar arquivos",
                           bg=C["primary"], fg="#D9AEFF",
                           font=("Segoe UI", 8), cursor="hand2", padx=8)
        cfg_btn.pack(side="right", pady=8)
        cfg_btn.bind("<Button-1>", lambda e: self._open_settings())
        cfg_btn.bind("<Enter>", lambda e: cfg_btn.config(fg="white"))
        cfg_btn.bind("<Leave>", lambda e: cfg_btn.config(fg="#D9AEFF"))

        # ── Modelo do documento ───────────────────────────────────────────────
        _, f_sel = self._card(self, "Modelo do documento", "📋", row=1)
        self.modelo_doc = tk.StringVar(value="antigo")
        for val, txt, ico in [
            ("antigo", "Dano ao Patrimônio",     "📄"),
            ("novo",   "Vale de Material Perdido","📊"),
        ]:
            ttk.Radiobutton(f_sel, text=f"{ico}  {txt}",
                            variable=self.modelo_doc, value=val,
                            command=self._on_doc_model_change).pack(
                            side="left", padx=(0, 30))

        # ── Dados do Técnico ──────────────────────────────────────────────────
        _, f_tec = self._card(self, "Dados do Técnico", "👤", row=2)

        self._lbl(f_tec, "Matrícula:").grid(row=0, column=0, sticky="w", pady=(0,6))
        self.matricula = self._entry(f_tec, tk.StringVar(), 15)
        self.matricula.grid(row=0, column=1, sticky="w", padx=(4,20), pady=(0,6))

        self._lbl(f_tec, "Nome completo:").grid(row=0, column=2, sticky="w", pady=(0,6))
        self.nome = self._entry(f_tec, tk.StringVar(), 34)
        self.nome.grid(row=0, column=3, columnspan=3, sticky="w", padx=4, pady=(0,6))

        self._lbl(f_tec, "Regional:").grid(row=1, column=0, sticky="w", pady=(0,6))
        self.regional_var = tk.StringVar()
        self.regional_cb  = ttk.Combobox(f_tec, textvariable=self.regional_var,
                                          values=list(REGIONAIS.keys()),
                                          state="readonly", width=24,
                                          font=("Segoe UI", 9))
        self.regional_cb.grid(row=1, column=1, columnspan=2, sticky="w",
                               padx=(4,20), pady=(0,6))
        self.regional_cb.set(list(REGIONAIS.keys())[0])
        self.regional_cb.bind("<<ComboboxSelected>>", lambda _: self._load_region())

        self._lbl(f_tec, "Data:").grid(row=1, column=3, sticky="w", pady=(0,6))
        self.data_var = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        self._entry(f_tec, self.data_var, 13).grid(row=1, column=4, sticky="w",
                                                    padx=4, pady=(0,6))

        self._lbl(f_tec, "Representante:").grid(row=2, column=0, sticky="w")
        self.representante_var = tk.StringVar()
        self._entry(f_tec, self.representante_var, 50).grid(
            row=2, column=1, columnspan=5, sticky="w", padx=4)

        # ── Campos adicionais (modelo novo) ───────────────────────────────────
        self.frame_novo_outer, f_novo = self._card(
            self, "Campos adicionais — Vale de Material", "🗂", row=3)
        self.frame_novo_outer.grid_remove()

        self._lbl(f_novo, "Contrato:").grid(row=0, column=0, sticky="w", pady=(0,6))
        self.contrato_var = tk.StringVar(value="32")
        self._entry(f_novo, self.contrato_var, 7).grid(row=0, column=1, sticky="w",
                                                        padx=(4,20), pady=(0,6))
        self._lbl(f_novo, "Projeto:").grid(row=0, column=2, sticky="w", pady=(0,6))
        self.projeto_var = tk.StringVar(value="INSTALAÇÃO GPON SP")
        self._entry(f_novo, self.projeto_var, 30).grid(row=0, column=3, sticky="w",
                                                        padx=4, pady=(0,6))
        self._lbl(f_novo, "C.Custo:").grid(row=1, column=0, sticky="w")
        self.ccusto_var = tk.StringVar(value="126/IHS SP- INSTALAÇÃO")
        self._entry(f_novo, self.ccusto_var, 32).grid(row=1, column=1, columnspan=3,
                                                       sticky="w", padx=(4,0))
        self._lbl(f_novo, "Doc.:").grid(row=1, column=4, sticky="w", padx=(16,0))
        self.docnum_var = tk.StringVar()
        self._entry(f_novo, self.docnum_var, 16).grid(row=1, column=5, sticky="w", padx=4)

        # ── Adicionar item ────────────────────────────────────────────────────
        _, f_add = self._card(self, "Adicionar Item", "➕", row=4)

        self._lbl(f_add, "Equipamento / Modelo:").grid(
            row=0, column=0, sticky="w", columnspan=2, pady=(0,6))
        self.modelo_var = tk.StringVar()
        self.modelo_cb  = ttk.Combobox(f_add, textvariable=self.modelo_var,
                                        state="readonly", width=58,
                                        font=("Segoe UI", 9))
        self.modelo_cb.grid(row=0, column=2, columnspan=6, sticky="w",
                             padx=(4,0), pady=(0,6))
        self.modelo_cb.bind("<<ComboboxSelected>>", self._on_model_select)

        fields = [
            ("Serial:",   "serial_var", tk.StringVar(), 20),
            ("Valor R$:", "valor_var",  tk.StringVar(), 11),
        ]
        for ci, (lbl_txt, attr, var, w) in enumerate(fields):
            self._lbl(f_add, lbl_txt).grid(row=1, column=ci*2,
                sticky="w", padx=(0 if ci==0 else 10, 0))
            e = self._entry(f_add, var, w)
            e.grid(row=1, column=ci*2+1, sticky="w", padx=(4, 6))
            setattr(self, attr, var)

        self._lbl(f_add, "Qtde:").grid(row=1, column=4, sticky="w", padx=(10,0))
        self.qty_var = tk.IntVar(value=1)
        ttk.Spinbox(f_add, from_=1, to=999, textvariable=self.qty_var,
                    width=5, font=("Segoe UI", 9)).grid(
                    row=1, column=5, sticky="w", padx=(4,6))

        self._lbl(f_add, "Unid.:").grid(row=1, column=6, sticky="w", padx=(10,0))
        self.unid_var = tk.StringVar(value="UN")
        ttk.Combobox(f_add, textvariable=self.unid_var,
                     values=["UN","UND","PÇ","RL","UNI"],
                     state="readonly", width=5,
                     font=("Segoe UI", 9)).grid(
                     row=1, column=7, sticky="w", padx=(4,10))

        self._btn(f_add, "➕  Adicionar", self._add_item,
                  padx=18, pady=7).grid(row=1, column=8)

        # ── Lista de itens ────────────────────────────────────────────────────
        _, f_list = self._card(self, "Itens adicionados", "📦", row=5)

        cols    = ("sku","descricao","serial","qtde","valor","total")
        widths  = [("SKU",110),("Descrição",310),("Serial",145),
                   ("Qtde",50),("Valor Unit.",90),("Total",90)]
        anchors = ["w","w","w","center","e","e"]

        self.tree = ttk.Treeview(f_list, columns=cols, show="headings", height=6)
        for (head, w), col, anch in zip(widths, cols, anchors):
            self.tree.heading(col, text=head)
            self.tree.column(col,  width=w, anchor=anch)
        self.tree.tag_configure("odd",  background="#F9F5FD")
        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.pack(side="left", fill="both", expand=True)

        sb = ttk.Scrollbar(f_list, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)

        self._btn(f_list, "🗑  Remover item selecionado", self._remove_item,
                  bg=C["red"], pady=5, padx=12,
                  font_size=9).pack(pady=(8,0))

        # ── Rodapé: total + gerar ─────────────────────────────────────────────
        foot = tk.Frame(self, bg=C["bg"])
        foot.grid(row=6, column=0, sticky="ew", padx=12, pady=(4,12))

        total_box = tk.Frame(foot, bg=C["primary"],
                              highlightbackground=C["pdk"],
                              highlightthickness=1)
        total_box.pack(side="left")
        tk.Label(total_box, text="  TOTAL  ",
                 bg=C["primary"], fg="#D9AEFF",
                 font=("Segoe UI", 9)).pack(side="left", padx=(4,0))
        self.total_lbl = tk.Label(total_box, text="R$ 0,00",
                                   bg=C["primary"], fg="white",
                                   font=("Segoe UI", 14, "bold"),
                                   padx=10, pady=6)
        self.total_lbl.pack(side="left")

        # Crédito
        tk.Label(foot,
                 text=f"{APP_NAME} v{APP_VERSION}",
                 bg=C["bg"], fg=C["border"],
                 font=("Segoe UI", 8)).pack(side="left", padx=14)

        self._btn(foot, "📄  Gerar Documento", self._generate,
                  bg=C["green"], padx=20, pady=8).pack(side="right")

    # ── Lógica ────────────────────────────────────────────────────────────────
    def _open_settings(self):
        setup = SetupDialog(self)
        self.wait_window(setup)
        if setup.ok:
            self._load_region()

    def _on_doc_model_change(self):
        if self.modelo_doc.get() == "novo":
            self.frame_novo_outer.grid(
                row=3, column=0, sticky="ew", padx=12, pady=(4,2))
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
        sku  = sel.split("  –  ")[0].strip()
        info = self.prices.get(sku)
        if info:
            self.valor_var.set(f"{info['valor']:.2f}".replace(".", ","))

    def _add_item(self):
        sel    = self.modelo_var.get()
        serial = self.serial_var.get().strip()
        if not sel:
            messagebox.showwarning("Atenção", "Selecione um modelo.")
            return
        sku  = sel.split("  –  ")[0].strip()
        desc = (self.prices[sku]["desc"] if sku in self.prices
                else sel.split("  –  ")[-1].strip())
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

        modelo   = self.modelo_doc.get()
        sugestao = (f"Comprovante_{mat}_{nome.split()[0]}.docx" if modelo == "antigo"
                    else f"Vale_Material_{mat}_{nome.split()[0]}.docx")

        out_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document","*.docx")],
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
                    self.items_list, out_path,
                )
            messagebox.showinfo("✔ Documento gerado",
                                f"Arquivo salvo com sucesso:\n{out_path}")
            os.startfile(out_path)
        except Exception as e:
            messagebox.showerror("Erro ao gerar documento", str(e))


if __name__ == "__main__":
    app = App()
    app.mainloop()
