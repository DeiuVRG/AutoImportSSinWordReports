# -*- coding: utf-8 -*-
"""
App: Tests → Subchapters → Folder Match → Insert Images at Subchapter End → Export new .docx
Rev J: Fix CTk (fara tag_configure). Instructiunile sunt un CTkScrollableFrame cu etichete colorate,
       pozitionate JOS. Restul logicii ramane identica (arbore, REVERSE_ORDER etc.).
Author: VRG_Assistent
"""

import os
import sys
import re
import traceback
from pathlib import Path
from typing import Dict, List, Optional, Tuple

# ======= CONFIG =======
# True = ordonare inversa pe toate nivelurile (ex. Device 2 inainte de Device 1; 70, 25, -40)
# False = ordonare crescatoare naturala (ex. Device 1, Device 2; -40, 25, 70)
REVERSE_ORDER = True
# ======================

# --- GUI: prefer customtkinter, fallback la tkinter ---
try:
    import customtkinter as ctk
    from tkinter import filedialog, messagebox
    USING_CTK = True
except Exception:
    USING_CTK = False
    import tkinter as tk
    from tkinter import filedialog, messagebox

# --- DOCX ---
from docx import Document
from docx.text.paragraph import Paragraph
from docx.shared import Inches
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement

# --- Formate imagine acceptate ---
IMG_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".wmf", ".emf"}

# ===================== TEXT INSTRUCtIUNI =====================
USAGE_BLOCKS = [
    ("title", "INSTRUCtIUNI DE UTILIZARE -> Pasii 1,2 cei mai importanti!!!!"),
    ("gap", ""),
    ("section", "1) Pregatirea documentului Word (.docx)"),
    ("bullet", "• Creeaza in document capitolul „Tests” ca Heading 1 (Titlu 1)."),
    ("bullet", "• Sub „Tests”, creeaza subcapitolele ca Heading 2 (Titlu 2). Exemplu:"),
    ("mono",   "    Can1\n    Can2\n    Can3"),
    ("hint",   "(aplicatia lucreaza doar in cadrul „Tests”!!!)"),
    ("gap", ""),
    ("section", "2) Pregatirea folderelor"),
    ("bullet", "• Creeaza un „folder mare” (root). Sub el, creeaza subfoldere cu NUME IDENTICE cu subcapitolele din „Tests”."),
    ("mono",   "    <root>/\n     Can1/\n      Can2\n      Can3/\n"),
    ("bullet", "• in interiorul fiecarui subfolder, creeaza ierarhia cum doresti (Device 1/2, -40/25/70 etc.)."),
    ("bullet", "• Formate imagini acceptate: PNG, JPG/JPEG, BMP, GIF, TIF/TIFF, WMF, EMF."),
    ("gap", ""),
    ("section", "3) Flux in aplicatie — ASTEAPTA dupa fiecare pas pana apare mesajul in log"),
    ("bullet", "1. „Importa .docx (Word)” → selecteaza fisierul. (Asteapta ✔ Importat)"),
    ("bullet", "2. „Alege folder mare” → selecteaza root-ul. (Asteapta ✔ Folder mare selectat)"),
    ("bullet", "3. „Analizeaza & Mapeaza” → detecteaza „Tests” + subcapitole si le mapeaza la subfoldere. (Asteapta lista)"),
    ("bullet", "4. „Previzualizeaza pozele gasite” → numara imaginile pe fiecare subcapitol. (Asteapta totalurile)"),
    ("bullet", "5. „Insereaza imaginile la finalul subcap.” → creeaza pagini noi la finalul fiecarui subcapitol si insereaza pozele. (Asteapta ✔)"),
    ("bullet", "6. „Exporta .docx nou” → salveaza documentul rezultat (originalul NU e modificat)."),
    ("gap", ""),
    ("section", "4) Observatii"),
    ("bullet", "• Inserarea se face la FINALUL fiecarui subcapitol din „Tests”."),
    ("bullet", "• Ierarhia de foldere este reflectata 1:1 in document (un heading pe nivel)."),
    ("bullet", f"• Ordinea curenta: REVERSE_ORDER = {'True (inversa)' if REVERSE_ORDER else 'False (crescatoare)'}"),
    ("warn",   "• OneDrive „Files On-Demand”: daca pozele sunt „placeholder”, click dreapta pe folder → „Always keep on this device”, apoi reincearca."),
]

# ===================== Natural sort helpers =====================

_NUM_TOKEN_RE = re.compile(r'(-?\d+)')

def natsort_key_tokens(s: str):
    parts = _NUM_TOKEN_RE.split(s)
    key = []
    for part in parts:
        if part == "":
            continue
        if part.lstrip('-').isdigit():
            key.append((1, int(part)))
        else:
            key.append((0, part.lower()))
    return tuple(key)

def natsort_key_path(segments: List[str]):
    return tuple(natsort_key_tokens(seg) for seg in segments)

# ===================== Utilitare DOCX =====================

def _norm(name: Optional[str]) -> str:
    return (name or "").strip().lower()

def _is_heading(p: Paragraph) -> Tuple[bool, Optional[int]]:
    lvl = None
    try:
        sname = _norm(p.style.name if p.style else None)
        for prefix in ("heading", "titlu"):
            if sname.startswith(prefix):
                tail = sname[len(prefix):].strip()
                for ch in tail:
                    if ch.isdigit():
                        lvl = int(ch)
                        return True, lvl
    except Exception:
        pass
    try:
        pPr = p._p.pPr
        if pPr is not None and pPr.outlineLvl is not None:
            lvl = int(pPr.outlineLvl.val) + 1
            return True, lvl
    except Exception:
        pass
    return False, None

def _find_heading(doc: Document, text_eq: str, desired_level: Optional[int] = None) -> Optional[int]:
    t = _norm(text_eq)
    for i, p in enumerate(doc.paragraphs):
        if _norm(p.text) == t:
            is_h, lvl = _is_heading(p)
            if is_h and (desired_level is None or lvl == desired_level):
                return i
    return None

def _heading_style(doc: Document, level: int) -> Optional[str]:
    names = [f"Heading {level}", f"Titlu {level}"]
    existing = {getattr(s, "name", "") for s in doc.styles}
    for n in names:
        if n in existing:
            return n
    return None

def _insert_after(paragraph: Paragraph, text: Optional[str] = None, style: Optional[str] = None) -> Paragraph:
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if style:
        try:
            new_para.style = style
        except Exception:
            pass
    if text:
        new_para.add_run(text)
    return new_para

def _par(doc: Document, idx: int) -> Paragraph:
    return doc.paragraphs[idx]

# ===================== Analiza structura "Tests" =====================

class TestsStructure:
    def __init__(self):
        self.tests_idx: Optional[int] = None
        self.tests_lvl: Optional[int] = None
        self.subs: Dict[str, Tuple[int, int, int]] = {}

class Analyzer:
    def __init__(self, doc: Document):
        self.doc = doc

    def find(self) -> TestsStructure:
        st = TestsStructure()
        ti, tl = None, None
        for i, p in enumerate(self.doc.paragraphs):
            if _norm(p.text) == "tests":
                is_h, lvl = _is_heading(p)
                if is_h:
                    ti, tl = i, lvl
                    break
        if ti is None:
            raise RuntimeError("Nu am gasit capitolul 'Tests' ca heading.")
        st.tests_idx, st.tests_lvl = ti, tl

        end_tests = len(self.doc.paragraphs) - 1
        for j in range(ti + 1, len(self.doc.paragraphs)):
            is_h, lvl = _is_heading(self.doc.paragraphs[j])
            if is_h and lvl is not None and lvl <= tl:
                end_tests = j - 1
                break

        sub_lvl = tl + 1
        subs = []
        for k in range(ti + 1, end_tests + 1):
            p = self.doc.paragraphs[k]
            is_h, lvl = _is_heading(p)
            if is_h and lvl == sub_lvl:
                subs.append((p.text.strip(), k, lvl))

        for idx, (name, sidx, lvl) in enumerate(subs):
            eidx = subs[idx + 1][1] - 1 if idx + 1 < len(subs) else end_tests
            st.subs[name] = (sidx, eidx, lvl)

        return st

# ===================== Scanare directoare & mapare =====================

def _key(s: str) -> str:
    return "".join(c for c in s.lower() if c.isalnum())

def map_subfolders(root: Path, subchapter_names: List[str]) -> Dict[str, Optional[Path]]:
    mapping = {n: None for n in subchapter_names}
    if not root.exists() or not root.is_dir():
        return mapping
    buckets: Dict[str, Path] = {}
    for child in root.iterdir():
        if child.is_dir():
            buckets[_key(child.name)] = child.resolve()
    for name in subchapter_names:
        mapping[name] = buckets.get(_key(name))
    return mapping

def _is_image_file(p: Path) -> bool:
    return p.is_file() and p.suffix.lower() in IMG_EXTS

def _is_onedrive_placeholder(p: Path) -> bool:
    try:
        if p.stat().st_size == 0:
            return True
        with open(p, "rb") as f:
            f.read(1)
        return False
    except Exception:
        return True

def collect_leaf_groups(base: Path) -> List[Tuple[List[str], List[Path]]]:
    results: List[Tuple[List[str], List[Path]]] = []
    base = base.resolve()
    for dirpath, dirnames, filenames in os.walk(base):
        dirnames[:] = sorted([d for d in dirnames if not d.startswith(".")],
                             key=natsort_key_tokens, reverse=REVERSE_ORDER)
        file_names_sorted = sorted([fn for fn in filenames if not fn.startswith(".")],
                                   key=natsort_key_tokens, reverse=False)
        images = []
        for fn in file_names_sorted:
            p = Path(dirpath) / fn
            if _is_image_file(p):
                images.append(p)
        if images:
            rel = Path(dirpath).resolve().relative_to(base)
            segments = list(rel.parts) if rel.parts else []
            images.sort(key=lambda pp: natsort_key_tokens(pp.name), reverse=False)
            results.append((segments, images))

    results.sort(
        key=lambda x: (natsort_key_path(x[0]),
                       tuple(natsort_key_tokens(p.name) for p in x[1])),
        reverse=REVERSE_ORDER
    )
    return results

# ===================== Inserare in document (arbore) =====================

def _page_width_inches(doc: Document, scale: float = 0.96) -> Inches:
    sec = doc.sections[0]
    usable = (sec.page_width - sec.left_margin - sec.right_margin) * scale
    return Inches(float(usable) / 914400.0)

def _insert_heading(doc: Document, after_p: Paragraph, text: str, level: int) -> Paragraph:
    style = _heading_style(doc, min(level, 9))
    h = _insert_after(after_p, text, style=style)
    if style is None:
        if not h.runs:
            h.add_run(text)
        try:
            h.runs[0].bold = True
        except Exception:
            pass
    return h

class TreeNode:
    __slots__ = ("name", "children", "images")
    def __init__(self, name: str = ""):
        self.name: str = name
        self.children: Dict[str, "TreeNode"] = {}
        self.images: List[Path] = []

def _build_tree(groups: List[Tuple[List[str], List[Path]]]) -> TreeNode:
    root = TreeNode("")
    for segs, imgs in groups:
        node = root
        for seg in segs:
            if seg not in node.children:
                node.children[seg] = TreeNode(seg)
            node = node.children[seg]
        node.images.extend(imgs)
    return root

def _emit_tree(doc: Document, node: TreeNode, parent_para: Paragraph, base_heading_level: int, depth: int, maxw: Inches):
    for name in sorted(node.children.keys(), key=natsort_key_tokens, reverse=REVERSE_ORDER):
        child = node.children[name]
        h = _insert_heading(doc, parent_para, name, base_heading_level + depth)
        after = h
        for img in child.images:
            p = _insert_after(after, "")
            try:
                run = p.add_run()
                run.add_picture(str(img), width=maxw)
                after = p
            except Exception as e:
                after = _insert_after(p, f"[Nu pot insera {img.name}: {e}]")
        after = _insert_after(after, "")
        _emit_tree(doc, child, after, base_heading_level, depth + 1, maxw)

def insert_block_for_subchapter(doc: Document, end_paragraph: Paragraph, base_heading_level: int,
                                groups: List[Tuple[List[str], List[Path]]], log_fn):
    if not groups:
        log_fn("    ↳ 0 imagini (nimic de inserat)")
        return 0
    root_anchor = _insert_after(end_paragraph, "")
    root_anchor.add_run().add_break(WD_BREAK.PAGE)
    maxw = _page_width_inches(doc)
    tree = _build_tree(groups)
    _emit_tree(doc, tree, root_anchor, base_heading_level, depth=0, maxw=maxw)
    total_imgs = sum(len(imgs) for _, imgs in groups)
    log_fn(f"    ↳ imagini inserate: {total_imgs}")
    return total_imgs

# ===================== GUI =====================

class App:
    def __init__(self):
        if USING_CTK:
            ctk.set_appearance_mode("system")
            ctk.set_default_color_theme("blue")
            self.root = ctk.CTk()
            self.root.title("Tests → Images Inserter (.docx)")
        else:
            self.root = tk.Tk()
            self.root.title("Tests → Images Inserter (.docx)")

        # Log (mijloc)
        if USING_CTK:
            self.txt = ctk.CTkTextbox(self.root, width=1000, height=380)
        else:
            self.txt = tk.Text(self.root, width=130, height=22)

        # Instructiuni (JOS)
        if USING_CTK:
            self.help_title = ctk.CTkLabel(
                self.root, text="ℹ️  Instructiuni de utilizare",
                text_color=("#0ea5e9", "#22d3ee"),  # teal/cyan
                font=("Segoe UI", 14, "bold")
            )
            self.help_frame = ctk.CTkScrollableFrame(
                self.root, width=1000, height=220, fg_color=("#f8fafc", "#0b1221")
            )
        else:
            self.help_title = tk.Label(self.root, text="ℹ️  Instructiuni de utilizare", fg="#0ea5e9", font=("Segoe UI", 12, "bold"))
            self.help_text = tk.Text(self.root, width=130, height=12, wrap="word", bg="#0b1221", fg="#e5e7eb")

        # State
        self.doc: Optional[Document] = None
        self.doc_path: Optional[Path] = None
        self.analyzer: Optional[Analyzer] = None
        self.struct: Optional[TestsStructure] = None
        self.root_folder: Optional[Path] = None
        self.mapping: Dict[str, Optional[Path]] = {}
        self.preview_cache: Dict[str, List[Tuple[List[str], List[Path]]]] = {}

        self._build_ui()

    def _add_btn(self, parent, text, cmd):
        if USING_CTK:
            return ctk.CTkButton(parent, text=text, command=cmd)
        else:
            return tk.Button(parent, text=text, command=cmd)

    def _build_ui(self):
        # Row 1 (butoane sus)
        row1 = ctk.CTkFrame(self.root) if USING_CTK else tk.Frame(self.root)
        row1.pack(padx=10, pady=(10, 6), fill="x")

        self.b1 = self._add_btn(row1, "1) Importa .docx (Word)", self.on_import)
        self.b1.pack(side="left", padx=5)
        self.b2 = self._add_btn(row1, "2) Alege folder mare", self.on_pick_folder)
        self.b2.pack(side="left", padx=5)
        self.b3 = self._add_btn(row1, "3) Analizeaza & Mapeaza", self.on_analyze_map)
        self.b3.pack(side="left", padx=5)

        # Row 2 (butoane)
        row2 = ctk.CTkFrame(self.root) if USING_CTK else tk.Frame(self.root)
        row2.pack(padx=10, pady=6, fill="x")

        self.b4p = self._add_btn(row2, "4) Previzualizeaza pozele gasite", self.on_preview)
        self.b4p.pack(side="left", padx=5)

        self.b4 = self._add_btn(row2, "5) Insereaza imaginile la finalul subcap.", self.on_build)
        self.b4.pack(side="left", padx=5)

        self.b5 = self._add_btn(row2, "6) Exporta .docx nou", self.on_export)
        self.b5.pack(side="left", padx=5)

        # Log (mijloc)
        self.txt.pack(padx=10, pady=(6, 6), fill="both", expand=True)
        self.log(f"Nota: REVERSE_ORDER={REVERSE_ORDER}. Seteaza False in cod pentru ordonare crescatoare.")

        # Instructiuni (JOS)
        self.help_title.pack(padx=10, pady=(0, 4), anchor="w")
        if USING_CTK:
            self.help_frame.pack(padx=10, pady=(0, 10), fill="x")
            self._fill_usage_ctk(self.help_frame)
        else:
            self.help_text.pack(padx=10, pady=(0, 10), fill="x")
            self._fill_usage_tk(self.help_text)

    # ---------- Instructiuni (CTk / Tk) ----------
    def _fill_usage_ctk(self, frame):
        """Construieste un panou scrollabil cu etichete colorate (CTk)."""
        colors = {
            "title": ("#0b1221", "#22d3ee"),
            "section": ("#a78bfa", "#a78bfa"),
            "bullet": ("#34d399", "#34d399"),
            "mono": ("#e5e7eb", "#e5e7eb"),
            "hint": ("#94a3b8", "#94a3b8"),
            "warn": ("#f59e0b", "#f59e0b"),
        }
        fonts = {
            "title": ("Segoe UI", 14, "bold"),
            "section": ("Segoe UI", 13, "bold"),
            "bullet": ("Segoe UI", 12),
            "mono": ("Consolas", 11),
            "hint": ("Segoe UI", 10, "italic"),
            "warn": ("Segoe UI", 12),
        }

        # mic accent color bar
        bar = ctk.CTkFrame(frame, height=2, fg_color=("#22d3ee", "#22d3ee"))
        bar.pack(fill="x", padx=6, pady=(6, 6))

        for kind, text in USAGE_BLOCKS:
            if kind == "gap":
                ctk.CTkLabel(frame, text="").pack(anchor="w", padx=8, pady=2)
                continue
            fg = colors.get(kind, ("#e5e7eb", "#e5e7eb"))
            font = fonts.get(kind, ("Segoe UI", 12))
            # prefix emoji pentru sectiuni / bullets / warn
            prefix = ""
            if kind == "section":
                prefix = "📘 "
            elif kind == "bullet":
                prefix = "• "
            elif kind == "warn":
                prefix = "⚠️ "
            lbl = ctk.CTkLabel(
                frame,
                text=prefix + text,
                text_color=fg,
                font=font,
                justify="left",
                anchor="w"
            )
            lbl.pack(fill="x", padx=8, pady=2, anchor="w")

    def _fill_usage_tk(self, widget: "tk.Text"):
        """Fallback pe Tk: text simplu cu o singura culoare (fara tags complicate)."""
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        out = []
        for kind, text in USAGE_BLOCKS:
            if kind == "gap":
                out.append("")
            elif kind == "section":
                out.append(f"[SECTION] {text}")
            elif kind == "bullet":
                out.append(f"• {text}")
            elif kind == "warn":
                out.append(f"[!] {text}")
            else:
                out.append(text)
        widget.insert("end", "\n".join(out))
        widget.configure(state="disabled")

    # ---------- Log helper ----------
    def log(self, s: str):
        self.txt.insert("end", s + "\n")
        self.txt.see("end")
        if USING_CTK:
            self.root.update_idletasks()

    # -------- Handlers --------

    def on_import(self):
        fp = filedialog.askopenfilename(title="Selecteaza .docx", filetypes=[("Word", "*.docx")])
        if not fp:
            return
        try:
            self.doc = Document(fp)
        except Exception as e:
            messagebox.showerror("Eroare", f"Nu pot deschide documentul:\n{e}")
            return
        self.doc_path = Path(fp)
        self.analyzer = Analyzer(self.doc)
        self.struct = None
        self.preview_cache.clear()
        self.log(f"✔ Importat: {fp}")

    def on_pick_folder(self):
        dp = filedialog.askdirectory(title="Alege folderul mare (root)")
        if not dp:
            return
        self.root_folder = Path(dp).resolve()
        self.preview_cache.clear()
        self.log(f"✔ Folder mare selectat: {self.root_folder}")

    def on_analyze_map(self):
        if not self.doc:
            messagebox.showwarning("Atentie", "Importa mai intai un .docx.")
            return
        try:
            st = self.analyzer.find()
        except Exception as e:
            messagebox.showerror("Eroare analiza", str(e))
            return

        self.struct = st
        self.preview_cache.clear()

        self.log("=== Analiza 'Tests' ===")
        self.log(f"- Heading 'Tests' la paragraf #{st.tests_idx} (nivel {st.tests_lvl})")

        if not st.subs:
            self.log("⚠ Niciun subcapitol in 'Tests'.")
        else:
            self.log("Subcapitole gasite:")
            for name, (sidx, eidx, lvl) in st.subs.items():
                self.log(f"  • {name}: start_par={sidx}, end_par={eidx}, level={lvl}")

        if not self.root_folder:
            self.log("ℹ Selecteaza folderul mare pentru mapare subcapitol → subfolder.")
            return

        names = list(st.subs.keys())
        self.mapping = map_subfolders(self.root_folder, names)

        self.log("=== Mapare subcapitole → subfoldere ===")
        for k, v in self.mapping.items():
            self.log(f"  • {k}  ->  {v if v else '(NEGaSIT)'}")

    def on_preview(self):
        if not (self.struct and self.mapping):
            messagebox.showwarning("Atentie", "Fa intai analiza si maparea.")
            return

        self.log("=== Previzualizare imagini per subcapitol ===")
        total = 0
        for name, (sidx, eidx, lvl) in self.struct.subs.items():
            folder = self.mapping.get(name)
            if not folder:
                self.log(f"  • {name}: (NEGaSIT) – 0 imagini")
                self.preview_cache[name] = []
                continue
            try:
                groups = collect_leaf_groups(folder)
            except Exception as e:
                self.log(f"  • {name}: eroare la scanare ({e}). Continui cu urmatoarele.")
                groups = []
            self.preview_cache[name] = groups
            cnt = sum(len(imgs) for _, imgs in groups)
            total += cnt
            self.log(f"  • {name}: {folder} → {len(groups)} foldere cu imagini, total {cnt} imagini")
        self.log(f"Total imagini detectate: {total}")
        if total == 0:
            self.log("⚠ Nu s-au gasit imagini sau fisierele sunt indisponibile local (OneDrive?). "
                     "Click dreapta → 'Always keep on this device'.")

    def on_build(self):
        if not (self.doc and self.struct and self.mapping):
            messagebox.showwarning("Atentie", "Fa importul, analiza & maparea inainte.")
            return

        items = []
        for name, (sidx, eidx, lvl) in self.struct.subs.items():
            folder = self.mapping.get(name)
            if folder and folder.exists():
                items.append((name, sidx, eidx, lvl, folder))
            else:
                self.log(f"⚠ '{name}' - folder nu există: {folder}")
        
        if not items:
            self.log("⚠ Niciun subcapitol mapat la un folder existent.")
            return

        self.log(f"\n📋 Total subcapitole de procesat: {len(items)}")
        for name, sidx, eidx, lvl, folder in items:
            self.log(f"  - {name}: index {sidx}-{sidx}, nivel {lvl}, folder: {folder}")

        # Sortez descrescător după index pentru a insera de la ultimul subcapitol la primul
        # Astfel, inserțiile nu invalidează indexurile subcapitolelor anterioare
        items.sort(key=lambda x: x[1], reverse=True)
        
        self.log(f"\n📋 Ordine de procesare (reverse):")
        for name, sidx, _, _, _ in items:
            self.log(f"  {sidx}: {name}")
        
        base_folder_h = (self.struct.tests_lvl or 1) + 2

        grand_total = 0
        self.log("\n=== Inserare imagini ===")
        
        # Salvez toate numele subcapitolelor originale pentru verificare
        original_subs = {_norm(n): lvl_info for n, lvl_info in self.struct.subs.items()}
        
        for name, sidx, eidx, lvl, folder in items:
            self.log(f"\n→ Procesez: {name} (nivel={lvl})")
            
            # Recalculez indexul headingului pentru a evita probleme după inserții
            start_now = _find_heading(self.doc, name, desired_level=lvl)
            if start_now is None:
                self.log(f"  • {name}: ✖ Headingul nu mai este gasit. Sar peste.")
                continue
            
            self.log(f"  Start index: {start_now}")
            
            # Găsesc sfârșitul subcapitolului - caut următorul subcapitol ORIGINAL din Tests
            # sau un heading de nivel superior (capitolul următor)
            end_now = len(self.doc.paragraphs) - 1
            for j in range(start_now + 1, len(self.doc.paragraphs)):
                p = self.doc.paragraphs[j]
                is_h, jl = _is_heading(p)
                if is_h and jl is not None:
                    # Dacă găsesc un heading de nivel superior (ex. "4 Appendix"), stop
                    if jl < lvl:
                        self.log(f"  Găsit heading nivel superior la {j}: '{p.text}' (nivel {jl})")
                        end_now = j - 1
                        break
                    # Dacă găsesc un heading de același nivel, verific dacă e subcapitol original
                    elif jl == lvl:
                        if _norm(p.text) in original_subs:
                            self.log(f"  Găsit subcapitol original la {j}: '{p.text}' (nivel {jl})")
                            end_now = j - 1
                            break
                        else:
                            self.log(f"  Ignorat heading inserat la {j}: '{p.text}' (nivel {jl})")
            
            self.log(f"  End index: {end_now}")

            try:
                end_par = _par(self.doc, end_now)
            except Exception:
                self.log(f"  • {name}: ✖ Nu pot determina paragraful de sfarsit. Sar peste.")
                continue

            try:
                groups = self.preview_cache.get(name) or collect_leaf_groups(folder)
            except Exception as e:
                self.log(f"    ↳ eroare la scanarea imaginilor pentru {name}: {e}")
                groups = []

            self.log(f"  • {name}: {folder} → {len(groups)} foldere cu imagini")
            if not groups:
                self.log("    ↳ 0 imagini gasite in subfolderele acestui subcapitol.")

            inserted = insert_block_for_subchapter(
                self.doc, end_par, base_folder_h, groups, log_fn=self.log
            )
            grand_total += inserted

        self.log(f"✔ Inserare finalizata. Total imagini inserate: {grand_total}.")
        self.log("→ Acum apasa „Exporta .docx nou” pentru salvare.")

    def on_export(self):
        if not self.doc:
            messagebox.showwarning("Atentie", "Nu exista document incarcat.")
            return
        default_name = (self.doc_path.stem + "_with_images.docx") if self.doc_path else "output_with_images.docx"
        sp = filedialog.asksaveasfilename(
            title="Salveaza .docx",
            defaultextension=".docx",
            initialfile=default_name,
            filetypes=[("Word", "*.docx")]
        )
        if not sp:
            return
        try:
            self.doc.save(sp)
        except Exception as e:
            messagebox.showerror("Eroare la salvare", f"Nu pot salva:\n{e}")
            return
        self.log(f"✔ Exportat: {sp}")
        messagebox.showinfo("Gata", f"Document exportat:\n{sp}")

    def run(self):
        self.root.mainloop()

# ===================== main =====================

def main():
    try:
        App().run()
    except Exception:
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()
