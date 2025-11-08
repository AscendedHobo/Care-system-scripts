"""
Merge DOCX Files (styles preserved) via docxcompose
---------------------------------------------------
Requirements:
  pip install python-docx docxcompose tkinterdnd2

Notes:
- Drag & drop requires 'tkinterdnd2'. If it's not installed, use the "Add Files" button.
- Can accept non-.docx inputs (e.g., .doc, .rtf, .odt) and attempt conversion to .docx using Word (COM on Windows), LibreOffice, or Pandoc if available.
- You can choose whether the FIRST file acts as the style source (master) or start from a blank document (useful when inserting labels).
"""

import os
import sys
import re
import traceback
import subprocess
import shutil
from typing import Optional
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Try to enable drag & drop
_DND_READY = True
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:
    _DND_READY = False
    DND_FILES = None
    TkinterDnD = None

# DOCX compose
from docxcompose.composer import Composer
from docx import Document as Document_compose

APP_TITLE = "DOCX Merger (docxcompose)"
DOCX_EXT = (".docx",)
CONVERTIBLE_EXTS = (".doc", ".docm", ".rtf", ".odt", ".txt", ".htm", ".html", ".md")

# -------------------- Names config --------------------
DEFAULT_NAMES_FILE = "names.txt"
DEFAULT_NAME_LIST = [
    "ted",
    "DP", "ES", "JB", "JC", "JD", "KC", "TB",
    "Jame", "Jame s", "Jame's",
    "Peter",
    "beany", "daniel", "edwin", "graham", "jadon", "james",
    "jonathan", "joseph", "kai", "troy",
]

def program_dir() -> str:
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except Exception:
        return os.getcwd()

def names_file_path() -> str:
    return os.path.join(program_dir(), DEFAULT_NAMES_FILE)

def ensure_names_file() -> str:
    """
    Deprecated behavior: previously auto-created a names.txt beside the script.
    Now only returns the intended path without creating a file so the app is
    fully self-contained with baked-in default names. External file is optional.
    """
    return names_file_path()

def load_names_from_file(path: str) -> set[str]:
    """Load names from a text file, one per line.
    Tries utf-8-sig, utf-8, then cp1252 to handle common encodings.
    Ignores empty lines and lines starting with '#'.
    """
    encodings = ("utf-8-sig", "utf-8", "cp1252")
    for enc in encodings:
        try:
            with open(path, "r", encoding=enc) as f:
                names = []
                for ln in f:
                    s = ln.strip()
                    if not s or s.startswith("#"):
                        continue
                    names.append(s)
                return set(names)
        except Exception:
            continue
    return set()

class NameReplacer:
    def __init__(self, names: set[str]):
        self.set_names(names)

    def set_names(self, names: set[str]):
        self.names = {n for n in (names or set()) if n.strip()}
        self._compiled: list[tuple[str, re.Pattern]] = []
        apos = "\u2019'"  # right single quotation mark or straight apostrophe
        for name in sorted(self.names, key=len, reverse=True):
            # Optional possessive/plural suffix: 's or s' or s (optionally with apostrophe)
            pat = re.compile(
                r"\b" + re.escape(name) + rf"(?P<suffix>(?:[{apos}]s)|s(?:[{apos}])?)?\b",
                re.IGNORECASE,
            )
            self._compiled.append((name, pat))

    @staticmethod
    def _suffix_to_service(suffix: str) -> str:
        if suffix in ("'s", "\u2019s"):
            return "service user's"
        elif suffix.startswith("s"):
            if len(suffix) > 1 and suffix[1] in ("'", "\u2019"):
                return "service users" + suffix[1]
            return "service users"
        return "service user"

    def anonymize_text(self, text: str) -> str:
        out = text
        for _name, pat in self._compiled:
            def repl(m):
                return self._suffix_to_service(m.group('suffix') or '')
            out = pat.sub(repl, out)
        return out

def _anonymize_paragraph_element_inplace(p_el, replacer: NameReplacer):
    """Apply anonymization across all w:t nodes in a paragraph element.
    This handles names split across runs by joining all texts, replacing,
    then writing back across the same sequence of w:t nodes.
    """
    # python-docx BaseOxmlElement.xpath doesn't accept a namespaces kwarg; it
    # already has the Word namespaces registered, so call without it.
    t_nodes = p_el.xpath(".//w:t")
    if not t_nodes:
        return
    texts = [(t, t.text or "") for t in t_nodes]
    combined = "".join(s for _t, s in texts)
    replaced = replacer.anonymize_text(combined)
    if replaced == combined:
        return
    # Distribute replaced text back across the same t nodes in order.
    pos = 0
    total_nodes = len(texts)
    for i, (t, original) in enumerate(texts):
        if i < total_nodes - 1:
            take = len(original)
            chunk = replaced[pos:pos+take]
            t.text = chunk
            pos += len(chunk)
        else:
            # last node takes the remainder
            t.text = replaced[pos:]

def anonymize_document_inplace(doc: Document_compose, replacer: NameReplacer):
    # Body paragraphs
    for p_el in doc.element.xpath('.//w:p'):
        _anonymize_paragraph_element_inplace(p_el, replacer)
    # Headers/Footers (if any)
    try:
        for section in doc.sections:
            for hdrftr in (section.header, section.footer):
                if hdrftr is None:
                    continue
                for p in hdrftr._element.xpath('.//w:p'):
                    _anonymize_paragraph_element_inplace(p, replacer)
    except Exception:
        # Best-effort; missing sections in some docs
        pass

def is_docx(path: str) -> bool:
    return path.lower().endswith(DOCX_EXT) and os.path.isfile(path)

def is_convertible(path: str) -> bool:
    return path.lower().endswith(CONVERTIBLE_EXTS) and os.path.isfile(path)

def normalize_dnd_paths(data: str) -> list[str]:
    """
    Convert a DnD data string into a list of file paths.
    On Windows, paths may come in like:
      {C:/path with spaces/file.docx} {D:/file2.docx}
    On macOS/Linux similar quoting rules may apply.
    """
    out = []
    token = ""
    brace = 0
    for ch in data:
        if ch == "{":
            brace += 1
            if brace == 1:
                token = ""
                continue
        if ch == "}":
            brace -= 1
            if brace == 0:
                out.append(token)
                token = ""
                continue
        if brace > 0:
            token += ch
        elif ch == " ":
            # space separates bare paths
            if token:
                out.append(token)
                token = ""
        else:
            token += ch
    if token:
        out.append(token)
    # Fallback: if nothing parsed with braces, split by spaces
    if not out and data.strip():
        out = data.strip().split()
    # Clean and keep only files
    out = [p.strip().strip('"') for p in out]
    return out

def _safe_mkdir(p: str):
    os.makedirs(p, exist_ok=True)

def _which(cmd: str) -> Optional[str]:
    try:
        return shutil.which(cmd)
    except Exception:
        return None

def _converted_out_path(src: str) -> str:
    base_dir = os.path.dirname(os.path.abspath(src))
    out_dir = os.path.join(base_dir, "converted_docx")
    _safe_mkdir(out_dir)
    name = os.path.splitext(os.path.basename(src))[0] + ".docx"
    return os.path.join(out_dir, name)

def _convert_with_word_com(src: str, dst: str) -> bool:
    if not sys.platform.startswith('win'):
        return False
    try:
        import win32com.client  # type: ignore
    except Exception:
        return False
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        # 16 = wdFormatDocumentDefault (.docx)
        fmt = 16
        try:
            doc = word.Documents.Open(src, ReadOnly=True)
            doc.SaveAs2(dst, FileFormat=fmt)
            doc.Close(False)
            return os.path.isfile(dst)
        finally:
            word.Quit()
    except Exception:
        return False

def _convert_with_soffice(src: str, dst: str) -> bool:
    soffice = _which('soffice') or _which('soffice.bin')
    if not soffice:
        return False
    out_dir = os.path.dirname(os.path.abspath(dst))
    _safe_mkdir(out_dir)
    try:
        # LibreOffice writes to out_dir with same basename
        cmd = [soffice, '--headless', '--nologo', '--nofirststartwizard', '--convert-to', 'docx', '--outdir', out_dir, src]
        subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=False)
        return os.path.isfile(dst)
    except Exception:
        return False

def _convert_with_pandoc(src: str, dst: str) -> bool:
    pandoc = _which('pandoc')
    if not pandoc:
        return False
    _safe_mkdir(os.path.dirname(dst))
    try:
        cmd = [pandoc, src, '-o', dst]
        subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=False)
        return os.path.isfile(dst)
    except Exception:
        return False

def prepare_input_file(path: str) -> Optional[str]:
    """Return a .docx path for the input. If already .docx, returns the
    same path. If convertible, attempts conversion via Word, LibreOffice,
    then Pandoc. Returns None on failure.
    """
    if is_docx(path):
        return path
    if not is_convertible(path):
        return None
    dst = _converted_out_path(path)
    # Try Word (COM) first on Windows
    if _convert_with_word_com(path, dst):
        return dst
    # Then try LibreOffice
    if _convert_with_soffice(path, dst):
        return dst
    # Then try Pandoc
    if _convert_with_pandoc(path, dst):
        return dst
    return None

class DocxMergerApp((TkinterDnD.Tk if _DND_READY else tk.Tk)):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.minsize(700, 460)

        self._build_ui()

        # State
        self.files: list[str] = []  # original input paths (pre-conversion)
        self._prepared_map: dict[str, str] = {}  # original -> .docx path used
        # Names replacement
        self.names_file = ensure_names_file()
        # Baked-in defaults; optionally overridden by names.txt if present
        if os.path.exists(self.names_file):
            self.names_to_replace = load_names_from_file(self.names_file)
        else:
            self.names_to_replace = set(DEFAULT_NAME_LIST)

    def _build_ui(self):
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        # Top description
        desc = ttk.Label(
            root,
            text=(
                "Drag & drop documents below (or use Add Files). "
                "Non-.docx files are converted when possible. "
                "Reorder so the master (style source) is FIRST."
            ),
        )
        desc.pack(anchor="w", pady=(0,8))

        # Listbox + scrollbar
        lb_frame = ttk.Frame(root)
        lb_frame.pack(fill="both", expand=True)

        self.listbox = tk.Listbox(lb_frame, selectmode="extended", activestyle="dotbox")
        self.listbox.pack(side="left", fill="both", expand=True)

        sb = ttk.Scrollbar(lb_frame, orient="vertical", command=self.listbox.yview)
        sb.pack(side="right", fill="y")
        self.listbox.configure(yscrollcommand=sb.set)

        # Enable DnD on the listbox if possible
        if _DND_READY:
            try:
                self.listbox.drop_target_register(DND_FILES)
                self.listbox.dnd_bind("<<Drop>>", self._on_drop)
            except Exception:
                pass

        # Buttons row
        btns = ttk.Frame(root)
        btns.pack(fill="x", pady=8)

        ttk.Button(btns, text="Add Files", command=self.add_files).pack(side="left")
        ttk.Button(btns, text="Remove Selected", command=self.remove_selected).pack(side="left", padx=6)
        ttk.Button(btns, text="Clear", command=self.clear_all).pack(side="left")
        ttk.Button(btns, text="Reload Names", command=self.reload_names).pack(side="left", padx=(12,0))
        ttk.Button(btns, text="Edit Names...", command=self.edit_names).pack(side="left", padx=(6,0))

        ttk.Separator(root).pack(fill="x", pady=8)

        # Reorder + output
        bottom = ttk.Frame(root)
        bottom.pack(fill="x")

        reorder = ttk.Frame(bottom)
        reorder.pack(side="left")

        ttk.Button(reorder, text="Move Up", command=lambda: self._move(-1)).grid(row=0, column=0, padx=2, pady=2)
        ttk.Button(reorder, text="Move Down", command=lambda: self._move(1)).grid(row=0, column=1, padx=2, pady=2)

        self.out_var = tk.StringVar(value="")
        out_box = ttk.Frame(bottom)
        out_box.pack(side="right", fill="x", expand=True)
        ttk.Label(out_box, text="Output file:").pack(side="left", padx=(0,6))
        self.out_entry = ttk.Entry(out_box, textvariable=self.out_var)
        self.out_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(out_box, text="Browse...", command=self.choose_output).pack(side="left", padx=6)

        # Options
        opts = ttk.Frame(root)
        opts.pack(fill="x", pady=(6,0))
        self.use_first_as_master = tk.BooleanVar(value=True)
        self.insert_labels = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="Use FIRST file as style source", variable=self.use_first_as_master).pack(side="left")
        ttk.Checkbutton(opts, text="Insert filename labels", variable=self.insert_labels).pack(side="left", padx=(12,0))

        # Merge row
        merge_row = ttk.Frame(root)
        merge_row.pack(fill="x", pady=(10,0))
        self.status = ttk.Label(merge_row, text="")
        self.status.pack(side="left", fill="x", expand=True)
        ttk.Button(merge_row, text="Merge", command=self.merge).pack(side="right")

        # DnD Hint
        if not _DND_READY:
            hint = ttk.Label(root, foreground="#a00", text="Drag & drop not available (install 'tkinterdnd2'). Use Add Files instead.")
            hint.pack(anchor="w", pady=(8,0))

    # -------- File list mgmt --------

    def _refresh_listbox(self):
        self.listbox.delete(0, tk.END)
        for p in self.files:
            display = p
            used = self._prepared_map.get(p)
            if used and os.path.abspath(used) != os.path.abspath(p):
                display = f"{p}  ->  {os.path.basename(used)}"
            self.listbox.insert(tk.END, display)

    def add_files(self):
        filetypes = [
            ("Word documents", "*.docx;*.doc;*.docm;*.rtf;*.odt"),
            ("All files", "*.*"),
        ]
        paths = filedialog.askopenfilenames(title="Select files", filetypes=filetypes)
        if not paths:
            return
        added = 0
        for p in paths:
            if not os.path.isfile(p):
                continue
            # Prepare (convert if needed)
            used = prepare_input_file(p)
            if used is None:
                # allow as-is only if it's already docx
                if not is_docx(p):
                    continue
                used = p
            if p not in self.files:
                self.files.append(p)
                self._prepared_map[p] = used
                added += 1
        self._refresh_listbox()
        if added:
            self.set_status(f"Added {added} file(s).")

    def remove_selected(self):
        sel = list(self.listbox.curselection())
        if not sel:
            return
        sel.sort(reverse=True)
        for idx in sel:
            del self.files[idx]
            # also drop prepared mapping if present
        # rebuild mapping excluding removed items
        self._prepared_map = {k: v for k, v in self._prepared_map.items() if k in self.files}
        self._refresh_listbox()
        self.set_status("Removed selected.")

    def clear_all(self):
        self.files.clear()
        self._prepared_map.clear()
        self._refresh_listbox()
        self.set_status("Cleared list.")

    def _move(self, delta: int):
        # Move selected items up/down, maintaining relative order
        sel = list(self.listbox.curselection())
        if not sel:
            return
        if delta < 0:
            # up: iterate in ascending order
            for i in sel:
                if i == 0:
                    continue
                self.files[i-1], self.files[i] = self.files[i], self.files[i-1]
            new_sel = [max(0, i-1) for i in sel]
        else:
            # down: iterate in descending to avoid double-move
            for i in reversed(sel):
                if i == len(self.files)-1:
                    continue
                self.files[i+1], self.files[i] = self.files[i], self.files[i+1]
            new_sel = [min(len(self.files)-1, i+1) for i in sel]
        self._refresh_listbox()
        self.listbox.selection_clear(0, tk.END)
        for i in new_sel:
            self.listbox.selection_set(i)
        self.set_status("Reordered. (First item is the master)")

    # -------- DnD --------

    def _on_drop(self, event):
        paths = normalize_dnd_paths(event.data)
        added = 0
        for p in paths:
            if not os.path.isfile(p):
                continue
            used = prepare_input_file(p)
            if used is None:
                if not is_docx(p):
                    continue
                used = p
            if p not in self.files:
                self.files.append(p)
                self._prepared_map[p] = used
                added += 1
        self._refresh_listbox()
        if added:
            self.set_status(f"Dropped {added} file(s).")

    # -------- Output --------

    def choose_output(self):
        path = filedialog.asksaveasfilename(
            title="Save merged DOCX as",
            defaultextension=".docx",
            filetypes=[("Word documents", "*.docx")],
            initialfile="combined.docx"
        )
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.out_var.set(path)

    # -------- Merge --------

    def merge(self):
        try:
            if len(self.files) == 0:
                messagebox.showwarning(APP_TITLE, "Add at least one file.")
                return

            out_path = self.out_var.get().strip()
            if not out_path:
                base_dir = os.path.dirname(self.files[0]) or os.getcwd()
                out_path = os.path.join(base_dir, "combined.docx")
                self.out_var.set(out_path)

            if os.path.abspath(out_path) in map(os.path.abspath, self.files):
                messagebox.showerror(APP_TITLE, "Output path cannot be one of the input files.")
                return

            # --- helper: build a tiny DOCX that contains the label text ---
            def build_label_doc(text: str, pagebreak_before: bool) -> Document_compose:
                d = Document_compose()
                if pagebreak_before:
                    # add an empty paragraph with a page break before the label
                    pb = d.add_paragraph()
                    pb.runs.append(pb.add_run())
                    pb.runs[-1].add_break()  # page break

                p = d.add_paragraph()
                run = p.add_run(text)
                run.bold = True
                # breathing space after the label
                d.add_paragraph()
                return d

            # Resolve the .docx paths to actually merge
            pairs = [(p, self._prepared_map.get(p, p)) for p in self.files]
            # Keep only items whose prepared path exists
            pairs = [(orig, use) for (orig, use) in pairs if os.path.isfile(use)]
            total = len(pairs)
            if total == 0:
                messagebox.showerror(APP_TITLE, "No valid .docx files to merge (conversion may have failed).")
                return

            # Choose composer master
            use_first_master = self.use_first_as_master.get() and total > 0
            if use_first_master:
                composer = Composer(Document_compose(pairs[0][1]))
            else:
                composer = Composer(Document_compose())

            for i, (orig_path, use_path) in enumerate(pairs):
                fname = os.path.splitext(os.path.basename(orig_path))[0]
                label = f"--- This is file: {fname} ---"

                # Insert label before each file if requested.
                # If using first file as master, skip label before the first.
                insert_label_here = self.insert_labels.get() and not (use_first_master and i == 0)
                if insert_label_here:
                    label_doc = build_label_doc(label, pagebreak_before=(i > 0))
                    composer.append(label_doc)

                # Append the actual file (skip re-appending the first if it's already the master)
                self.set_status(f"Appending {i+1}/{total}: {os.path.basename(orig_path)}")
                self.update_idletasks()
                if not (use_first_master and i == 0):
                    composer.append(Document_compose(use_path))

            os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
            composer.save(out_path)

            # Anonymize merged output if names are configured
            if self.names_to_replace:
                try:
                    self.set_status("Anonymizing names...")
                    self.update_idletasks()
                    replacer = NameReplacer(self.names_to_replace)
                    doc_final = Document_compose(out_path)
                    anonymize_document_inplace(doc_final, replacer)
                    doc_final.save(out_path)
                except Exception as _e:
                    # Non-fatal: keep merged file even if anonymization fails
                    traceback.print_exc()

            self.set_status(f"Done: {out_path}")
            messagebox.showinfo(APP_TITLE, f"Merged {total} file(s) to:\n{out_path}")

        except Exception as e:
            traceback.print_exc()
            messagebox.showerror(APP_TITLE, f"Merge failed:\n{e}")
            self.set_status("Merge failed.")

    def set_status(self, text: str):
        self.status.configure(text=text)

    # -------- Names helpers --------
    def reload_names(self):
        if os.path.exists(self.names_file):
            self.names_to_replace = load_names_from_file(self.names_file)
            self.set_status(f"Loaded {len(self.names_to_replace)} name(s) from file.")
        else:
            self.names_to_replace = set(DEFAULT_NAME_LIST)
            self.set_status(f"Loaded default {len(self.names_to_replace)} name(s).")

    def edit_names(self):
        try:
            # If no file exists yet, create one pre-populated with defaults
            if not os.path.exists(self.names_file):
                with open(self.names_file, "w", encoding="utf-8") as f:
                    for n in DEFAULT_NAME_LIST:
                        f.write(n + "\n")
            # On Windows, os.startfile opens with default editor
            if sys.platform.startswith('win'):
                os.startfile(self.names_file)  # type: ignore[attr-defined]
            else:
                # Try xdg-open or open
                opener = _which('xdg-open') or _which('open')
                if opener:
                    subprocess.Popen([opener, self.names_file])
                else:
                    messagebox.showinfo(APP_TITLE, f"Edit names in:\n{self.names_file}")
        except Exception:
            messagebox.showinfo(APP_TITLE, f"Edit names in:\n{self.names_file}")


def main():
    app = DocxMergerApp()
    app.mainloop()

if __name__ == "__main__":
    main()
