#!/usr/bin/env python3
"""
incident_filler_gui.py

A simple Tkinter GUI to:
  1) Paste AI structured output (key=value lines or JSON)
  2) Choose a DOCX template file
  3) Click "Run" to fill only the whitelisted fields and auto-open the filled DOCX

Requires:
  pip install python-docx
"""
import os
import sys
import re
import json
import tempfile
import subprocess
from pathlib import Path
from typing import Dict, Any, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

try:
    from docx import Document
except Exception:
    print("This app requires python-docx. Install it with: pip install python-docx", file=sys.stderr)
    raise

# ---------------- Packaging helpers ----------------

def resource_path(relative: str) -> Path:
    """Return absolute path to resource, works for dev and PyInstaller onefile."""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base) / relative
    return Path(__file__).resolve().parent / relative

def ensure_sample_template_in_cwd(filename: str = "Incident Report Blank format.docx") -> Optional[Path]:
    """If bundled sample exists, copy it into CWD when not present, and return its path."""
    try:
        src = resource_path(filename)
        if src.exists():
            dst = Path.cwd() / filename
            if not dst.exists():
                try:
                    dst.write_bytes(src.read_bytes())
                except Exception:
                    # If copy fails, just return src path for read-only use
                    return src
            return dst
    except Exception:
        pass
    return None

# Canonical AI prompt text
PROMPT_GUIDE_TEXT = (
    "Please produce key=value lines for filling a Word incident report. "
    "Use exactly these keys (numbers only for risk). "
    "Ensure the incident narrative is thorough and detailed (not brief).\n\n"
    "Date of Incident = DD/MM/YYYY\n"
    "Time of Incident = HH:MM\n"
    "Location of Incident = ...\n"
    "Name and role of other person(s) involved (witness, victim, etc) = ...\n"
    "Brief details of incident/accident = Provide a comprehensive, detailed narrative of what happened (who/what/when/where/why/how), injuries/damage, sequence of events, and immediate context.\n"
    "Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held): = Actions taken during and after the incident; risk controls implemented; plans/briefings.\n"
    "Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future? = Reflections, learning points, prevention strategies.\n"
    "impact = 1-5\n"
    "likelihood = 1-5\n"
)

# ---------------- Configuration: fields to fill ----------------

RIGHT_OF_LABELS = [
    "Date of Incident",
    "Time of Incident",
    "Location of Incident",
    "Name and role of other person(s) involved (witness, victim, etc)",
    # Impact bands (mark right cell â˜‘ for selected number 1..5)
    "Low (1)",
    "Minor (2)",
    "Moderate (3)",
    "Major (4)",
    "Catastrophic (5)",
    # Likelihood bands (mark right cell â˜‘ for selected number 1..5)
    "Rare (1)",
    "Unlikely (2)",
    "Possible (3)",
    "Likely (4)",
    "Almost Certain (5)",
    # Risk & Severity rows
    "Risk Score = Impact x Likelihood (e.g., 3x3 = 9):",
    "1-4 = LOW",
    "5-12 = MODERATE",
    "15-25 = HIGH",
    # Reflections
    "Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future?",
]

BELOW_LABELS = [
    "Brief details of incident/accident",
    "Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held):",
]

# ---------------- Parsing: accept line pairs or JSON ----------------

PAIR_RE = re.compile(r'^\s*[*_`"]*(?P<key>[^:=]+?)[:=]\s*(?P<val>.*?)\s*$', re.IGNORECASE)

ALIASES = {
    # Simple canonical names -> template labels
    "date of incident": "Date of Incident",
    "time of incident": "Time of Incident",
    "location of incident": "Location of Incident",
    "others involved": "Name and role of other person(s) involved (witness, victim, etc)",
    "name and role of other persons involved": "Name and role of other person(s) involved (witness, victim, etc)",
    "brief details": "Brief details of incident/accident",
    "brief details of incident/accident": "Brief details of incident/accident",
    "actions taken": "Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held):",
    "detail action taken": "Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held):",
    "reflections": "Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future?",
    # Risk data
    "impact": "impact_value",
    "risk impact": "impact_value",
    "likelihood": "likelihood_value",
    "risk likelihood": "likelihood_value",
    "risk score": "risk_score_value",  # optional direct value, we compute anyway
    "severity": "severity_value",      # optional direct
}

def norm(s: str) -> str:
    s2 = re.sub(r'\s+', ' ', re.sub(r'[\*\`\_\:\(\)\[\]\.]+', ' ', s.lower())).strip()
    return s2

def parse_ai(text: str) -> Dict[str, Any]:
    text = text.strip()
    out: Dict[str, Any] = {}
    # Try JSON
    if text.startswith("{") and text.endswith("}"):
        try:
            data = json.loads(text)
            for k, v in data.items():
                nk = norm(str(k))
                key = ALIASES.get(nk, None) or k
                out[key] = v
            return out
        except Exception:
            pass
    # Fallback: line pairs
    for line in text.splitlines():
        m = PAIR_RE.match(line)
        if not m:
            continue
        k = norm(m.group("key"))
        v = m.group("val").strip()
        key = ALIASES.get(k, None) or m.group("key").strip()
        out[key] = v
    return out

# ---------------- Risk helpers ----------------

def to_int_or_none(v: Any) -> Optional[int]:
    try:
        return int(str(v).strip())
    except Exception:
        return None

def compute_risk(impact: Optional[int], likelihood: Optional[int]) -> Tuple[Optional[int], Optional[str]]:
    if impact is None or likelihood is None:
        return None, None
    score = impact * likelihood
    if score <= 4:
        sev = "LOW"
    elif score <= 12:
        sev = "MODERATE"
    else:
        sev = "HIGH"
    return score, sev

# ---------------- DOCX helpers ----------------

def find_cell_and_table(doc, label_text: str):
    """Return (table, row_index, col_index) for a cell whose text contains label_text (normed)."""
    ndl = norm(label_text)
    for tbl in doc.tables:
        for r_i, row in enumerate(tbl.rows):
            for c_i, cell in enumerate(row.cells):
                if ndl in norm(cell.text):
                    return tbl, r_i, c_i
    return None, None, None

def write_right_of(doc, label_text: str, value: str) -> bool:
    # Intercept severity labels to avoid writing in the wrong box
    lbln = norm(label_text)
    if lbln in {norm("1-4 = LOW"), norm("5-12 = MODERATE"), norm("15-25 = HIGH")}:
        if "low" in lbln:
            return write_severity(doc, "LOW")
        if "high" in lbln:
            return write_severity(doc, "HIGH")
        return write_severity(doc, "MODERATE")
    tbl, r_i, c_i = find_cell_and_table(doc, label_text)
    if tbl is None:
        return False
    if c_i + 1 < len(tbl.rows[r_i].cells):
        tbl.rows[r_i].cells[c_i + 1].text = str(value)
        return True
    return False

def write_below(doc, label_text: str, value: str) -> bool:
    tbl, r_i, c_i = find_cell_and_table(doc, label_text)
    if tbl is None:
        return False
    if r_i + 1 < len(tbl.rows) and c_i < len(tbl.rows[r_i + 1].cells):
        tbl.rows[r_i + 1].cells[c_i].text = str(value)
        return True
    return False

def write_left_of(doc, label_text: str, value: str) -> bool:
    tbl, r_i, c_i = find_cell_and_table(doc, label_text)
    if tbl is None:
        return False
    if c_i - 1 >= 0:
        tbl.rows[r_i].cells[c_i - 1].text = str(value)
        return True
    return False

def write_right_of_smart(doc, label_text: str, value: str) -> bool:
    """Write to the first blank cell to the right of the label on the same row."""
    tbl, r_i, c_i = find_cell_and_table(doc, label_text)
    if tbl is None:
        return False
    row = tbl.rows[r_i]
    for cc in range(c_i + 1, len(row.cells)):
        if row.cells[cc].text.strip() == "":
            row.cells[cc].text = str(value)
            return True
    return False

def write_severity(doc, severity: Optional[str]) -> bool:
    """Place a tick in the correct Severity box without overwriting labels.
    Strategy:
      - Prefer layout using LOW and HIGH labels on the same row; choose a blank cell between them.
      - If 'MODERATE' label is present, avoid writing on the label cell where possible.
    """
    if not severity:
        return False
    # Try to locate LOW and HIGH on the same row
    tbl_low, r_low, c_low = find_cell_and_table(doc, "1-4 = LOW")
    tbl_high, r_high, c_high = find_cell_and_table(doc, "15-25 = HIGH")
    if tbl_low is not None and tbl_high is not None and tbl_low is tbl_high and r_low == r_high:
        tbl = tbl_low
        r = r_low
        cells = tbl.rows[r].cells
        left = min(c_low, c_high)
        right = max(c_low, c_high)
        between = list(range(left + 1, right)) if right - left > 1 else []
        # Prefer blank cells only (avoid overwriting labels)
        def is_blank(ci: int) -> bool:
            return cells[ci].text.strip() == ""
        blank_between = [ci for ci in between if is_blank(ci)]
        target_ci: Optional[int] = None
        if severity == "LOW":
            # first blank after LOW
            if c_low < c_high:
                seq = [ci for ci in blank_between if ci > c_low]
            else:
                seq = [ci for ci in blank_between if ci < c_low]
            if seq:
                target_ci = seq[0]
        elif severity == "HIGH":
            # last blank before HIGH
            if c_low < c_high:
                seq = [ci for ci in blank_between if ci < c_high]
            else:
                seq = [ci for ci in blank_between if ci > c_high]
            if seq:
                target_ci = seq[-1]
        else:  # MODERATE
            if blank_between:
                target_ci = blank_between[len(blank_between)//2]
        # If no blank targets, fall back to positions adjacent to labels
        if target_ci is None:
            if severity == "LOW" and c_low + 1 < len(cells):
                target_ci = c_low + 1
            elif severity == "HIGH" and c_high - 1 >= 0:
                target_ci = c_high - 1
            elif severity == "MODERATE":
                mid = (c_low + c_high) // 2
                if 0 <= mid < len(cells):
                    target_ci = mid
        if target_ci is not None and 0 <= target_ci < len(cells):
            cells[target_ci].text = "â˜‘"
            return True
    # Label-based fallbacks
    if severity == "LOW":
        return write_right_of(doc, "1-4 = LOW", "â˜‘") or write_below(doc, "1-4 = LOW", "â˜‘")
    if severity == "HIGH":
        return write_left_of(doc, "15-25 = HIGH", "â˜‘") or write_right_of(doc, "15-25 = HIGH", "â˜‘")
    # MODERATE: try multiple anchors without overwriting label text where possible
    if write_left_of(doc, "15-25 = HIGH", "â˜‘"):
        return True
    if write_right_of(doc, "1-4 = LOW", "â˜‘"):
        return True
    if write_left_of(doc, "5-12 = MODERATE", "â˜‘"):
        return True
    if write_right_of(doc, "5-12 = MODERATE", "â˜‘"):
        return True
    return False

def fill_document(template_path: Path, ai_text: str) -> Path:
    # Parse
    data_raw = parse_ai(ai_text)

    # Canonical short keys â†’ full labels
    if "Date of Incident" not in data_raw and "date of incident" in data_raw:
        data_raw["Date of Incident"] = data_raw["date of incident"]
    if "Time of Incident" not in data_raw and "time of incident" in data_raw:
        data_raw["Time of Incident"] = data_raw["time of incident"]
    if "Location of Incident" not in data_raw and "location of incident" in data_raw:
        data_raw["Location of Incident"] = data_raw["location of incident"]
    if "Brief details of incident/accident" not in data_raw and "brief details" in data_raw:
        data_raw["Brief details of incident/accident"] = data_raw["brief details"]
    ACTION_LABEL = "Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held):"
    if ACTION_LABEL not in data_raw and "actions taken" in data_raw:
        data_raw[ACTION_LABEL] = data_raw["actions taken"]
    if ACTION_LABEL not in data_raw and "detail action taken" in data_raw:
        data_raw[ACTION_LABEL] = data_raw["detail action taken"]
    _no_colon = ACTION_LABEL.rstrip(":")
    if ACTION_LABEL not in data_raw and _no_colon in data_raw:
        data_raw[ACTION_LABEL] = data_raw[_no_colon]
    if "Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future?" not in data_raw and "reflections" in data_raw:
        data_raw["Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future?"] = data_raw["reflections"]

    # Impact/Likelihood
    impact_val = to_int_or_none(data_raw.get("impact_value") or data_raw.get("Impact") or data_raw.get("impact"))
    likelihood_val = to_int_or_none(data_raw.get("likelihood_value") or data_raw.get("Likelihood") or data_raw.get("likelihood"))
    score, severity = compute_risk(impact_val, likelihood_val)

    # Load template
    if template_path.suffix.lower() == ".doc":
        raise RuntimeError("Please convert the template to .docx (Word .doc is not supported).")
    doc = Document(str(template_path))

    # Fill whitelisted fields
    key_to_label = {
        # RIGHT_OF
        "Date of Incident": "Date of Incident",
        "Time of Incident": "Time of Incident",
        "Location of Incident": "Location of Incident",
        "Name and role of other person(s) involved (witness, victim, etc)": "Name and role of other person(s) involved (witness, victim, etc)",
        "Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future?": "Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future?",
        # BELOW
        "Brief details of incident/accident": "Brief details of incident/accident",
        "Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held):":
            "Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held):",
    }

    for k, label in key_to_label.items():
        if k in data_raw:
            val = str(data_raw[k])
            ok = False
            if label in RIGHT_OF_LABELS:
                # Prefer smart placement first
                ok = write_right_of_smart(doc, label, val)
                if not ok:
                    ok = write_right_of(doc, label, val)
            if (not ok) and (label in BELOW_LABELS):
                ok = write_below(doc, label, val)

    # Extra tolerant handling for the long "Detail action taken..." label
    if ACTION_LABEL in data_raw:
        actions_val = str(data_raw[ACTION_LABEL])
        ACTION_LABEL_VARIANTS = [
            ACTION_LABEL,
            ACTION_LABEL.rstrip(":"),
            "Detail action taken / control measures implemented or planned",
            "Detail action taken",
        ]
        for _lbl in ACTION_LABEL_VARIANTS:
            if write_below(doc, _lbl, actions_val):
                break
            if write_right_of(doc, _lbl, actions_val):
                break

    # Bands
    if impact_val in (1,2,3,4,5):
        band_map = {1:"Low (1)", 2:"Minor (2)", 3:"Moderate (3)", 4:"Major (4)", 5:"Catastrophic (5)"}
        write_right_of(doc, band_map[impact_val], "â˜‘")
    if likelihood_val in (1,2,3,4,5):
        band_map_l = {1:"Rare (1)", 2:"Unlikely (2)", 3:"Possible (3)", 4:"Likely (4)", 5:"Almost Certain (5)"}
        write_right_of(doc, band_map_l[likelihood_val], "â˜‘")

    # Score + Severity
    if score is not None:
        RISK_SCORE_LABELS = [
            "Risk Score = Impact x Likelihood (e.g., 3x3 = 9):",
            "Risk Score = Impact x Likelihood",
            "Risk Score = Impact",
            "Risk Score",
        ]
        for _lbl in RISK_SCORE_LABELS:
            if write_right_of_smart(doc, _lbl, f"{impact_val} x {likelihood_val} = {score}") or \
               write_right_of(doc, _lbl, f"{impact_val} x {likelihood_val} = {score}"):
                break
        if severity == "LOW":
            write_right_of(doc, "1-4 = LOW", "â˜‘")
        elif severity == "MODERATE":
            write_right_of(doc, "5-12 = MODERATE", "â˜‘")
        elif severity == "HIGH":
            write_right_of(doc, "15-25 = HIGH", "â˜‘")

    # Save next to template
    stem = template_path.stem
    out_path = template_path.with_name(f"{stem} - filled.docx")
    doc.save(str(out_path))
    return out_path

def open_file(path: Path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        # swallow errors in headless environments
        pass

# ---------------- GUI ----------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Incident Filler")
        self.geometry("900x600")

        # Template chooser
        top = tk.Frame(self)
        top.pack(fill="x", padx=10, pady=8)

        # Default template: ensure bundled sample is available in CWD and pre-select it
        ensured = ensure_sample_template_in_cwd()
        self.template_var = tk.StringVar(value=str(ensured) if ensured and Path(ensured).exists() else "")
        tk.Label(top, text="Template (.docx):").pack(side="left")
        tk.Entry(top, textvariable=self.template_var, width=70).pack(side="left", padx=6)
        tk.Button(top, text="Browse...", command=self.browse_template).pack(side="left")

        # AI text area
        tk.Label(self, text="Paste AI Response:").pack(anchor="w", padx=10)
        self.text = ScrolledText(self, wrap="word", height=22)
        self.text.pack(fill="both", expand=True, padx=10, pady=6)

        # Buttons
        btns = tk.Frame(self)
        btns.pack(fill="x", padx=10, pady=8)
        tk.Button(btns, text="Run", command=self.run_fill, width=12).pack(side="left")
        tk.Button(btns, text="Copy Prompt", command=self.copy_prompt_to_clipboard, width=14).pack(side="left", padx=(8,0))
        tk.Button(btns, text="Help", command=self.show_help, width=12).pack(side="left", padx=(8,0))
        tk.Button(btns, text="Quit", command=self.destroy, width=12).pack(side="right")

    def browse_template(self):
        path = filedialog.askopenfilename(
            title="Choose template",
            filetypes=[("Word Documents", "*.docx *.doc"), ("All files", "*.*")],
        )
        if path:
            self.template_var.set(path)

    def run_fill(self):
        template_path = Path(self.template_var.get().strip())
        if not template_path.exists():
            messagebox.showerror("Error", "Please choose a valid template file (.docx).")
            return
        if template_path.suffix.lower() == ".doc":
            messagebox.showerror("Unsupported format", "Please convert the template to .docx and try again.")
            return

        ai_text = self.text.get("1.0", "end").strip()
        if not ai_text:
            messagebox.showerror("Error", "Please paste the AI response text.")
            return

        try:
            out_path = fill_document(template_path, ai_text)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to fill document:\n{e}")
            return

        messagebox.showinfo("Done", f"Filled document saved:\n{out_path}")
        open_file(out_path)

    def copy_prompt_to_clipboard(self):
        try:
            self.clipboard_clear()
            self.clipboard_append(PROMPT_GUIDE_TEXT)
            self.update()  # keeps it on clipboard after window focus changes
            messagebox.showinfo("Copied", "Prompt instructions copied to clipboard.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to copy prompt:\n{e}")

    def show_help(self):
        help_text = (
            "How to use:\n\n"
            "1) Choose a .docx template (auto-selected if bundled sample is present).\n"
            "2) Paste AI output in key=value format (or JSON).\n"
            "3) Click Run to generate '<template> - filled.docx'.\n\n"
            "Notes:\n"
            "- Right-of fields write to the first blank cell on the same row.\n"
            "- 'Brief details of incident/accident' should be detailed, not brief.\n"
            "- Risk score and severity are auto-placed.\n\n"
            "Click 'Open Documentation' for the full guide."
        )
        win = tk.Toplevel(self)
        win.title("Incident Filler Help")
        win.geometry("620x420")
        txt = ScrolledText(win, wrap="word")
        txt.pack(fill="both", expand=True, padx=10, pady=10)
        txt.insert("1.0", help_text + "\n\n" + "Prompt template:\n\n" + PROMPT_GUIDE_TEXT)
        txt.configure(state="disabled")

        btns = tk.Frame(win)
        btns.pack(fill="x", padx=10, pady=(0,10))
        tk.Button(btns, text="Copy Prompt", command=self.copy_prompt_to_clipboard, width=14).pack(side="left")
        tk.Button(btns, text="Open Documentation", command=self.open_documentation, width=18).pack(side="right")

    def open_documentation(self):
        # Attempt to open the bundled or local README
        candidate_paths = [
            resource_path("readme/INCIDENT_FILLER.md"),
            Path.cwd() / "readme" / "INCIDENT_FILLER.md",
        ]
        for p in candidate_paths:
            try:
                if Path(p).exists():
                    open_file(Path(p))
                    return
            except Exception:
                pass
        messagebox.showerror("Not found", "Documentation file not found.")

if __name__ == "__main__":
    App().mainloop()



