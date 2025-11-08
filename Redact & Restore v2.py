import tkinter as tk
from tkinter import scrolledtext, messagebox, ttk
import re
import os
import sys
import shutil
import subprocess

APP_NAME = "Redact & Restore"
VENDOR_DIR = "RedactRestore"  # under %APPDATA%
DEFAULT_NAMES_FILE = "names.txt"  # included in bundle

def resource_path(rel_path: str) -> str:
    """
    Get absolute path to resource in both dev and PyInstaller bundle.
    """
    base_path = getattr(sys, "_MEIPASS", os.path.abspath("."))
    return os.path.join(base_path, rel_path)

def user_names_path() -> str:
    """
    Location where we keep a writable names.txt for the EXE.
    Windows: %APPDATA%\RedactRestore\names.txt
    Others: ~/.config/RedactRestore/names.txt
    """
    appdata = os.getenv("APPDATA")
    if appdata:  # Windows
        base = os.path.join(appdata, VENDOR_DIR)
    else:
        # Cross-platform fallback (~/.config/RedactRestore)
        base = os.path.join(os.path.expanduser("~"), ".config", VENDOR_DIR)
    os.makedirs(base, exist_ok=True)
    return os.path.join(base, "names.txt")

class NameReplacerApp:
    def __init__(self, master):
        self.master = master
        master.title(APP_NAME)
        master.geometry("900x650")

        # ensure we have a writable names.txt in user storage
        self.names_file = self.ensure_user_names_file()
        self.names_to_replace = self.load_names()

        # --- STATE ---
        self.mode = tk.StringVar(value="anonymize")  # "anonymize" or "deanonymize"

        # --- GUI ---

        # Mode + quick controls
        self.topbar = tk.Frame(master, padx=10, pady=8)
        self.topbar.pack(fill="x")

        ttk.Label(self.topbar, text="Mode:").pack(side=tk.LEFT)
        ttk.Radiobutton(self.topbar, text="Anonymize → 'service user'", value="anonymize",
                        variable=self.mode, command=self._sync_button_label).pack(side=tk.LEFT, padx=(6, 12))
        ttk.Radiobutton(self.topbar, text="De-anonymize → name", value="deanonymize",
                        variable=self.mode, command=self._sync_button_label).pack(side=tk.LEFT)

        ttk.Button(self.topbar, text="Swap Mode (Tab)", command=self.toggle_mode).pack(side=tk.LEFT, padx=12)
        # Global Tab: toggle mode and focus the target name field
        master.bind_all("<Tab>", self._on_tab_key)

        # Input / Output frames
        self.io_frame = tk.Frame(master)
        self.io_frame.pack(padx=10, pady=(0, 6), fill="both", expand=True)

        # INPUT
        self.input_frame = tk.LabelFrame(self.io_frame, text="Input Text", padx=5, pady=5)
        self.input_frame.pack(side=tk.LEFT, padx=(0, 6), fill="both", expand=True)

        self.input_text = scrolledtext.ScrolledText(self.input_frame, wrap=tk.WORD, width=60, height=20, font=("Arial", 10))
        self.input_text.pack(fill="both", expand=True)

        # OUTPUT
        self.output_frame = tk.LabelFrame(self.io_frame, text="Processed Text (Preview)", padx=5, pady=5)
        self.output_frame.pack(side=tk.LEFT, fill="both", expand=True)

        self.output_text = scrolledtext.ScrolledText(self.output_frame, wrap=tk.WORD, width=60, height=20, font=("Arial", 10))
        self.output_text.pack(fill="both", expand=True)

        # Controls row
        self.control_frame = tk.Frame(master, padx=10, pady=8)
        self.control_frame.pack(fill="x")

        # Main action
        self.action_button = tk.Button(self.control_frame, text="", command=self.process_and_copy,
                                       bg="#4CAF50", fg="white", font=("Arial", 10, "bold"))
        self.action_button.pack(side=tk.LEFT)
        self._sync_button_label()

        ttk.Button(self.control_frame, text="Copy Output", command=self.copy_output).pack(side=tk.LEFT, padx=8)
        ttk.Button(self.control_frame, text="Clear Output", command=lambda: self.output_text.delete("1.0", tk.END)).pack(side=tk.LEFT)

        # --- Manage Names (De-anonymize target FIRST, then Add) ---
        self.name_mgmt = tk.LabelFrame(master, text="Manage Names", padx=8, pady=8)
        self.name_mgmt.pack(fill="x", padx=10, pady=(0,10))

        # De-anonymize target
        target_wrap = tk.Frame(self.name_mgmt)
        target_wrap.pack(fill="x", pady=(0,6))
        ttk.Label(target_wrap, text="De-anonymize target name (applies to 'service user' / SU):").pack(side=tk.LEFT)
        self.target_name = tk.StringVar()
        self.target_combo = ttk.ComboBox = ttk.Combobox(target_wrap, textvariable=self.target_name, width=24, values=sorted(self.names_to_replace))
        self.target_combo.pack(side=tk.LEFT, padx=(6,6))
        ttk.Button(target_wrap, text="Refresh List", command=self.refresh_target_values).pack(side=tk.LEFT)

        # Add name
        add_wrap = tk.Frame(self.name_mgmt)
        add_wrap.pack(fill="x")
        ttk.Label(add_wrap, text="Add New Name:").pack(side=tk.LEFT)
        self.new_name_entry = ttk.Entry(add_wrap, width=24)
        self.new_name_entry.pack(side=tk.LEFT, padx=(6,6))
        ttk.Button(add_wrap, text="Add", command=self.add_name).pack(side=tk.LEFT, padx=(0,10))
        ttk.Button(add_wrap, text="View / Remove…", command=self.show_name_list_window).pack(side=tk.LEFT)

        # Shortcuts
        master.bind("<Control-Return>", lambda e: self.process_and_copy())
        master.bind("<Control-c>", lambda e: self.copy_output())

    # ---------- File bootstrap ----------
    def ensure_user_names_file(self) -> str:
        """
        Ensure a writable names file exists in user storage.
        If absent, copy bundled default names.txt (if present), else create empty.
        Returns the path we will use for all reads/writes.
        """
        user_path = user_names_path()
        if not os.path.exists(user_path):
            # try to copy bundled default
            bundled = resource_path(DEFAULT_NAMES_FILE)
            try:
                if os.path.exists(bundled):
                    os.makedirs(os.path.dirname(user_path), exist_ok=True)
                    shutil.copy2(bundled, user_path)
                else:
                    # create empty file
                    os.makedirs(os.path.dirname(user_path), exist_ok=True)
                    with open(user_path, "w", encoding="utf-8") as f:
                        f.write("")  # empty
            except Exception:
                # fallback: try to create empty
                try:
                    with open(user_path, "w", encoding="utf-8") as f:
                        f.write("")
                except Exception:
                    # last resort: keep alongside exe (may fail if read-only)
                    return os.path.abspath(DEFAULT_NAMES_FILE)
        return user_path

    # ---------- Persistence ----------
    def load_names(self):
        try:
            with open(self.names_file, "r", encoding="utf-8") as f:
                return {line.strip() for line in f if line.strip()}
        except Exception:
            messagebox.showwarning("Warning", f"Could not read names file at:\n{self.names_file}")
            return set()

    def save_names(self):
        try:
            with open(self.names_file, "w", encoding="utf-8") as f:
                for name in sorted(self.names_to_replace):
                    f.write(name + "\n")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save names:\n{e}")

    def refresh_target_values(self):
        self.target_combo["values"] = sorted(self.names_to_replace)

    # ---------- Name management ----------
    def add_name(self):
        new_name = self.new_name_entry.get().strip()
        if not new_name:
            messagebox.showwarning("Warning", "Please enter a name to add.")
            return
        if new_name in self.names_to_replace:
            messagebox.showinfo("Info", f"'{new_name}' is already in the list.")
            return
        self.names_to_replace.add(new_name)
        self.save_names()
        self.refresh_target_values()
        self.new_name_entry.delete(0, tk.END)
        messagebox.showinfo("Success", f"'{new_name}' added.")

    def remove_name(self, name_to_remove, listbox, window):
        if name_to_remove in self.names_to_replace:
            self.names_to_replace.remove(name_to_remove)
            self.save_names()
            self.refresh_target_values()
            messagebox.showinfo("Success", f"'{name_to_remove}' removed.")
            listbox.delete(0, tk.END)
            for name in sorted(self.names_to_replace):
                listbox.insert(tk.END, name)
            if not self.names_to_replace:
                window.destroy()
        else:
            messagebox.showwarning("Warning", f"'{name_to_remove}' not found.")

    def show_name_list_window(self):
        """Open the names.txt directly for editing instead of a list window."""
        path = self.names_file
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Error", f"Could not open names file:\n{e}")

    # ---------- Processing ----------
    def anonymize_text(self, text):
        """
        Replace any listed name (incl. ’s/'s or plural s / s’) with 'service user'.
        """
        processed = text
        for name in sorted(self.names_to_replace, key=len, reverse=True):
            pattern = r'\b' + re.escape(name) + r"(?P<suffix>(?:['’]s)|s(?:['’])?)?\b"

            def repl(m):
                suffix = m.group('suffix') or ''
                if suffix in ("'s", "’s"):
                    return "service user's"
                elif suffix.startswith("s"):
                    # plural or plural possessive (s or s’)
                    if len(suffix) > 1 and suffix[1] in ("'", "’"):
                        return "service users" + suffix[1]
                    return "service users"
                return "service user"

            processed = re.sub(pattern, repl, processed, flags=re.IGNORECASE)
        return processed

    def deanonymize_text(self, text, target_name):
        """
        Replace 'service user' and SU variants (S.U., S U) incl. ’s/'s / s / s’ with target_name.
        """
        if not target_name:
            messagebox.showwarning("No Target Name", "Choose a de-anonymize target name.")
            return text

        processed = text

        def repl(m):
            suffix = m.group('suffix') or ''
            if suffix in ("'s", "’s"):
                return f"{target_name}'s"
            elif suffix.startswith("s"):
                if len(suffix) > 1 and suffix[1] in ("'", "’"):
                    return f"{target_name}s{suffix[1]}"
                return f"{target_name}s"
            return target_name

        # 1) service user (allow any whitespace between words)
        pattern_svc = r"\bservice\s+user(?P<suffix>(?:['’]s)|s(?:['’])?)?\b"
        processed = re.sub(pattern_svc, repl, processed, flags=re.IGNORECASE)

        # 2) SU / S.U. / S U
        pattern_su = r"\bS\.?\s*U\.?(?P<suffix>(?:['’]s)|s(?:['’])?)?\b"
        processed = re.sub(pattern_su, repl, processed, flags=re.IGNORECASE)

        return processed

    # ---------- Actions ----------
    def process_and_copy(self):
        original_text = self.input_text.get("1.0", tk.END).strip()
        if not original_text:
            messagebox.showwarning("No Text", "Paste text into the input box.")
            return

        if self.mode.get() == "anonymize":
            if not self.names_to_replace:
                messagebox.showwarning("No Names", "Add names to anonymize first.")
                return
            out = self.anonymize_text(original_text)
        else:
            target = self.target_name.get().strip()
            if not target:
                messagebox.showwarning("No Target Name", "Pick a name in the dropdown.")
                return
            out = self.deanonymize_text(original_text, target)
            # Post-process: remove leading 'The ' before the restored name
            out = self._drop_leading_article_before_name(out, target)

        self.output_text.delete("1.0", tk.END)
        self.output_text.insert("1.0", out)

        self.master.clipboard_clear()
        self.master.clipboard_append(out)
        messagebox.showinfo("Done", "Processed and copied to clipboard.")

    def copy_output(self):
        out = self.output_text.get("1.0", tk.END).strip()
        if not out:
            messagebox.showwarning("No Output", "Nothing to copy.")
            return
        self.master.clipboard_clear()
        self.master.clipboard_append(out)
        messagebox.showinfo("Copied", "Output copied to clipboard.")

    def _drop_leading_article_before_name(self, text: str, name: str) -> str:
        """Remove a leading 'The ' before the specified name, preserving possessive/plural.
        Examples:
        - 'The James went' -> 'James went'
        - 'the James\'s book' -> 'James\'s book'
        - 'THE JAMES' -> 'JAMES'
        Only affects the specific name provided to avoid over-removing generic 'the'.
        """
        if not name:
            return text
        name_escaped = re.escape(name)
        # Allow possessive/plural suffixes and case-insensitive 'the'
        article_pat = rf"\bthe\s+({name_escaped}(?:'s|’s|s'|s’|s)?\b)"
        return re.sub(article_pat, r"\1", text, flags=re.IGNORECASE)

    def toggle_mode(self):
        self.mode.set("deanonymize" if self.mode.get() == "anonymize" else "anonymize")
        self._sync_button_label()

    def _sync_button_label(self):
        if self.mode.get() == "anonymize":
            self.action_button.config(text="Anonymize (Ctrl+Enter)")
        else:
            self.action_button.config(text="De-anonymize (Ctrl+Enter)")

    def _on_tab_key(self, event=None):
        """Global Tab key: swap mode and focus the de-anonymize target field."""
        self.toggle_mode()
        try:
            self.target_combo.focus_set()
            self.target_combo.icursor(len(self.target_combo.get()))
        except Exception:
            pass
        return "break"

if __name__ == "__main__":
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")
    except Exception:
        pass

    app = NameReplacerApp(root)
    root.mainloop()
