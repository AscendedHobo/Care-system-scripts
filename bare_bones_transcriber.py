import os
import shutil
import subprocess
from typing import Optional
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

# Try to import the Whisper library (pip package: openai-whisper)
try:
    import whisper
except Exception:
    # Keep UI minimal but clear about how to install
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "Whisper Not Installed",
        "The 'openai-whisper' package is required.\n\nInstall with:\n  pip install openai-whisper\n\nAlso ensure ffmpeg is installed and on PATH."
    )
    raise


class BareBonesTranscriber(tk.Tk):
    MODELS = [
        "tiny", "base", "small", "medium",
        "large", "large-v2", "large-v3",
    ]

    def __init__(self):
        super().__init__()
        self.title("Bare Bones Transcriber")
        self.geometry("520x180")
        self.resizable(False, False)

        self.audio_path = tk.StringVar()
        self.model_name = tk.StringVar(value="base")
        self.status_text = tk.StringVar(value="Ready")

        self._build_ui()

    def _build_ui(self):
        # File picker row
        frm_file = tk.Frame(self)
        frm_file.pack(fill=tk.X, padx=10, pady=(12, 6))

        tk.Label(frm_file, text="Audio File:").pack(side=tk.LEFT)

        ent = tk.Entry(frm_file, textvariable=self.audio_path, width=52, state="readonly")
        ent.pack(side=tk.LEFT, padx=6)

        tk.Button(frm_file, text="Browse...", command=self._browse_file).pack(side=tk.LEFT)

        # Model dropdown row
        frm_model = tk.Frame(self)
        frm_model.pack(fill=tk.X, padx=10, pady=6)

        tk.Label(frm_model, text="Model:").pack(side=tk.LEFT)
        tk.OptionMenu(frm_model, self.model_name, *self.MODELS).pack(side=tk.LEFT, padx=6)

        # Action row
        frm_actions = tk.Frame(self)
        frm_actions.pack(fill=tk.X, padx=10, pady=10)

        self.btn_transcribe = tk.Button(frm_actions, text="Transcribe", command=self._start_transcription)
        self.btn_transcribe.pack(side=tk.LEFT)

        # Status row
        frm_status = tk.Frame(self)
        frm_status.pack(fill=tk.X, padx=10, pady=(6, 10))
        tk.Label(frm_status, textvariable=self.status_text, anchor="w").pack(side=tk.LEFT)

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="Select Audio File",
            filetypes=[
                ("Audio Files", "*.mp3 *.wav"),
                ("MP3 Files", "*.mp3"),
                ("WAV Files", "*.wav"),
            ]
        )
        if path:
            self.audio_path.set(path)

    def _set_busy(self, busy: bool):
        state = tk.DISABLED if busy else tk.NORMAL
        self.btn_transcribe.configure(state=state)

    def _start_transcription(self):
        path = self.audio_path.get().strip()
        model = self.model_name.get().strip()

        if not path:
            messagebox.showerror("No File", "Please choose an audio file (.mp3 or .wav).")
            return
        if not os.path.isfile(path):
            messagebox.showerror("Invalid File", "The selected file does not exist.")
            return
        if not (path.lower().endswith(".mp3") or path.lower().endswith(".wav")):
            messagebox.showerror("Invalid Type", "Please select a .mp3 or .wav file.")
            return

        self._set_busy(True)
        self.status_text.set(f"Loading model '{model}'...")

        threading.Thread(target=self._run_transcription, args=(path, model), daemon=True).start()

    def _run_transcription(self, audio_path: str, model_name: str):
        try:
            model = whisper.load_model(model_name)
            self._update_status("Transcribing...")

            # Perform transcription (Whisper supports MP3 and WAV directly)
            result = model.transcribe(audio_path)
            text = (result.get("text") or "").strip()

            # Save next to the audio file
            base, _ = os.path.splitext(audio_path)
            out_path = base + ".txt"
            with open(out_path, "w", encoding="utf-8") as f:
                f.write(text + "\n")

            self._update_status("Done")
            messagebox.showinfo("Transcription Complete", f"Saved transcript:\n{out_path}")
        except Exception as e:
            self._update_status("Error")
            messagebox.showerror("Transcription Error", str(e))
        finally:
            self._set_busy(False)

    def _update_status(self, msg: str):
        # Update status from worker thread
        self.after(0, lambda: self.status_text.set(msg))

    # Utility: Convert WAV to MP3 using ffmpeg (optional; Whisper can read WAV directly)
    @staticmethod
    def convert_wav_to_mp3(input_wav: str, output_mp3: Optional[str] = None, bitrate: str = "192k") -> str:
        """
        Convert a .wav file to .mp3 using ffmpeg.

        Notes:
        - Whisper can transcribe .wav directly, so conversion is optional.
        - Requires ffmpeg to be installed and available on PATH.

        Args:
            input_wav: Path to the source WAV file.
            output_mp3: Optional output path. Defaults to input basename with .mp3.
            bitrate: Audio bitrate for MP3, e.g. "192k".

        Returns:
            Path to the created MP3 file.
        """
        if not os.path.isfile(input_wav):
            raise FileNotFoundError(f"Input WAV not found: {input_wav}")
        if not input_wav.lower().endswith(".wav"):
            raise ValueError("input_wav must be a .wav file")

        ffmpeg_path = shutil.which("ffmpeg")
        if not ffmpeg_path:
            raise RuntimeError("ffmpeg not found on PATH. Please install ffmpeg and try again.")

        base, _ = os.path.splitext(input_wav)
        output_mp3 = output_mp3 or (base + ".mp3")

        # Build command: ffmpeg -y -i input.wav -vn -ar 44100 -ac 2 -b:a 192k output.mp3
        cmd = [
            ffmpeg_path,
            "-y",
            "-i", input_wav,
            "-vn",
            "-ar", "44100",
            "-ac", "2",
            "-b:a", bitrate,
            output_mp3,
        ]

        try:
            subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        except subprocess.CalledProcessError as e:
            # Include stderr in the error for easier troubleshooting
            stderr = e.stderr.decode(errors="ignore") if e.stderr else str(e)
            raise RuntimeError(f"ffmpeg conversion failed: {stderr}")

        if not os.path.isfile(output_mp3):
            raise RuntimeError("Conversion reported success but output file was not created.")

        return output_mp3


if __name__ == "__main__":
    app = BareBonesTranscriber()
    app.mainloop()
