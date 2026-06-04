#!/usr/bin/env python3
"""
ReadAloud — Natural Reader-style text-to-speech desktop app
============================================================
Supports PDF, Word (.docx), plain text, and scanned images.
Uses macOS built-in 'say' command for speech — no API key needed.

Install once:
    pip install pdfplumber python-docx Pillow pytesseract
    brew install tesseract   ← only for scanned/image files

Run:
    python3 readaloud.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import subprocess
import tempfile
import os
import re
import time


# ── Text extraction ────────────────────────────────────────────────────────────

def extract_text(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return _from_pdf(path)
    elif ext in (".docx", ".doc"):
        return _from_docx(path)
    elif ext in (".txt", ".md", ".rst"):
        with open(path, "r", encoding="utf-8", errors="replace") as f:
            return f.read()
    elif ext in (".png", ".jpg", ".jpeg", ".tiff", ".tif", ".bmp"):
        return _from_image(path)
    else:
        raise ValueError(f"Unsupported file type: {ext}\n\nSupported: PDF, DOCX, TXT, PNG, JPG, TIFF")


def _from_pdf(path):
    try:
        import pdfplumber
    except ImportError:
        raise ImportError("Run: pip install pdfplumber")
    pages = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text and text.strip():
                pages.append(text.strip())
            else:
                try:
                    img = page.to_image(resolution=200).original
                    pages.append(_ocr_pil(img))
                except Exception:
                    pass
    if not pages:
        raise ValueError("No readable text found in this PDF.")
    return "\n\n".join(pages)


def _from_docx(path):
    try:
        from docx import Document
    except ImportError:
        raise ImportError("Run: pip install python-docx")
    doc = Document(path)
    return "\n\n".join(p.text for p in doc.paragraphs if p.text.strip())


def _from_image(path):
    from PIL import Image
    return _ocr_pil(Image.open(path))


def _ocr_pil(img):
    try:
        import pytesseract
        return pytesseract.image_to_string(img)
    except ImportError:
        raise ImportError("Run: pip install pytesseract  and  brew install tesseract")
    except Exception as e:
        if "tesseract" in str(e).lower():
            raise RuntimeError("Tesseract not found. Run: brew install tesseract")
        raise


# ── Colours ────────────────────────────────────────────────────────────────────

BG       = "#1e1e2e"
SURFACE  = "#313244"
SURFACE2 = "#181825"
TEXT     = "#cdd6f4"
SUBTEXT  = "#a6adc8"
MUTED    = "#585b70"
ACCENT   = "#89b4fa"
GREEN    = "#a6e3a1"
YELLOW   = "#f9e2af"
ORANGE   = "#fab387"
RED      = "#f38ba8"
PINK     = "#f5c2e7"


# ── App ────────────────────────────────────────────────────────────────────────

class ReadAloudApp:
    def __init__(self, root):
        self.root = root
        self.root.title("ReadAloud")
        self.root.geometry("960x700")
        self.root.minsize(720, 500)
        self.root.configure(bg=BG)

        self.words        = []      # [(tk_start, tk_end), ...]
        self.current_word = 0
        self.is_playing   = False
        self.is_paused    = False
        self._proc        = None    # subprocess for 'say'
        self._stop_event  = threading.Event()
        self._voices      = []      # list of voice name strings

        self._build_ui()
        self._load_voices()
        self._show_placeholder()

    # ── UI ─────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        self._build_header()
        self._build_text_area()
        self._build_controls()

    def _build_header(self):
        hdr = tk.Frame(self.root, bg=SURFACE2, height=52)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        tk.Label(hdr, text="📖  ReadAloud",
                 font=("Helvetica Neue", 15, "bold"),
                 bg=SURFACE2, fg=TEXT).pack(side="left", padx=18, pady=12)

        self.file_label = tk.Label(hdr, text="",
                                    font=("Helvetica Neue", 11),
                                    bg=SURFACE2, fg=SUBTEXT)
        self.file_label.pack(side="left", padx=6)

        open_btn = _btn(hdr, "  Open File  ", ACCENT, SURFACE2, self.open_file)
        open_btn.pack(side="right", padx=14, pady=10)

        paste_btn = _btn(hdr, "  Paste Text  ", SURFACE, TEXT, self.open_paste_dialog)
        paste_btn.pack(side="right", padx=4, pady=10)

    def _build_text_area(self):
        frame = tk.Frame(self.root, bg=BG)
        frame.pack(fill="both", expand=True, padx=16, pady=(12, 0))

        sb = ttk.Scrollbar(frame)
        sb.pack(side="right", fill="y")

        self.text_box = tk.Text(
            frame, wrap="word",
            font=("Georgia", 14),
            bg=SURFACE, fg=TEXT,
            insertbackground=TEXT,
            selectbackground=ACCENT,
            selectforeground=SURFACE2,
            relief="flat", padx=24, pady=20,
            spacing1=2, spacing3=4,
            yscrollcommand=sb.set,
            cursor="arrow", state="disabled",
        )
        self.text_box.pack(fill="both", expand=True)
        sb.config(command=self.text_box.yview)

        self.text_box.tag_configure("highlight",
            background=YELLOW, foreground="#1e1e2e",
            font=("Georgia", 14, "bold"))
        self.text_box.tag_configure("spoken", foreground=MUTED)

        # Progress bar
        self.progress_var = tk.DoubleVar(value=0)
        ttk.Progressbar(self.root, variable=self.progress_var,
                        maximum=100, style="R.Horizontal.TProgressbar"
                        ).pack(fill="x", padx=16, pady=(4, 0))

    def _build_controls(self):
        bar = tk.Frame(self.root, bg=SURFACE2, height=82)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)

        # Playback
        bf = tk.Frame(bar, bg=SURFACE2)
        bf.pack(side="left", padx=20, pady=20)

        self.play_btn = _btn(bf, "▶  Play", GREEN, SURFACE2, self.toggle_play,
                              font=("Helvetica Neue", 12, "bold"))
        self.play_btn.pack(side="left", padx=4)

        self.stop_btn = _btn(bf, "⏹  Stop", RED, SURFACE2, self.stop,
                              state="disabled",
                              font=("Helvetica Neue", 12, "bold"))
        self.stop_btn.pack(side="left", padx=4)

        # Speed
        sf = tk.Frame(bar, bg=SURFACE2)
        sf.pack(side="left", padx=24, pady=8)
        tk.Label(sf, text="SPEED", font=("Helvetica Neue", 9, "bold"),
                 bg=SURFACE2, fg=MUTED).pack()
        row = tk.Frame(sf, bg=SURFACE2)
        row.pack()
        self.speed_var = tk.IntVar(value=175)
        ttk.Scale(row, from_=80, to=350, orient="horizontal",
                  variable=self.speed_var, length=130,
                  command=lambda v: self.speed_label.config(text=f"{int(float(v))} wpm")
                  ).pack(side="left")
        self.speed_label = tk.Label(row, text="175 wpm",
                                     font=("Helvetica Neue", 11),
                                     bg=SURFACE2, fg=TEXT, width=7)
        self.speed_label.pack(side="left", padx=4)

        # Voice
        vf = tk.Frame(bar, bg=SURFACE2)
        vf.pack(side="left", padx=16, pady=8)
        tk.Label(vf, text="VOICE", font=("Helvetica Neue", 9, "bold"),
                 bg=SURFACE2, fg=MUTED).pack()
        self.voice_var = tk.StringVar()
        self.voice_combo = ttk.Combobox(vf, textvariable=self.voice_var,
                                         width=18, state="readonly",
                                         font=("Helvetica Neue", 12))
        self.voice_combo.pack(pady=2)

        # Status
        self.status_var = tk.StringVar(value="Open a file or paste text to begin")
        tk.Label(bar, textvariable=self.status_var,
                 font=("Helvetica Neue", 11), bg=SURFACE2, fg=SUBTEXT,
                 wraplength=220, justify="right"
                 ).pack(side="right", padx=20)

    # ── Voices ─────────────────────────────────────────────────────────────────

    def _load_voices(self):
        """Get available macOS voices from the 'say' command."""
        try:
            result = subprocess.run(["say", "-v", "?"],
                                     capture_output=True, text=True)
            voices = []
            for line in result.stdout.splitlines():
                name = line.split()[0] if line.strip() else None
                if name:
                    voices.append(name)
            self._voices = voices
            self.voice_combo["values"] = voices
            # Default to Samantha
            default = next((v for v in voices if v in ("Samantha", "Alex")), voices[0] if voices else "")
            self.voice_combo.set(default)
        except Exception:
            self.voice_combo["values"] = ["Default"]
            self.voice_combo.set("Default")

    # ── File loading ───────────────────────────────────────────────────────────

    def open_file(self):
        path = filedialog.askopenfilename(
            title="Open Document",
            filetypes=[
                ("All supported", "*.pdf *.docx *.doc *.txt *.md *.png *.jpg *.jpeg *.tiff"),
                ("PDF",   "*.pdf"),
                ("Word",  "*.docx *.doc"),
                ("Text",  "*.txt *.md"),
                ("Image", "*.png *.jpg *.jpeg *.tiff"),
            ]
        )
        if not path:
            return
        self.status_var.set("Extracting text…")
        self.root.update_idletasks()

        def _load():
            try:
                text = extract_text(path)
                self.root.after(0, lambda: self._load_text(text, os.path.basename(path)))
            except Exception as e:
                self.root.after(0, lambda err=e: messagebox.showerror("Error loading file", str(err)))

        threading.Thread(target=_load, daemon=True).start()

    def open_paste_dialog(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Paste Text")
        dlg.geometry("600x400")
        dlg.configure(bg=BG)
        dlg.grab_set()

        tk.Label(dlg, text="Paste or type your text below:",
                 font=("Helvetica Neue", 13), bg=BG, fg=TEXT
                 ).pack(padx=20, pady=(16, 4), anchor="w")

        ta = tk.Text(dlg, wrap="word", font=("Georgia", 13),
                     bg=SURFACE, fg=TEXT, relief="flat",
                     padx=12, pady=10, insertbackground=TEXT)
        ta.pack(fill="both", expand=True, padx=20, pady=4)

        def _ok():
            text = ta.get("1.0", "end").strip()
            if text:
                self._load_text(text, "Pasted Text")
            dlg.destroy()

        _btn(dlg, "  Read This  ", GREEN, SURFACE2, _ok,
             font=("Helvetica Neue", 12, "bold")).pack(pady=10)

    def _load_text(self, text, title=""):
        self.stop()
        self.progress_var.set(0)
        self.text_box.config(state="normal", fg=TEXT)
        self.text_box.delete("1.0", "end")
        self.text_box.insert("1.0", text)

        # Index every word
        self.words = []
        content = self.text_box.get("1.0", "end")
        for m in re.finditer(r'\S+', content):
            self.words.append((f"1.0 + {m.start()} chars",
                               f"1.0 + {m.end()} chars"))

        self.current_word = 0
        self.text_box.config(state="disabled")
        self.text_box.see("1.0")

        wc   = len(self.words)
        mins = wc / max(self.speed_var.get(), 1)
        self.file_label.config(text=f"  {title}")
        self.status_var.set(f"{wc:,} words  ·  ~{int(mins)}m {int((mins%1)*60)}s to read")

    def _show_placeholder(self):
        self.text_box.config(state="normal")
        self.text_box.delete("1.0", "end")
        self.text_box.insert("1.0",
            "Welcome to ReadAloud ✦\n\n"
            "Click  Open File  to load a document, or  Paste Text  to type directly.\n\n"
            "Supported formats:\n"
            "  • PDF (including scanned pages via OCR)\n"
            "  • Word documents (.docx)\n"
            "  • Plain text and Markdown\n"
            "  • Images (PNG, JPG, TIFF)\n\n"
            "Adjust speed and voice below, then press Play."
        )
        self.text_box.config(state="disabled", fg=MUTED)

    # ── Playback ───────────────────────────────────────────────────────────────

    def toggle_play(self):
        if not self.words:
            messagebox.showinfo("No text", "Please open a file or paste text first.")
            return
        if self.is_playing and not self.is_paused:
            self._pause()
        elif self.is_paused:
            self._resume()
        else:
            self._play()

    def _play(self):
        if self.current_word >= len(self.words):
            self.current_word = 0
        self.is_playing  = True
        self.is_paused   = False
        self._stop_event.clear()
        self.play_btn.config(text="⏸  Pause", bg=ORANGE)
        self.stop_btn.config(state="normal")
        self.text_box.config(fg=TEXT)
        threading.Thread(target=self._speak_worker, daemon=True).start()

    def _pause(self):
        self.is_paused = True
        self._stop_event.set()
        if self._proc:
            try:
                self._proc.terminate()
            except Exception:
                pass
        self.play_btn.config(text="▶  Resume", bg=GREEN)
        self.status_var.set(f"Paused at word {self.current_word + 1:,} of {len(self.words):,}")

    def _resume(self):
        self.is_paused = False
        self._stop_event.clear()
        self.play_btn.config(text="⏸  Pause", bg=ORANGE)
        threading.Thread(target=self._speak_worker, daemon=True).start()

    def stop(self):
        self._stop_event.set()
        if self._proc:
            try:
                self._proc.terminate()
            except Exception:
                pass
        self.is_playing   = False
        self.is_paused    = False
        self.current_word = 0
        self.play_btn.config(text="▶  Play", bg=GREEN)
        self.stop_btn.config(state="disabled")
        self.progress_var.set(0)
        self._clear_highlight()
        if self.words:
            self.status_var.set(f"Stopped  ·  {len(self.words):,} words")

    def _speak_worker(self):
        """
        Background thread:
        1. Calls macOS 'say' to speak text from current word
        2. Simultaneously advances word highlight based on timing
        """
        start_idx = self.current_word
        words_slice = self.words[start_idx:]

        if not words_slice:
            return

        # Build the speech text
        word_strings = [self.text_box.get(s, e) for s, e in words_slice]
        speech_text  = " ".join(word_strings)

        # Write to temp file (avoids shell quoting issues)
        tmp = tempfile.NamedTemporaryFile(mode="w", suffix=".txt",
                                          delete=False, encoding="utf-8")
        tmp.write(speech_text)
        tmp.close()

        # Build 'say' command
        rate  = self.speed_var.get()
        voice = self.voice_var.get()
        cmd   = ["say", "-r", str(rate), "-f", tmp.name]
        if voice and voice != "Default":
            cmd += ["-v", voice]

        try:
            self._proc = subprocess.Popen(cmd)

            # Advance word highlighting in parallel using timing estimates
            # Average seconds per word at this rate, scaled by word length
            avg_spw = 60.0 / rate   # seconds per word at given wpm

            for i, word in enumerate(word_strings):
                if self._stop_event.is_set():
                    break

                abs_idx = start_idx + i
                self.current_word = abs_idx
                pct = (abs_idx / len(self.words)) * 100
                self.root.after(0, self._highlight_word, abs_idx, pct)

                # Estimate how long this word takes:
                # longer words take more time; punctuation is brief
                syllables  = max(1, len(re.findall(r'[aeiouAEIOU]', word)))
                word_time  = avg_spw * (0.4 + syllables * 0.15)
                word_time  = max(0.05, min(word_time, avg_spw * 2.5))
                time.sleep(word_time)

            # Wait for 'say' to finish naturally
            self._proc.wait()

        except Exception as e:
            if not self._stop_event.is_set():
                self.root.after(0, lambda err=e:
                    self.status_var.set(f"Speech error: {err}"))
        finally:
            try:
                os.unlink(tmp.name)
            except Exception:
                pass
            self._proc = None

        if not self._stop_event.is_set():
            self.root.after(0, self._on_finished)

    def _highlight_word(self, idx, pct=None):
        self._clear_highlight()
        if 0 < idx:
            s0, _   = self.words[0]
            _, eprev = self.words[idx - 1]
            self.text_box.tag_add("spoken", s0, eprev)
        if idx < len(self.words):
            s, e = self.words[idx]
            self.text_box.tag_add("highlight", s, e)
            self.text_box.see(s)
        if pct is not None:
            self.progress_var.set(pct)
        remaining  = len(self.words) - idx
        mins_left  = remaining / max(self.speed_var.get(), 1)
        self.status_var.set(
            f"Word {idx+1:,} of {len(self.words):,}  ·  "
            f"~{int(mins_left)}m {int((mins_left%1)*60)}s left"
        )

    def _clear_highlight(self):
        self.text_box.tag_remove("highlight", "1.0", "end")
        self.text_box.tag_remove("spoken",    "1.0", "end")

    def _on_finished(self):
        self.is_playing   = False
        self.is_paused    = False
        self.current_word = 0
        self._clear_highlight()
        self.play_btn.config(text="▶  Play", bg=GREEN)
        self.stop_btn.config(state="disabled")
        self.progress_var.set(100)
        self.status_var.set(f"✓ Finished  ·  {len(self.words):,} words read")


# ── Widget helpers ─────────────────────────────────────────────────────────────

def _btn(parent, text, bg, fg, cmd, state="normal",
         font=("Helvetica Neue", 12)):
    b = tk.Button(parent, text=text, command=cmd, state=state,
                  bg=bg, fg=fg, font=font,
                  relief="flat", cursor="hand2", padx=10, pady=5)
    normal, hover = bg, _lighten(bg)
    b.bind("<Enter>", lambda _: b.config(bg=hover))
    b.bind("<Leave>", lambda _: b.config(bg=normal))
    return b


def _lighten(h):
    h = h.lstrip("#")
    r, g, b = (min(255, int(h[i:i+2], 16) + 28) for i in (0, 2, 4))
    return f"#{r:02x}{g:02x}{b:02x}"


# ── Entry point ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    root = tk.Tk()

    s = ttk.Style(root)
    s.theme_use("clam")
    s.configure("Vertical.TScrollbar",
                background=SURFACE, troughcolor=BG,
                arrowcolor=SUBTEXT, bordercolor=BG)
    s.configure("R.Horizontal.TProgressbar",
                background=ACCENT, troughcolor=SURFACE2, thickness=5)
    s.configure("TCombobox",
                fieldbackground=SURFACE, background=SURFACE,
                foreground=TEXT, selectbackground=ACCENT,
                arrowcolor=SUBTEXT)
    s.map("TCombobox", fieldbackground=[("readonly", SURFACE)])

    app = ReadAloudApp(root)
    root.mainloop()
