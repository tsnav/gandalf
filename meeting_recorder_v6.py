import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import tkinter.font as tkfont
import threading
import subprocess
import time
import os
import re
import json
import uuid
from datetime import datetime
from pathlib import Path

import ctypes
_font_path = r"C:\Users\thale\AppData\Local\Microsoft\Windows\Fonts\KOMIKAX_.ttf"
ctypes.windll.gdi32.AddFontResourceW(_font_path)

OBS_DIR            = r"E:\Gandalf\Recordings\mkv"
WAV_DIR            = r"E:\Gandalf\Recordings\wav"
TRANSCRIPTIONS_DIR = r"E:\Gandalf\Transcriptions"
DIGEST_CONFIG      = r"E:\Gandalf\digest_config.json"

THEMES       = ["—", "Pricing", "Rebate", "SAP / Systems",
                "Commercial Operations", "Commercial", "Project",
                "Automation", "People Management", "Personal"]
ACTION_TYPES = ["To-Do", "Next Steps", "Follow-Up"]

# Gandalf Color Palette — inspired by the app icon
BG_MAIN      = "#0D1525"   # deep navy
BG_CARD      = "#111D30"   # card surface
BG_INPUT     = "#080F1C"   # input fields
ACCENT       = "#6B4DA8"   # wizard hat purple
ACCENT_DIM   = "#5A3E8F"   # purple hover
ICE_BLUE     = "#7AB8D4"   # sound wave / ice accent
CARD_BORDER  = "#253D5C"   # 1px card border
TEXT_PRI     = "#D4E2F4"   # cold white glow
TEXT_SEC     = "#3D566E"   # muted blue-grey
SUCCESS      = "#2DD4BF"   # teal
WARNING      = "#F0A855"   # warm amber
ERROR        = "#E05555"   # red
BORDER       = "#172236"   # separator line
BTN_SEC      = "#1A3354"   # secondary button fill
BTN_SEC_HV   = "#244065"   # secondary button hover
BTN_STOP     = "#C23B3B"
BTN_STOP_HV  = "#A02E2E"

class MeetingRecorder:
    def __init__(self, root):
        self.root = root
        self.root.title("Gandalf")
        self.root.geometry("820x740")
        self.root.resizable(True, True)
        self.root.configure(bg=BG_MAIN)

        self.recording = False
        self.start_time = None
        self.obs_process = None
        self.transcribing = False

        self._last_transcription_dir = TRANSCRIPTIONS_DIR
        self._last_summary_dir       = TRANSCRIPTIONS_DIR
        self._txt_folder             = TRANSCRIPTIONS_DIR

        # Diarization — always on
        self.hf_token_var = tk.StringVar(value="")

        # Screen OCR (shared-screen context) — opt-in per transcription
        self.read_screen_var = tk.BooleanVar(value=False)
        self._ocr_reader      = None   # easyocr.Reader, lazy-initialized

        # Digest state
        self._digest_path = None
        self._digest_data = {"processed_files": [], "items": []}
        self._item_vars   = {}          # item_id -> BooleanVar
        self._filter_var  = None        # set in _build_digest_tab
        self._project_var = None        # set in _build_digest_tab
        self._project_cb  = None        # project filter combobox
        self._resp_var    = None        # set in _build_digest_tab
        self._resp_cb     = None        # responsável filter combobox

        Path(OBS_DIR).mkdir(parents=True, exist_ok=True)
        Path(WAV_DIR).mkdir(parents=True, exist_ok=True)
        Path(TRANSCRIPTIONS_DIR).mkdir(parents=True, exist_ok=True)

        self._load_digest_config()
        self._build_ui()

    # ── Shared helpers ────────────────────────────────────────────

    def _card(self, parent, **kwargs):
        return tk.Frame(parent, bg=BG_CARD,
                        highlightthickness=1,
                        highlightbackground=CARD_BORDER,
                        **kwargs)

    def _label(self, parent, text, size=10, bold=False, color=TEXT_PRI, **kwargs):
        weight = "bold" if bold else "normal"
        return tk.Label(parent, text=text,
                        font=("Segoe UI", size, weight),
                        bg=parent["bg"], fg=color, **kwargs)

    def _notify(self, title, message):
        try:
            t = title.replace('"', "'")
            m = message.replace('"', "'")
            ps = (
                'Add-Type -AssemblyName System.Windows.Forms\n'
                '$n = New-Object System.Windows.Forms.NotifyIcon\n'
                '$n.Icon = [System.Drawing.SystemIcons]::Application\n'
                '$n.BalloonTipIcon = [System.Windows.Forms.ToolTipIcon]::Info\n'
                f'$n.BalloonTipTitle = "{t}"\n'
                f'$n.BalloonTipText  = "{m}"\n'
                '$n.Visible = $true\n'
                '$n.ShowBalloonTip(4000)\n'
                'Start-Sleep -Seconds 5\n'
                '$n.Dispose()'
            )
            subprocess.Popen(
                ['powershell', '-WindowStyle', 'Hidden',
                 '-NonInteractive', '-Command', ps],
                creationflags=subprocess.CREATE_NO_WINDOW
            )
        except Exception:
            pass

    # ── Build UI ──────────────────────────────────────────────────

    def _build_ui(self):
        self.root.option_add("*Button.takeFocus", 0)
        self.root.option_add("*Button.highlightThickness", 0)

        header = tk.Frame(self.root, bg=BG_MAIN)
        header.pack(fill=tk.X, padx=24, pady=(24, 0))

        tk.Label(header, text="Personal Assistant",
                 font=("Bahnschrift", 22, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(side=tk.LEFT)

        tk.Frame(self.root, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(12, 0))

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Dark.TNotebook", background=BG_MAIN, borderwidth=0)
        style.configure("Dark.TNotebook.Tab",
                        background=BG_CARD, foreground="#253D5C",
                        font=("Segoe UI", 10), padding=(20, 8), borderwidth=0)
        style.map("Dark.TNotebook.Tab",
                  background=[("selected", ACCENT),   ("!selected", BG_CARD)],
                  foreground=[("selected", "#E8D4FF"), ("!selected", "#253D5C")],
                  padding=[("selected", (20, 8)),      ("!selected", (20, 8))])
        style.configure("Modern.Horizontal.TProgressbar",
                        troughcolor=BG_CARD, background=ICE_BLUE, thickness=4)

        self.notebook = ttk.Notebook(self.root, style="Dark.TNotebook")
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=24, pady=16)

        self.tab_record     = tk.Frame(self.notebook, bg=BG_MAIN)
        self.tab_transcribe = tk.Frame(self.notebook, bg=BG_MAIN)
        self.tab_summarize  = tk.Frame(self.notebook, bg=BG_MAIN)
        self.tab_digest     = tk.Frame(self.notebook, bg=BG_MAIN)

        self.notebook.add(self.tab_record,     text="  ⏺  Record  ")
        self.notebook.add(self.tab_transcribe, text="  📝  Transcribe  ")
        self.notebook.add(self.tab_summarize,  text="  ✨  Summarize  ")
        self.notebook.add(self.tab_digest,     text="  📋  Digest  ")

        self._build_record_tab()
        self._build_transcribe_tab()
        self._build_summarize_tab()
        self._build_digest_tab()

    # ══════════════════════════════════════════════════════════════
    # TAB 1 — RECORD
    # ══════════════════════════════════════════════════════════════

    def _build_record_tab(self):
        p = self.tab_record

        status_card = self._card(p)
        status_card.pack(fill=tk.X, pady=(12, 0))

        left = tk.Frame(status_card, bg=BG_CARD, padx=16, pady=14)
        left.pack(fill=tk.BOTH, expand=True)

        status_row = tk.Frame(left, bg=BG_CARD)
        status_row.pack(anchor=tk.W)

        self.dot = tk.Label(status_row, text="●", font=("Segoe UI", 10),
                            bg=BG_CARD, fg=TEXT_SEC)
        self.dot.pack(side=tk.LEFT)

        self.status_label = tk.Label(status_row, text="  Idle",
                                     font=("Segoe UI", 10),
                                     bg=BG_CARD, fg=TEXT_SEC)
        self.status_label.pack(side=tk.LEFT)

        self.time_label = tk.Label(left, text="00:00:00",
                                   font=("Segoe UI", 36, "bold"),
                                   bg=BG_CARD, fg=TEXT_PRI)
        self.time_label.pack(anchor=tk.W, pady=(4, 0))
        self._label(left, "Recording duration", size=8, color=TEXT_SEC).pack(anchor=tk.W)

        btn_frame = tk.Frame(p, bg=BG_MAIN)
        btn_frame.pack(fill=tk.X, pady=16)

        self.start_btn = tk.Button(
            btn_frame, text="▶   Start Recording",
            font=("Segoe UI", 11, "bold"),
            bg=ACCENT, fg="white", activebackground=ACCENT_DIM,
            activeforeground="white", relief=tk.FLAT,
            cursor="hand2", padx=20, pady=10,
            command=self.start_recording)
        self.start_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.stop_btn = tk.Button(
            btn_frame, text="⏹   Stop",
            font=("Segoe UI", 11, "bold"),
            bg=BG_CARD, fg=TEXT_SEC,
            activeforeground="white", relief=tk.FLAT,
            cursor="hand2", padx=20, pady=10,
            state=tk.DISABLED,
            command=self.stop_recording)
        self.stop_btn.pack(side=tk.LEFT)

        self.rec_progress = ttk.Progressbar(p, mode="indeterminate",
                                            style="Modern.Horizontal.TProgressbar")
        self.rec_progress.pack(fill=tk.X, pady=(0, 12))

        log_card = self._card(p)
        log_card.pack(fill=tk.BOTH, expand=True)

        log_header = tk.Frame(log_card, bg=BG_CARD, padx=16, pady=10)
        log_header.pack(fill=tk.X)
        self._label(log_header, "ACTIVITY LOG", size=8, bold=True, color=TEXT_SEC).pack(side=tk.LEFT)

        tk.Frame(log_card, bg=BORDER, height=1).pack(fill=tk.X)

        scrollbar = tk.Scrollbar(log_card, bg=BG_CARD, troughcolor=BG_INPUT, relief=tk.FLAT)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.rec_log = tk.Text(log_card, font=("Consolas", 9),
                               bg=BG_INPUT, fg=TEXT_SEC,
                               relief=tk.FLAT, padx=16, pady=12,
                               state=tk.DISABLED, wrap=tk.WORD,
                               selectbackground=ACCENT,
                               yscrollcommand=scrollbar.set)
        self.rec_log.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.rec_log.yview)

        self.log_rec("Ready. Click Start Recording to begin.")

    # ══════════════════════════════════════════════════════════════
    # TAB 2 — TRANSCRIBE
    # ══════════════════════════════════════════════════════════════

    def _build_transcribe_tab(self):
        p = self.tab_transcribe

        top = tk.Frame(p, bg=BG_MAIN)
        top.pack(fill=tk.X, pady=(12, 0))

        self._label(top, "Select recordings to transcribe", size=10,
                    color=TEXT_SEC).pack(side=tk.LEFT)

        tk.Button(top, text="⟳  Refresh",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=self.refresh_file_list).pack(side=tk.RIGHT)

        cfg_card = self._card(p)
        cfg_card.pack(fill=tk.X, pady=(10, 0))
        cfg_inner = tk.Frame(cfg_card, bg=BG_CARD, padx=16, pady=12)
        cfg_inner.pack(fill=tk.X)

        self._label(cfg_inner, "WHISPER SETTINGS", size=8, bold=True,
                    color=TEXT_SEC).grid(row=0, column=0, columnspan=4, sticky=tk.W, pady=(0, 8))

        self._label(cfg_inner, "Model:", size=9, color=TEXT_SEC).grid(row=1, column=0, sticky=tk.W, padx=(0, 8))
        self.whisper_model = tk.StringVar(value="small")
        ttk.Combobox(cfg_inner, textvariable=self.whisper_model,
                     values=["tiny", "base", "small", "medium", "large-v3"],
                     state="readonly", width=10, font=("Segoe UI", 9)
                     ).grid(row=1, column=1, sticky=tk.W, padx=(0, 24))

        self._label(cfg_inner, "Language:", size=9, color=TEXT_SEC).grid(row=1, column=2, sticky=tk.W, padx=(0, 8))
        self.whisper_lang = tk.StringVar(value="pt")
        ttk.Combobox(cfg_inner, textvariable=self.whisper_lang,
                     values=["pt", "en", "es", "fr", "de", "auto"],
                     state="readonly", width=8, font=("Segoe UI", 9)
                     ).grid(row=1, column=3, sticky=tk.W)

        tk.Label(cfg_inner,
                 text="small ≈ 3× faster than audio  |  medium ≈ real-time  |  large-v3 = slow (CPU)",
                 font=("Segoe UI", 8), bg=BG_CARD, fg=TEXT_SEC
                 ).grid(row=2, column=0, columnspan=4, sticky=tk.W, pady=(6, 0))
        tk.Label(cfg_inner,
                 text="Speaker labels (Speaker 1, 2, …) are detected automatically.",
                 font=("Segoe UI", 8), bg=BG_CARD, fg=TEXT_SEC
                 ).grid(row=3, column=0, columnspan=4, sticky=tk.W, pady=(2, 0))

        ttk.Checkbutton(cfg_inner,
                        text="Read shared screen for context (OCR — needs the video)",
                        variable=self.read_screen_var,
                        style="TCheckbutton"
                        ).grid(row=4, column=0, columnspan=4, sticky=tk.W, pady=(8, 0))

        list_card = self._card(p)
        list_card.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        list_header = tk.Frame(list_card, bg=BG_CARD, padx=16, pady=10)
        list_header.pack(fill=tk.X)
        self._label(list_header, "WAV FILES", size=8, bold=True, color=TEXT_SEC).pack(side=tk.LEFT)
        tk.Label(list_header, text="📝 = transcribed",
                 font=("Segoe UI", 8), bg=BG_CARD, fg=TEXT_SEC).pack(side=tk.RIGHT)
        self.file_count_label = self._label(list_header, "", size=8, color=TEXT_SEC)
        self.file_count_label.pack(side=tk.RIGHT, padx=(0, 10))

        tk.Frame(list_card, bg=BORDER, height=1).pack(fill=tk.X)

        list_scroll = tk.Scrollbar(list_card, bg=BG_CARD, troughcolor=BG_INPUT, relief=tk.FLAT)
        list_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.file_listbox = tk.Listbox(
            list_card, font=("Consolas", 9),
            bg=BG_INPUT, fg=TEXT_PRI,
            selectbackground=ACCENT, selectforeground="white",
            relief=tk.FLAT, selectmode=tk.MULTIPLE,
            activestyle="none", yscrollcommand=list_scroll.set)
        self.file_listbox.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)
        list_scroll.config(command=self.file_listbox.yview)

        btn_frame = tk.Frame(p, bg=BG_MAIN)
        btn_frame.pack(fill=tk.X, pady=12)

        tk.Button(btn_frame, text="Select All",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=lambda: self.file_listbox.select_set(0, tk.END)
                  ).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(btn_frame, text="Deselect All",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=lambda: self.file_listbox.select_clear(0, tk.END)
                  ).pack(side=tk.LEFT)

        self.transcribe_btn = tk.Button(
            btn_frame, text="▶   Transcribe Selected",
            font=("Segoe UI", 11, "bold"),
            bg=ACCENT, fg="white", activebackground=ACCENT_DIM,
            activeforeground="white", relief=tk.FLAT,
            cursor="hand2", padx=20, pady=10,
            command=self.start_transcription)
        self.transcribe_btn.pack(side=tk.RIGHT)

        self.trans_progress = ttk.Progressbar(p, mode="indeterminate",
                                              style="Modern.Horizontal.TProgressbar")
        self.trans_progress.pack(fill=tk.X, pady=(0, 8))

        log_card2 = self._card(p)
        log_card2.pack(fill=tk.BOTH, expand=True)

        log_header2 = tk.Frame(log_card2, bg=BG_CARD, padx=16, pady=10)
        log_header2.pack(fill=tk.X)
        self._label(log_header2, "TRANSCRIPTION LOG", size=8, bold=True, color=TEXT_SEC).pack(side=tk.LEFT)

        tk.Frame(log_card2, bg=BORDER, height=1).pack(fill=tk.X)

        scrollbar2 = tk.Scrollbar(log_card2, bg=BG_CARD, troughcolor=BG_INPUT, relief=tk.FLAT)
        scrollbar2.pack(side=tk.RIGHT, fill=tk.Y)

        self.trans_log = tk.Text(log_card2, font=("Consolas", 9),
                                 bg=BG_INPUT, fg=TEXT_SEC,
                                 relief=tk.FLAT, padx=16, pady=12,
                                 state=tk.DISABLED, wrap=tk.WORD,
                                 selectbackground=ACCENT,
                                 yscrollcommand=scrollbar2.set)
        self.trans_log.pack(fill=tk.BOTH, expand=True)
        scrollbar2.config(command=self.trans_log.yview)

        self.refresh_file_list()

    # ══════════════════════════════════════════════════════════════
    # HELPERS
    # ══════════════════════════════════════════════════════════════

    def log_rec(self, message):
        self.rec_log.config(state=tk.NORMAL)
        ts = datetime.now().strftime("%H:%M:%S")
        self.rec_log.insert(tk.END, f"[{ts}]  {message}\n")
        self.rec_log.see(tk.END)
        self.rec_log.config(state=tk.DISABLED)
        self.root.update()

    def log_trans(self, message):
        self.trans_log.config(state=tk.NORMAL)
        ts = datetime.now().strftime("%H:%M:%S")
        self.trans_log.insert(tk.END, f"[{ts}]  {message}\n")
        self.trans_log.see(tk.END)
        self.trans_log.config(state=tk.DISABLED)
        self.root.update()

    def set_status(self, text, color=TEXT_SEC):
        self.status_label.config(text=f"  {text}", fg=color)
        self.dot.config(fg=color)

    def update_timer(self):
        while self.recording:
            elapsed = int(time.time() - self.start_time)
            h = elapsed // 3600
            m = (elapsed % 3600) // 60
            s = elapsed % 60
            self.time_label.config(text=f"{h:02d}:{m:02d}:{s:02d}")
            self.root.update()
            time.sleep(1)

    def refresh_file_list(self):
        self.file_listbox.delete(0, tk.END)
        try:
            files = sorted(
                [f for f in os.listdir(WAV_DIR) if f.endswith('.wav')],
                reverse=True)
            for f in files:
                size    = os.path.getsize(os.path.join(WAV_DIR, f)) / (1024 * 1024)
                stem    = os.path.splitext(f)[0]
                has_txt = (
                    os.path.exists(os.path.join(TRANSCRIPTIONS_DIR, stem + ".txt")) or
                    os.path.exists(os.path.join(self._last_transcription_dir, stem + ".txt")))
                icon = "📝 " if has_txt else "   "
                self.file_listbox.insert(tk.END, f"{icon}{f}  ({size:.1f} MB)")
            count = len(files)
            self.file_count_label.config(text=f"{count} file{'s' if count != 1 else ''}")
        except Exception as e:
            self.file_listbox.insert(tk.END, f"  Error: {e}")

    # ══════════════════════════════════════════════════════════════
    # RECORDING
    # ══════════════════════════════════════════════════════════════

    def _close_obs_gracefully(self):
        subprocess.run(['taskkill', '/IM', 'obs64.exe'], capture_output=True)

    def start_obs(self):
        try:
            obs_exe = r"C:\Program Files\obs-studio\bin\64bit\obs64.exe"
            obs_dir = r"C:\Program Files\obs-studio\bin\64bit"
            if not os.path.exists(obs_exe):
                self.log_rec("ERROR: OBS Studio not found!")
                return
            self.log_rec("Starting OBS and recording automatically...")
            self.obs_process = subprocess.Popen(
                [obs_exe, '--startrecording', '--minimize-to-tray'],
                cwd=obs_dir,
                stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            time.sleep(4)
            self.set_status("Recording", SUCCESS)
            self.log_rec("Recording started.")
        except Exception as e:
            self.log_rec(f"OBS error: {e}")

    def ask_meeting_name(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("New Recording")
        dialog.geometry("420x180")
        dialog.resizable(False, False)
        dialog.configure(bg=BG_MAIN)
        dialog.transient(self.root)
        dialog.grab_set()

        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - 210
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 90
        dialog.geometry(f"+{x}+{y}")

        tk.Label(dialog, text="Meeting Name",
                 font=("Segoe UI", 12, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(anchor=tk.W, padx=24, pady=(20, 4))
        tk.Label(dialog, text="Enter a name for this recording (optional)",
                 font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_SEC).pack(anchor=tk.W, padx=24)

        entry_frame = tk.Frame(dialog, bg=BG_CARD, pady=1)
        entry_frame.pack(fill=tk.X, padx=24, pady=10)

        entry = tk.Entry(entry_frame, font=("Segoe UI", 10),
                         bg=BG_INPUT, fg=TEXT_PRI,
                         insertbackground=TEXT_PRI, relief=tk.FLAT, bd=8)
        entry.pack(fill=tk.X)
        entry.focus_set()

        result = {"name": None}

        def confirm(event=None):
            result["name"] = entry.get().strip()
            dialog.destroy()

        def cancel():
            result["name"] = None
            dialog.destroy()

        btn_frame = tk.Frame(dialog, bg=BG_MAIN)
        btn_frame.pack(fill=tk.X, padx=24, pady=(0, 16))

        tk.Button(btn_frame, text="Cancel",
                  font=("Segoe UI", 9), bg=BG_CARD, fg=TEXT_SEC,
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=cancel).pack(side=tk.RIGHT, padx=(8, 0))

        tk.Button(btn_frame, text="Start Recording",
                  font=("Segoe UI", 9, "bold"), bg=ACCENT, fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=confirm).pack(side=tk.RIGHT)

        entry.bind("<Return>", confirm)
        entry.bind("<Escape>", lambda e: cancel())
        dialog.wait_window()
        return result["name"]

    def start_recording(self):
        meeting_name = self.ask_meeting_name()
        if meeting_name is None:
            return
        timestamp = datetime.now().strftime("%Y-%m-%d %H-%M-%S")
        self.meeting_base_name = f"{meeting_name} - {timestamp}" if meeting_name else timestamp
        self.recording = True
        self.start_time = time.time()
        self.set_status("Waiting for OBS...", WARNING)
        self.start_btn.config(state=tk.DISABLED, bg=BG_CARD, fg=TEXT_SEC)
        self.stop_btn.config(state=tk.NORMAL, bg=BTN_STOP, fg="white")
        threading.Thread(target=self.start_obs, daemon=True).start()
        threading.Thread(target=self.update_timer, daemon=True).start()

    def stop_recording(self):
        self.recording = False
        self.set_status("Saving...", WARNING)
        self.stop_btn.config(state=tk.DISABLED, bg=BG_CARD, fg=TEXT_SEC)
        self.rec_progress.start(12)
        threading.Thread(target=self.finalize_recording, daemon=True).start()

    def get_latest_mkv(self):
        try:
            files = [f for f in os.listdir(OBS_DIR) if f.endswith(('.mkv', '.mp4'))]
            if files:
                files.sort(key=lambda x: os.path.getmtime(os.path.join(OBS_DIR, x)), reverse=True)
                latest = os.path.join(OBS_DIR, files[0])
                if os.path.getmtime(latest) > self.start_time:
                    return latest
        except:
            pass
        return None

    def finalize_recording(self):
        try:
            self.log_rec("Closing OBS...")
            self._close_obs_gracefully()
            time.sleep(4)

            mkv_file = self.get_latest_mkv()
            if not mkv_file:
                self.log_rec("ERROR: No recording found.")
                return

            self.log_rec(f"File: {os.path.basename(mkv_file)}")
            base_name = getattr(self, 'meeting_base_name',
                                os.path.splitext(os.path.basename(mkv_file))[0])

            self.log_rec("Converting audio...")
            final_wav = os.path.join(WAV_DIR, f"{base_name}.wav")
            ffmpeg_result = subprocess.run([
                'ffmpeg', '-y', '-i', mkv_file,
                '-filter_complex', '[0:a:0][0:a:1]amix=inputs=2:duration=longest:normalize=0[aout]',
                '-map', '[aout]', '-ac', '2', final_wav
            ], capture_output=True, text=True, timeout=600)

            wav_ok = (ffmpeg_result.returncode == 0
                      and os.path.exists(final_wav)
                      and os.path.getsize(final_wav) > 1024)

            if not wav_ok:
                self.log_rec("ERROR: Audio conversion failed! MKV file preserved.")
                self.log_rec(f"ffmpeg: {ffmpeg_result.stderr[-300:]}")
                self.set_status("Conversion Error", ERROR)
                return

            # Keep the video so the shared screen can be read (OCR) at transcription time.
            try:
                kept_mkv = os.path.join(OBS_DIR, f"{base_name}.mkv")
                if os.path.abspath(kept_mkv) != os.path.abspath(mkv_file):
                    os.replace(mkv_file, kept_mkv)
                self.log_rec(f"Video preserved: {os.path.basename(kept_mkv)}")
            except Exception as e:
                self.log_rec(f"Warning: could not preserve video: {e}")

            wav_size = os.path.getsize(final_wav) / (1024 * 1024)
            self.log_rec(f"Saved: {os.path.basename(final_wav)} ({wav_size:.1f} MB)")
            self.log_rec("Recording complete. Go to Transcribe tab when ready.")
            self.set_status("Done", SUCCESS)
            self.refresh_file_list()

        except Exception as e:
            self.log_rec(f"Error: {e}")
            self.set_status("Error", ERROR)
        finally:
            self.rec_progress.stop()
            self.start_btn.config(state=tk.NORMAL, bg=ACCENT, fg="white")
            self.time_label.config(text="00:00:00")

    # ══════════════════════════════════════════════════════════════
    # TRANSCRIPTION
    # ══════════════════════════════════════════════════════════════

    def start_transcription(self):
        selections = self.file_listbox.curselection()
        if not selections:
            self.log_trans("No files selected. Please select at least one WAV file.")
            return

        out_dir = TRANSCRIPTIONS_DIR
        files = []
        for i in selections:
            entry    = self.file_listbox.get(i).strip()
            filename = entry.split('  (')[0].strip()
            if filename.startswith("📝 ") or filename.startswith("   "):
                filename = filename[3:]
            files.append(os.path.join(WAV_DIR, filename))

        self.transcribe_btn.config(state=tk.DISABLED, bg=BG_CARD, fg=TEXT_SEC)
        self.trans_progress.start(12)
        threading.Thread(target=self.batch_transcribe,
                         args=(files, out_dir), daemon=True).start()

    def batch_transcribe(self, files, out_dir):
        done = 0
        try:
            self.log_trans(f"Starting transcription of {len(files)} file(s)...")
            self.log_trans(f"Output folder: {out_dir}")
            for i, wav_file in enumerate(files, 1):
                self.log_trans(f"[{i}/{len(files)}] {os.path.basename(wav_file)}")
                segments = self.whisperx_transcribe(wav_file, out_dir)
                if segments:
                    has_speakers = any(s.get('speaker') for s in segments)
                    if has_speakers:
                        speakers = sorted({s.get('speaker', '') for s in segments if s.get('speaker')})
                        mapping  = {spk: f"Speaker {n+1}" for n, spk in enumerate(speakers)}
                        segments = self._apply_speaker_mapping(segments, mapping)
                    stem     = os.path.splitext(os.path.basename(wav_file))[0]
                    txt_file = os.path.join(out_dir, stem + ".txt")
                    self.save_txt(segments, txt_file)
                    self.log_trans(f"  ✓ Saved: {os.path.basename(txt_file)}")
                    if self.read_screen_var.get():
                        self._append_screen_context(stem, txt_file)
                    done += 1
                else:
                    self.log_trans(f"  ✗ No speech detected.")
            self.log_trans("All done!")
            self.refresh_file_list()
            self._txt_folder = out_dir
            self.refresh_txt_list()
            self._notify("Transcription Complete ✓",
                         f"{done}/{len(files)} file(s) transcribed → {out_dir}")
        except Exception as e:
            self.log_trans(f"Error: {e}")
        finally:
            self.trans_progress.stop()
            self.transcribe_btn.config(state=tk.NORMAL, bg=ACCENT, fg="white")

    def whisperx_transcribe(self, wav_file, out_dir):
        """Transcribe with WhisperX + pyannote speaker diarization."""
        token = self.hf_token_var.get().strip()
        if not token:
            self.log_trans("  ERROR: HuggingFace token not found in digest_config.json (key 'hf_token').")
            return []
        try:
            base = os.path.splitext(os.path.basename(wav_file))[0]
            cmd = [
                'whisperx', wav_file,
                '--model',      self.whisper_model.get(),
                '--language',   self.whisper_lang.get(),
                '--output_format', 'json',
                '--output_dir', out_dir,
                '--diarize',
                '--hf_token',   token,
            ]
            self.log_trans(f"  WhisperX | Model: {self.whisper_model.get()} | Lang: {self.whisper_lang.get()}")
            self.log_trans("  Running diarization (this may take a while on first run — models download)...")
            env = os.environ.copy()
            env.pop('ANTHROPIC_API_KEY', None)
            result = subprocess.run(cmd, capture_output=True, text=True,
                                    timeout=7200, env=env)
            if result.returncode != 0:
                self.log_trans(f"  WhisperX stderr: {result.stderr[-500:]}")
                return []
            json_file = os.path.join(out_dir, f"{base}.json")
            if os.path.exists(json_file):
                with open(json_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                os.remove(json_file)
                segments = data.get('segments', [])
                n_speakers = len(set(s.get('speaker', '') for s in segments if s.get('speaker')))
                self.log_trans(f"  ✓ Diarization done — {n_speakers} speaker(s) detected.")
                return segments
        except subprocess.TimeoutExpired:
            self.log_trans("  ERROR: WhisperX timed out.")
        except FileNotFoundError:
            self.log_trans("  ERROR: 'whisperx' not found. Run: pip install whisperx")
        except Exception as e:
            self.log_trans(f"  WhisperX error: {e}")
        return []

    def _apply_speaker_mapping(self, segments, mapping):
        """Relabel raw SPEAKER_XX tags (segment + word level) using the given mapping."""
        for seg in segments:
            spk = seg.get('speaker', '')
            if spk:
                seg['speaker'] = mapping.get(spk, spk)
            for word in seg.get('words', []):
                wsp = word.get('speaker', '')
                if wsp:
                    word['speaker'] = mapping.get(wsp, wsp)
        return segments

    # ── Shared-screen OCR ─────────────────────────────────────────

    def _find_video_for(self, stem):
        """Locate the recorded video that matches a transcript stem (same base name)."""
        for ext in ('.mkv', '.mp4'):
            candidate = os.path.join(OBS_DIR, stem + ext)
            if os.path.exists(candidate):
                return candidate
        return None

    def _extract_keyframes(self, video_path, out_dir, scene_threshold=0.3, max_frames=60):
        """Extract distinct frames (scene changes) with their timestamps via ffmpeg.

        Returns a list of (seconds, frame_path) ordered by time.
        """
        log_path = os.path.join(out_dir, "_showinfo.log")
        pattern  = os.path.join(out_dir, "frame_%04d.jpg")
        # eq(n,0) always grabs the opening screen; gt(scene,...) catches every change after it
        cmd = [
            'ffmpeg', '-y', '-i', video_path,
            '-vf', f"select='eq(n\\,0)+gt(scene\\,{scene_threshold})',showinfo",
            '-vsync', 'vfr', '-q:v', '3', pattern
        ]
        with open(log_path, 'w', encoding='utf-8', errors='ignore') as logf:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=logf,
                           text=True, timeout=1800)

        # showinfo prints one "pts_time:NN.NN" per emitted frame, in order
        times = []
        try:
            with open(log_path, 'r', encoding='utf-8', errors='ignore') as logf:
                for line in logf:
                    m = re.search(r'pts_time:([0-9.]+)', line)
                    if m:
                        times.append(float(m.group(1)))
        except Exception:
            pass
        try:
            os.remove(log_path)
        except Exception:
            pass

        frames = sorted(f for f in os.listdir(out_dir)
                        if f.startswith("frame_") and f.endswith(".jpg"))
        paired = []
        for idx, fname in enumerate(frames):
            secs = times[idx] if idx < len(times) else 0
            paired.append((secs, os.path.join(out_dir, fname)))

        # Bound the cost: if too many scenes, keep an evenly-spaced subset
        if len(paired) > max_frames:
            step   = len(paired) / max_frames
            paired = [paired[int(i * step)] for i in range(max_frames)]
        return paired

    def _get_ocr_reader(self):
        """Lazily build the easyocr reader (slow first call — loads models)."""
        if self._ocr_reader is None:
            import easyocr
            lang = self.whisper_lang.get()
            langs = ['en'] if lang in ('en', 'auto') else [lang, 'en']
            self._ocr_reader = easyocr.Reader(langs, gpu=False, verbose=False)
        return self._ocr_reader

    def _append_screen_context(self, stem, txt_file):
        """Read the shared screen from the matching video (OCR) and append it to the transcript."""
        video = self._find_video_for(stem)
        if not video:
            self.log_trans("  ⚠ Screen OCR skipped — no matching video found.")
            return

        import tempfile, shutil
        self.log_trans("  Reading shared screen (OCR)…")
        tmp_dir = tempfile.mkdtemp(prefix="gandalf_ocr_")
        try:
            frames = self._extract_keyframes(video, tmp_dir)
            if not frames:
                self.log_trans("  ⚠ No distinct screens detected in the video.")
                return

            reader = self._get_ocr_reader()
            entries  = []
            prev_text = ""
            for secs, frame_path in frames:
                try:
                    lines = reader.readtext(frame_path, detail=0, paragraph=True)
                except Exception:
                    lines = []
                text = " ".join(l.strip() for l in lines if l.strip())
                text = re.sub(r'\s+', ' ', text).strip()
                # Skip empty or near-duplicate screens
                if len(text) < 10 or text == prev_text:
                    continue
                entries.append(f"[{self.format_timestamp(secs)}] {text}")
                prev_text = text

            if not entries:
                self.log_trans("  ⚠ Screen OCR found no readable text.")
                return

            with open(txt_file, 'a', encoding='utf-8') as f:
                f.write("\n\n")
                f.write("=" * 50 + "\n")
                f.write("SHARED SCREEN CONTEXT (OCR — auto-extracted)\n")
                f.write("=" * 50 + "\n\n")
                f.write("\n\n".join(entries) + "\n")
            self.log_trans(f"  ✓ Screen context added ({len(entries)} screen(s)).")
        except Exception as e:
            self.log_trans(f"  Screen OCR error: {e}")
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    def format_timestamp(self, seconds):
        h = int(seconds // 3600)
        m = int((seconds % 3600) // 60)
        s = int(seconds % 60)
        return f"{h:02d}:{m:02d}:{s:02d}"

    def save_txt(self, segments, output_file):
        PAUSE_THRESHOLD = 0.3
        has_speakers = any(s.get('speaker') for s in segments)

        # Flatten words, carrying segment-level speaker down to word level
        all_words = []
        for seg in segments:
            seg_speaker = seg.get('speaker', '')
            for word in seg.get('words', []):
                w = word.get('word', '').strip()
                if w:
                    all_words.append({
                        'word':    w,
                        'start':   word.get('start', seg.get('start', 0)),
                        'end':     word.get('end',   seg.get('end',   0)),
                        'speaker': word.get('speaker', seg_speaker),
                    })

        if not all_words:
            with open(output_file, 'w', encoding='utf-8') as f:
                for seg in segments:
                    text = seg.get('text', '').strip()
                    if text:
                        ts     = self.format_timestamp(seg.get('start', 0))
                        prefix = f"[{ts}] "
                        if has_speakers and seg.get('speaker'):
                            prefix += f"{seg['speaker']}: "
                        f.write(prefix + text + '\n\n')
            return

        with open(output_file, 'w', encoding='utf-8') as f:
            current_para    = []
            para_start      = all_words[0]['start']
            para_speaker    = all_words[0]['speaker']
            last_end        = None

            for word in all_words:
                speaker_changed = has_speakers and word['speaker'] and word['speaker'] != para_speaker
                pause_break     = last_end is not None and (word['start'] - last_end) > PAUSE_THRESHOLD

                if (pause_break or speaker_changed) and current_para:
                    ts     = self.format_timestamp(para_start)
                    prefix = f"[{ts}] "
                    if has_speakers and para_speaker:
                        prefix += f"{para_speaker}: "
                    f.write(prefix + ' '.join(current_para) + '\n\n')
                    current_para = []
                    para_start   = word['start']
                    para_speaker = word['speaker']

                current_para.append(word['word'])
                last_end = word['end']

            if current_para:
                ts     = self.format_timestamp(para_start)
                prefix = f"[{ts}] "
                if has_speakers and para_speaker:
                    prefix += f"{para_speaker}: "
                f.write(prefix + ' '.join(current_para) + '\n')

    # ══════════════════════════════════════════════════════════════
    # TAB 3 — SUMMARIZE
    # ══════════════════════════════════════════════════════════════

    def _build_summarize_tab(self):
        p = self.tab_summarize

        top = tk.Frame(p, bg=BG_MAIN)
        top.pack(fill=tk.X, pady=(12, 0))

        self._label(top, "Select a transcript to summarize", size=10,
                    color=TEXT_SEC).pack(side=tk.LEFT)

        tk.Button(top, text="⟳  Refresh",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=self.refresh_txt_list).pack(side=tk.RIGHT)

        tk.Button(top, text="📂  Browse Folder",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=self._browse_txt_folder).pack(side=tk.RIGHT, padx=(0, 6))

        list_card = self._card(p)
        list_card.pack(fill=tk.BOTH, expand=False, pady=(10, 0))
        list_card.configure(height=180)

        list_header = tk.Frame(list_card, bg=BG_CARD, padx=16, pady=10)
        list_header.pack(fill=tk.X)
        self._label(list_header, "TXT FILES", size=8, bold=True, color=TEXT_SEC).pack(side=tk.LEFT)
        tk.Label(list_header, text="✨ = summarized",
                 font=("Segoe UI", 8), bg=BG_CARD, fg=TEXT_SEC).pack(side=tk.RIGHT)
        self.txt_count_label = self._label(list_header, "", size=8, color=TEXT_SEC)
        self.txt_count_label.pack(side=tk.RIGHT, padx=(0, 10))

        tk.Frame(list_card, bg=BORDER, height=1).pack(fill=tk.X)

        list_scroll = tk.Scrollbar(list_card, bg=BG_CARD, troughcolor=BG_INPUT, relief=tk.FLAT)
        list_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.txt_listbox = tk.Listbox(
            list_card, font=("Consolas", 9),
            bg=BG_INPUT, fg=TEXT_PRI,
            selectbackground=ACCENT, selectforeground="white",
            relief=tk.FLAT, selectmode=tk.SINGLE,
            activestyle="none", height=6,
            yscrollcommand=list_scroll.set)
        self.txt_listbox.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)
        list_scroll.config(command=self.txt_listbox.yview)

        btn_frame = tk.Frame(p, bg=BG_MAIN)
        btn_frame.pack(fill=tk.X, pady=12)

        self.summarize_btn = tk.Button(
            btn_frame, text="✨   Summarize Selected",
            font=("Segoe UI", 11, "bold"),
            bg=ACCENT, fg="white", activebackground=ACCENT_DIM,
            activeforeground="white", relief=tk.FLAT,
            cursor="hand2", padx=20, pady=10,
            command=self.open_summarize_options)
        self.summarize_btn.pack(side=tk.LEFT)

        self.sum_save_btn = tk.Button(
            btn_frame, text="💾  Save as DOCX",
            font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
            activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
            relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
            state=tk.DISABLED,
            command=self.save_summary)
        self.sum_save_btn.pack(side=tk.RIGHT)

        self.sum_progress = ttk.Progressbar(p, mode="indeterminate",
                                            style="Modern.Horizontal.TProgressbar")
        self.sum_progress.pack(fill=tk.X, pady=(0, 8))

        result_card = self._card(p)
        result_card.pack(fill=tk.BOTH, expand=True)

        result_header = tk.Frame(result_card, bg=BG_CARD, padx=16, pady=10)
        result_header.pack(fill=tk.X)
        self._label(result_header, "SUMMARY RESULT", size=8, bold=True, color=TEXT_SEC).pack(side=tk.LEFT)

        tk.Frame(result_card, bg=BORDER, height=1).pack(fill=tk.X)

        scrollbar3 = tk.Scrollbar(result_card, bg=BG_CARD, troughcolor=BG_INPUT, relief=tk.FLAT)
        scrollbar3.pack(side=tk.RIGHT, fill=tk.Y)

        self.sum_result = tk.Text(result_card, font=("Segoe UI", 9),
                                  bg=BG_INPUT, fg=TEXT_PRI,
                                  relief=tk.FLAT, padx=16, pady=12,
                                  state=tk.DISABLED, wrap=tk.WORD,
                                  selectbackground=ACCENT,
                                  yscrollcommand=scrollbar3.set)
        self.sum_result.pack(fill=tk.BOTH, expand=True)
        scrollbar3.config(command=self.sum_result.yview)

        self.refresh_txt_list()

    def refresh_txt_list(self):
        self.txt_listbox.delete(0, tk.END)
        try:
            files = sorted(
                [f for f in os.listdir(self._txt_folder) if f.endswith('.txt')],
                reverse=True)
            for f in files:
                size     = os.path.getsize(os.path.join(self._txt_folder, f)) / 1024
                stem     = os.path.splitext(f)[0]
                has_docx = os.path.exists(
                    os.path.join(self._last_summary_dir, f"Summary_{stem}.docx"))
                icon = "✨ " if has_docx else "   "
                self.txt_listbox.insert(tk.END, f"{icon}{f}  ({size:.0f} KB)")
            count = len(files)
            self.txt_count_label.config(text=f"{count} file{'s' if count != 1 else ''}")
        except Exception as e:
            self.txt_listbox.insert(tk.END, f"  Error: {e}")

    def open_summarize_options(self):
        selection = self.txt_listbox.curselection()
        if not selection:
            self.sum_result.config(state=tk.NORMAL)
            self.sum_result.delete("1.0", tk.END)
            self.sum_result.insert(tk.END, "No file selected. Please select a TXT file.")
            self.sum_result.config(state=tk.DISABLED)
            return

        entry    = self.txt_listbox.get(selection[0]).strip()
        filename = entry.split('  (')[0].strip()
        if filename.startswith("✨ ") or filename.startswith("   "):
            filename = filename[3:]
        self._selected_txt = os.path.join(self._txt_folder, filename)

        dlg = tk.Toplevel(self.root)
        dlg.title("Summarize Options")
        dlg.geometry("500x700")
        dlg.resizable(False, False)
        dlg.configure(bg=BG_MAIN)
        dlg.transient(self.root)
        dlg.grab_set()

        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - 250
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 290
        dlg.geometry(f"+{x}+{y}")

        tk.Label(dlg, text="Summarize Options",
                 font=("Segoe UI", 12, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(anchor=tk.W, padx=24, pady=(20, 4))
        tk.Label(dlg, text="Fill in context (optional) and select what to generate",
                 font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_SEC).pack(anchor=tk.W, padx=24)

        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(10, 0))

        scroll_frame_outer = tk.Frame(dlg, bg=BG_MAIN)
        scroll_frame_outer.pack(fill=tk.BOTH, expand=True, padx=24, pady=8)

        canvas = tk.Canvas(scroll_frame_outer, bg=BG_MAIN, highlightthickness=0)
        vsb    = tk.Scrollbar(scroll_frame_outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        inner         = tk.Frame(canvas, bg=BG_MAIN)
        canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")

        def on_inner_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
        def on_canvas_configure(event):
            canvas.itemconfig(canvas_window, width=event.width)
        inner.bind("<Configure>", on_inner_configure)
        canvas.bind("<Configure>", on_canvas_configure)

        tk.Label(inner, text="MEETING CONTEXT",
                 font=("Segoe UI", 8, "bold"), bg=BG_MAIN, fg=TEXT_SEC
                 ).pack(anchor=tk.W, pady=(6, 2))
        tk.Frame(inner, bg=BORDER, height=1).pack(fill=tk.X, pady=(0, 6))

        ctx_card = tk.Frame(inner, bg=BG_CARD, padx=12, pady=10)
        ctx_card.pack(fill=tk.X, pady=(0, 4))
        ctx_card.columnconfigure(0, weight=1)

        tk.Label(ctx_card, text="Theme",
                 font=("Segoe UI", 8, "bold"), bg=BG_CARD, fg=TEXT_PRI
                 ).grid(row=0, column=0, sticky=tk.W, pady=(0, 2))
        topic_var = tk.StringVar(value="—")
        ttk.Combobox(ctx_card, textvariable=topic_var,
                     values=THEMES, state="readonly",
                     font=("Segoe UI", 9), width=22
                     ).grid(row=1, column=0, sticky=tk.W, pady=(0, 8))

        tk.Label(ctx_card, text="Meeting Type",
                 font=("Segoe UI", 8, "bold"), bg=BG_CARD, fg=TEXT_PRI
                 ).grid(row=2, column=0, sticky=tk.W, pady=(0, 2))
        type_var = tk.StringVar(value="—")
        ttk.Combobox(ctx_card, textvariable=type_var,
                     values=["—", "Status", "Decision", "Planning", "Problem",
                             "Training", "Alignment", "One-on-One", "Other"],
                     state="readonly", font=("Segoe UI", 9), width=22
                     ).grid(row=3, column=0, sticky=tk.W, pady=(0, 8))

        tk.Label(ctx_card, text="Participants  (one per line: Name – Role)",
                 font=("Segoe UI", 8, "bold"), bg=BG_CARD, fg=TEXT_PRI
                 ).grid(row=4, column=0, sticky=tk.W, pady=(0, 2))
        part_text = tk.Text(ctx_card, font=("Segoe UI", 9),
                            bg=BG_INPUT, fg=TEXT_PRI, insertbackground=TEXT_PRI,
                            relief=tk.FLAT, bd=6, height=3, wrap=tk.WORD)
        part_text.grid(row=5, column=0, sticky=tk.EW)

        GROUPS = [
            ("MEETING DOCUMENTATION", [
                ("ata",      "Meeting Minutes",   "Formal record of topics discussed in chronological order"),
                ("resumo",   "Executive Summary", "Short paragraph with meeting context and objective"),
                ("decisoes", "Decisions Made",    "List of final agreed decisions"),
            ]),
            ("ACTIONS & FOLLOW-UP", [
                ("todo",     "To-Do List",  "Tasks with owner and deadline (when mentioned)"),
                ("followup", "Follow-Up",   "Points that need a future response or confirmation"),
                ("proximos", "Next Steps",  "Sequence of actions to advance the project"),
            ]),
            ("ANALYSIS", [
                ("topicos",      "Key Topics",             "List of main subjects covered"),
                ("aberto",       "Open Issues",            "Issues raised that were not resolved"),
                ("participantes","Mentioned Participants", "Names and context of people mentioned"),
            ]),
            ("COMMUNICATION", [
                ("email", "Follow-Up Email", "Draft email to send to participants after the meeting"),
            ]),
        ]

        checkvars = {}
        for group_title, items in GROUPS:
            grp = tk.Frame(inner, bg=BG_MAIN)
            grp.pack(fill=tk.X, pady=(10, 2))
            tk.Label(grp, text=group_title, font=("Segoe UI", 8, "bold"),
                     bg=BG_MAIN, fg=TEXT_SEC).pack(anchor=tk.W)
            tk.Frame(inner, bg=BORDER, height=1).pack(fill=tk.X, pady=(2, 4))

            for key, label, desc in items:
                var = tk.BooleanVar(value=False)
                checkvars[key] = var
                row = tk.Frame(inner, bg=BG_CARD, padx=12, pady=8)
                row.pack(fill=tk.X, pady=2)
                cb = tk.Checkbutton(row, variable=var, bg=BG_CARD,
                                    activebackground=BG_CARD,
                                    selectcolor=ACCENT, relief=tk.FLAT, cursor="hand2")
                cb.pack(side=tk.LEFT)
                text_col = tk.Frame(row, bg=BG_CARD)
                text_col.pack(side=tk.LEFT, padx=(4, 0))
                tk.Label(text_col, text=label, font=("Segoe UI", 9, "bold"),
                         bg=BG_CARD, fg=TEXT_PRI, anchor=tk.W).pack(anchor=tk.W)
                tk.Label(text_col, text=desc, font=("Segoe UI", 8),
                         bg=BG_CARD, fg=TEXT_SEC, anchor=tk.W).pack(anchor=tk.W)
                row.bind("<Button-1>", lambda e, v=var: v.set(not v.get()))

        tk.Frame(inner, bg=BORDER, height=1).pack(fill=tk.X, pady=(12, 4))
        opts_row = tk.Frame(inner, bg=BG_MAIN)
        opts_row.pack(fill=tk.X, pady=4)

        lang_col = tk.Frame(opts_row, bg=BG_MAIN)
        lang_col.pack(side=tk.LEFT, expand=True, anchor=tk.NW)
        tk.Label(lang_col, text="OUTPUT LANGUAGE", font=("Segoe UI", 8, "bold"),
                 bg=BG_MAIN, fg=TEXT_SEC).pack(anchor=tk.W)
        lang_var = tk.StringVar(value="pt")
        for val, lbl in [("pt", "Portuguese"), ("en", "English")]:
            tk.Radiobutton(lang_col, text=lbl, variable=lang_var, value=val,
                           font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_PRI,
                           selectcolor=BG_MAIN, activebackground=BG_MAIN,
                           cursor="hand2").pack(anchor=tk.W)

        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(4, 0))

        btn_row = tk.Frame(dlg, bg=BG_MAIN)
        btn_row.pack(fill=tk.X, padx=24, pady=12)

        def on_cancel():
            dlg.destroy()

        def on_generate():
            selected = {k for k, v in checkvars.items() if v.get()}
            if not selected:
                tk.Label(dlg, text="Select at least one option.",
                         font=("Segoe UI", 9), bg=BG_MAIN, fg=ERROR).pack()
                return
            context = {
                "topic":        topic_var.get() if topic_var.get() != "—" else "",
                "meeting_type": type_var.get()  if type_var.get()  != "—" else "",
                "participants": part_text.get("1.0", tk.END).strip(),
            }
            dlg.destroy()
            threading.Thread(
                target=self.run_summarize,
                args=(selected, lang_var.get(), "conciso", context),
                daemon=True).start()

        tk.Button(btn_row, text="Cancel",
                  font=("Segoe UI", 9), bg=BG_CARD, fg=TEXT_SEC,
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=on_cancel).pack(side=tk.RIGHT, padx=(8, 0))

        tk.Button(btn_row, text="▶   Generate",
                  font=("Segoe UI", 9, "bold"), bg=ACCENT, fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=on_generate).pack(side=tk.RIGHT)

    def _build_prompt(self, transcript, selected, lang, detail, context=None):
        LABELS = {
            "ata":           "Meeting Minutes",
            "resumo":        "Executive Summary",
            "decisoes":      "Decisions Made",
            "todo":          "To-Do List",
            "followup":      "Follow-Up",
            "proximos":      "Next Steps",
            "topicos":       "Key Topics",
            "aberto":        "Open Issues",
            "participantes": "Mentioned Participants",
            "email":         "Follow-Up Email",
        }
        INSTRUCTIONS = {
            "ata":           "Write formal meeting minutes with topics discussed in chronological order.",
            "resumo":        "Write an executive summary in 1-2 paragraphs covering the meeting context and objective.",
            "decisoes":      "List only the final decisions agreed upon during the meeting.",
            "todo":          "List identified tasks with owner and deadline when mentioned.",
            "followup":      "List points that require a future response, confirmation, or return.",
            "proximos":      "List the sequence of next actions to advance the project.",
            "topicos":       "List the main subjects covered (useful for future search).",
            "aberto":        "List questions and doubts raised that were not resolved.",
            "participantes": "List participants or names mentioned with context for each.",
            "email":         "Write a draft follow-up email to send to participants after the meeting.",
        }

        lang_instruction = ("Responda SEMPRE em Português do Brasil."
                            if lang == "pt" else "Always respond in English.")
        detail_instruction = "Be concise and use bullet points where appropriate."

        ctx_lines = []
        if context:
            if context.get("topic"):
                ctx_lines.append(f"- Theme: {context['topic']}")
            if context.get("meeting_type"):
                ctx_lines.append(f"- Type: {context['meeting_type']}")
            if context.get("participants"):
                ctx_lines.append(f"- Participants:\n{context['participants']}")
        context_block = ("CONTEXT PROVIDED:\n" + "\n".join(ctx_lines) + "\n\n"
                         if ctx_lines else "")

        ORDER    = ["ata", "resumo", "decisoes", "todo", "followup",
                    "proximos", "topicos", "aberto", "participantes", "email"]
        sections = [k for k in ORDER if k in selected]
        sections_text = "\n".join(f"## {LABELS[k]}\n{INSTRUCTIONS[k]}" for k in sections)

        return (f"{lang_instruction}\n{detail_instruction}\n\n"
                f"{context_block}"
                f"You will receive a meeting transcript. "
                f"Generate ONLY the sections requested. "
                f"Use the exact section titles as headings.\n\n"
                f"{sections_text}\n\n---\nTRANSCRIPT:\n{transcript}\n")

    def _find_claude(self):
        import shutil
        found = shutil.which('claude')
        if found:
            return found
        candidates = [
            r'C:\Users\thale\.local\bin\claude.exe',
            os.path.join(os.path.expanduser('~'), r'.local\bin\claude.exe'),
            os.path.join(os.environ.get('APPDATA', ''), r'npm\claude.cmd'),
            os.path.join(os.environ.get('APPDATA', ''), r'npm\claude'),
            r'C:\Users\thale\AppData\Roaming\npm\claude.cmd',
            r'C:\Program Files\nodejs\claude.cmd',
        ]
        for c in candidates:
            if os.path.isfile(c):
                return c
        raise FileNotFoundError(
            "claude CLI not found in PATH.\n"
            "Open a CMD and run:  where claude\n"
            "Then ensure that folder is in your system PATH.")

    CHUNK_LIMIT = 14000  # chars per claude call in chunked mode

    def _claude_call(self, claude_exe, prompt, timeout=180):
        """Run one claude --print call; returns stdout or raises on failure."""
        import tempfile, os as _os
        # Write prompt to temp file — avoids encoding issues with special chars
        with tempfile.NamedTemporaryFile(
                mode='w', encoding='utf-8', suffix='.txt', delete=False) as tf:
            tf.write(prompt)
            prompt_path = tf.name
        try:
            # Remove ANTHROPIC_API_KEY from env so claude uses OAuth subscription
            # instead of an API key that may have no balance.
            env = _os.environ.copy()
            env.pop('ANTHROPIC_API_KEY', None)
            with open(prompt_path, 'r', encoding='utf-8') as stdin_f:
                result = subprocess.run(
                    [claude_exe, '--print'],
                    stdin=stdin_f, capture_output=True,
                    text=True, encoding='utf-8', timeout=timeout,
                    env=env)
        finally:
            try:
                _os.unlink(prompt_path)
            except Exception:
                pass
        output = result.stdout.strip()
        if output:
            return output
        detail = result.stderr.strip() or f"(no output — exit {result.returncode})"
        raise RuntimeError(detail)

    def _set_status_text(self, msg):
        self.sum_result.config(state=tk.NORMAL)
        self.sum_result.delete("1.0", tk.END)
        self.sum_result.insert(tk.END, msg)
        self.sum_result.config(state=tk.DISABLED)
        self.root.update_idletasks()

    def _summarize_direct(self, claude_exe, transcript, selected, lang, detail, context):
        prompt = self._build_prompt(transcript, selected, lang, detail, context)
        return self._claude_call(claude_exe, prompt, timeout=300)

    def _summarize_chunked(self, claude_exe, transcript, selected, lang, detail, context):
        """Split large transcript, extract key points per chunk, then final pass."""
        size = self.CHUNK_LIMIT
        overlap = 400
        chunks, start = [], 0
        while start < len(transcript):
            end = start + size
            if end < len(transcript):
                brk = transcript.rfind('\n', end - 800, end)
                if brk > start:
                    end = brk
            chunks.append(transcript[start:end])
            start = end - overlap
            if start >= len(transcript):
                break

        extractions = []
        for i, chunk in enumerate(chunks):
            self._set_status_text(f"Extracting part {i+1} of {len(chunks)}…")
            chunk_prompt = (
                f"You are processing part {i+1} of {len(chunks)} of a meeting transcript.\n"
                f"Extract ALL key points, decisions made, action items, and important numbers "
                f"from this segment. Be thorough but concise.\n\n"
                f"TRANSCRIPT SEGMENT {i+1}/{len(chunks)}:\n{chunk}"
            )
            extractions.append(f"[Segment {i+1}/{len(chunks)}]\n"
                               + self._claude_call(claude_exe, chunk_prompt, timeout=120))

        self._set_status_text(f"Generating final summary from {len(chunks)} parts…")
        combined = "\n\n".join(extractions)
        final_prompt = self._build_prompt(combined, selected, lang, detail, context)
        final_prompt = final_prompt.replace(
            "TRANSCRIPT:\n",
            "NOTE: The content below consists of extracted key points from a long transcript "
            "(already pre-processed). Use it to produce the requested structured summary.\n\n"
            "EXTRACTED CONTENT:\n")
        return self._claude_call(claude_exe, final_prompt, timeout=300)

    def run_summarize(self, selected, lang, detail, context=None):
        try:
            self.summarize_btn.config(state=tk.DISABLED, bg=BG_CARD, fg=TEXT_SEC)
            self.sum_save_btn.config(state=tk.DISABLED)
            self.sum_progress.start(12)

            self._set_status_text("Running Claude… please wait.")

            with open(self._selected_txt, 'r', encoding='utf-8') as f:
                transcript = f.read()

            claude_exe = self._find_claude()

            if len(transcript) <= self.CHUNK_LIMIT:
                output = self._summarize_direct(claude_exe, transcript, selected, lang, detail, context)
            else:
                output = self._summarize_chunked(claude_exe, transcript, selected, lang, detail, context)

            self.sum_result.config(state=tk.NORMAL)
            self.sum_result.delete("1.0", tk.END)
            self.sum_result.insert(tk.END, output)
            self.sum_result.config(state=tk.DISABLED)
            self._last_summary = output
            self.sum_save_btn.config(state=tk.NORMAL)
            self._notify("Summary Ready ✓",
                         f"{os.path.basename(self._selected_txt)} — click Save as DOCX")

        except subprocess.TimeoutExpired:
            self.sum_result.config(state=tk.NORMAL)
            self.sum_result.delete("1.0", tk.END)
            self.sum_result.insert(tk.END, "Timeout: Claude took too long to respond.")
            self.sum_result.config(state=tk.DISABLED)
        except Exception as e:
            self.sum_result.config(state=tk.NORMAL)
            self.sum_result.delete("1.0", tk.END)
            self.sum_result.insert(tk.END, f"Error: {e}")
            self.sum_result.config(state=tk.DISABLED)
        finally:
            self.sum_progress.stop()
            self.summarize_btn.config(state=tk.NORMAL, bg=ACCENT, fg="white")

    def save_summary(self):
        if not hasattr(self, '_last_summary') or not self._last_summary:
            return
        try:
            from docx import Document
            from docx.shared import Pt, RGBColor, Cm
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.oxml.ns import qn
            from docx.oxml import OxmlElement
        except ImportError:
            self.sum_result.config(state=tk.NORMAL)
            self.sum_result.insert(tk.END,
                "\n\n⚠  python-docx not installed.\nRun:  pip install python-docx")
            self.sum_result.config(state=tk.DISABLED)
            return

        txt_name     = os.path.splitext(os.path.basename(self._selected_txt))[0]
        default_name = f"Summary_{txt_name}.docx"
        out_file = filedialog.asksaveasfilename(
            title="Save Summary as DOCX",
            initialdir=self._last_summary_dir,
            initialfile=default_name,
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx"), ("All files", "*.*")])
        if not out_file:
            return
        self._last_summary_dir = os.path.dirname(out_file)
        generated = datetime.now().strftime("%d/%m/%Y %H:%M")

        doc = Document()
        for section in doc.sections:
            section.top_margin    = Cm(2.5)
            section.bottom_margin = Cm(2.5)
            section.left_margin   = Cm(3.0)
            section.right_margin  = Cm(2.5)

        ACCENT_RGB = RGBColor(0x6B, 0x4D, 0xA8)
        GRAY_RGB   = RGBColor(0x64, 0x74, 0x8B)

        def _add_top_border(paragraph):
            pPr  = paragraph._p.get_or_add_pPr()
            pBdr = OxmlElement('w:pBdr')
            top  = OxmlElement('w:top')
            top.set(qn('w:val'), 'single'); top.set(qn('w:sz'), '12')
            top.set(qn('w:space'), '1');   top.set(qn('w:color'), '6B4DA8')
            pBdr.append(top); pPr.append(pBdr)

        title_p = doc.add_paragraph()
        _add_top_border(title_p)
        title_p.paragraph_format.space_before = Pt(0)
        title_p.paragraph_format.space_after  = Pt(4)
        run = title_p.add_run(txt_name)
        run.font.size = Pt(18); run.font.bold = True
        run.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

        sub_p = doc.add_paragraph()
        sub_p.paragraph_format.space_before = Pt(0)
        sub_p.paragraph_format.space_after  = Pt(16)
        sub_run = sub_p.add_run(f"Meeting Summary  ·  Generated {generated}")
        sub_run.font.size = Pt(9); sub_run.font.color.rgb = GRAY_RGB

        def add_heading(text):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(16)
            p.paragraph_format.space_after  = Pt(6)
            pPr  = p._p.get_or_add_pPr()
            pBdr = OxmlElement('w:pBdr')
            left = OxmlElement('w:left')
            left.set(qn('w:val'), 'single'); left.set(qn('w:sz'), '18')
            left.set(qn('w:space'), '8');   left.set(qn('w:color'), '6B4DA8')
            pBdr.append(left); pPr.append(pBdr)
            run = p.add_run(text.upper())
            run.font.size = Pt(11); run.font.bold = True
            run.font.color.rgb = ACCENT_RGB

        def add_bullet(text):
            p = doc.add_paragraph(style='List Bullet')
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after  = Pt(1)
            p.paragraph_format.left_indent  = Cm(0.8)
            self._docx_inline(p, text)

        def add_numbered(text):
            p = doc.add_paragraph(style='List Number')
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after  = Pt(1)
            p.paragraph_format.left_indent  = Cm(0.8)
            self._docx_inline(p, text)

        def add_body(text):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(4)
            self._docx_inline(p, text)

        lines = self._last_summary.splitlines()
        for line in lines:
            if re.match(r'^#{1,3}\s+', line):
                add_heading(re.sub(r'^#{1,3}\s+', '', line).strip())
            elif re.match(r'^[-*•]\s+', line):
                add_bullet(re.sub(r'^[-*•]\s+', '', line).strip())
            elif re.match(r'^\d+[.)]\s+', line):
                add_numbered(re.sub(r'^\d+[.)]\s+', '', line).strip())
            elif re.match(r'^\*\*.+\*\*$', line.strip()):
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after  = Pt(2)
                r = p.add_run(re.sub(r'\*\*', '', line).strip())
                r.font.bold = True; r.font.size = Pt(10)
                r.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
            elif re.match(r'^[-_*]{3,}$', line.strip()):
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after  = Pt(8)
                pPr  = p._p.get_or_add_pPr()
                pBdr = OxmlElement('w:pBdr')
                bot  = OxmlElement('w:bottom')
                bot.set(qn('w:val'), 'single'); bot.set(qn('w:sz'), '4')
                bot.set(qn('w:color'), 'CCCCCC')
                pBdr.append(bot); pPr.append(pBdr)
            elif line.strip():
                add_body(line.strip())

        for section in doc.sections:
            footer = section.footer
            fp = footer.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            fp.clear()
            fp.add_run("Page ").font.size = Pt(8)
            fld = OxmlElement('w:fldChar')
            fld.set(qn('w:fldCharType'), 'begin')
            fp.runs[-1]._r.append(fld)
            instrText      = OxmlElement('w:instrText')
            instrText.text = 'PAGE'
            run_el         = OxmlElement('w:r')
            run_el.append(instrText)
            fp._p.append(run_el)
            fld2 = OxmlElement('w:fldChar')
            fld2.set(qn('w:fldCharType'), 'end')
            end_run = OxmlElement('w:r')
            end_run.append(fld2)
            fp._p.append(end_run)

        doc.save(out_file)
        self.refresh_txt_list()
        self.sum_result.config(state=tk.NORMAL)
        self.sum_result.insert(tk.END, f"\n\n✓ Saved: {os.path.basename(out_file)}")
        self.sum_result.config(state=tk.DISABLED)

    def _browse_txt_folder(self):
        folder = filedialog.askdirectory(
            title="Select folder with TXT transcriptions",
            initialdir=self._txt_folder)
        if folder:
            self._txt_folder = folder
            self.refresh_txt_list()

    def _docx_inline(self, paragraph, text):
        for part in re.split(r'(\*\*[^*]+\*\*)', text):
            if part.startswith('**') and part.endswith('**'):
                run = paragraph.add_run(part[2:-2])
                run.font.bold = True
            else:
                paragraph.add_run(part)

    # ══════════════════════════════════════════════════════════════
    # TAB 4 — DIGEST  (data)
    # ══════════════════════════════════════════════════════════════

    def _load_digest_config(self):
        try:
            if os.path.exists(DIGEST_CONFIG):
                with open(DIGEST_CONFIG, 'r') as f:
                    cfg = json.load(f)
                path = cfg.get("digest_path", "")
                if path and os.path.exists(path):
                    self._digest_path = path
                    self._load_digest()
                token = cfg.get("hf_token", "")
                if token:
                    self.hf_token_var.set(token)
        except Exception:
            pass

    def _setup_digest_path(self):
        path = filedialog.asksaveasfilename(
            title="Choose where to save the Digest data file",
            initialdir=r"E:\Gandalf",
            initialfile="digest.json",
            defaultextension=".json",
            filetypes=[("JSON file", "*.json")])
        if not path:
            return False
        self._digest_path = path
        self._digest_data = {"processed_files": [], "items": []}
        self._save_digest()
        try:
            cfg = {}
            if os.path.exists(DIGEST_CONFIG):
                with open(DIGEST_CONFIG, 'r') as f:
                    cfg = json.load(f)
            cfg["digest_path"] = path
            with open(DIGEST_CONFIG, 'w') as f:
                json.dump(cfg, f)
        except Exception:
            pass
        return True

    def _load_digest(self):
        try:
            with open(self._digest_path, 'r', encoding='utf-8') as f:
                self._digest_data = json.load(f)
        except Exception:
            self._digest_data = {"processed_files": [], "items": []}

    def _save_digest(self):
        if not self._digest_path:
            return
        try:
            with open(self._digest_path, 'w', encoding='utf-8') as f:
                json.dump(self._digest_data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    # ══════════════════════════════════════════════════════════════
    # TAB 4 — DIGEST  (DOCX parsing)
    # ══════════════════════════════════════════════════════════════

    def _parse_docx_actions(self, filepath):
        """Extract To-Do, Next Steps, Follow-Up items from a summary DOCX."""
        try:
            from docx import Document
        except ImportError:
            return {}

        # Case-insensitive section matching
        SECTION_MAP = {
            "TO-DO LIST":        "To-Do",
            "TO DO LIST":        "To-Do",
            "FOLLOW-UP":         "Follow-Up",
            "FOLLOW UP":         "Follow-Up",
            "NEXT STEPS":        "Next Steps",
            "FOLLOW-UP EMAIL":   "Follow-Up E-mail",
            "FOLLOW UP EMAIL":   "Follow-Up E-mail",
            "FOLLOW-UP E-MAIL":  "Follow-Up E-mail",
            "FOLLOW UP E-MAIL":  "Follow-Up E-mail",
        }
        NON_ACTION = {
            "MEETING MINUTES", "EXECUTIVE SUMMARY", "DECISIONS MADE",
            "KEY TOPICS", "OPEN ISSUES", "MENTIONED PARTICIPANTS",
        }

        doc     = Document(filepath)
        result  = {"To-Do": [], "Follow-Up": [], "Next Steps": [],
                   "Follow-Up E-mail": False}
        current = None

        for para in doc.paragraphs:
            text  = para.text.strip()
            upper = text.upper()
            if not text:
                continue
            if upper in SECTION_MAP:
                current = SECTION_MAP[upper]
                if current == "Follow-Up E-mail":
                    result["Follow-Up E-mail"] = True
            elif upper in NON_ACTION:
                current = None
            elif current and current != "Follow-Up E-mail":
                if para.style.name.startswith("List"):
                    result[current].append(text)
                elif re.match(r'^[-•*]|\d+[.)]\s', text):
                    cleaned = re.sub(r'^[-•*\d.)]\s*', '', text).strip()
                    if cleaned:
                        result[current].append(cleaned)

        return result

    # ══════════════════════════════════════════════════════════════
    # TAB 4 — DIGEST  (UI)
    # ══════════════════════════════════════════════════════════════

    def _build_digest_tab(self):
        p = self.tab_digest

        # ── Top bar ──────────────────────────────────────────────
        top = tk.Frame(p, bg=BG_MAIN)
        top.pack(fill=tk.X, pady=(12, 0))

        tk.Button(top, text="📥  Import DOCX",
                  font=("Segoe UI", 9), bg=ACCENT, fg="white",
                  activebackground=ACCENT_DIM, relief=tk.FLAT,
                  cursor="hand2", padx=12, pady=6,
                  command=self._import_docx_dialog).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(top, text="➕  Add Item",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=self._add_item_dialog).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(top, text="⟳  Refresh",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=self._render_digest).pack(side=tk.LEFT)

        tk.Button(top, text="📤  Export",
                  font=("Segoe UI", 9), bg=BTN_SEC, fg=ICE_BLUE,
                  activebackground=BTN_SEC_HV, activeforeground=ICE_BLUE,
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=6,
                  command=self._export_digest_dialog).pack(side=tk.LEFT, padx=(8, 0))

        # ── Filter ───────────────────────────────────────────────
        filter_frame = tk.Frame(top, bg=BG_MAIN)
        filter_frame.pack(side=tk.RIGHT)
        tk.Label(filter_frame, text="Show:", font=("Segoe UI", 9),
                 bg=BG_MAIN, fg=TEXT_SEC).pack(side=tk.LEFT, padx=(0, 4))
        self._filter_var = tk.StringVar(value="all")
        for val, lbl in [("all", "All"), ("pending", "Pending"), ("done", "Done")]:
            tk.Radiobutton(filter_frame, text=lbl, variable=self._filter_var, value=val,
                           font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_PRI,
                           selectcolor=BG_MAIN, activebackground=BG_MAIN,
                           cursor="hand2",
                           command=self._render_digest).pack(side=tk.LEFT, padx=3)

        # ── Project + Responsável filters ─────────────────────────
        proj_bar = tk.Frame(p, bg=BG_MAIN)
        proj_bar.pack(fill=tk.X, pady=(4, 0))

        tk.Label(proj_bar, text="Project:", font=("Segoe UI", 9),
                 bg=BG_MAIN, fg=TEXT_SEC).pack(side=tk.LEFT, padx=(0, 6))
        self._project_var = tk.StringVar(value="")
        self._project_cb  = ttk.Combobox(proj_bar, textvariable=self._project_var,
                                          values=[""],
                                          state="readonly", font=("Segoe UI", 9), width=20)
        self._project_cb.pack(side=tk.LEFT)
        self._project_var.trace_add("write", lambda *_: self._render_digest())
        tk.Button(proj_bar, text="✕", font=("Segoe UI", 8),
                  bg=BG_MAIN, fg=TEXT_SEC, relief=tk.FLAT, cursor="hand2",
                  padx=4, pady=0,
                  command=lambda: self._project_var.set("")
                  ).pack(side=tk.LEFT, padx=(2, 12))

        tk.Label(proj_bar, text="Responsável:", font=("Segoe UI", 9),
                 bg=BG_MAIN, fg=TEXT_SEC).pack(side=tk.LEFT, padx=(0, 6))
        self._resp_var = tk.StringVar(value="")
        self._resp_cb  = ttk.Combobox(proj_bar, textvariable=self._resp_var,
                                       values=[""],
                                       state="readonly", font=("Segoe UI", 9), width=20)
        self._resp_cb.pack(side=tk.LEFT)
        self._resp_var.trace_add("write", lambda *_: self._render_digest())
        tk.Button(proj_bar, text="✕", font=("Segoe UI", 8),
                  bg=BG_MAIN, fg=TEXT_SEC, relief=tk.FLAT, cursor="hand2",
                  padx=4, pady=0,
                  command=lambda: self._resp_var.set("")
                  ).pack(side=tk.LEFT, padx=(2, 0))

        # ── Scrollable content area ───────────────────────────────
        content_card = self._card(p)
        content_card.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        self._digest_canvas = tk.Canvas(content_card, bg=BG_INPUT, highlightthickness=0)
        digest_vscroll = tk.Scrollbar(content_card, bg=BG_CARD,
                                      troughcolor=BG_INPUT, relief=tk.FLAT,
                                      command=self._digest_canvas.yview)
        self._digest_canvas.configure(yscrollcommand=digest_vscroll.set)
        digest_vscroll.pack(side=tk.RIGHT, fill=tk.Y)
        self._digest_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self._digest_inner = tk.Frame(self._digest_canvas, bg=BG_INPUT)
        self._digest_cw    = self._digest_canvas.create_window(
            (0, 0), window=self._digest_inner, anchor="nw")

        def _on_inner_cfg(event):
            self._digest_canvas.configure(scrollregion=self._digest_canvas.bbox("all"))
        def _on_canvas_cfg(event):
            self._digest_canvas.itemconfig(self._digest_cw, width=event.width)
        def _on_wheel(event):
            self._digest_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind_wheel(widget):
            widget.bind("<MouseWheel>", _on_wheel)
            for child in widget.winfo_children():
                _bind_wheel(child)

        self._digest_inner.bind("<Configure>", _on_inner_cfg)
        self._digest_canvas.bind("<Configure>", _on_canvas_cfg)
        self._digest_canvas.bind("<MouseWheel>", _on_wheel)
        self._digest_inner.bind("<Configure>",
            lambda e: (_on_inner_cfg(e), _bind_wheel(self._digest_inner)), add="+")

        # ── Status bar ───────────────────────────────────────────
        status_bar = tk.Frame(p, bg=BG_CARD, padx=16, pady=8)
        status_bar.pack(fill=tk.X, pady=(6, 0))
        self._digest_status = tk.Label(status_bar, text="No digest file loaded.",
                                       font=("Segoe UI", 9), bg=BG_CARD, fg=TEXT_SEC)
        self._digest_status.pack(side=tk.LEFT)

        self._render_digest()

    def _get_responsaveis(self, pending_only=False):
        seen, result = set(), []
        for item in self._digest_data.get("items", []):
            if pending_only and item.get("completed", False):
                continue
            r = item.get("responsavel", "").strip()
            if r and r not in seen:
                seen.add(r)
                result.append(r)
        return sorted(result)

    def _get_projects(self, pending_only=False):
        seen, result = set(), []
        for item in self._digest_data.get("items", []):
            if pending_only and item.get("completed", False):
                continue
            p = item.get("project", "").strip()
            if p and p not in seen:
                seen.add(p)
                result.append(p)
        return sorted(result)

    def _render_digest(self):
        # Hide the canvas window item so the canvas BG shows during rebuild (no flash)
        self._digest_canvas.itemconfig(self._digest_cw, state='hidden')
        self.root.update_idletasks()
        self._render_digest_inner()
        self.root.update_idletasks()
        self._digest_canvas.itemconfig(self._digest_cw, state='normal')

    def _render_digest_inner(self):
        for w in self._digest_inner.winfo_children():
            w.destroy()
        self._item_vars = {}
        self._drag_rows   = []   # [(item_id, row_widget)] in display order
        self._dragging_id = None
        self._item_labels = {}   # item_id → text Label widget (for in-place updates)

        if not self._digest_path:
            tk.Label(self._digest_inner,
                     text="No digest file loaded.\nClick '📥 Import DOCX' to get started.",
                     font=("Segoe UI", 10), bg=BG_INPUT, fg=TEXT_SEC,
                     justify=tk.CENTER).pack(pady=60)
            self._digest_status.config(text="No digest file loaded.")
            return

        all_items = self._digest_data.get("items", [])
        filt = self._filter_var.get() if self._filter_var else "all"
        proj = self._project_var.get().strip() if self._project_var else ""
        resp = self._resp_var.get().strip() if self._resp_var else ""

        # Refresh filter combobox values
        if self._project_cb and self._project_cb.winfo_exists():
            self._project_cb['values'] = [""] + self._get_projects()
        if self._resp_cb and self._resp_cb.winfo_exists():
            self._resp_cb['values'] = [""] + self._get_responsaveis()

        if filt == "pending":
            visible = [i for i in all_items if not i.get("completed")]
        elif filt == "done":
            visible = [i for i in all_items if i.get("completed")]
        else:
            visible = list(all_items)

        if proj:
            visible = [i for i in visible if i.get("project", "").strip() == proj]
        if resp:
            visible = [i for i in visible if i.get("responsavel", "").strip() == resp]

        THEME_ORDER = ["Pricing", "Rebate", "SAP / Systems", "SAP",
                       "Commercial Operations", "Commercial", "Project",
                       "Automation", "People Management", "Personal", "General"]

        if not visible:
            msg = "No items yet." if filt == "all" else f"No {filt} items."
            tk.Label(self._digest_inner, text=msg,
                     font=("Segoe UI", 10), bg=BG_INPUT, fg=TEXT_SEC).pack(pady=60)
        else:
            theme_map = {}
            for item in visible:
                t = item.get("theme", "General")
                theme_map.setdefault(t, []).append(item)

            sorted_themes = sorted(theme_map.keys(),
                                   key=lambda t: THEME_ORDER.index(t)
                                   if t in THEME_ORDER else 99)

            for theme in sorted_themes:
                th_row = tk.Frame(self._digest_inner, bg=BG_INPUT, padx=16)
                th_row.pack(fill=tk.X, pady=(14, 2))
                tk.Label(th_row, text=theme.upper(),
                         font=("Segoe UI", 9, "bold"),
                         bg=BG_INPUT, fg=ACCENT).pack(side=tk.LEFT)
                done_n = sum(1 for i in theme_map[theme] if i.get("completed"))
                tk.Label(th_row, text=f"  {done_n}/{len(theme_map[theme])} done",
                         font=("Segoe UI", 8), bg=BG_INPUT, fg=TEXT_SEC
                         ).pack(side=tk.LEFT, pady=(2, 0))
                tk.Frame(self._digest_inner, bg=ACCENT, height=1
                         ).pack(fill=tk.X, padx=16, pady=(0, 4))

                for item in theme_map[theme]:
                    self._render_item_row(item)

        # Status bar counts
        total   = len(all_items)
        done    = sum(1 for i in all_items if i.get("completed"))
        pending = total - done
        self._digest_status.config(
            text=f"{pending} pending  ·  {done} completed  ·  {total} total")

    def _render_item_row(self, item):
        completed = item.get("completed", False)
        item_id   = item["id"]

        row = tk.Frame(self._digest_inner, bg=BG_CARD, padx=12, pady=7)
        row.pack(fill=tk.X, padx=16, pady=2)
        self._drag_rows.append((item_id, row))

        # Drag handle
        handle = tk.Label(row, text="⠿", font=("Segoe UI", 11),
                          bg=BG_CARD, fg=TEXT_SEC, cursor="fleur")
        handle.pack(side=tk.LEFT, anchor=tk.N, padx=(0, 4), pady=2)
        handle.bind("<Button-1>",        lambda e, iid=item_id: self._drag_start(e, iid))
        handle.bind("<B1-Motion>",       self._drag_motion)
        handle.bind("<ButtonRelease-1>", self._drag_end)

        # Checkbox
        var = tk.BooleanVar(value=completed)
        self._item_vars[item_id] = var
        tk.Checkbutton(row, variable=var, bg=BG_CARD,
                       activebackground=BG_CARD,
                       selectcolor=ACCENT, relief=tk.FLAT, cursor="hand2",
                       command=lambda iid=item_id, v=var: self._toggle_item(iid, v)
                       ).pack(side=tk.LEFT, anchor=tk.N, pady=2)

        # Text + metadata block
        body = tk.Frame(row, bg=BG_CARD)
        body.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 8))

        atype = item.get("action_type", "To-Do")
        TYPE_COLOR = {
            "To-Do":           ACCENT,
            "Next Steps":      ACCENT,
            "Follow-Up":       ICE_BLUE,
            "Follow-Up E-mail": WARNING,
        }
        prefix_color = TYPE_COLOR.get(atype, ACCENT)
        prefix_label = {
            "To-Do":           "To-Do",
            "Next Steps":      "To-Do",
            "Follow-Up":       "Follow-Up",
            "Follow-Up E-mail": "Follow-Up E-mail",
        }.get(atype, atype)

        text_line = tk.Frame(body, bg=BG_CARD)
        text_line.pack(anchor=tk.W, fill=tk.X)

        tk.Label(text_line, text=f"{prefix_label}: ",
                 font=("Segoe UI", 9, "bold"),
                 bg=BG_CARD, fg=prefix_color).pack(side=tk.LEFT, anchor=tk.N)

        if completed:
            strike = tkfont.Font(family="Segoe UI", size=9, overstrike=True)
            lbl = tk.Label(text_line, text=item.get("text", ""),
                           font=strike, bg=BG_CARD, fg=TEXT_SEC,
                           anchor=tk.W, justify=tk.LEFT, wraplength=440)
        else:
            lbl = tk.Label(text_line, text=item.get("text", ""),
                           font=("Segoe UI", 9), bg=BG_CARD, fg=TEXT_PRI,
                           anchor=tk.W, justify=tk.LEFT, wraplength=440)
        lbl.pack(side=tk.LEFT, anchor=tk.N)
        self._item_labels[item_id] = lbl

        # Project + Responsável badges
        project  = item.get("project", "").strip()
        responsavel = item.get("responsavel", "").strip()
        badges = []
        if project:    badges.append(("  " + project, ICE_BLUE))
        if responsavel: badges.append(("  👤 " + responsavel, WARNING))
        if badges:
            badge_line = tk.Frame(body, bg=BG_CARD)
            badge_line.pack(anchor=tk.W)
            for txt, color in badges:
                tk.Label(badge_line, text=txt, font=("Segoe UI", 7, "bold"),
                         bg=BG_CARD, fg=color).pack(side=tk.LEFT)
        meta_parts = []
        src = item.get("source_file", "")
        if src:
            short = src[:40] + ("…" if len(src) > 40 else "")
            meta_parts.append(short)
        if item.get("date_added"):
            meta_parts.append(item["date_added"])
        if meta_parts:
            tk.Label(body, text="  ·  ".join(meta_parts),
                     font=("Segoe UI", 7), bg=BG_CARD, fg=TEXT_SEC).pack(anchor=tk.W)

        # Delete button
        tk.Button(row, text="✕", font=("Segoe UI", 8),
                  bg=BG_CARD, fg=TEXT_SEC, relief=tk.FLAT,
                  cursor="hand2", padx=4, pady=0,
                  command=lambda iid=item_id: self._remove_item(iid)
                  ).pack(side=tk.RIGHT, anchor=tk.N, pady=2)

        # Edit button
        tk.Button(row, text="✎", font=("Segoe UI", 9),
                  bg=BG_CARD, fg=ICE_BLUE, relief=tk.FLAT,
                  cursor="hand2", padx=4, pady=0,
                  command=lambda iid=item_id: self._edit_item_dialog(iid)
                  ).pack(side=tk.RIGHT, anchor=tk.N, pady=2)

    def _toggle_item(self, item_id, var):
        for item in self._digest_data["items"]:
            if item["id"] == item_id:
                item["completed"] = var.get()
                break
        self._save_digest()

        # Update label in place — no full re-render, no flash
        lbl = self._item_labels.get(item_id)
        if lbl and lbl.winfo_exists():
            if var.get():
                lbl.config(font=tkfont.Font(family="Segoe UI", size=9, overstrike=True),
                           fg=TEXT_SEC)
            else:
                lbl.config(font=("Segoe UI", 9), fg=TEXT_PRI)

        # Update status bar counts only
        all_items = self._digest_data.get("items", [])
        total   = len(all_items)
        done    = sum(1 for i in all_items if i.get("completed"))
        pending = total - done
        self._digest_status.config(
            text=f"{pending} pending  ·  {done} completed  ·  {total} total")

        # If filter is pending/done, a full re-render is needed to hide/show the item
        filt = self._filter_var.get() if self._filter_var else "all"
        if filt != "all":
            self._render_digest()

    def _remove_item(self, item_id):
        self._digest_data["items"] = [
            i for i in self._digest_data["items"] if i["id"] != item_id]
        self._save_digest()
        self._render_digest()

    # ── Drag-and-drop reorder ─────────────────────────────────────

    def _screen_to_canvas_y(self, y_root):
        top  = self._digest_canvas.winfo_rooty()
        frac = self._digest_canvas.yview()[0]
        h    = self._digest_inner.winfo_height()
        return (y_root - top) + frac * h

    def _find_drop_idx(self, canvas_y):
        for i, (_, row) in enumerate(self._drag_rows):
            if canvas_y < row.winfo_y() + row.winfo_height() / 2:
                return i
        return len(self._drag_rows)

    def _drag_start(self, event, item_id):
        self._dragging_id = item_id
        self._drop_line = tk.Frame(self._digest_inner, bg=ACCENT, height=2)

    def _drag_motion(self, event):
        if not self._dragging_id:
            return
        idx = self._find_drop_idx(self._screen_to_canvas_y(event.y_root))
        if self._drag_rows:
            if idx < len(self._drag_rows):
                _, row = self._drag_rows[idx]
                y = row.winfo_y()
            else:
                _, row = self._drag_rows[-1]
                y = row.winfo_y() + row.winfo_height()
            self._drop_line.place(in_=self._digest_inner,
                                  x=16, y=y - 1, relwidth=1, width=-32, height=2)
            self._drop_line.lift()

    def _drag_end(self, event):
        if not self._dragging_id:
            return
        idx      = self._find_drop_idx(self._screen_to_canvas_y(event.y_root))
        drag_id  = self._dragging_id
        self._dragging_id = None
        if hasattr(self, '_drop_line') and self._drop_line.winfo_exists():
            self._drop_line.destroy()

        display_ids = [iid for iid, _ in self._drag_rows]
        cur = display_ids.index(drag_id) if drag_id in display_ids else -1
        if cur == -1 or idx == cur or idx == cur + 1:
            return  # no movement

        # New display order after removal + insertion
        new_display = display_ids[:]
        new_display.pop(cur)
        target = idx if idx <= cur else idx - 1
        new_display.insert(target, drag_id)

        # Apply to full items list preserving non-visible items in place
        all_items   = self._digest_data["items"]
        visible_set = set(display_ids)
        id_to_item  = {i["id"]: i for i in all_items}
        order_iter  = iter(new_display)
        result = []
        for item in all_items:
            if item["id"] in visible_set:
                result.append(id_to_item[next(order_iter)])
            else:
                result.append(item)
        self._digest_data["items"] = result
        self._save_digest()
        self._render_digest()

    def _edit_item_dialog(self, item_id):
        item = next((i for i in self._digest_data["items"] if i["id"] == item_id), None)
        if not item:
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Edit Item")
        dlg.configure(bg=BG_MAIN)
        dlg.resizable(True, False)
        dlg.minsize(480, 0)

        # Type selector
        type_row = tk.Frame(dlg, bg=BG_MAIN)
        type_row.pack(fill=tk.X, padx=16, pady=(14, 4))
        tk.Label(type_row, text="Type:", font=("Segoe UI", 9),
                 bg=BG_MAIN, fg=TEXT_SEC).pack(side=tk.LEFT, padx=(0, 8))
        type_var = tk.StringVar(value=item.get("action_type", "To-Do"))
        type_cb  = ttk.Combobox(type_row, textvariable=type_var,
                                values=["To-Do", "Next Steps", "Follow-Up", "Follow-Up E-mail"],
                                state="readonly", font=("Segoe UI", 9), width=20)
        type_cb.pack(side=tk.LEFT)

        # Project + Responsável fields
        pr_row = tk.Frame(dlg, bg=BG_MAIN)
        pr_row.pack(fill=tk.X, padx=16, pady=(0, 8))
        tk.Label(pr_row, text="Project:", font=("Segoe UI", 9),
                 bg=BG_MAIN, fg=TEXT_SEC).pack(side=tk.LEFT, padx=(0, 6))
        project_var = tk.StringVar(value=item.get("project", ""))
        ttk.Combobox(pr_row, textvariable=project_var,
                     values=self._get_projects(pending_only=True),
                     font=("Segoe UI", 9), width=18).pack(side=tk.LEFT)
        tk.Label(pr_row, text="  Responsável:", font=("Segoe UI", 9),
                 bg=BG_MAIN, fg=TEXT_SEC).pack(side=tk.LEFT, padx=(10, 6))
        resp_var = tk.StringVar(value=item.get("responsavel", ""))
        ttk.Combobox(pr_row, textvariable=resp_var,
                     values=self._get_responsaveis(pending_only=True),
                     font=("Segoe UI", 9), width=18).pack(side=tk.LEFT)

        tk.Label(dlg, text="Description:",
                 font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_SEC
                 ).pack(anchor=tk.W, padx=16, pady=(0, 4))

        txt = tk.Text(dlg, font=("Segoe UI", 9), bg=BG_INPUT, fg=TEXT_PRI,
                      insertbackground=TEXT_PRI, relief=tk.FLAT,
                      wrap=tk.WORD, height=5, bd=0)
        txt.pack(fill=tk.X, padx=16, pady=(0, 12))
        txt.insert("1.0", item.get("text", ""))

        btn_row = tk.Frame(dlg, bg=BG_MAIN)
        btn_row.pack(fill=tk.X, padx=16, pady=(0, 14))

        def save():
            new_text = txt.get("1.0", tk.END).strip()
            if new_text:
                item["text"]        = new_text
                item["action_type"] = type_var.get()
                item["project"]     = project_var.get().strip()
                item["responsavel"] = resp_var.get().strip()
                self._save_digest()
                self._render_digest()
            dlg.destroy()

        tk.Button(btn_row, text="Save", font=("Segoe UI", 9),
                  bg=ACCENT, fg="white", activebackground=ACCENT_DIM,
                  relief=tk.FLAT, cursor="hand2", padx=14, pady=5,
                  command=save).pack(side=tk.LEFT)
        tk.Button(btn_row, text="Cancel", font=("Segoe UI", 9),
                  bg=BTN_SEC, fg=ICE_BLUE, activebackground=BTN_SEC_HV,
                  relief=tk.FLAT, cursor="hand2", padx=14, pady=5,
                  command=dlg.destroy).pack(side=tk.LEFT, padx=(8, 0))

        txt.bind("<Control-Return>", lambda e: save())

        # Delay focus so the window is fully rendered before focusing
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.after(50, txt.focus_set)

    # ══════════════════════════════════════════════════════════════
    # TAB 4 — DIGEST  (import dialog)
    # ══════════════════════════════════════════════════════════════

    # ══════════════════════════════════════════════════════════════
    # TAB 4 — DIGEST  (export)
    # ══════════════════════════════════════════════════════════════

    def _export_digest_dialog(self):
        if not self._digest_path:
            messagebox.showwarning("Export", "No digest file loaded.")
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Export Digest")
        dlg.resizable(False, False)
        dlg.configure(bg=BG_MAIN)
        dlg.transient(self.root)
        dlg.grab_set()

        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width()  // 2) - 200
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 120
        dlg.geometry(f"+{x}+{y}")

        tk.Label(dlg, text="Export Digest",
                 font=("Segoe UI", 12, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(anchor=tk.W, padx=24, pady=(20, 4))
        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(6, 12))

        # Items scope
        scope_var = tk.StringVar(value="pending")
        scope_frame = tk.Frame(dlg, bg=BG_MAIN)
        scope_frame.pack(anchor=tk.W, padx=24, pady=(0, 8))
        tk.Label(scope_frame, text="Itens:", font=("Segoe UI", 9, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(anchor=tk.W, pady=(0, 4))
        for val, lbl in [("pending", "Somente pendentes"),
                         ("all",     "Todos os itens"),
                         ("view",    "Visão atual (filtros aplicados)")]:
            tk.Radiobutton(scope_frame, text=lbl, variable=scope_var, value=val,
                           font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_PRI,
                           selectcolor=BG_MAIN, activebackground=BG_MAIN,
                           cursor="hand2").pack(anchor=tk.W, pady=1)

        # Format
        fmt_var = tk.StringVar(value="docx")
        fmt_frame = tk.Frame(dlg, bg=BG_MAIN)
        fmt_frame.pack(anchor=tk.W, padx=24, pady=(0, 16))
        tk.Label(fmt_frame, text="Formato:", font=("Segoe UI", 9, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(anchor=tk.W, pady=(0, 4))
        for val, lbl in [("docx", "Word (.docx)"), ("txt", "Texto (.txt)")]:
            tk.Radiobutton(fmt_frame, text=lbl, variable=fmt_var, value=val,
                           font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_PRI,
                           selectcolor=BG_MAIN, activebackground=BG_MAIN,
                           cursor="hand2").pack(anchor=tk.W, pady=1)

        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(0, 0))
        btn_row = tk.Frame(dlg, bg=BG_MAIN)
        btn_row.pack(fill=tk.X, padx=24, pady=12)

        def on_export():
            all_items = self._digest_data.get("items", [])
            scope = scope_var.get()
            if scope == "pending":
                items = [i for i in all_items if not i.get("completed")]
            elif scope == "view":
                proj = self._project_var.get().strip() if self._project_var else ""
                resp = self._resp_var.get().strip()    if self._resp_var    else ""
                filt = self._filter_var.get()          if self._filter_var  else "all"
                items = list(all_items)
                if filt == "pending": items = [i for i in items if not i.get("completed")]
                elif filt == "done":  items = [i for i in items if i.get("completed")]
                if proj: items = [i for i in items if i.get("project", "") == proj]
                if resp: items = [i for i in items if i.get("responsavel", "") == resp]
            else:
                items = list(all_items)

            fmt = fmt_var.get()
            ext = ".docx" if fmt == "docx" else ".txt"
            default = f"Digest_{datetime.now().strftime('%Y-%m-%d')}{ext}"
            path = filedialog.asksaveasfilename(
                title="Salvar exportação",
                initialfile=default,
                defaultextension=ext,
                filetypes=[("Word", "*.docx")] if fmt == "docx" else [("Texto", "*.txt")])
            if not path:
                return
            dlg.destroy()
            try:
                self._do_export_digest(items, fmt, path)
                messagebox.showinfo("Export", f"Exportado com sucesso:\n{path}")
            except Exception as e:
                messagebox.showerror("Export Error", str(e))

        tk.Button(btn_row, text="Exportar", font=("Segoe UI", 9),
                  bg=ACCENT, fg="white", activebackground=ACCENT_DIM,
                  relief=tk.FLAT, cursor="hand2", padx=14, pady=5,
                  command=on_export).pack(side=tk.LEFT)
        tk.Button(btn_row, text="Cancelar", font=("Segoe UI", 9),
                  bg=BTN_SEC, fg=ICE_BLUE, activebackground=BTN_SEC_HV,
                  relief=tk.FLAT, cursor="hand2", padx=14, pady=5,
                  command=dlg.destroy).pack(side=tk.LEFT, padx=(8, 0))

    def _do_export_digest(self, items, fmt, path):
        THEME_ORDER = ["Pricing", "Rebate", "SAP / Systems", "SAP",
                       "Commercial Operations", "Commercial", "Project",
                       "Automation", "People Management", "Personal", "General"]
        # Group by theme preserving order
        grouped = {}
        for item in items:
            t = item.get("theme", "General")
            grouped.setdefault(t, []).append(item)
        themes = [t for t in THEME_ORDER if t in grouped]
        themes += sorted(t for t in grouped if t not in THEME_ORDER)

        TYPE_PREFIX = {
            "To-Do": "To-Do", "Next Steps": "To-Do",
            "Follow-Up": "Follow-Up", "Follow-Up E-mail": "Follow-Up E-mail",
        }

        if fmt == "txt":
            lines = [f"DIGEST — {datetime.now().strftime('%d/%m/%Y')}", ""]
            for theme in themes:
                lines.append(f"{'═'*60}")
                lines.append(f"  {theme.upper()}")
                lines.append(f"{'═'*60}")
                for item in grouped[theme]:
                    chk   = "☑" if item.get("completed") else "☐"
                    pref  = TYPE_PREFIX.get(item.get("action_type", "To-Do"), "To-Do")
                    text  = item.get("text", "")
                    proj  = item.get("project", "")
                    resp  = item.get("responsavel", "")
                    line  = f"  {chk}  {pref}: {text}"
                    lines.append(line)
                    meta  = "      "
                    if proj: meta += f"[{proj}]  "
                    if resp: meta += f"👤 {resp}"
                    if proj or resp:
                        lines.append(meta.rstrip())
                lines.append("")
            with open(path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))

        else:  # docx
            from docx import Document
            from docx.shared import Pt, RGBColor, Cm
            from docx.enum.text import WD_ALIGN_PARAGRAPH

            doc = Document()
            # Page margins
            for sec in doc.sections:
                sec.top_margin = Cm(2); sec.bottom_margin = Cm(2)
                sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)

            # Title
            title = doc.add_heading("", level=0)
            run = title.add_run(f"Digest — {datetime.now().strftime('%d/%m/%Y')}")
            run.font.size = Pt(18)
            run.font.color.rgb = RGBColor(0x7C, 0x6F, 0xD8)
            title.alignment = WD_ALIGN_PARAGRAPH.LEFT

            for theme in themes:
                # Theme heading
                h = doc.add_heading("", level=1)
                hr = h.add_run(theme.upper())
                hr.font.size = Pt(11)
                hr.font.color.rgb = RGBColor(0xA0, 0xA8, 0xC0)
                hr.font.bold = True

                for item in grouped[theme]:
                    chk  = "☑  " if item.get("completed") else "☐  "
                    pref = TYPE_PREFIX.get(item.get("action_type", "To-Do"), "To-Do")
                    text = item.get("text", "")
                    proj = item.get("project", "")
                    resp = item.get("responsavel", "")

                    p = doc.add_paragraph(style="List Bullet")
                    p.paragraph_format.space_after = Pt(2)
                    p.add_run(chk)
                    run_pref = p.add_run(f"{pref}: ")
                    run_pref.bold = True
                    run_pref.font.color.rgb = (RGBColor(0x7C, 0x6F, 0xD8)
                                               if pref == "To-Do"
                                               else RGBColor(0x7E, 0xC8, 0xE3))
                    p.add_run(text)

                    if proj or resp:
                        meta = doc.add_paragraph()
                        meta.paragraph_format.space_before = Pt(0)
                        meta.paragraph_format.space_after  = Pt(4)
                        meta.paragraph_format.left_indent  = Cm(0.8)
                        if proj:
                            r = meta.add_run(f"  {proj}  ")
                            r.font.size = Pt(8)
                            r.font.color.rgb = RGBColor(0x7E, 0xC8, 0xE3)
                            r.bold = True
                        if resp:
                            r = meta.add_run(f"👤 {resp}")
                            r.font.size = Pt(8)
                            r.font.color.rgb = RGBColor(0xFF, 0xB8, 0x6C)
                            r.bold = True

                doc.add_paragraph()

            doc.save(path)

    def _import_docx_dialog(self):
        if not self._digest_path:
            if not self._setup_digest_path():
                return

        files = filedialog.askopenfilenames(
            title="Select summary DOCX files to import",
            initialdir=self._last_summary_dir,
            filetypes=[("Word Documents", "*.docx")])
        if not files:
            return

        processed = set(self._digest_data.get("processed_files", []))
        new_files = [f for f in files if os.path.basename(f) not in processed]
        already   = [f for f in files if os.path.basename(f) in processed]

        if not new_files:
            messagebox.showinfo(
                "Already Imported",
                "All selected files have already been imported.\n\n"
                + "\n".join(os.path.basename(f) for f in already))
            return

        self._theme_assignment_dialog(new_files, already)

    def _theme_assignment_dialog(self, new_files, already_files):
        dlg = tk.Toplevel(self.root)
        dlg.title("Assign Themes")
        dlg.resizable(False, False)
        dlg.configure(bg=BG_MAIN)
        dlg.transient(self.root)
        dlg.grab_set()

        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width()  // 2) - 290
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 200
        dlg.geometry(f"+{x}+{y}")

        tk.Label(dlg, text="Assign Theme to Each File",
                 font=("Segoe UI", 12, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(anchor=tk.W, padx=24, pady=(20, 4))
        tk.Label(dlg, text="Select the theme for each file before importing",
                 font=("Segoe UI", 9), bg=BG_MAIN, fg=TEXT_SEC).pack(anchor=tk.W, padx=24)

        if already_files:
            tk.Label(dlg,
                     text=f"⚠  {len(already_files)} already imported — skipped",
                     font=("Segoe UI", 8), bg=BG_MAIN, fg=WARNING
                     ).pack(anchor=tk.W, padx=24, pady=(4, 0))

        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(10, 8))

        file_vars = {}    # f -> (theme_var, project_var)
        for f in new_files:
            row = tk.Frame(dlg, bg=BG_CARD, padx=12, pady=8)
            row.pack(fill=tk.X, padx=24, pady=2)

            fname = os.path.basename(f)
            short = (fname[:36] + "…") if len(fname) > 36 else fname
            tk.Label(row, text=short, font=("Consolas", 8),
                     bg=BG_CARD, fg=TEXT_PRI, anchor=tk.W, width=38
                     ).pack(side=tk.LEFT)

            theme_var = tk.StringVar(value="—")
            ttk.Combobox(row, textvariable=theme_var, values=THEMES,
                         state="readonly", font=("Segoe UI", 9), width=16
                         ).pack(side=tk.LEFT, padx=(6, 0))

            proj_var = tk.StringVar(value="")
            ttk.Combobox(row, textvariable=proj_var,
                         values=self._get_projects(pending_only=True),
                         font=("Segoe UI", 9), width=14
                         ).pack(side=tk.LEFT, padx=(6, 0))

            resp_var = tk.StringVar(value="")
            ttk.Combobox(row, textvariable=resp_var,
                         values=self._get_responsaveis(pending_only=True),
                         font=("Segoe UI", 9), width=14
                         ).pack(side=tk.LEFT, padx=(6, 0))

            file_vars[f] = (theme_var, proj_var, resp_var)

        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(8, 0))

        btn_row = tk.Frame(dlg, bg=BG_MAIN)
        btn_row.pack(fill=tk.X, padx=24, pady=12)

        def on_import():
            today = datetime.now().strftime("%Y-%m-%d")
            for f, (theme_var, proj_var, resp_var) in file_vars.items():
                theme      = theme_var.get() if theme_var.get() != "—" else "General"
                project    = proj_var.get().strip()
                responsavel = resp_var.get().strip()
                actions = self._parse_docx_actions(f)
                fname   = os.path.basename(f)

                # Regular action items
                for atype in ("To-Do", "Next Steps", "Follow-Up"):
                    for text in actions.get(atype, []):
                        self._digest_data["items"].append({
                            "id":          str(uuid.uuid4()),
                            "theme":       theme,
                            "project":     project,
                            "responsavel": responsavel,
                            "action_type": atype,
                            "text":        text,
                            "source_file": fname,
                            "date_added":  today,
                            "completed":   False,
                        })

                # Follow-Up E-mail: one entry per meeting, no body text
                if actions.get("Follow-Up E-mail"):
                    meeting = os.path.splitext(fname)[0]
                    if meeting.lower().startswith("summary_"):
                        meeting = meeting[8:]
                    self._digest_data["items"].append({
                        "id":          str(uuid.uuid4()),
                        "theme":       theme,
                        "project":     project,
                        "responsavel": responsavel,
                        "action_type": "Follow-Up E-mail",
                        "text":        f"Follow-up e-mail · {meeting}",
                        "source_file": fname,
                        "date_added":  today,
                        "completed":   False,
                    })

                self._digest_data.setdefault("processed_files", []).append(fname)

            self._save_digest()
            dlg.destroy()
            self._render_digest()

        tk.Button(btn_row, text="Cancel",
                  font=("Segoe UI", 9), bg=BG_CARD, fg=TEXT_SEC,
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=dlg.destroy).pack(side=tk.RIGHT, padx=(8, 0))

        tk.Button(btn_row, text="📥  Import",
                  font=("Segoe UI", 9, "bold"), bg=ACCENT, fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=on_import).pack(side=tk.RIGHT)

    # ══════════════════════════════════════════════════════════════
    # TAB 4 — DIGEST  (add item manually)
    # ══════════════════════════════════════════════════════════════

    def _add_item_dialog(self):
        if not self._digest_path:
            if not self._setup_digest_path():
                return

        dlg = tk.Toplevel(self.root)
        dlg.title("Add Item")
        dlg.geometry("460x405")
        dlg.resizable(False, False)
        dlg.configure(bg=BG_MAIN)
        dlg.transient(self.root)
        dlg.grab_set()

        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width()  // 2) - 230
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 155
        dlg.geometry(f"+{x}+{y}")

        tk.Label(dlg, text="Add Item Manually",
                 font=("Segoe UI", 12, "bold"),
                 bg=BG_MAIN, fg=TEXT_PRI).pack(anchor=tk.W, padx=24, pady=(20, 4))

        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(6, 8))

        form = tk.Frame(dlg, bg=BG_CARD, padx=16, pady=12)
        form.pack(fill=tk.X, padx=24)
        form.columnconfigure(1, weight=1)

        tk.Label(form, text="Theme", font=("Segoe UI", 8, "bold"),
                 bg=BG_CARD, fg=TEXT_PRI).grid(row=0, column=0, sticky=tk.W, padx=(0, 12), pady=(0, 4))
        theme_var = tk.StringVar(value="—")
        ttk.Combobox(form, textvariable=theme_var, values=THEMES,
                     state="readonly", font=("Segoe UI", 9), width=22
                     ).grid(row=0, column=1, sticky=tk.W, pady=(0, 8))

        tk.Label(form, text="Project", font=("Segoe UI", 8, "bold"),
                 bg=BG_CARD, fg=TEXT_PRI).grid(row=1, column=0, sticky=tk.W, padx=(0, 12), pady=(0, 4))
        project_var = tk.StringVar(value="")
        ttk.Combobox(form, textvariable=project_var, values=self._get_projects(pending_only=True),
                     font=("Segoe UI", 9), width=22
                     ).grid(row=1, column=1, sticky=tk.W, pady=(0, 8))

        tk.Label(form, text="Responsável", font=("Segoe UI", 8, "bold"),
                 bg=BG_CARD, fg=TEXT_PRI).grid(row=2, column=0, sticky=tk.W, padx=(0, 12), pady=(0, 4))
        resp_var = tk.StringVar(value="")
        ttk.Combobox(form, textvariable=resp_var,
                     values=self._get_responsaveis(pending_only=True),
                     font=("Segoe UI", 9), width=22
                     ).grid(row=2, column=1, sticky=tk.W, pady=(0, 8))

        tk.Label(form, text="Type", font=("Segoe UI", 8, "bold"),
                 bg=BG_CARD, fg=TEXT_PRI).grid(row=3, column=0, sticky=tk.W, padx=(0, 12), pady=(0, 4))
        type_var = tk.StringVar(value="To-Do")
        ttk.Combobox(form, textvariable=type_var, values=ACTION_TYPES,
                     state="readonly", font=("Segoe UI", 9), width=22
                     ).grid(row=3, column=1, sticky=tk.W, pady=(0, 8))

        tk.Label(form, text="Description", font=("Segoe UI", 8, "bold"),
                 bg=BG_CARD, fg=TEXT_PRI).grid(row=4, column=0, sticky=tk.NW, padx=(0, 12), pady=(0, 4))
        text_box = tk.Text(form, font=("Segoe UI", 9),
                           bg=BG_INPUT, fg=TEXT_PRI, insertbackground=TEXT_PRI,
                           relief=tk.FLAT, bd=6, height=3, wrap=tk.WORD)
        text_box.grid(row=4, column=1, sticky=tk.EW)
        text_box.focus_set()

        tk.Frame(dlg, bg=BORDER, height=1).pack(fill=tk.X, padx=24, pady=(12, 0))

        btn_row = tk.Frame(dlg, bg=BG_MAIN)
        btn_row.pack(fill=tk.X, padx=24, pady=12)

        def on_add():
            text = text_box.get("1.0", tk.END).strip()
            if not text:
                return
            theme = theme_var.get() if theme_var.get() != "—" else "General"
            self._digest_data["items"].append({
                "id":          str(uuid.uuid4()),
                "theme":       theme,
                "project":     project_var.get().strip(),
                "responsavel": resp_var.get().strip(),
                "action_type": type_var.get(),
                "text":        text,
                "source_file": "",
                "date_added":  datetime.now().strftime("%Y-%m-%d"),
                "completed":   False,
            })
            self._save_digest()
            dlg.destroy()
            self._render_digest()

        tk.Button(btn_row, text="Cancel",
                  font=("Segoe UI", 9), bg=BG_CARD, fg=TEXT_SEC,
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=dlg.destroy).pack(side=tk.RIGHT, padx=(8, 0))

        tk.Button(btn_row, text="➕  Add",
                  font=("Segoe UI", 9, "bold"), bg=ACCENT, fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=16, pady=6,
                  command=on_add).pack(side=tk.RIGHT)

        text_box.bind("<Control-Return>", lambda e: on_add())


if __name__ == "__main__":
    root = tk.Tk()
    app  = MeetingRecorder(root)
    root.mainloop()
