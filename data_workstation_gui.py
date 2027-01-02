#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
=============================================================================
  DATA PROCESSING WORKSTATION - GUI EDITION (v2.0)
  Copyright (c) Hendrawan 2026. All rights reserved.
=============================================================================
  Antarmuka grafis desktop (klik-klik) berbasis Tkinter + TTK dengan
  engine berkecepatan tinggi (workstation_engine.py).
  Versi CLI stabil (data_workstation.py) tetap terpisah dan tidak diubah.
=============================================================================
"""

import csv
import os
import queue
import re
import subprocess
import sys
import threading
import time
import traceback
from typing import Any, Callable, Dict, List, Optional, Tuple

import workstation_engine as eng

APP_TITLE = f"{eng.APP_NAME} ({eng.APP_VERSION})"

# Palet warna gelap modern selaras identitas brand
BG = "#0d1117"
PANEL = "#141923"
CARD = "#1b2230"
CARD_ALT = "#212a3b"
BORDER = "#2c374b"
ACCENT = "#22b8cf"
ACCENT_DARK = "#1098ad"
OK = "#51cf66"
WARN = "#fcc419"
ERR = "#ff6b6b"
TEXT = "#f1f3f5"
MUTED = "#93a0b5"

FORMAT_CHOICES = ["XLSX", "TXT", "CSV_MIN", "CSV_ALL", "JSON"]
FORMAT_LABELS = {
    "XLSX": "XLSX (Excel)",
    "TXT": "TXT (Tab-Separated)",
    "CSV_MIN": "CSV Standar",
    "CSV_ALL": "CSV Full Quote",
    "JSON": "JSON (Array of Objects)",
}


def open_folder_in_os(path: str) -> None:
    target = os.path.abspath(path) if path else os.getcwd()
    if os.path.isfile(target):
        target = os.path.dirname(target)
    if not os.path.exists(target):
        return
    try:
        if sys.platform.startswith("win"):
            os.startfile(target)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", target])
        else:
            subprocess.Popen(["xdg-open", target])
    except OSError:
        pass


def handle_cli_flags(argv: List[str]) -> Optional[int]:
    if "--version" in argv:
        print(f"{eng.APP_NAME} {eng.APP_VERSION} — {eng.COPYRIGHT_TEXT}")
        return 0

    if "--check" in argv:
        print(f"{eng.APP_NAME} {eng.APP_VERSION}")
        print(f"calamine(Rust): {'OK' if eng.CALAMINE_AVAILABLE else 'FALLBACK'}")
        print(f"xlsxwriter    : {'OK' if eng.XLSXWRITER_AVAILABLE else 'FALLBACK'}")
        print(f"openpyxl      : {'OK' if eng.OPENPYXL_AVAILABLE else 'MISSING'}")
        print(f"cryptography  : {'OK' if eng.CRYPTO_AVAILABLE else 'MISSING'}")
        try:
            import tkinter  # noqa: F401
            print("tkinter       : OK")
        except ImportError:
            print("tkinter       : MISSING")
            return 1
        has_excel = eng.CALAMINE_AVAILABLE or eng.OPENPYXL_AVAILABLE
        return 0 if (has_excel and eng.CRYPTO_AVAILABLE) else 1

    if "--self-test" in argv:
        idx = argv.index("--self-test")
        marker_path = argv[idx + 1] if idx + 1 < len(argv) else ""
        try:
            import tkinter as tk
            from tkinter import filedialog, messagebox, ttk  # noqa: F401
            if not (eng.CALAMINE_AVAILABLE or eng.OPENPYXL_AVAILABLE):
                raise RuntimeError("Engine Excel (calamine/openpyxl) tidak tersedia di bundle EXE.")
            if not eng.CRYPTO_AVAILABLE:
                raise RuntimeError("cryptography tidak tersedia di bundle EXE.")
            # Cek pembuatan & penutupan root window jika display tersedia
            try:
                root = tk.Tk()
                root.withdraw()
                root.update_idletasks()
                root.destroy()
            except tk.TclError:
                pass
            if marker_path:
                parent = os.path.dirname(os.path.abspath(marker_path))
                if parent:
                    os.makedirs(parent, exist_ok=True)
                with open(marker_path, "w", encoding="utf-8") as f:
                    f.write("OK\n")
            return 0
        except Exception as exc:
            if marker_path:
                try:
                    with open(marker_path, "w", encoding="utf-8") as f:
                        f.write(f"FAIL: {exc}\n")
                except OSError:
                    pass
            return 1

    return None


def launch_gui() -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    class ScrollableFrame(ttk.Frame):
        """Area konten yang otomatis dapat di-scroll dengan mouse wheel."""

        def __init__(self, master: tk.Widget, bg: str = BG):
            super().__init__(master, style="Main.TFrame")
            self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
            self.vbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
            self.inner = ttk.Frame(self.canvas, style="Main.TFrame")
            self.win_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
            self.canvas.configure(yscrollcommand=self.vbar.set)
            self.canvas.pack(side="left", fill="both", expand=True)
            self.vbar.pack(side="right", fill="y")

            self.inner.bind("<Configure>", self._on_inner_configure)
            self.canvas.bind("<Configure>", self._on_canvas_configure)
            self.canvas.bind("<Enter>", self._bind_wheel)
            self.canvas.bind("<Leave>", self._unbind_wheel)

        def _on_inner_configure(self, _event: Any) -> None:
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))

        def _on_canvas_configure(self, event: Any) -> None:
            self.canvas.itemconfigure(self.win_id, width=event.width)

        def _on_wheel(self, event: Any) -> None:
            if getattr(event, "num", None) == 4:
                self.canvas.yview_scroll(-1, "units")
            elif getattr(event, "num", None) == 5:
                self.canvas.yview_scroll(1, "units")
            elif getattr(event, "delta", 0):
                step = -1 if event.delta > 0 else 1
                self.canvas.yview_scroll(step, "units")

        def _bind_wheel(self, _event: Any) -> None:
            self.canvas.bind_all("<MouseWheel>", self._on_wheel)
            self.canvas.bind_all("<Button-4>", self._on_wheel)
            self.canvas.bind_all("<Button-5>", self._on_wheel)

        def _unbind_wheel(self, _event: Any) -> None:
            self.canvas.unbind_all("<MouseWheel>")
            self.canvas.unbind_all("<Button-4>")
            self.canvas.unbind_all("<Button-5>")

        def scroll_top(self) -> None:
            self.canvas.yview_moveto(0)

    class TemplateDialog(tk.Toplevel):
        """Modal Tambah / Edit Template Fixed-Width untuk Modul 8 & 9."""

        def __init__(
            self,
            parent: tk.Widget,
            title: str,
            group_id: str = "",
            ginfo: Optional[Dict[str, Any]] = None,
            edit_mode: bool = False,
            existing_ids: Optional[List[str]] = None,
        ):
            super().__init__(parent)
            self.title(title)
            self.configure(bg=BG)
            self.geometry("680x560")
            self.minsize(580, 480)
            self.transient(parent)
            self.edit_mode = edit_mode
            self.existing_ids = {str(x).strip().upper() for x in (existing_ids or [])}
            self.result: Optional[Tuple[str, Dict[str, Any]]] = None

            self.gid_var = tk.StringVar(value=group_id)
            self.name_var = tk.StringVar(value=(ginfo or {}).get("nama_group", ""))
            self.desc_var = tk.StringVar(value=(ginfo or {}).get("keterangan", ""))
            self.rules: List[Dict[str, Any]] = [
                dict(r) for r in (ginfo or {}).get("kolom_rules", [])
            ]

            body = ttk.Frame(self, style="Main.TFrame", padding=16)
            body.pack(fill="both", expand=True)

            # Pin bar tombol Simpan / Batal DI BAWAH terlebih dahulu agar tidak pernah terpotong
            btns = ttk.Frame(body, style="Main.TFrame")
            btns.pack(side="bottom", fill="x", pady=(12, 0))
            self.total_len_var = tk.StringVar(value="Total panjang: 0 karakter")
            ttk.Label(btns, textvariable=self.total_len_var, style="MainMuted.TLabel").pack(side="left")
            ttk.Button(btns, text="Batal", command=self.destroy).pack(side="right", padx=(6, 0))
            ttk.Button(btns, text="Simpan Template", style="Accent.TButton", command=self._save).pack(side="right")

            form = ttk.Frame(body, style="Card.TFrame", padding=12)
            form.pack(fill="x", pady=(0, 10))
            form.columnconfigure(1, weight=1)

            ttk.Label(form, text="Group ID *", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 8))
            gid_entry = ttk.Entry(form, textvariable=self.gid_var, state="disabled" if edit_mode else "normal")
            gid_entry.grid(row=0, column=1, sticky="ew", pady=4)

            ttk.Label(form, text="Nama Group *", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 8))
            name_entry = ttk.Entry(form, textvariable=self.name_var)
            name_entry.grid(row=1, column=1, sticky="ew", pady=4)

            ttk.Label(form, text="Keterangan", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4, padx=(0, 8))
            ttk.Entry(form, textvariable=self.desc_var).grid(row=2, column=1, sticky="ew", pady=4)

            # Daftar kolom rule
            rcard = ttk.Frame(body, style="Card.TFrame", padding=12)
            rcard.pack(fill="both", expand=True)
            ttk.Label(rcard, text="Daftar Potongan Kolom (Urut Sesuai Posisi Karakter)", style="Section.TLabel").pack(anchor="w", pady=(0, 6))

            add_bar = ttk.Frame(rcard, style="Card.TFrame")
            add_bar.pack(side="bottom", fill="x", pady=(8, 0))
            add_bar.columnconfigure(1, weight=1)

            self.col_name_var = tk.StringVar()
            self.col_len_var = tk.StringVar(value="10")
            ttk.Label(add_bar, text="Nama Kolom:", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=2)
            col_entry = ttk.Entry(add_bar, textvariable=self.col_name_var)
            col_entry.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=2)
            ttk.Label(add_bar, text="Panjang:", style="Card.TLabel").grid(row=0, column=2, sticky="w", padx=(0, 6), pady=2)
            len_entry = ttk.Entry(add_bar, textvariable=self.col_len_var, width=8)
            len_entry.grid(row=0, column=3, sticky="w", padx=(0, 8), pady=2)
            ttk.Button(add_bar, text="+ Tambah", style="Accent.TButton", command=self._add_rule).grid(row=0, column=4, sticky="e", pady=2)

            act_bar = ttk.Frame(rcard, style="Card.TFrame")
            act_bar.pack(side="bottom", fill="x", pady=(6, 0))
            ttk.Label(act_bar, text="Tips: Tekan Enter di kolom panjang untuk tambah cepat.", style="CardMuted.TLabel").pack(side="left")
            ttk.Button(act_bar, text="Hapus Dipilih", command=self._del_rule).pack(side="right")

            tree_wrap = ttk.Frame(rcard, style="Card.TFrame")
            tree_wrap.pack(fill="both", expand=True)
            cols = ("urutan", "kolom", "length")
            self.tree = ttk.Treeview(tree_wrap, columns=cols, show="headings", height=6)
            self.tree.heading("urutan", text="Urutan")
            self.tree.heading("kolom", text="Nama Kolom")
            self.tree.heading("length", text="Panjang")
            self.tree.column("urutan", width=70, anchor="center")
            self.tree.column("kolom", width=320, anchor="w")
            self.tree.column("length", width=90, anchor="center")
            sb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
            self.tree.configure(yscrollcommand=sb.set)
            self.tree.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")

            col_entry.bind("<Return>", lambda _e: self._add_rule())
            len_entry.bind("<Return>", lambda _e: self._add_rule())
            self.bind("<Escape>", lambda _e: self.destroy())

            self._refresh_tree()
            # Posisikan di tengah jendela utama & aktifkan modal grab setelah semua widget selesai
            self.update_idletasks()
            try:
                px = parent.winfo_rootx() + max(0, (parent.winfo_width() - self.winfo_width()) // 2)
                py = parent.winfo_rooty() + max(0, (parent.winfo_height() - self.winfo_height()) // 2)
                self.geometry(f"+{px}+{py}")
            except tk.TclError:
                pass
            self.lift()
            self.grab_set()
            (name_entry if edit_mode else gid_entry).focus_set()

        def _refresh_tree(self) -> None:
            for item in self.tree.get_children():
                self.tree.delete(item)
            total = 0
            for idx, r in enumerate(self.rules, 1):
                r["urutan"] = idx
                total += int(r["length"])
                self.tree.insert("", "end", values=(idx, r["kolom"], r["length"]))
            self.total_len_var.set(f"Total panjang: {total} karakter ({len(self.rules)} kolom)")

        def _add_rule(self) -> bool:
            name = self.col_name_var.get().strip()
            if not name:
                messagebox.showwarning("Input Kurang", "Nama kolom tidak boleh kosong.", parent=self)
                return False
            try:
                length = int(self.col_len_var.get().strip())
                if length <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Input Salah", "Panjang karakter harus angka bulat > 0.", parent=self)
                return False
            self.rules.append({"urutan": len(self.rules) + 1, "kolom": name, "length": length})
            self.col_name_var.set("")
            self._refresh_tree()
            return True

        def _del_rule(self) -> None:
            sel = self.tree.selection()
            if not sel:
                return
            idx = self.tree.index(sel[0])
            if 0 <= idx < len(self.rules):
                self.rules.pop(idx)
                self._refresh_tree()

        def _save(self) -> None:
            gid = self.gid_var.get().strip().upper()
            gname = self.name_var.get().strip()
            if not gid or not gname:
                messagebox.showwarning("Input Kurang", "Group ID dan Nama Group wajib diisi.", parent=self)
                return
            if not self.edit_mode and gid in self.existing_ids:
                messagebox.showwarning("Group ID Sudah Ada", f"Group ID '{gid}' sudah terdaftar. Gunakan ID lain atau klik Edit.", parent=self)
                return
            # Jika pengguna sudah mengetik nama kolom tapi lupa klik "+ Tambah", otomatis tambahkan
            if self.col_name_var.get().strip():
                if not self._add_rule():
                    return
            if not self.rules:
                messagebox.showwarning("Input Kurang", "Tambahkan minimal 1 aturan kolom terlebih dahulu.", parent=self)
                return
            self.result = (
                gid,
                {
                    "nama_group": gname,
                    "keterangan": self.desc_var.get().strip(),
                    "kolom_rules": [dict(r) for r in self.rules],
                },
            )
            self.destroy()

    class TemplateNameDialog(tk.Toplevel):
        """Modal ringan bertema gelap untuk memberi nama template aturan Modul 3."""

        def __init__(self, parent: tk.Widget, title: str, initial: str = ""):
            super().__init__(parent)
            self.title(title)
            self.configure(bg=BG)
            self.geometry("420x160")
            self.resizable(False, False)
            self.transient(parent)
            self.result: Optional[str] = None
            self.name_var = tk.StringVar(value=initial)

            body = ttk.Frame(self, style="Main.TFrame", padding=16)
            body.pack(fill="both", expand=True)

            btns = ttk.Frame(body, style="Main.TFrame")
            btns.pack(side="bottom", fill="x", pady=(12, 0))
            ttk.Button(btns, text="Batal", command=self.destroy).pack(side="right", padx=(6, 0))
            ttk.Button(btns, text="Simpan", style="Accent.TButton", command=self._submit).pack(side="right")

            card = ttk.Frame(body, style="Card.TFrame", padding=12)
            card.pack(fill="both", expand=True)
            ttk.Label(card, text="Nama Template Validasi:", style="Card.TLabel").pack(anchor="w", pady=(0, 6))
            ent = ttk.Entry(card, textvariable=self.name_var)
            ent.pack(fill="x")
            ent.bind("<Return>", lambda _e: self._submit())
            self.bind("<Escape>", lambda _e: self.destroy())

            self.update_idletasks()
            try:
                px = parent.winfo_rootx() + max(0, (parent.winfo_width() - self.winfo_width()) // 2)
                py = parent.winfo_rooty() + max(0, (parent.winfo_height() - self.winfo_height()) // 2)
                self.geometry(f"+{px}+{py}")
            except tk.TclError:
                pass
            self.lift()
            self.grab_set()
            ent.focus_set()

        def _submit(self) -> None:
            name = self.name_var.get().strip()
            if not name:
                messagebox.showwarning("Nama Kosong", "Masukkan nama template terlebih dahulu.", parent=self)
                return
            self.result = name
            self.destroy()

    class DataWorkstationGUI:
        """Aplikasi desktop utama Data Processing Workstation v2.0 GUI."""

        def __init__(self, root: tk.Tk):
            self.root = root
            self.root.title(APP_TITLE)
            self.root.geometry("1220x780")
            self.root.minsize(1020, 660)
            self.root.configure(bg=BG)

            self.msg_queue: "queue.Queue[Tuple[Any, ...]]" = queue.Queue()
            self.cancel_event = threading.Event()
            self.worker_thread: Optional[threading.Thread] = None
            self.task_started_at: Optional[float] = None
            self.last_output_dir: str = os.getcwd()
            self.is_busy = False

            # State modul 3 (rules per sheet + template tersimpan)
            self.m3_sheets: Dict[str, List[str]] = {}
            self.m3_rules: Dict[str, Dict[str, Any]] = {}
            self.m3_ref_sheets: Dict[str, List[str]] = {}
            self.m3_last_result: Optional[Dict[str, Any]] = None
            self.m3_templates: Dict[str, Dict[str, Any]] = {}
            self.m3_templates_path: str = eng.get_default_config_path(eng.VALIDATOR_TEMPLATES_FILENAME)

            # State modul 5 & 6 untuk ekspor
            self.m5_last_result: Optional[Dict[str, Any]] = None
            self.m6_last_result: Optional[Dict[str, Any]] = None

            # State modul 8 & 9 (template config_master.xlsx)
            self.master_config: Dict[str, Dict[str, Any]] = {}
            self.active_config_path: str = eng.get_default_config_path()
            self.template_sync_callbacks: List[Callable[[], None]] = []

            self._configure_styles()
            self._build_shell()

            self.modules: Dict[str, Tuple[str, str, ttk.Frame]] = {}
            self.nav_buttons: Dict[str, tk.Button] = {}
            self._register_nav_and_pages()
            self.show_page("home")

            self.root.after(60, self._poll_queue)
            self.root.after(250, self._tick_timer)

        def _configure_styles(self) -> None:
            style = ttk.Style()
            try:
                style.theme_use("clam")
            except tk.TclError:
                pass

            base_font = ("Segoe UI", 9) if sys.platform.startswith("win") else ("DejaVu Sans", 9)
            title_font = ("Segoe UI", 14, "bold") if sys.platform.startswith("win") else ("DejaVu Sans", 14, "bold")
            sec_font = ("Segoe UI", 10, "bold") if sys.platform.startswith("win") else ("DejaVu Sans", 10, "bold")
            mono_font = ("Consolas", 9) if sys.platform.startswith("win") else ("DejaVu Sans Mono", 9)
            self.mono_font = mono_font

            style.configure(".", background=BG, foreground=TEXT, font=base_font)
            style.configure("Main.TFrame", background=BG)
            style.configure("Panel.TFrame", background=PANEL)
            style.configure("Card.TFrame", background=CARD, relief="flat")
            style.configure("CardAlt.TFrame", background=CARD_ALT, relief="flat")

            style.configure("HeaderTitle.TLabel", background=PANEL, foreground=TEXT, font=title_font)
            style.configure("HeaderSub.TLabel", background=PANEL, foreground=MUTED, font=base_font)
            style.configure("Card.TLabel", background=CARD, foreground=TEXT)
            style.configure("CardMuted.TLabel", background=CARD, foreground=MUTED)
            style.configure("Section.TLabel", background=CARD, foreground=ACCENT, font=sec_font)
            style.configure("MainMuted.TLabel", background=BG, foreground=MUTED)
            style.configure("Status.TLabel", background=PANEL, foreground=MUTED)

            style.configure("TCheckbutton", background=CARD, foreground=TEXT)
            style.map("TCheckbutton", background=[("active", CARD)])
            style.configure("TRadiobutton", background=CARD, foreground=TEXT)
            style.map("TRadiobutton", background=[("active", CARD)])

            style.configure(
                "TEntry",
                fieldbackground=CARD_ALT,
                foreground=TEXT,
                insertcolor=TEXT,
                bordercolor=BORDER,
                padding=5,
            )
            style.configure(
                "TCombobox",
                fieldbackground=CARD_ALT,
                background=CARD_ALT,
                foreground=TEXT,
                arrowcolor=ACCENT,
                bordercolor=BORDER,
                padding=4,
            )
            style.map(
                "TCombobox",
                fieldbackground=[("readonly", CARD_ALT)],
                foreground=[("readonly", TEXT)],
                selectbackground=[("readonly", CARD_ALT)],
                selectforeground=[("readonly", TEXT)],
            )

            style.configure(
                "TButton",
                background=CARD_ALT,
                foreground=TEXT,
                bordercolor=BORDER,
                padding=(10, 6),
            )
            style.map(
                "TButton",
                background=[("active", BORDER), ("disabled", PANEL)],
                foreground=[("disabled", MUTED)],
            )
            style.configure(
                "Accent.TButton",
                background=ACCENT,
                foreground="#071014",
                font=(base_font[0], base_font[1], "bold"),
                bordercolor=ACCENT,
                padding=(12, 6),
            )
            style.map(
                "Accent.TButton",
                background=[("active", ACCENT_DARK), ("disabled", BORDER)],
                foreground=[("active", "#ffffff"), ("disabled", MUTED)],
            )
            style.configure(
                "Danger.TButton",
                background="#492329",
                foreground=ERR,
                bordercolor=ERR,
                padding=(10, 6),
            )
            style.map("Danger.TButton", background=[("active", "#632d35")])

            style.configure(
                "Treeview",
                background=CARD_ALT,
                foreground=TEXT,
                fieldbackground=CARD_ALT,
                bordercolor=BORDER,
                rowheight=24,
            )
            style.configure(
                "Treeview.Heading",
                background=PANEL,
                foreground=ACCENT,
                font=(base_font[0], base_font[1], "bold"),
                relief="flat",
            )
            style.map(
                "Treeview",
                background=[("selected", "#194350")],
                foreground=[("selected", "#ffffff")],
            )
            style.configure(
                "TNotebook",
                background=CARD,
                bordercolor=BORDER,
            )
            style.configure(
                "TNotebook.Tab",
                background=CARD_ALT,
                foreground=MUTED,
                padding=(10, 5),
            )
            style.map(
                "TNotebook.Tab",
                background=[("selected", ACCENT)],
                foreground=[("selected", "#071014")],
            )
            style.configure(
                "Horizontal.TProgressbar",
                troughcolor=CARD_ALT,
                background=ACCENT,
                bordercolor=BORDER,
                lightcolor=ACCENT,
                darkcolor=ACCENT,
            )

        def _build_shell(self) -> None:
            container = ttk.Frame(self.root, style="Main.TFrame")
            container.pack(fill="both", expand=True)

            # Sidebar kiri
            self.sidebar = tk.Frame(container, bg=PANEL, width=235, bd=0, highlightthickness=1, highlightbackground=BORDER)
            self.sidebar.pack(side="left", fill="y")
            self.sidebar.pack_propagate(False)

            brand = tk.Frame(self.sidebar, bg=PANEL, padx=14, pady=14)
            brand.pack(fill="x")
            tk.Label(brand, text="WORKSTATION", bg=PANEL, fg=ACCENT, font=("Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans", 12, "bold")).pack(anchor="w")
            tk.Label(brand, text=f"{eng.APP_VERSION} • Fast Engine", bg=PANEL, fg=MUTED, font=("Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans", 8)).pack(anchor="w", pady=(1, 0))

            tk.Frame(self.sidebar, bg=BORDER, height=1).pack(fill="x", padx=10, pady=(0, 6))

            self.nav_holder = tk.Frame(self.sidebar, bg=PANEL)
            self.nav_holder.pack(fill="both", expand=True, padx=6)

            # Status dependensi di bawah sidebar
            dep_box = tk.Frame(self.sidebar, bg=CARD, padx=10, pady=8, highlightthickness=1, highlightbackground=BORDER)
            dep_box.pack(fill="x", padx=10, pady=10)
            tk.Label(
                dep_box,
                text=f"calamine (Rust): {'OK' if eng.CALAMINE_AVAILABLE else 'OFF'}",
                bg=CARD,
                fg=OK if eng.CALAMINE_AVAILABLE else WARN,
                font=(self.mono_font[0], 8),
            ).pack(anchor="w")
            tk.Label(
                dep_box,
                text=f"xlsxwriter: {'OK' if eng.XLSXWRITER_AVAILABLE else 'OFF'}",
                bg=CARD,
                fg=OK if eng.XLSXWRITER_AVAILABLE else WARN,
                font=(self.mono_font[0], 8),
            ).pack(anchor="w")
            tk.Label(
                dep_box,
                text=f"cryptography: {'OK' if eng.CRYPTO_AVAILABLE else 'MISSING'}",
                bg=CARD,
                fg=OK if eng.CRYPTO_AVAILABLE else ERR,
                font=(self.mono_font[0], 8),
            ).pack(anchor="w")
            tk.Label(
                dep_box,
                text=eng.COPYRIGHT_TEXT,
                bg=CARD,
                fg=MUTED,
                font=(self.mono_font[0], 7),
            ).pack(anchor="w", pady=(4, 0))

            # Area kanan (header + content + status bar)
            right = ttk.Frame(container, style="Main.TFrame")
            right.pack(side="left", fill="both", expand=True)

            self.header = tk.Frame(right, bg=PANEL, padx=20, pady=12, highlightthickness=1, highlightbackground=BORDER)
            self.header.pack(fill="x")
            self.hdr_title_var = tk.StringVar(value="Dashboard")
            self.hdr_sub_var = tk.StringVar(value="")
            ttk.Label(self.header, textvariable=self.hdr_title_var, style="HeaderTitle.TLabel").pack(anchor="w")
            ttk.Label(self.header, textvariable=self.hdr_sub_var, style="HeaderSub.TLabel").pack(anchor="w", pady=(2, 0))

            self.scroll_area = ScrollableFrame(right, bg=BG)
            self.scroll_area.pack(fill="both", expand=True)
            self.page_container = self.scroll_area.inner

            # Status bar bawah
            self.status_bar = tk.Frame(right, bg=PANEL, padx=16, pady=8, highlightthickness=1, highlightbackground=BORDER)
            self.status_bar.pack(fill="x", side="bottom")

            self.status_var = tk.StringVar(value="Siap digunakan. Semua proses berjalan 100% offline di komputer Anda.")
            self.timer_var = tk.StringVar(value="")
            self.progress_var = tk.DoubleVar(value=0.0)

            ttk.Label(self.status_bar, textvariable=self.status_var, style="Status.TLabel").pack(side="left", padx=(0, 12))
            self.open_out_btn = ttk.Button(
                self.status_bar,
                text="Buka Folder Output",
                command=lambda: open_folder_in_os(self.last_output_dir),
            )
            self.open_out_btn.pack(side="right", padx=(6, 0))
            self.cancel_btn = ttk.Button(
                self.status_bar,
                text="Batal",
                style="Danger.TButton",
                command=self._cancel_active_task,
                state="disabled",
            )
            self.cancel_btn.pack(side="right", padx=(6, 0))
            ttk.Label(self.status_bar, textvariable=self.timer_var, style="Status.TLabel", width=10).pack(side="right", padx=(6, 0))
            self.progressbar = ttk.Progressbar(
                self.status_bar,
                variable=self.progress_var,
                maximum=100,
                length=180,
                mode="determinate",
            )
            self.progressbar.pack(side="right", padx=(6, 4))

        def _make_card(self, parent: tk.Widget, title: str = "", pady: Tuple[int, int] = (0, 12)) -> ttk.Frame:
            outer = tk.Frame(parent, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
            outer.pack(fill="x", padx=18, pady=pady)
            inner = ttk.Frame(outer, style="Card.TFrame", padding=14)
            inner.pack(fill="both", expand=True)
            if title:
                ttk.Label(inner, text=title, style="Section.TLabel").pack(anchor="w", pady=(0, 8))
            return inner

        def _browse_file(self, var: tk.StringVar, filetypes: Optional[List[Tuple[str, str]]] = None, on_pick: Optional[Callable[[str], None]] = None) -> None:
            fts = filetypes or [
                ("Data Files", "*.xlsx *.xlsm *.xlsb *.xls *.ods *.csv *.txt *.dat *.prn"),
                ("Spreadsheet (Excel/ODS)", "*.xlsx *.xlsm *.xlsb *.xls *.ods"),
                ("Text / CSV", "*.csv *.txt *.dat *.prn"),
                ("All Files", "*.*"),
            ]
            chosen = filedialog.askopenfilename(title="Pilih File", filetypes=fts)
            if chosen:
                var.set(chosen)
                self.last_output_dir = os.path.dirname(chosen) or self.last_output_dir
                if on_pick:
                    on_pick(chosen)

        def _browse_dir(self, var: tk.StringVar) -> None:
            chosen = filedialog.askdirectory(title="Pilih Folder")
            if chosen:
                var.set(chosen)
                self.last_output_dir = chosen

        def _add_file_row(
            self,
            parent: tk.Widget,
            label: str,
            var: tk.StringVar,
            row: int,
            is_dir: bool = False,
            on_pick: Optional[Callable[[str], None]] = None,
            filetypes: Optional[List[Tuple[str, str]]] = None,
        ) -> None:
            ttk.Label(parent, text=label, style="Card.TLabel").grid(row=row, column=0, sticky="w", pady=4, padx=(0, 10))
            ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky="ew", pady=4)
            cmd = (lambda: self._browse_dir(var)) if is_dir else (lambda: self._browse_file(var, filetypes=filetypes, on_pick=on_pick))
            ttk.Button(parent, text="Pilih...", command=cmd).grid(row=row, column=2, sticky="e", pady=4, padx=(8, 0))

        def _log_to_text(self, widget: tk.Text, content: str, clear: bool = True) -> None:
            widget.configure(state="normal")
            if clear:
                widget.delete("1.0", "end")
            widget.insert("end", content + ("\n" if not content.endswith("\n") else ""))
            widget.see("end")
            widget.configure(state="disabled")

        def _make_log_box(self, parent: tk.Widget, height: int = 8) -> tk.Text:
            frame = tk.Frame(parent, bg=CARD_ALT, highlightthickness=1, highlightbackground=BORDER)
            frame.pack(fill="both", expand=True)
            txt = tk.Text(
                frame,
                height=height,
                bg=CARD_ALT,
                fg=TEXT,
                insertbackground=TEXT,
                relief="flat",
                font=self.mono_font,
                wrap="word",
                state="disabled",
                padx=8,
                pady=8,
            )
            sb = ttk.Scrollbar(frame, orient="vertical", command=txt.yview)
            txt.configure(yscrollcommand=sb.set)
            txt.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")
            return txt

        def _register_nav_and_pages(self) -> None:
            items = [
                ("home", "Dashboard", "Ringkasan & akses cepat 12 fitur"),
                ("m1", "[1]  File Splitter", "Pecah file besar menjadi beberapa bagian"),
                ("m2", "[2]  Data Merger", "Gabungkan banyak file / 1 folder penuh"),
                ("m3", "[3]  Data Validator", "Audit lintas sheet (8 mesin aturan otomatis)"),
                ("m4", "[4]  File Converter", "Konversi silang Excel/ODS, CSV, TXT & JSON"),
                ("m5", "[5]  Data Profiler", "Cek kesehatan kolom (% terisi, unik, spasi)"),
                ("m6", "[6]  Data Searcher", "Cari kata kunci tanpa membuka dokumen"),
                ("m7", "[7]  Whitespace Clean", "Deteksi & bersihkan spasi sampah"),
                ("m8", "[8]  Fixed-Width Split", "Pecah string panjang per kolom (MID)"),
                ("m9", "[9]  Fixed-Width Build", "Gabung & padding kolom (CONCAT)"),
                ("m10", "[10] File Locker (AES)", "Enkripsi / dekripsi file secara aman"),
                ("m11", "[11] Data Comparator", "Bandingkan 2 file (Diff Added/Removed/Changed)"),
                ("m12", "[12] Dedupe & Filter", "Hapus duplikat & filter baris super cepat"),
            ]

            builders: Dict[str, Callable[[], ttk.Frame]] = {
                "home": self._build_home_page,
                "m1": self._build_m1_splitter,
                "m2": self._build_m2_merger,
                "m3": self._build_m3_validator,
                "m4": self._build_m4_converter,
                "m5": self._build_m5_profiler,
                "m6": self._build_m6_searcher,
                "m7": self._build_m7_sanitizer,
                "m8": self._build_m8_fw_splitter,
                "m9": self._build_m9_fw_builder,
                "m10": self._build_m10_locker,
                "m11": self._build_m11_comparator,
                "m12": self._build_m12_dedupe_filter,
            }

            for key, label, subtitle in items:
                if key in ("m8", "m11"):
                    tk.Frame(self.nav_holder, bg=BORDER, height=1).pack(fill="x", padx=6, pady=5)
                btn = tk.Button(
                    self.nav_holder,
                    text=label,
                    anchor="w",
                    bg=PANEL,
                    fg=TEXT,
                    activebackground=CARD_ALT,
                    activeforeground=ACCENT,
                    relief="flat",
                    bd=0,
                    padx=12,
                    pady=6,
                    font=("Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans", 9),
                    cursor="hand2",
                    command=lambda k=key: self.show_page(k),
                )
                btn.pack(fill="x", pady=1)
                self.nav_buttons[key] = btn
                frame = builders[key]()
                self.modules[key] = (label.strip(), subtitle, frame)

        def show_page(self, key: str) -> None:
            for k, (_t, _s, fr) in self.modules.items():
                fr.pack_forget()
                btn = self.nav_buttons[k]
                if k == key:
                    btn.configure(bg=CARD_ALT, fg=ACCENT, font=("Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans", 9, "bold"))
                else:
                    btn.configure(bg=PANEL, fg=TEXT, font=("Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans", 9))

            title, subtitle, frame = self.modules[key]
            self.hdr_title_var.set(title)
            self.hdr_sub_var.set(subtitle)
            frame.pack(fill="both", expand=True, pady=(14, 18))
            self.scroll_area.scroll_top()

        # =====================================================================
        # BACKGROUND WORKER ENGINE (ANTI-LAG / ANTI-NOT-RESPONDING)
        # =====================================================================
        def _run_light_bg(
            self,
            label: str,
            fn: Callable[[], Any],
            on_success: Callable[[Any], None],
            on_error: Optional[Callable[[str], None]] = None,
        ) -> None:
            """
            Menjalankan tugas ringan (inspect header, load referensi Enum) di thread background
            tanpa pernah memblokir mainloop Tkinter (anti Not Responding).
            """
            if not self.is_busy:
                self.status_var.set(label)

            def _worker() -> None:
                try:
                    res = fn()
                    self.msg_queue.put(("light_done", res, on_success))
                except Exception as exc:
                    self.msg_queue.put(("light_error", f"{exc}", on_error))

            threading.Thread(target=_worker, daemon=True).start()

        def _run_bg(
            self,
            label: str,
            fn: Callable[[Callable[[int, int, str], None], threading.Event], Any],
            on_success: Callable[[Any], None],
            on_error: Optional[Callable[[str], None]] = None,
            indeterminate: bool = False,
        ) -> None:
            if self.is_busy:
                messagebox.showinfo("Sedang Memproses", "Tunggu proses saat ini selesai atau tekan tombol Batal.")
                return
            self.is_busy = True
            self._pb_is_indeterminate = indeterminate
            self.cancel_event.clear()
            self.task_started_at = time.perf_counter()
            self.status_var.set(label)
            self.cancel_btn.configure(state="normal")
            if indeterminate:
                self.progressbar.configure(mode="indeterminate")
                self.progressbar.start(12)
            else:
                self.progressbar.configure(mode="determinate")
                self.progress_var.set(0.0)

            last_emit = [0.0]

            def _progress_cb(cur: int, tot: int, msg: str) -> None:
                now = time.perf_counter()
                if cur < tot and (now - last_emit[0]) < 0.08:
                    return
                last_emit[0] = now
                self.msg_queue.put(("progress", cur, tot, msg))

            def _worker() -> None:
                try:
                    res = fn(_progress_cb, self.cancel_event)
                    self.msg_queue.put(("done", res, on_success))
                except eng.OperationCancelled as exc:
                    self.msg_queue.put(("cancelled", str(exc)))
                except Exception as exc:
                    self.msg_queue.put(("error", f"{exc}", on_error, traceback.format_exc()))

            self.worker_thread = threading.Thread(target=_worker, daemon=True)
            self.worker_thread.start()

        def _cancel_active_task(self) -> None:
            if self.is_busy:
                self.cancel_event.set()
                self.status_var.set("Membatalkan proses...")
                self.cancel_btn.configure(state="disabled")

        def _finish_task(self) -> None:
            self.is_busy = False
            self._pb_is_indeterminate = False
            self.task_started_at = None
            self.cancel_btn.configure(state="disabled")
            self.progressbar.stop()
            self.progressbar.configure(mode="determinate")

        def _poll_queue(self) -> None:
            latest_progress: Optional[Tuple[int, int, str]] = None
            try:
                while True:
                    msg = self.msg_queue.get_nowait()
                    kind = msg[0]
                    if kind == "progress":
                        latest_progress = (msg[1], msg[2], msg[3])
                    elif kind == "light_done":
                        _, res, cb = msg
                        cb(res)
                    elif kind == "light_error":
                        _, err_text, err_cb = msg
                        if not self.is_busy:
                            self.status_var.set(f"Error: {err_text}")
                        if err_cb:
                            err_cb(err_text)
                        else:
                            messagebox.showerror("Gagal Memuat", err_text)
                    elif kind == "done":
                        latest_progress = None
                        _, res, cb = msg
                        self._finish_task()
                        self.progress_var.set(100.0)
                        cb(res)
                    elif kind == "cancelled":
                        latest_progress = None
                        _, text = msg
                        self._finish_task()
                        self.progress_var.set(0.0)
                        self.status_var.set(text)
                    elif kind == "error":
                        latest_progress = None
                        _, err_text, err_cb, _tb = msg
                        self._finish_task()
                        self.progress_var.set(0.0)
                        self.status_var.set(f"Error: {err_text}")
                        if err_cb:
                            err_cb(err_text)
                        else:
                            messagebox.showerror("Terjadi Kesalahan", err_text)
            except queue.Empty:
                pass

            if latest_progress is not None and self.is_busy:
                cur, tot, text = latest_progress
                if tot > 0:
                    if getattr(self, "_pb_is_indeterminate", False):
                        self.progressbar.stop()
                        self.progressbar.configure(mode="determinate")
                        self._pb_is_indeterminate = False
                    self.progress_var.set(min(100.0, (cur / tot) * 100.0))
                self.status_var.set(text)

            self.root.after(60, self._poll_queue)

        def _tick_timer(self) -> None:
            if self.is_busy and self.task_started_at is not None:
                el = time.perf_counter() - self.task_started_at
                self.timer_var.set(f"{el:.1f} dtk")
            self.root.after(250, self._tick_timer)

        def _parse_fmt(self, label_or_code: str) -> str:
            for code, lbl in FORMAT_LABELS.items():
                if label_or_code == lbl or label_or_code == code:
                    return code
            return "XLSX"

        # =====================================================================
        # DASHBOARD
        # =====================================================================
        def _build_home_page(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")

            hero = self._make_card(page, f"Selamat Datang — Edisi GUI Desktop ({eng.APP_VERSION})")
            ttk.Label(
                hero,
                text=(
                    "12 utilitas pengolahan data kini berjalan dengan Rust Calamine Engine (membaca .xlsx/.xls/.xlsb/.ods 10–40x lebih cepat)\n"
                    "dan XlsxWriter constant-memory streaming. Seluruh pemindaian file, referensi Enum/LOV, dan eksekusi berjalan 100% di\n"
                    "background thread agar antarmuka selalu mulus dan bebas 'Not Responding' meski mengolah ratusan ribu baris."
                ),
                style="Card.TLabel",
                justify="left",
            ).pack(anchor="w")

            pills = ttk.Frame(hero, style="Card.TFrame")
            pills.pack(anchor="w", pady=(10, 0))
            for txt, color in (
                ("100% Gratis & Full Akses", OK),
                ("100% Offline", ACCENT),
                ("Rust Calamine + XlsxWriter", WARN),
                ("Anti-Lag Async GUI", OK),
                ("Support .XLS / .XLSB / .ODS", ACCENT),
            ):
                tk.Label(pills, text=txt, bg=CARD_ALT, fg=color, padx=10, pady=4, font=(self.mono_font[0], 8, "bold")).pack(side="left", padx=(0, 8))

            grid_card = self._make_card(page, "Pilih Modul Cepat (12 Modul)")
            grid = ttk.Frame(grid_card, style="Card.TFrame")
            grid.pack(fill="x")
            for c in range(2):
                grid.columnconfigure(c, weight=1, uniform="cards")

            cards = [
                ("m1", "[1] File Splitter", "Pecah file ratusan ribu baris jadi beberapa file rapi."),
                ("m2", "[2] Data Merger", "Gabungkan banyak file, per prefix, atau 1 folder penuh."),
                ("m3", "[3] Data Validator (Unggulan)", "Audit lintas sheet 8 mesin + Enum multi-kolom presisi."),
                ("m4", "[4] File Converter", "Konversi silang Excel/XLS/XLSB/ODS, CSV, TXT & JSON."),
                ("m5", "[5] Data Profiler", "Medical check-up kolom: % terisi, unik, spasi ekstra."),
                ("m6", "[6] Data Searcher", "Cari transaksi spesifik cepat + ekspor hasil ke Excel."),
                ("m7", "[7] Whitespace Sanitizer", "Deteksi & bersihkan spasi sampah kiri/kanan."),
                ("m8", "[8] Fixed-Width Splitter (MID)", "Pecah log teks presisi pakai template master."),
                ("m9", "[9] Fixed-Width Builder (CONCAT)", "Susun & padding kolom menjadi string fixed-width."),
                ("m10", "[10] File Locker (AES)", "Kunci & buka file rahasia dengan PBKDF2 + Fernet."),
                ("m11", "[11] Data Comparator (Diff) — BARU", "Bandingkan 2 file: temukan Added, Removed & Changed."),
                ("m12", "[12] Deduplicator & Filter — BARU", "Hapus baris duplikat & filter data cepat tanpa Excel."),
            ]
            for idx, (key, title, desc) in enumerate(cards):
                r, c = divmod(idx, 2)
                box = tk.Frame(grid, bg=CARD_ALT, highlightthickness=1, highlightbackground=BORDER, padx=12, pady=10, cursor="hand2")
                box.grid(row=r, column=c, sticky="ew", padx=5, pady=5)
                lbl_t = tk.Label(box, text=title, bg=CARD_ALT, fg=ACCENT, font=("Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans", 10, "bold"), anchor="w", cursor="hand2")
                lbl_t.pack(anchor="w")
                lbl_d = tk.Label(box, text=desc, bg=CARD_ALT, fg=MUTED, anchor="w", cursor="hand2")
                lbl_d.pack(anchor="w", pady=(2, 0))
                for w in (box, lbl_t, lbl_d):
                    w.bind("<Button-1>", lambda _e, k=key: self.show_page(k))

            return page

        # =====================================================================
        # MODUL 1: FILE SPLITTER
        # =====================================================================
        def _build_m1_splitter(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "Pengaturan Pecah File")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar()
            header_var = tk.BooleanVar(value=True)
            chunk_var = tk.StringVar(value="5000")
            fmt_var = tk.StringVar(value=FORMAT_LABELS["XLSX"])
            prefix_var = tk.StringVar(value="hasil_pecah")
            out_dir_var = tk.StringVar(value=os.getcwd())

            def _load_sheets(path: str) -> None:
                hdr = header_var.get()

                def _on_ok(info: Dict[str, List[str]]) -> None:
                    names = list(info.keys())
                    sheet_cb["values"] = names
                    if names:
                        sheet_var.set(names[0])
                    if not out_dir_var.get() or out_dir_var.get() == os.getcwd():
                        out_dir_var.set(os.path.dirname(path))
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_on_ok,
                )

            self._add_file_row(grid, "File Sumber", in_var, 0, on_pick=_load_sheets)
            ttk.Label(grid, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            sheet_cb = ttk.Combobox(grid, textvariable=sheet_var, state="readonly")
            sheet_cb.grid(row=1, column=1, sticky="ew", pady=4)
            ttk.Checkbutton(grid, text="Baris pertama adalah Header", variable=header_var, command=lambda: in_var.get() and _load_sheets(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))

            ttk.Label(grid, text="Baris per File", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            ttk.Entry(grid, textvariable=chunk_var, width=18).grid(row=2, column=1, sticky="w", pady=4)

            ttk.Label(grid, text="Format Output", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
            ttk.Combobox(grid, textvariable=fmt_var, values=list(FORMAT_LABELS.values()), state="readonly").grid(row=3, column=1, sticky="ew", pady=4)

            ttk.Label(grid, text="Prefix Nama File", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
            ttk.Entry(grid, textvariable=prefix_var).grid(row=4, column=1, sticky="ew", pady=4)

            self._add_file_row(grid, "Folder Output", out_dir_var, 5, is_dir=True)

            out_card = self._make_card(page, "Hasil Eksekusi")
            log_box = self._make_log_box(out_card, height=9)

            def _run() -> None:
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                try:
                    chunk = int(chunk_var.get().strip())
                except ValueError:
                    messagebox.showwarning("Input Salah", "Jumlah baris per file harus berupa angka.")
                    return
                out_dir = out_dir_var.get().strip() or os.path.dirname(path)
                self.last_output_dir = out_dir
                fmt = self._parse_fmt(fmt_var.get())
                sname = sheet_var.get().strip() or None
                prefix = prefix_var.get().strip()
                hdr = header_var.get()

                self._run_bg(
                    "Memecah file...",
                    lambda cb, ev: eng.split_file(path, sname, chunk, fmt, out_dir, prefix, has_header=hdr, progress_cb=cb, cancel_event=ev),
                    on_success=lambda r: (
                        self.status_var.set(f"Selesai! {r['parts']} file dibuat dalam {r['elapsed']:.2f} dtk."),
                        self._log_to_text(
                            log_box,
                            f"[OK] Total baris : {r['total_rows']:,}\n"
                            f"[OK] Jumlah file : {r['parts']}\n"
                            f"[OK] Waktu proses: {r['elapsed']:.2f} detik\n"
                            f"[OK] Folder      : {r['output_dir']}\n\n"
                            + "\n".join(f"  - {os.path.basename(f)}" for f in r["files"]),
                        ),
                    ),
                )

            ttk.Button(card, text="Pecah File Sekarang", style="Accent.TButton", command=_run).pack(anchor="e", pady=(10, 0))
            return page

        # =====================================================================
        # MODUL 2: DATA MERGER
        # =====================================================================
        def _build_m2_merger(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "Sumber File yang Akan Digabungkan")

            mode_var = tk.StringVar(value="folder")
            folder_var = tk.StringVar(value=os.getcwd())
            prefix_match_var = tk.StringVar()
            has_hdr_var = tk.BooleanVar(value=True)
            fmt_var = tk.StringVar(value=FORMAT_LABELS["XLSX"])
            out_name_var = tk.StringVar(value="master_gabungan")
            out_dir_var = tk.StringVar(value=os.getcwd())
            manual_files: List[str] = []

            mode_bar = ttk.Frame(card, style="Card.TFrame")
            mode_bar.pack(fill="x", pady=(0, 8))
            ttk.Radiobutton(mode_bar, text="Seluruh Isi Folder", value="folder", variable=mode_var).pack(side="left", padx=(0, 14))
            ttk.Radiobutton(mode_bar, text="Filter Prefix Nama File", value="prefix", variable=mode_var).pack(side="left", padx=(0, 14))
            ttk.Radiobutton(mode_bar, text="Pilih File Manual", value="manual", variable=mode_var).pack(side="left")

            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)
            self._add_file_row(grid, "Folder Sumber", folder_var, 0, is_dir=True)
            ttk.Label(grid, text="Prefix File (mode prefix)", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(grid, textvariable=prefix_match_var).grid(row=1, column=1, sticky="ew", pady=4)

            # Manual listbox
            lb_frame = ttk.Frame(card, style="Card.TFrame")
            lb_frame.pack(fill="x", pady=(8, 4))
            lb = tk.Listbox(lb_frame, height=5, bg=CARD_ALT, fg=TEXT, selectbackground="#194350", bd=0, highlightthickness=1, highlightbackground=BORDER, font=self.mono_font)
            lb.pack(side="left", fill="x", expand=True)
            lb_btns = ttk.Frame(lb_frame, style="Card.TFrame")
            lb_btns.pack(side="left", fill="y", padx=(8, 0))

            def _add_manual() -> None:
                chosen = filedialog.askopenfilenames(
                    title="Pilih File untuk Digabungkan",
                    filetypes=[("Data Files", "*.xlsx *.xlsm *.csv *.txt *.dat *.prn"), ("All Files", "*.*")],
                )
                for p in chosen:
                    if p not in manual_files:
                        manual_files.append(p)
                        lb.insert("end", p)
                if chosen:
                    mode_var.set("manual")

            def _rm_manual() -> None:
                sel = list(lb.curselection())
                for i in reversed(sel):
                    manual_files.pop(i)
                    lb.delete(i)

            def _clr_manual() -> None:
                manual_files.clear()
                lb.delete(0, "end")

            ttk.Button(lb_btns, text="+ Tambah File", command=_add_manual).pack(fill="x", pady=(0, 4))
            ttk.Button(lb_btns, text="Hapus Dipilih", command=_rm_manual).pack(fill="x", pady=(0, 4))
            ttk.Button(lb_btns, text="Kosongkan", command=_clr_manual).pack(fill="x")

            opt_card = self._make_card(page, "Pengaturan Output")
            og = ttk.Frame(opt_card, style="Card.TFrame")
            og.pack(fill="x")
            og.columnconfigure(1, weight=1)
            ttk.Checkbutton(og, text="File teks (CSV/TXT) memiliki baris header", variable=has_hdr_var).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))
            ttk.Label(og, text="Format Output", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Combobox(og, textvariable=fmt_var, values=list(FORMAT_LABELS.values()), state="readonly").grid(row=1, column=1, sticky="ew", pady=4)
            ttk.Label(og, text="Nama File Output", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            ttk.Entry(og, textvariable=out_name_var).grid(row=2, column=1, sticky="ew", pady=4)
            self._add_file_row(og, "Folder Output", out_dir_var, 3, is_dir=True)

            res_card = self._make_card(page, "Hasil Eksekusi")
            log_box = self._make_log_box(res_card, height=7)

            def _run() -> None:
                mode = mode_var.get()
                try:
                    files = eng.collect_merge_files(mode, folder_var.get(), manual_files, prefix_match_var.get())
                except Exception as exc:
                    messagebox.showerror("Gagal Mengumpulkan File", str(exc))
                    return
                if not files:
                    messagebox.showwarning("Kosong", "Tidak ada file yang cocok untuk digabungkan.")
                    return
                out_dir = out_dir_var.get().strip() or folder_var.get().strip() or os.getcwd()
                self.last_output_dir = out_dir
                fmt = self._parse_fmt(fmt_var.get())
                out_name = out_name_var.get().strip()
                hdr = has_hdr_var.get()

                self._run_bg(
                    f"Menggabungkan {len(files)} file...",
                    lambda cb, ev: eng.merge_files(files, fmt, out_dir, out_name, text_has_header=hdr, progress_cb=cb, cancel_event=ev),
                    on_success=lambda r: (
                        self.status_var.set(f"Selesai! {r['files_merged']} file ({r['total_rows']:,} baris) dalam {r['elapsed']:.2f} dtk."),
                        self._log_to_text(
                            log_box,
                            f"[OK] File digabung : {r['files_merged']}\n"
                            f"[OK] Total baris   : {r['total_rows']:,}\n"
                            f"[OK] Waktu proses  : {r['elapsed']:.2f} detik\n"
                            f"[OK] Output        : {r['output_file']}",
                        ),
                    ),
                )

            ttk.Button(opt_card, text="Gabungkan File Sekarang", style="Accent.TButton", command=_run).pack(anchor="e", pady=(10, 0))
            return page

        # =====================================================================
        # MODUL 3: DATA VALIDATOR (8 MESIN ATURAN LINTAS SHEET)
        # =====================================================================
        def _build_m3_validator(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")

            # Kartu 1: File sumber & sheet aktif
            top_card = self._make_card(page, "1. File Sumber & Sheet Aktif (Audit Lintas Sheet)")
            tg = ttk.Frame(top_card, style="Card.TFrame")
            tg.pack(fill="x")
            tg.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            has_hdr_var = tk.BooleanVar(value=True)
            active_sheet_var = tk.StringVar()
            out_mode_var = tk.StringVar(value="excel")
            out_prefix_var = tk.StringVar(value="hasil_validasi")
            out_dir_var = tk.StringVar(value=os.getcwd())

            # Variabel builder rule
            single_col_var = tk.StringVar()
            comp_cols_lb: List[tk.Listbox] = []
            len_col_var = tk.StringVar()
            len_mode_var = tk.StringVar(value="exact")
            len_val_var = tk.StringVar(value="16")
            date_col_var = tk.StringVar()
            date_fmt_var = tk.StringVar(value="iso")
            regex_col_var = tk.StringVar()
            regex_preset_var = tk.StringVar(value=next(iter(eng.REGEX_PRESETS.keys())))
            regex_custom_var = tk.StringVar()
            ifthen_cond_col_var = tk.StringVar()
            ifthen_trig_var = tk.StringVar(value="equals")
            ifthen_cval_var = tk.StringVar()
            ifthen_targ_col_var = tk.StringVar()
            ifthen_act_var = tk.StringVar(value="wajib_terisi")
            ifthen_tval_var = tk.StringVar()
            enum_mode_var = tk.StringVar(value="manual")
            enum_col_var = tk.StringVar()
            enum_manual_var = tk.StringVar()
            enum_ref_file_var = tk.StringVar()
            enum_ref_sheet_var = tk.StringVar()
            enum_ref_hdr_var = tk.BooleanVar(value=True)

            col_combos: List[ttk.Combobox] = []

            def _ensure_sheet_rules(sname: str) -> Dict[str, Any]:
                if sname not in self.m3_rules:
                    self.m3_rules[sname] = eng.empty_sheet_rules()
                return self.m3_rules[sname]

            def _refresh_col_widgets() -> None:
                sname = active_sheet_var.get()
                cols = self.m3_sheets.get(sname, [])
                for cb in col_combos:
                    cb["values"] = cols
                    if cols and cb.get() not in cols:
                        cb.set(cols[0])
                for lb in comp_cols_lb:
                    lb.delete(0, "end")
                    for c in cols:
                        lb.insert("end", c)
                _refresh_rules_tree()

            def _load_src(path: str) -> None:
                hdr = has_hdr_var.get()

                def _on_ok(info: Dict[str, List[str]]) -> None:
                    self.m3_sheets = info
                    # Pertahankan aturan yang sudah dibuat jika nama sheet masih cocok
                    old_rules = dict(self.m3_rules)
                    self.m3_rules = {s: old_rules.get(s, eng.empty_sheet_rules()) for s in info}
                    names = list(info.keys())
                    sheet_cb["values"] = names
                    if names and active_sheet_var.get() not in names:
                        active_sheet_var.set(names[0])
                    out_dir_var.set(os.path.dirname(path) or os.getcwd())
                    _refresh_col_widgets()
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet & header {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_on_ok,
                )

            self._add_file_row(tg, "File Sumber", in_var, 0, on_pick=_load_src)
            ttk.Label(tg, text="Sheet Aktif", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            sheet_cb = ttk.Combobox(tg, textvariable=active_sheet_var, state="readonly")
            sheet_cb.grid(row=1, column=1, sticky="ew", pady=4)
            sheet_cb.bind("<<ComboboxSelected>>", lambda _e: _refresh_col_widgets())
            ttk.Checkbutton(tg, text="Ada Header", variable=has_hdr_var, command=lambda: in_var.get() and _load_src(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))

            # Kartu 2: Rule builder (Notebook compact)
            rb_card = self._make_card(page, "2. Tambah Aturan Validasi (Pilih Tab)")
            nb = ttk.Notebook(rb_card)
            nb.pack(fill="x")

            # Tab 1: Unique / Required / Numeric
            t1 = ttk.Frame(nb, style="Card.TFrame", padding=10)
            nb.add(t1, text="Unique / Wajib / Angka")
            ttk.Label(t1, text="Pilih Kolom:", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
            cb_basic = ttk.Combobox(t1, textvariable=single_col_var, state="readonly", width=28)
            cb_basic.grid(row=0, column=1, sticky="w", pady=4)
            col_combos.append(cb_basic)

            def _add_basic(kind: str) -> None:
                sn, col = active_sheet_var.get(), single_col_var.get()
                if not sn or not col:
                    messagebox.showwarning("Pilih Sheet/Kolom", "Pilih file, sheet, dan kolom terlebih dahulu.")
                    return
                r = _ensure_sheet_rules(sn)
                target = r[kind]
                if col not in target:
                    target.append(col)
                _refresh_rules_tree()

            bf = ttk.Frame(t1, style="Card.TFrame")
            bf.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 2))
            ttk.Button(bf, text="+ Unique (Single)", style="Accent.TButton", command=lambda: _add_basic("unique_cols")).pack(side="left", padx=(0, 6))
            ttk.Button(bf, text="+ Wajib Diisi (Required)", command=lambda: _add_basic("required_cols")).pack(side="left", padx=(0, 6))
            ttk.Button(bf, text="+ Angka Murni (Numeric)", command=lambda: _add_basic("numeric_cols")).pack(side="left")

            # Composite unique
            ttk.Label(t1, text="Atau Multi-Kolom Unique (tahan Ctrl):", style="CardMuted.TLabel").grid(row=2, column=0, columnspan=2, sticky="w", pady=(10, 2))
            lb_comp = tk.Listbox(t1, selectmode="multiple", height=4, bg=CARD_ALT, fg=TEXT, selectbackground="#194350", bd=0, highlightthickness=1, highlightbackground=BORDER, exportselection=False)
            lb_comp.grid(row=3, column=0, columnspan=2, sticky="ew", pady=2)
            comp_cols_lb.append(lb_comp)

            def _add_comp_unique() -> None:
                sn = active_sheet_var.get()
                idxs = lb_comp.curselection()
                cols = [lb_comp.get(i) for i in idxs]
                if not sn or len(cols) < 2:
                    messagebox.showwarning("Minimal 2 Kolom", "Pilih minimal 2 kolom untuk Composite Unique.")
                    return
                r = _ensure_sheet_rules(sn)
                if cols not in r["composite_unique_rules"]:
                    r["composite_unique_rules"].append(cols)
                _refresh_rules_tree()

            ttk.Button(t1, text="+ Tambah Composite Unique", command=_add_comp_unique).grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 0))

            # Tab 2: Length & Date
            t2 = ttk.Frame(nb, style="Card.TFrame", padding=10)
            nb.add(t2, text="Panjang & Tanggal")
            ttk.Label(t2, text="Kolom Panjang:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            cb_len = ttk.Combobox(t2, textvariable=len_col_var, state="readonly", width=22)
            cb_len.grid(row=0, column=1, sticky="w", padx=6, pady=4)
            col_combos.append(cb_len)
            ttk.Combobox(t2, textvariable=len_mode_var, values=["exact", "max", "min"], state="readonly", width=10).grid(row=0, column=2, padx=4, pady=4)
            ttk.Entry(t2, textvariable=len_val_var, width=8).grid(row=0, column=3, padx=4, pady=4)

            def _add_len() -> None:
                sn, col = active_sheet_var.get(), len_col_var.get()
                if not sn or not col:
                    return
                try:
                    val = int(len_val_var.get().strip())
                    if val < 0:
                        raise ValueError
                except ValueError:
                    messagebox.showwarning("Input Salah", "Panjang harus angka bulat >= 0.")
                    return
                _ensure_sheet_rules(sn)["length_rules"][col] = {"mode": len_mode_var.get(), "val": val}
                _refresh_rules_tree()

            ttk.Button(t2, text="+ Aturan Panjang", style="Accent.TButton", command=_add_len).grid(row=0, column=4, padx=8, pady=4)

            ttk.Label(t2, text="Kolom Tanggal:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=(10, 4))
            cb_date = ttk.Combobox(t2, textvariable=date_col_var, state="readonly", width=22)
            cb_date.grid(row=1, column=1, sticky="w", padx=6, pady=(10, 4))
            col_combos.append(cb_date)
            ttk.Combobox(t2, textvariable=date_fmt_var, values=["iso", "as400"], state="readonly", width=10).grid(row=1, column=2, padx=4, pady=(10, 4))

            def _add_date() -> None:
                sn, col = active_sheet_var.get(), date_col_var.get()
                if not sn or not col:
                    return
                _ensure_sheet_rules(sn)["date_rules"][col] = date_fmt_var.get()
                _refresh_rules_tree()

            ttk.Button(t2, text="+ Aturan Tanggal", style="Accent.TButton", command=_add_date).grid(row=1, column=4, padx=8, pady=(10, 4))
            ttk.Label(t2, text="iso = YYYYMMDD (8 digit)  |  as400 = CYYMMDD (7 digit, C=0/1)", style="CardMuted.TLabel").grid(row=2, column=0, columnspan=5, sticky="w", pady=(2, 0))

            # Tab 3: Regex
            t3 = ttk.Frame(nb, style="Card.TFrame", padding=10)
            nb.add(t3, text="Pola Regex")
            t3.columnconfigure(1, weight=1)
            ttk.Label(t3, text="Kolom:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            cb_reg = ttk.Combobox(t3, textvariable=regex_col_var, state="readonly", width=24)
            cb_reg.grid(row=0, column=1, sticky="w", padx=6, pady=4)
            col_combos.append(cb_reg)
            ttk.Label(t3, text="Preset:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Combobox(t3, textvariable=regex_preset_var, values=list(eng.REGEX_PRESETS.keys()), state="readonly").grid(row=1, column=1, sticky="ew", padx=6, pady=4)
            ttk.Label(t3, text="Custom Regex (opsional):", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            ttk.Entry(t3, textvariable=regex_custom_var).grid(row=2, column=1, sticky="ew", padx=6, pady=4)

            def _add_regex() -> None:
                sn, col = active_sheet_var.get(), regex_col_var.get()
                if not sn or not col:
                    return
                custom = regex_custom_var.get().strip()
                if custom:
                    pat, desc = custom, "Custom Regex"
                else:
                    pat, desc = eng.REGEX_PRESETS[regex_preset_var.get()]
                try:
                    re.compile(pat)
                except re.error as exc:
                    messagebox.showerror("Regex Tidak Valid", f"Pola regex error: {exc}")
                    return
                _ensure_sheet_rules(sn)["regex_rules"][col] = {"pattern": pat, "desc": desc}
                regex_custom_var.set("")
                _refresh_rules_tree()

            ttk.Button(t3, text="+ Aturan Regex", style="Accent.TButton", command=_add_regex).grid(row=3, column=1, sticky="w", padx=6, pady=(6, 0))

            # Tab 4: IF-THEN
            t4 = ttk.Frame(nb, style="Card.TFrame", padding=10)
            nb.add(t4, text="IF-THEN")
            ttk.Label(t4, text="JIKA Kolom:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            cb_ic = ttk.Combobox(t4, textvariable=ifthen_cond_col_var, state="readonly", width=20)
            cb_ic.grid(row=0, column=1, padx=4, pady=4)
            col_combos.append(cb_ic)
            ttk.Combobox(t4, textvariable=ifthen_trig_var, values=["equals", "not_empty", "empty"], state="readonly", width=11).grid(row=0, column=2, padx=4, pady=4)
            ttk.Entry(t4, textvariable=ifthen_cval_var, width=16).grid(row=0, column=3, padx=4, pady=4)

            ttk.Label(t4, text="MAKA Kolom:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_it = ttk.Combobox(t4, textvariable=ifthen_targ_col_var, state="readonly", width=20)
            cb_it.grid(row=1, column=1, padx=4, pady=4)
            col_combos.append(cb_it)
            ttk.Combobox(t4, textvariable=ifthen_act_var, values=["wajib_terisi", "harus_angka", "harus_sama_dengan"], state="readonly", width=18).grid(row=1, column=2, padx=4, pady=4)
            ttk.Entry(t4, textvariable=ifthen_tval_var, width=16).grid(row=1, column=3, padx=4, pady=4)

            def _add_ifthen() -> None:
                sn = active_sheet_var.get()
                cc, tc = ifthen_cond_col_var.get(), ifthen_targ_col_var.get()
                if not sn or not cc or not tc:
                    return
                _ensure_sheet_rules(sn)["if_then_rules"].append({
                    "cond_col": cc,
                    "trigger_mode": ifthen_trig_var.get(),
                    "cond_val": ifthen_cval_var.get().strip(),
                    "target_col": tc,
                    "action_mode": ifthen_act_var.get(),
                    "target_val": ifthen_tval_var.get().strip(),
                })
                _refresh_rules_tree()

            ttk.Button(t4, text="+ Aturan IF-THEN", style="Accent.TButton", command=_add_ifthen).grid(row=2, column=0, columnspan=4, sticky="w", pady=(6, 0))

            # Tab 5: Enum / LOV (Fixed & Async)
            t5 = ttk.Frame(nb, style="Card.TFrame", padding=10)
            nb.add(t5, text="Enum / LOV")
            t5.columnconfigure(1, weight=1)

            enum_ci_var = tk.BooleanVar(value=False)
            enum_info_var = tk.StringVar(value="Mode Manual: ketik daftar nilai diizinkan dipisahkan koma.")

            em_row = ttk.Frame(t5, style="Card.TFrame")
            em_row.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))
            ttk.Radiobutton(em_row, text="Input Manual (pisahkan koma)", value="manual", variable=enum_mode_var, command=lambda: _toggle_enum_mode()).pack(side="left", padx=(0, 14))
            ttk.Radiobutton(em_row, text="Dari File Referensi (Excel/CSV/TXT)", value="file", variable=enum_mode_var, command=lambda: _toggle_enum_mode()).pack(side="left", padx=(0, 14))
            ttk.Checkbutton(em_row, text="Abaikan huruf besar/kecil", variable=enum_ci_var).pack(side="left")

            # Container Mode Manual
            manual_box = ttk.Frame(t5, style="Card.TFrame")
            manual_box.grid(row=1, column=0, columnspan=3, sticky="ew")
            manual_box.columnconfigure(1, weight=1)

            ttk.Label(manual_box, text="Kolom Target:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 8))
            cb_ec = ttk.Combobox(manual_box, textvariable=enum_col_var, state="readonly", width=26)
            cb_ec.grid(row=0, column=1, sticky="w", pady=4)
            col_combos.append(cb_ec)

            ttk.Label(manual_box, text="Daftar Nilai (pisahkan koma):", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 8))
            ttk.Entry(manual_box, textvariable=enum_manual_var).grid(row=1, column=1, sticky="ew", pady=4)

            # Container Mode File Referensi
            file_box = ttk.Frame(t5, style="Card.TFrame")
            file_box.grid(row=2, column=0, columnspan=3, sticky="ew")
            file_box.columnconfigure(1, weight=1)

            def _fill_ref_cols() -> None:
                rcols = self.m3_ref_sheets.get(enum_ref_sheet_var.get(), [])
                ref_col_lb.delete(0, "end")
                for c in rcols:
                    ref_col_lb.insert("end", c)
                enum_info_var.set(
                    f"Referensi siap: {len(rcols)} kolom di sheet '{enum_ref_sheet_var.get()}'. "
                    "Pilih kolom target & kolom referensi (urutan harus sama untuk multi-kolom)."
                )

            def _load_ref(path: str) -> None:
                hdr_ref = enum_ref_hdr_var.get()
                enum_info_var.set(f"Memindai file referensi {os.path.basename(path)}...")

                def _on_ref_ok(info: Dict[str, List[str]]) -> None:
                    self.m3_ref_sheets = info
                    rnames = list(info.keys())
                    ref_sheet_cb["values"] = rnames
                    if rnames:
                        enum_ref_sheet_var.set(rnames[0])
                        _fill_ref_cols()
                    else:
                        ref_col_lb.delete(0, "end")
                        enum_info_var.set("File referensi tidak memiliki sheet/header yang terbaca.")

                self._run_light_bg(
                    f"Memindai file referensi {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr_ref),
                    on_success=_on_ref_ok,
                    on_error=lambda err: enum_info_var.set(f"Gagal membaca referensi: {err}"),
                )

            ttk.Label(file_box, text="File Referensi:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 8))
            ttk.Entry(file_box, textvariable=enum_ref_file_var).grid(row=0, column=1, sticky="ew", pady=4)
            ttk.Button(file_box, text="Pilih...", command=lambda: self._browse_file(enum_ref_file_var, on_pick=_load_ref)).grid(row=0, column=2, padx=(6, 0), pady=4)

            ttk.Label(file_box, text="Sheet Referensi:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 8))
            ref_sheet_cb = ttk.Combobox(file_box, textvariable=enum_ref_sheet_var, state="readonly")
            ref_sheet_cb.grid(row=1, column=1, sticky="ew", pady=4)
            ref_sheet_cb.bind("<<ComboboxSelected>>", lambda _e: _fill_ref_cols())
            ttk.Checkbutton(file_box, text="Ada Header", variable=enum_ref_hdr_var, command=lambda: enum_ref_file_var.get() and _load_ref(enum_ref_file_var.get())).grid(row=1, column=2, sticky="w", padx=(6, 0))

            map_cols = ttk.Frame(file_box, style="Card.TFrame")
            map_cols.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 2))
            map_cols.columnconfigure(0, weight=1)
            map_cols.columnconfigure(1, weight=1)

            ttk.Label(map_cols, text="Kolom Target (Sheet Aktif — 1 atau multi):", style="CardMuted.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
            ttk.Label(map_cols, text="Kolom Referensi (File Master — urutan sama):", style="CardMuted.TLabel").grid(row=0, column=1, sticky="w", padx=(6, 0))

            enum_target_lb = tk.Listbox(map_cols, selectmode="multiple", height=4, bg=CARD_ALT, fg=TEXT, selectbackground="#194350", bd=0, highlightthickness=1, highlightbackground=BORDER, exportselection=False)
            enum_target_lb.grid(row=1, column=0, sticky="ew", padx=(0, 6), pady=2)
            comp_cols_lb.append(enum_target_lb)

            ref_col_lb = tk.Listbox(map_cols, selectmode="multiple", height=4, bg=CARD_ALT, fg=TEXT, selectbackground="#194350", bd=0, highlightthickness=1, highlightbackground=BORDER, exportselection=False)
            ref_col_lb.grid(row=1, column=1, sticky="ew", padx=(6, 0), pady=2)

            ttk.Label(t5, textvariable=enum_info_var, style="CardMuted.TLabel").grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 4))

            def _toggle_enum_mode() -> None:
                if enum_mode_var.get() == "manual":
                    file_box.grid_remove()
                    manual_box.grid()
                    enum_info_var.set("Mode Manual: pilih kolom target lalu ketik nilai yang diizinkan (pisahkan koma).")
                else:
                    manual_box.grid_remove()
                    file_box.grid()
                    if not enum_ref_file_var.get().strip():
                        enum_info_var.set("Mode File Referensi: pilih file master (Excel/CSV/TXT), lalu pilih pasangan kolom Target & Referensi.")

            _toggle_enum_mode()

            add_enum_btn = ttk.Button(t5, text="+ Aturan Enum / LOV", style="Accent.TButton")

            def _add_enum() -> None:
                sn = active_sheet_var.get()
                if not sn:
                    messagebox.showwarning("Belum Ada File", "Pilih file sumber & sheet aktif terlebih dahulu.")
                    return
                ci_flag = bool(enum_ci_var.get())
                sheet_cols = self.m3_sheets.get(sn, [])

                if enum_mode_var.get() == "manual":
                    col = enum_col_var.get().strip()
                    raw_vals = [x.strip() for x in enum_manual_var.get().split(",") if x.strip()]
                    if not col or not raw_vals:
                        messagebox.showwarning("Input Kurang", "Pilih kolom target dan isi nilai yang diizinkan (pisahkan koma).")
                        return
                    allowed = {v.casefold() for v in raw_vals} if ci_flag else set(raw_vals)
                    _ensure_sheet_rules(sn)["enum_rules"].append({
                        "is_multi": False,
                        "col_names": [col],
                        "col_name": col,
                        "case_insensitive": ci_flag,
                        "ref_cols": [],
                        "allowed_set": allowed,
                    })
                    enum_manual_var.set("")
                    enum_info_var.set(f"Aturan Enum manual ditambahkan untuk [{col}] ({len(allowed)} nilai).")
                    _refresh_rules_tree()
                    return

                rfile = enum_ref_file_var.get().strip()
                rsheet = enum_ref_sheet_var.get().strip() or None
                rcols = [ref_col_lb.get(i) for i in ref_col_lb.curselection()]
                tcols = [enum_target_lb.get(i) for i in enum_target_lb.curselection()]
                if not rfile or not rcols:
                    messagebox.showwarning("Input Kurang", "Pilih file referensi dan minimal 1 kolom referensi.")
                    return

                # Resolusi kolom target secara eksplisit & aman (tidak pernah diam-diam terlewati!)
                if not tcols:
                    if all(c in sheet_cols for c in rcols):
                        tcols = list(rcols)
                    elif len(rcols) == 1 and enum_col_var.get() in sheet_cols:
                        tcols = [enum_col_var.get()]
                    else:
                        messagebox.showwarning(
                            "Pilih Kolom Target",
                            "Nama kolom referensi tidak sama persis dengan sheet aktif.\n\n"
                            f"Silakan pilih {len(rcols)} Kolom Target di kotak sebelah kiri "
                            "sesuai urutan Kolom Referensi yang dipilih.",
                        )
                        return

                if len(tcols) != len(rcols):
                    messagebox.showwarning(
                        "Jumlah Kolom Tidak Sama",
                        f"Anda memilih {len(tcols)} Kolom Target ({', '.join(tcols)}) "
                        f"tetapi {len(rcols)} Kolom Referensi ({', '.join(rcols)}).\n\n"
                        "Pastikan jumlah dan urutan keduanya sama.",
                    )
                    return

                is_multi = len(tcols) > 1
                disp_name = f"Kombinasi [{', '.join(tcols)}]" if is_multi else tcols[0]
                hdr_ref = enum_ref_hdr_var.get()

                add_enum_btn.configure(state="disabled")
                enum_info_var.set(f"Memuat daftar referensi dari {os.path.basename(rfile)}...")

                def _on_loaded(allowed: set) -> None:
                    add_enum_btn.configure(state="normal")
                    if not allowed:
                        enum_info_var.set("Peringatan: tidak ada nilai referensi non-kosong yang ditemukan.")
                        messagebox.showwarning("Referensi Kosong", "Tidak ditemukan nilai non-kosong pada kolom referensi yang dipilih.")
                        return
                    _ensure_sheet_rules(sn)["enum_rules"].append({
                        "is_multi": is_multi,
                        "col_names": list(tcols),
                        "col_name": disp_name,
                        "case_insensitive": ci_flag,
                        "ref_cols": list(rcols),
                        "allowed_set": allowed,
                    })
                    sample_items = list(allowed)[:4]
                    sample_txt = ", ".join(
                        (" + ".join(x) if isinstance(x, tuple) else str(x)) for x in sample_items
                    )
                    enum_info_var.set(
                        f"Berhasil memuat {len(allowed):,} nilai referensi untuk [{disp_name}] (contoh: {sample_txt})."
                    )
                    _refresh_rules_tree()

                def _on_err(err: str) -> None:
                    add_enum_btn.configure(state="normal")
                    enum_info_var.set(f"Gagal memuat referensi: {err}")
                    messagebox.showerror("Gagal Memuat Referensi", err)

                self._run_light_bg(
                    f"Memuat referensi Enum dari {os.path.basename(rfile)}...",
                    lambda: eng.load_enum_reference_set(
                        rfile, rsheet, rcols, has_header=hdr_ref, case_insensitive=ci_flag
                    ),
                    on_success=_on_loaded,
                    on_error=_on_err,
                )

            add_enum_btn.configure(command=_add_enum)
            add_enum_btn.grid(row=4, column=0, columnspan=3, sticky="w", pady=(4, 0))

            # Kartu 3: Daftar aturan aktif
            list_card = self._make_card(page, "3. Daftar Aturan Aktif")
            r_tree = ttk.Treeview(list_card, columns=("sheet", "jenis", "target", "detail"), show="headings", height=6)
            for cid, text, w in (
                ("sheet", "Sheet", 130),
                ("jenis", "Jenis Aturan", 150),
                ("target", "Kolom", 200),
                ("detail", "Detail", 360),
            ):
                r_tree.heading(cid, text=text)
                r_tree.column(cid, width=w, anchor="w")
            r_tree.pack(fill="x", pady=(0, 6))

            rule_meta: List[Tuple[str, str, Any]] = []

            def _refresh_rules_tree() -> None:
                for item in r_tree.get_children():
                    r_tree.delete(item)
                rule_meta.clear()
                for sn, rd in self.m3_rules.items():
                    for c in rd["unique_cols"]:
                        r_tree.insert("", "end", values=(sn, "Unique (Single)", c, "Tidak boleh duplikat"))
                        rule_meta.append((sn, "unique_cols", c))
                    for cu in rd["composite_unique_rules"]:
                        r_tree.insert("", "end", values=(sn, "Unique (Multi)", " + ".join(cu), "Kombinasi unik"))
                        rule_meta.append((sn, "composite_unique_rules", cu))
                    for c in rd["required_cols"]:
                        r_tree.insert("", "end", values=(sn, "Required", c, "Wajib diisi"))
                        rule_meta.append((sn, "required_cols", c))
                    for c in rd["numeric_cols"]:
                        r_tree.insert("", "end", values=(sn, "Numeric", c, "Harus angka murni"))
                        rule_meta.append((sn, "numeric_cols", c))
                    for c, info in rd["length_rules"].items():
                        r_tree.insert("", "end", values=(sn, "Length", c, f"{info['mode']} {info['val']} karakter"))
                        rule_meta.append((sn, "length_rules", c))
                    for c, ftype in rd["date_rules"].items():
                        r_tree.insert("", "end", values=(sn, "Date", c, f"Format {ftype.upper()}"))
                        rule_meta.append((sn, "date_rules", c))
                    for c, info in rd["regex_rules"].items():
                        r_tree.insert("", "end", values=(sn, "Regex", c, f"{info['desc']} ({info['pattern']})"))
                        rule_meta.append((sn, "regex_rules", c))
                    for idx, it in enumerate(rd["if_then_rules"]):
                        desc = f"IF {it['cond_col']} {it['trigger_mode']} '{it['cond_val']}' -> {it['action_mode']} '{it['target_val']}'"
                        r_tree.insert("", "end", values=(sn, "IF-THEN", it["target_col"], desc))
                        rule_meta.append((sn, "if_then_rules", idx))
                    for idx, en in enumerate(rd["enum_rules"]):
                        ci_tag = " [CI]" if en.get("case_insensitive") else ""
                        ref_info = f" | Ref: {', '.join(en['ref_cols'])}" if en.get("ref_cols") else ""
                        r_tree.insert("", "end", values=(sn, "Enum / LOV", en["col_name"], f"{len(en['allowed_set']):,} nilai referensi{ci_tag}{ref_info}"))
                        rule_meta.append((sn, "enum_rules", idx))

            def _del_selected_rule() -> None:
                sel = r_tree.selection()
                if not sel:
                    return
                pos = r_tree.index(sel[0])
                sn, cat, key = rule_meta[pos]
                rd = self.m3_rules[sn]
                if cat in ("unique_cols", "composite_unique_rules", "required_cols", "numeric_cols"):
                    if key in rd[cat]:
                        rd[cat].remove(key)
                elif cat in ("length_rules", "date_rules", "regex_rules"):
                    rd[cat].pop(key, None)
                elif cat in ("if_then_rules", "enum_rules"):
                    if 0 <= key < len(rd[cat]):
                        rd[cat].pop(key)
                _refresh_rules_tree()

            def _reset_sheet_rules() -> None:
                sn = active_sheet_var.get()
                if sn:
                    self.m3_rules[sn] = eng.empty_sheet_rules()
                    _refresh_rules_tree()

            r_btns = ttk.Frame(list_card, style="Card.TFrame")
            r_btns.pack(fill="x")
            ttk.Button(r_btns, text="Hapus Aturan Dipilih", command=_del_selected_rule).pack(side="left", padx=(0, 6))
            ttk.Button(r_btns, text="Reset Sheet Aktif", style="Danger.TButton", command=_reset_sheet_rules).pack(side="left")

            # Bar Template Konfigurasi Validasi (simpan/muat/hapus/ekspor/impor JSON)
            tk.Frame(list_card, bg=BORDER, height=1).pack(fill="x", pady=(10, 8))
            tpl_lbl = ttk.Label(list_card, text="Template Konfigurasi Validasi (biar tidak perlu atur ulang):", style="Section.TLabel")
            tpl_lbl.pack(anchor="w", pady=(0, 4))

            tpl_var = tk.StringVar()
            tpl_bar = ttk.Frame(list_card, style="Card.TFrame")
            tpl_bar.pack(fill="x")
            tpl_cb = ttk.Combobox(tpl_bar, textvariable=tpl_var, state="readonly", width=28)
            tpl_cb.pack(side="left", padx=(0, 6))

            tpl_path_lbl = ttk.Label(list_card, text=f"File template: {self.m3_templates_path}", style="CardMuted.TLabel")
            tpl_path_lbl.pack(anchor="w", pady=(4, 0))

            def _refresh_m3_tpl_list() -> None:
                try:
                    self.m3_templates_path = eng.get_default_config_path(eng.VALIDATOR_TEMPLATES_FILENAME)
                    self.m3_templates = eng.load_validator_templates(self.m3_templates_path)
                    names = sorted(self.m3_templates.keys())
                    tpl_cb["values"] = names
                    if names and tpl_var.get() not in names:
                        tpl_var.set(names[0])
                    elif not names:
                        tpl_var.set("")
                    tpl_path_lbl.configure(text=f"File template: {self.m3_templates_path}")
                except Exception as exc:
                    messagebox.showerror("Gagal Memuat Template Validasi", f"Lokasi: {self.m3_templates_path}\n\nDetail: {exc}")

            def _apply_rules_to_m3(loaded_rules: Dict[str, Dict[str, Any]], tpl_name: str) -> None:
                cur_sheets = list(self.m3_sheets.keys())
                # Jika template 1 sheet & file aktif juga 1 sheet dengan nama berbeda, tawarkan petakan otomatis
                if len(loaded_rules) == 1 and len(cur_sheets) == 1:
                    tpl_sn = next(iter(loaded_rules))
                    cur_sn = cur_sheets[0]
                    if tpl_sn != cur_sn:
                        loaded_rules = {cur_sn: loaded_rules[tpl_sn]}
                self.m3_rules = {sn: rd for sn, rd in loaded_rules.items()}
                # Pastikan sheet aktif saat ini tetap ada di dict
                for sn in cur_sheets:
                    self.m3_rules.setdefault(sn, eng.empty_sheet_rules())
                if loaded_rules and not cur_sheets:
                    first_sn = next(iter(loaded_rules))
                    active_sheet_var.set(first_sn)
                _refresh_rules_tree()
                cnt = eng.count_validator_rules(self.m3_rules)
                self.status_var.set(f"Template validasi '{tpl_name}' dimuat ({cnt} aturan).")

            def _save_m3_tpl() -> None:
                if eng.count_validator_rules(self.m3_rules) == 0:
                    messagebox.showwarning("Aturan Kosong", "Tambahkan minimal 1 aturan validasi sebelum menyimpan template.")
                    return
                dlg = TemplateNameDialog(self.root, "Simpan Template Validasi", initial=tpl_var.get())
                self.root.wait_window(dlg)
                if not dlg.result:
                    return
                tname = dlg.result
                if tname in self.m3_templates:
                    if not messagebox.askyesno("Timpa Template?", f"Template '{tname}' sudah ada. Perbarui dengan aturan saat ini?"):
                        return
                try:
                    updated = dict(self.m3_templates)
                    updated[tname] = {"saved_at": eng.get_unique_timestamp(), "rules": self.m3_rules}
                    saved = eng.save_validator_templates(updated, self.m3_templates_path)
                    self.m3_templates_path = saved
                    self.m3_templates = eng.load_validator_templates(saved)
                    tpl_cb["values"] = sorted(self.m3_templates.keys())
                    tpl_var.set(tname)
                    tpl_path_lbl.configure(text=f"File template: {self.m3_templates_path}")
                    self.last_output_dir = os.path.dirname(saved)
                    self.status_var.set(f"Template validasi '{tname}' disimpan.")
                    messagebox.showinfo("Template Tersimpan", f"Template validasi '{tname}' berhasil disimpan!\n\nLokasi: {saved}")
                except Exception as exc:
                    messagebox.showerror("Gagal Menyimpan Template", f"Lokasi: {self.m3_templates_path}\n\nDetail: {exc}")

            def _load_m3_tpl() -> None:
                _refresh_m3_tpl_list()
                tname = tpl_var.get()
                if not tname or tname not in self.m3_templates:
                    messagebox.showinfo("Pilih Template", "Belum ada template validasi yang dipilih.")
                    return
                raw_entry = self.m3_templates[tname]
                # Deep copy via deserialize(serialize()) agar aman saat diedit
                cloned = eng.deserialize_validator_rules(eng.serialize_validator_rules(raw_entry["rules"]))
                _apply_rules_to_m3(cloned, tname)

            def _del_m3_tpl() -> None:
                tname = tpl_var.get()
                if not tname or tname not in self.m3_templates:
                    return
                if not messagebox.askyesno("Hapus Template", f"Hapus template validasi '{tname}'?"):
                    return
                try:
                    updated = dict(self.m3_templates)
                    updated.pop(tname, None)
                    eng.save_validator_templates(updated, self.m3_templates_path)
                    _refresh_m3_tpl_list()
                    self.status_var.set(f"Template validasi '{tname}' dihapus.")
                except Exception as exc:
                    messagebox.showerror("Gagal Menghapus Template", str(exc))

            def _export_m3_tpl() -> None:
                if eng.count_validator_rules(self.m3_rules) == 0:
                    messagebox.showwarning("Aturan Kosong", "Tambahkan minimal 1 aturan validasi sebelum ekspor.")
                    return
                dest = filedialog.asksaveasfilename(
                    title="Ekspor Template Validasi (.json)",
                    defaultextension=".json",
                    initialfile=f"{tpl_var.get() or 'template_validasi'}.json",
                    filetypes=[("JSON Template", "*.json")],
                )
                if not dest:
                    return
                try:
                    saved = eng.export_validator_template_file(dest, tpl_var.get() or "template_validasi", self.m3_rules)
                    self.last_output_dir = os.path.dirname(saved)
                    self.status_var.set(f"Template diekspor ke {os.path.basename(saved)}.")
                    messagebox.showinfo("Ekspor Berhasil", f"Template berhasil diekspor ke:\n{saved}")
                except Exception as exc:
                    messagebox.showerror("Gagal Ekspor", str(exc))

            def _import_m3_tpl() -> None:
                src = filedialog.askopenfilename(
                    title="Impor Template Validasi (.json)",
                    filetypes=[("JSON Template", "*.json"), ("All Files", "*.*")],
                )
                if not src:
                    return
                try:
                    tname, loaded_rules = eng.import_validator_template_file(src)
                    updated = dict(self.m3_templates)
                    updated[tname] = {"saved_at": eng.get_unique_timestamp(), "rules": loaded_rules}
                    eng.save_validator_templates(updated, self.m3_templates_path)
                    _refresh_m3_tpl_list()
                    tpl_var.set(tname)
                    _apply_rules_to_m3(loaded_rules, tname)
                    messagebox.showinfo("Impor Berhasil", f"Template '{tname}' berhasil diimpor & dimuat!")
                except Exception as exc:
                    messagebox.showerror("Gagal Impor Template", str(exc))

            ttk.Button(tpl_bar, text="Muat", command=_load_m3_tpl).pack(side="left", padx=2)
            ttk.Button(tpl_bar, text="Simpan", style="Accent.TButton", command=_save_m3_tpl).pack(side="left", padx=2)
            ttk.Button(tpl_bar, text="Hapus", style="Danger.TButton", command=_del_m3_tpl).pack(side="left", padx=2)
            ttk.Button(tpl_bar, text="Ekspor .JSON", command=_export_m3_tpl).pack(side="left", padx=(8, 2))
            ttk.Button(tpl_bar, text="Impor .JSON", command=_import_m3_tpl).pack(side="left", padx=2)
            _refresh_m3_tpl_list()

            # Kartu 4: Output & Eksekusi
            run_card = self._make_card(page, "4. Mode Output & Jalankan Audit")
            om = ttk.Frame(run_card, style="Card.TFrame")
            om.pack(fill="x", pady=(0, 6))
            ttk.Radiobutton(om, text="Layar Saja (Report Cepat)", value="report", variable=out_mode_var).pack(side="left", padx=(0, 14))
            ttk.Radiobutton(om, text="Layar + Simpan Report .TXT", value="txt", variable=out_mode_var).pack(side="left", padx=(0, 14))
            ttk.Radiobutton(om, text="Pisah Otomatis ke 2 File Excel (_lolos & _error_log)", value="excel", variable=out_mode_var).pack(side="left")

            og = ttk.Frame(run_card, style="Card.TFrame")
            og.pack(fill="x")
            og.columnconfigure(1, weight=1)
            ttk.Label(og, text="Prefix File Output", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Entry(og, textvariable=out_prefix_var).grid(row=0, column=1, sticky="ew", pady=4)
            self._add_file_row(og, "Folder Output", out_dir_var, 1, is_dir=True)

            # Kartu 5: Hasil Audit
            out_card = self._make_card(page, "Hasil Audit Validasi")
            res_nb = ttk.Notebook(out_card)
            res_nb.pack(fill="both", expand=True)

            tab_rep = ttk.Frame(res_nb, style="Card.TFrame")
            res_nb.add(tab_rep, text="Ringkasan Teks")
            rep_box = self._make_log_box(tab_rep, height=11)

            tab_err = ttk.Frame(res_nb, style="Card.TFrame")
            res_nb.add(tab_err, text="Tabel Baris Error (maks. 500)")
            err_filter_bar = ttk.Frame(tab_err, style="Card.TFrame")
            err_filter_bar.pack(fill="x", pady=(4, 4))
            err_filter_var = tk.StringVar()
            ttk.Label(err_filter_bar, text="Filter cepat error:", style="CardMuted.TLabel").pack(side="left", padx=(4, 6))
            err_filter_entry = ttk.Entry(err_filter_bar, textvariable=err_filter_var, width=36)
            err_filter_entry.pack(side="left", padx=(0, 6))

            err_tree = ttk.Treeview(tab_err, columns=("sheet", "baris", "alasan"), show="headings", height=10)
            err_tree.heading("sheet", text="Sheet")
            err_tree.heading("baris", text="Baris")
            err_tree.heading("alasan", text="Keterangan Error")
            err_tree.column("sheet", width=130, anchor="w")
            err_tree.column("baris", width=70, anchor="center")
            err_tree.column("alasan", width=650, anchor="w")
            err_tree.pack(fill="both", expand=True)

            def _render_err_tree(*_args: Any) -> None:
                for item in err_tree.get_children():
                    err_tree.delete(item)
                if not self.m3_last_result:
                    return
                q = err_filter_var.get().strip().lower()
                shown = 0
                for e in self.m3_last_result.get("errors", []):
                    if q and (q not in str(e["alasan"]).lower() and q not in str(e["sheet"]).lower() and q not in str(e["baris"])):
                        continue
                    err_tree.insert("", "end", values=(e["sheet"], e["baris"], e["alasan"]))
                    shown += 1
                    if shown >= 500:
                        break

            err_filter_var.trace_add("write", _render_err_tree)

            def _on_done(r: Dict[str, Any]) -> None:
                self.m3_last_result = r
                self._log_to_text(rep_box, r["report_text"])
                _render_err_tree()
                extra = ""
                if r["output_files"]:
                    extra = " | Output: " + ", ".join(os.path.basename(f) for f in r["output_files"])
                self.status_var.set(
                    f"Audit selesai ({r['elapsed']:.2f} dtk): {r['total_rows']:,} baris dipindai, {r['error_rows']:,} error{extra}"
                )
                if r.get("warnings"):
                    messagebox.showwarning(
                        "Peringatan Konfigurasi Aturan",
                        "Sebagian aturan dilewati karena sheet/kolom tidak ditemukan:\n\n- "
                        + "\n- ".join(r["warnings"][:10]),
                    )

            def _run_audit() -> None:
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                if not rule_meta:
                    messagebox.showwarning("Aturan Kosong", "Tambahkan minimal 1 aturan validasi terlebih dahulu.")
                    return
                out_dir = out_dir_var.get().strip() or os.path.dirname(path)
                self.last_output_dir = out_dir
                # Snapshot deep copy aturan agar aman di thread background
                rules_copy = {
                    sn: {
                        "unique_cols": list(rd["unique_cols"]),
                        "composite_unique_rules": [list(x) for x in rd["composite_unique_rules"]],
                        "required_cols": list(rd["required_cols"]),
                        "numeric_cols": list(rd["numeric_cols"]),
                        "length_rules": {k: dict(v) for k, v in rd["length_rules"].items()},
                        "date_rules": dict(rd["date_rules"]),
                        "regex_rules": {k: dict(v) for k, v in rd["regex_rules"].items()},
                        "if_then_rules": [dict(x) for x in rd["if_then_rules"]],
                        "enum_rules": [
                            {**en, "col_names": list(en["col_names"]), "allowed_set": set(en["allowed_set"])}
                            for en in rd["enum_rules"]
                        ],
                    }
                    for sn, rd in self.m3_rules.items()
                }
                mode = out_mode_var.get()
                prefix = out_prefix_var.get().strip()
                hdr = has_hdr_var.get()

                self._run_bg(
                    "Menjalankan audit validasi lintas sheet...",
                    lambda cb, ev: eng.validate_workbook(
                        path, rules_copy, output_mode=mode, output_dir=out_dir,
                        output_prefix=prefix, has_header=hdr, progress_cb=cb, cancel_event=ev,
                    ),
                    on_success=_on_done,
                )

            ttk.Button(run_card, text="Jalankan Audit Validasi", style="Accent.TButton", command=_run_audit).pack(anchor="e", pady=(10, 0))
            return page

        # =====================================================================
        # MODUL 4: FILE CONVERTER
        # =====================================================================
        def _build_m4_converter(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "Pengaturan Konversi File")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar()
            hdr_var = tk.BooleanVar(value=True)
            fmt_var = tk.StringVar(value=FORMAT_LABELS["CSV_MIN"])
            out_name_var = tk.StringVar(value="hasil_konversi")
            out_dir_var = tk.StringVar(value=os.getcwd())

            def _load(path: str) -> None:
                hdr = hdr_var.get()

                def _on_ok(info: Dict[str, List[str]]) -> None:
                    names = list(info.keys())
                    cb_sheet["values"] = names
                    if names:
                        sheet_var.set(names[0])
                    out_dir_var.set(os.path.dirname(path) or os.getcwd())
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_on_ok,
                )

            self._add_file_row(grid, "File Sumber", in_var, 0, on_pick=_load)
            ttk.Label(grid, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sheet = ttk.Combobox(grid, textvariable=sheet_var, state="readonly")
            cb_sheet.grid(row=1, column=1, sticky="ew", pady=4)
            ttk.Checkbutton(grid, text="Ada Header", variable=hdr_var, command=lambda: in_var.get() and _load(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))
            ttk.Label(grid, text="Format Tujuan", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            ttk.Combobox(grid, textvariable=fmt_var, values=list(FORMAT_LABELS.values()), state="readonly").grid(row=2, column=1, sticky="ew", pady=4)
            ttk.Label(grid, text="Nama File Output", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
            ttk.Entry(grid, textvariable=out_name_var).grid(row=3, column=1, sticky="ew", pady=4)
            self._add_file_row(grid, "Folder Output", out_dir_var, 4, is_dir=True)

            res_card = self._make_card(page, "Hasil Eksekusi")
            log_box = self._make_log_box(res_card, height=6)

            def _run() -> None:
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                out_dir = out_dir_var.get().strip() or os.path.dirname(path)
                self.last_output_dir = out_dir
                fmt = self._parse_fmt(fmt_var.get())
                sname = sheet_var.get().strip() or None
                oname = out_name_var.get().strip()
                hdr = hdr_var.get()
                self._run_bg(
                    "Mengonversi file...",
                    lambda cb, ev: eng.convert_file(path, sname, fmt, out_dir, oname, has_header=hdr, cancel_event=ev, progress_cb=cb),
                    on_success=lambda r: (
                        self.status_var.set(f"Konversi selesai dalam {r['elapsed']:.2f} dtk."),
                        self._log_to_text(
                            log_box,
                            f"[OK] Total baris  : {r['total_rows']:,}\n"
                            f"[OK] Waktu proses : {r['elapsed']:.2f} detik\n"
                            f"[OK] Output       : {r['output_file']}",
                        ),
                    ),
                )

            ttk.Button(card, text="Konversi Sekarang", style="Accent.TButton", command=_run).pack(anchor="e", pady=(10, 0))
            return page

        # =====================================================================
        # MODUL 5: DATA PROFILER
        # =====================================================================
        def _build_m5_profiler(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "Cek Kesehatan File (Medical Check-Up)")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar(value="(Semua Sheet)")
            hdr_var = tk.BooleanVar(value=True)

            def _load(path: str) -> None:
                hdr = hdr_var.get()

                def _on_ok(info: Dict[str, List[str]]) -> None:
                    names = list(info.keys())
                    cb_sheet["values"] = ["(Semua Sheet)"] + names
                    sheet_var.set("(Semua Sheet)")
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_on_ok,
                )

            self._add_file_row(grid, "File Sumber", in_var, 0, on_pick=_load)
            ttk.Label(grid, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sheet = ttk.Combobox(grid, textvariable=sheet_var, values=["(Semua Sheet)"], state="readonly")
            cb_sheet.grid(row=1, column=1, sticky="ew", pady=4)
            ttk.Checkbutton(grid, text="Ada Header", variable=hdr_var, command=lambda: in_var.get() and _load(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))

            res_card = self._make_card(page, "Hasil Profiling Kolom")
            cols = ("sheet", "no", "kolom", "terisi", "kosong", "unik", "spasi", "status")
            tree = ttk.Treeview(res_card, columns=cols, show="headings", height=13)
            for cid, text, w, anc in (
                ("sheet", "Sheet", 110, "w"),
                ("no", "No", 42, "center"),
                ("kolom", "Nama Kolom", 200, "w"),
                ("terisi", "Terisi %", 85, "center"),
                ("kosong", "Kosong", 75, "center"),
                ("unik", "Unik", 75, "center"),
                ("spasi", "Spasi Ekstra", 90, "center"),
                ("status", "Status", 160, "w"),
            ):
                tree.heading(cid, text=text)
                tree.column(cid, width=w, anchor=anc)
            tree.tag_configure("ok", foreground=OK)
            tree.tag_configure("warn", foreground=WARN)
            tree.tag_configure("err", foreground=ERR)
            tree.pack(fill="both", expand=True)

            def _run() -> None:
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                sel_sheet = None if sheet_var.get() == "(Semua Sheet)" else sheet_var.get()
                hdr = hdr_var.get()

                def _done(r: Dict[str, Any]) -> None:
                    self.m5_last_result = r
                    for item in tree.get_children():
                        tree.delete(item)
                    for sname, sdata in r["sheets"].items():
                        for m in sdata["metrics"]:
                            tag = "ok" if m["status"] == "Sehat" else ("err" if m["status"] == "Banyak Kosong" else "warn")
                            tree.insert(
                                "", "end",
                                values=(
                                    sname, m["no"], m["col_name"], f"{m['completeness']:.1f}%",
                                    f"{m['empty']:,}", f"{m['unique']:,}", f"{m['whitespace_count']:,}", m["status"],
                                ),
                                tags=(tag,),
                            )
                    self.status_var.set(f"Profiling selesai ({r['elapsed']:.2f} dtk) — {len(r['sheets'])} sheet dianalisis.")

                self._run_bg(
                    "Menganalisis kualitas data...",
                    lambda cb, ev: eng.profile_file(path, sheet_name=sel_sheet, has_header=hdr, cancel_event=ev, progress_cb=cb),
                    on_success=_done,
                )

            def _export_csv() -> None:
                if not self.m5_last_result:
                    messagebox.showinfo("Belum Ada Data", "Jalankan profiling terlebih dahulu.")
                    return
                dest = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv"), ("TXT", "*.txt")])
                if not dest:
                    return
                with open(dest, "w", encoding="utf-8", newline="") as f:
                    w = csv.writer(f)
                    w.writerow(["Sheet", "No", "Kolom", "Terisi", "Kosong", "Kelengkapan_Persen", "Unik", "Spasi_Ekstra", "Status"])
                    for sname, sdata in self.m5_last_result["sheets"].items():
                        for m in sdata["metrics"]:
                            w.writerow([sname, m["no"], m["col_name"], m["filled"], m["empty"], f"{m['completeness']:.2f}", m["unique"], m["whitespace_count"], m["status"]])
                self.last_output_dir = os.path.dirname(dest)
                self.status_var.set(f"Laporan profiling disimpan: {os.path.basename(dest)}")

            btn_bar = ttk.Frame(card, style="Card.TFrame")
            btn_bar.pack(anchor="e", pady=(10, 0))
            ttk.Button(btn_bar, text="Ekspor Laporan CSV", command=_export_csv).pack(side="left", padx=(0, 8))
            ttk.Button(btn_bar, text="Jalankan Profiling", style="Accent.TButton", command=_run).pack(side="left")
            return page

        # =====================================================================
        # MODUL 6: DATA SEARCHER
        # =====================================================================
        def _build_m6_searcher(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "Pencarian Cepat Tanpa Buka Excel")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar()
            scope_var = tk.StringVar(value="(Semua Kolom)")
            kw_var = tk.StringVar()
            hdr_var = tk.BooleanVar(value=True)
            export_all_var = tk.BooleanVar(value=False)
            sheets_cache: Dict[str, List[str]] = {}

            def _update_cols() -> None:
                cols = sheets_cache.get(sheet_var.get(), [])
                cb_scope["values"] = ["(Semua Kolom)"] + cols
                scope_var.set("(Semua Kolom)")

            def _load(path: str) -> None:
                hdr = hdr_var.get()

                def _on_ok(info: Dict[str, List[str]]) -> None:
                    sheets_cache.clear()
                    sheets_cache.update(info)
                    names = list(info.keys())
                    cb_sheet["values"] = names
                    if names:
                        sheet_var.set(names[0])
                    _update_cols()
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_on_ok,
                )

            self._add_file_row(grid, "File Sumber", in_var, 0, on_pick=_load)
            ttk.Label(grid, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sheet = ttk.Combobox(grid, textvariable=sheet_var, state="readonly")
            cb_sheet.grid(row=1, column=1, sticky="ew", pady=4)
            cb_sheet.bind("<<ComboboxSelected>>", lambda _e: _update_cols())
            ttk.Checkbutton(grid, text="Ada Header", variable=hdr_var, command=lambda: in_var.get() and _load(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))

            ttk.Label(grid, text="Target Kolom", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            cb_scope = ttk.Combobox(grid, textvariable=scope_var, values=["(Semua Kolom)"], state="readonly")
            cb_scope.grid(row=2, column=1, sticky="ew", pady=4)

            ttk.Label(grid, text="Kata Kunci", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
            kw_entry = ttk.Entry(grid, textvariable=kw_var)
            kw_entry.grid(row=3, column=1, sticky="ew", pady=4)
            ttk.Checkbutton(grid, text="Simpan semua hasil ke .XLSX", variable=export_all_var).grid(row=3, column=2, sticky="w", padx=(8, 0))

            res_card = self._make_card(page, "Hasil Pencarian")
            res_tree = ttk.Treeview(res_card, columns=("baris", "isi"), show="headings", height=9)
            res_tree.heading("baris", text="No Baris")
            res_tree.heading("isi", text="Ringkasan Data")
            res_tree.column("baris", width=80, anchor="center")
            res_tree.column("isi", width=760, anchor="w")
            res_tree.pack(fill="x", pady=(0, 8))

            detail_box = self._make_log_box(res_card, height=6)

            def _on_select(_e: Any) -> None:
                sel = res_tree.selection()
                if not sel or not self.m6_last_result:
                    return
                idx = res_tree.index(sel[0])
                hdrs = self.m6_last_result["headers"]
                r_num, r_data = self.m6_last_result["matches"][idx]
                lines = [f"BARIS #{r_num}"] + [f"  {hdrs[i] if i < len(hdrs) else f'Kol_{i+1}':<20}: {v}" for i, v in enumerate(r_data)]
                self._log_to_text(detail_box, "\n".join(lines))

            res_tree.bind("<<TreeviewSelect>>", _on_select)

            def _run() -> None:
                path = in_var.get().strip()
                kw = kw_var.get().strip()
                if not path or not kw:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber dan masukkan kata kunci pencarian.")
                    return
                sname = sheet_var.get().strip() or None
                tcol = None if scope_var.get() == "(Semua Kolom)" else scope_var.get()
                hdr = hdr_var.get()
                exp_dir = os.path.dirname(path) if export_all_var.get() else None
                exp_fmt = "XLSX" if export_all_var.get() else None

                def _done(r: Dict[str, Any]) -> None:
                    self.m6_last_result = r
                    for item in res_tree.get_children():
                        res_tree.delete(item)
                    for rnum, rdata in r["matches"]:
                        res_tree.insert("", "end", values=(rnum, " | ".join(str(x) for x in rdata)))
                    extra = f"\n[OK] Seluruh hasil diekspor ke: {r['output_file']}" if r.get("output_file") else ""
                    if r.get("output_file"):
                        self.last_output_dir = os.path.dirname(r["output_file"])
                    self._log_to_text(
                        detail_box,
                        ("Klik salah satu baris di atas untuk melihat detail lengkap per kolom." if r["matches"] else "Tidak ada data yang cocok.") + extra,
                    )
                    trunc = " (menampilkan 500 pertama)" if r["truncated"] else ""
                    self.status_var.set(f"Ditemukan {r['total_matches']:,} baris cocok{trunc} dalam {r['elapsed']:.2f} dtk.")

                self._run_bg(
                    "Mencari data...",
                    lambda cb, ev: eng.search_rows(
                        path, sname, kw, target_column=tcol, has_header=hdr,
                        cancel_event=ev, progress_cb=cb, export_dir=exp_dir, export_fmt=exp_fmt,
                    ),
                    on_success=_done,
                )

            def _export() -> None:
                if not self.m6_last_result or not self.m6_last_result["matches"]:
                    messagebox.showinfo("Kosong", "Belum ada hasil pencarian untuk diekspor.")
                    return
                dest = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
                if not dest:
                    return
                with open(dest, "w", encoding="utf-8", newline="") as f:
                    w = csv.writer(f)
                    w.writerow(["No_Baris"] + self.m6_last_result["headers"])
                    for rnum, rdata in self.m6_last_result["matches"]:
                        w.writerow([rnum] + rdata)
                self.last_output_dir = os.path.dirname(dest)
                self.status_var.set(f"Hasil pencarian disimpan: {os.path.basename(dest)}")

            kw_entry.bind("<Return>", lambda _e: _run())
            btn_bar = ttk.Frame(card, style="Card.TFrame")
            btn_bar.pack(anchor="e", pady=(10, 0))
            ttk.Button(btn_bar, text="Ekspor Hasil CSV", command=_export).pack(side="left", padx=(0, 8))
            ttk.Button(btn_bar, text="Cari Sekarang", style="Accent.TButton", command=_run).pack(side="left")
            return page

        # =====================================================================
        # MODUL 7: WHITESPACE SANITIZER
        # =====================================================================
        def _build_m7_sanitizer(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "1. Deteksi Kolom Berspasi Ekstra")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar()
            hdr_var = tk.BooleanVar(value=True)
            fmt_var = tk.StringVar(value=FORMAT_LABELS["XLSX"])
            out_name_var = tk.StringVar(value="data_bersih")
            out_dir_var = tk.StringVar(value=os.getcwd())

            def _load(path: str) -> None:
                hdr = hdr_var.get()

                def _on_ok(info: Dict[str, List[str]]) -> None:
                    names = list(info.keys())
                    cb_sheet["values"] = names
                    if names:
                        sheet_var.set(names[0])
                    out_dir_var.set(os.path.dirname(path) or os.getcwd())
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_on_ok,
                )

            self._add_file_row(grid, "File Sumber", in_var, 0, on_pick=_load)
            ttk.Label(grid, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sheet = ttk.Combobox(grid, textvariable=sheet_var, state="readonly")
            cb_sheet.grid(row=1, column=1, sticky="ew", pady=4)
            ttk.Checkbutton(grid, text="Ada Header", variable=hdr_var, command=lambda: in_var.get() and _load(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))

            an_card = self._make_card(page, "2. Pilih Kolom yang Akan Dibersihkan (Ctrl / Shift untuk multi-pilih)")
            tree = ttk.Treeview(an_card, columns=("no", "kolom", "dirty", "status"), show="headings", height=9, selectmode="extended")
            for cid, text, w, anc in (
                ("no", "No", 50, "center"),
                ("kolom", "Nama Kolom", 280, "w"),
                ("dirty", "Sel Spasi Ekstra", 140, "center"),
                ("status", "Status", 180, "w"),
            ):
                tree.heading(cid, text=text)
                tree.column(cid, width=w, anchor=anc)
            tree.tag_configure("dirty", foreground=WARN)
            tree.tag_configure("clean", foreground=OK)
            tree.pack(fill="x", pady=(0, 6))

            dirty_items: List[str] = []

            def _analyze() -> None:
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                sname = sheet_var.get().strip() or None
                hdr = hdr_var.get()

                def _done(r: Dict[str, Any]) -> None:
                    for item in tree.get_children():
                        tree.delete(item)
                    dirty_items.clear()
                    for m in r["analysis"]:
                        tag = "dirty" if m["dirty_count"] > 0 else "clean"
                        st = "Perlu Dibersihkan" if m["dirty_count"] > 0 else "Bersih"
                        iid = tree.insert("", "end", values=(m["no"], m["col_name"], f"{m['dirty_count']:,}", st), tags=(tag,))
                        if m["dirty_count"] > 0:
                            dirty_items.append(iid)
                    tree.selection_set(dirty_items)
                    self.status_var.set(f"Analisis selesai ({r['elapsed']:.2f} dtk): {len(dirty_items)} kolom mengandung spasi ekstra.")

                self._run_bg(
                    "Mendeteksi spasi ekstra...",
                    lambda cb, ev: eng.analyze_whitespace(path, sname, has_header=hdr, cancel_event=ev, progress_cb=cb),
                    on_success=_done,
                )

            sel_bar = ttk.Frame(an_card, style="Card.TFrame")
            sel_bar.pack(fill="x")
            ttk.Button(sel_bar, text="Pilih Semua Kolom Kotor", command=lambda: tree.selection_set(dirty_items)).pack(side="left", padx=(0, 6))
            ttk.Button(sel_bar, text="Pilih Semua Kolom", command=lambda: tree.selection_set(tree.get_children())).pack(side="left")
            ttk.Button(card, text="Analisis Spasi Sekarang", style="Accent.TButton", command=_analyze).pack(anchor="e", pady=(8, 0))

            out_card = self._make_card(page, "3. Eksekusi Pembersihan & Simpan")
            og = ttk.Frame(out_card, style="Card.TFrame")
            og.pack(fill="x")
            og.columnconfigure(1, weight=1)
            ttk.Label(og, text="Format Output", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Combobox(og, textvariable=fmt_var, values=list(FORMAT_LABELS.values()), state="readonly").grid(row=0, column=1, sticky="ew", pady=4)
            ttk.Label(og, text="Nama File Output", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(og, textvariable=out_name_var).grid(row=1, column=1, sticky="ew", pady=4)
            self._add_file_row(og, "Folder Output", out_dir_var, 2, is_dir=True)

            def _clean() -> None:
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                selected = [tree.item(iid, "values")[1] for iid in tree.selection()]
                if not selected:
                    messagebox.showwarning("Pilih Kolom", "Pilih minimal 1 kolom pada tabel di atas.")
                    return
                out_dir = out_dir_var.get().strip() or os.path.dirname(path)
                self.last_output_dir = out_dir
                fmt = self._parse_fmt(fmt_var.get())
                sname = sheet_var.get().strip() or None
                oname = out_name_var.get().strip()
                hdr = hdr_var.get()

                self._run_bg(
                    "Membersihkan spasi ekstra...",
                    lambda _cb, ev: eng.sanitize_whitespace(path, sname, selected, fmt, out_dir, oname, has_header=hdr, cancel_event=ev),
                    on_success=lambda r: (
                        self.status_var.set(f"Selesai ({r['elapsed']:.2f} dtk): {r['cleaned_cells']:,} sel dibersihkan -> {os.path.basename(r['output_file'])}"),
                        messagebox.showinfo("Berhasil Dibersihkan", f"{r['cleaned_cells']:,} sel spasi sampah berhasil dirapikan.\nFile: {r['output_file']}"),
                    ),
                    indeterminate=True,
                )

            ttk.Button(out_card, text="Bersihkan & Simpan File", style="Accent.TButton", command=_clean).pack(anchor="e", pady=(10, 0))
            return page

        # =====================================================================
        # HELPER TEMPLATE MANAGER (Dipakai Modul 8 & 9)
        # =====================================================================
        def _load_templates_safe(self, show_error: bool = True) -> bool:
            if not eng.OPENPYXL_AVAILABLE:
                if show_error:
                    messagebox.showerror("openpyxl Belum Terpasang", "Pasang openpyxl terlebih dahulu untuk memakai config_master.xlsx.")
                return False
            try:
                self.active_config_path = eng.get_default_config_path()
                self.master_config = eng.load_master_config(self.active_config_path, max_wait_seconds=3)
                return True
            except Exception as exc:
                if show_error:
                    messagebox.showerror(
                        "Gagal Memuat Template",
                        f"Tidak dapat membaca/membuat file konfigurasi:\n{self.active_config_path}\n\nDetail: {exc}",
                    )
                self.status_var.set(f"Gagal memuat template: {exc}")
                return False

        def _save_templates_safe(self, updated: Dict[str, Dict[str, Any]]) -> bool:
            if not eng.OPENPYXL_AVAILABLE:
                messagebox.showerror("openpyxl Belum Terpasang", "Pasang openpyxl terlebih dahulu untuk menyimpan config_master.xlsx.")
                return False
            try:
                saved_path = eng.save_master_config(updated, self.active_config_path, max_wait_seconds=3)
                self.active_config_path = saved_path
                self.master_config = updated
                return True
            except PermissionError:
                messagebox.showerror(
                    "File Config Sedang Terkunci",
                    f"Gagal menyimpan karena file sedang dibuka di Excel atau folder tidak bisa ditulis:\n{self.active_config_path}\n\n"
                    "Tutup config_master.xlsx di Excel lalu coba simpan ulang.",
                )
                return False
            except Exception as exc:
                messagebox.showerror(
                    "Gagal Menyimpan Template",
                    f"Terjadi kesalahan saat menyimpan ke:\n{self.active_config_path}\n\nDetail: {exc}",
                )
                return False

        def _notify_template_pickers(self) -> None:
            for cb in self.template_sync_callbacks:
                try:
                    cb()
                except Exception:
                    pass

        def _build_template_picker(self, parent: tk.Widget, group_var: tk.StringVar, on_change: Optional[Callable[[], None]] = None) -> Callable[[], None]:
            bar = ttk.Frame(parent, style="Card.TFrame")
            bar.pack(fill="x", pady=(0, 6))
            ttk.Label(bar, text="Template:", style="Card.TLabel").pack(side="left", padx=(0, 6))
            cb = ttk.Combobox(bar, textvariable=group_var, state="readonly", width=34)
            cb.pack(side="left", padx=(0, 6))

            def _apply_local() -> None:
                gids = list(self.master_config.keys())
                cb["values"] = gids
                if gids and group_var.get() not in gids:
                    group_var.set(gids[0])
                elif not gids:
                    group_var.set("")
                if on_change:
                    on_change()

            def _refresh() -> None:
                if self._load_templates_safe():
                    self._notify_template_pickers()
                    self.status_var.set(f"Template dimuat ({len(self.master_config)} group) dari {os.path.basename(self.active_config_path)}.")

            def _add() -> None:
                self._load_templates_safe(show_error=False)
                dlg = TemplateDialog(
                    self.root,
                    "Tambah Template Fixed-Width",
                    existing_ids=list(self.master_config.keys()),
                )
                self.root.wait_window(dlg)
                if dlg.result:
                    gid, ginfo = dlg.result
                    updated = dict(self.master_config)
                    updated[gid] = ginfo
                    if self._save_templates_safe(updated):
                        group_var.set(gid)
                        self._notify_template_pickers()
                        self.last_output_dir = os.path.dirname(self.active_config_path)
                        self.status_var.set(f"Template '{gid}' berhasil disimpan ke {self.active_config_path}.")
                        messagebox.showinfo("Template Tersimpan", f"Template '{gid}' berhasil disimpan!\n\nLokasi: {self.active_config_path}")

            def _edit() -> None:
                if not self.master_config:
                    self._load_templates_safe(show_error=False)
                gid = group_var.get()
                if not gid or gid not in self.master_config:
                    messagebox.showinfo("Pilih Template", "Klik 'Muat' lalu pilih template yang ingin diedit.")
                    return
                dlg = TemplateDialog(
                    self.root,
                    f"Edit Template: {gid}",
                    gid,
                    self.master_config[gid],
                    edit_mode=True,
                )
                self.root.wait_window(dlg)
                if dlg.result:
                    _, ginfo = dlg.result
                    updated = dict(self.master_config)
                    updated[gid] = ginfo
                    if self._save_templates_safe(updated):
                        self._notify_template_pickers()
                        self.last_output_dir = os.path.dirname(self.active_config_path)
                        self.status_var.set(f"Perubahan template '{gid}' berhasil disimpan.")
                        messagebox.showinfo("Template Diperbarui", f"Perubahan template '{gid}' berhasil disimpan!\n\nLokasi: {self.active_config_path}")

            def _delete() -> None:
                gid = group_var.get()
                if not gid or gid not in self.master_config:
                    return
                if messagebox.askyesno("Hapus Template", f"Hapus template '{gid}' dari config_master.xlsx?"):
                    updated = dict(self.master_config)
                    updated.pop(gid, None)
                    if self._save_templates_safe(updated):
                        group_var.set("")
                        self._notify_template_pickers()
                        self.status_var.set(f"Template '{gid}' dihapus dari config_master.xlsx.")

            cb.bind("<<ComboboxSelected>>", lambda _e: on_change() if on_change else None)
            ttk.Button(bar, text="Muat", command=_refresh).pack(side="left", padx=2)
            ttk.Button(bar, text="+ Baru", command=_add).pack(side="left", padx=2)
            ttk.Button(bar, text="Edit", command=_edit).pack(side="left", padx=2)
            ttk.Button(bar, text="Hapus", style="Danger.TButton", command=_delete).pack(side="left", padx=2)

            path_lbl = ttk.Label(parent, text=f"File config: {self.active_config_path}", style="CardMuted.TLabel")
            path_lbl.pack(anchor="w", pady=(0, 2))
            self.template_sync_callbacks.append(lambda: (path_lbl.configure(text=f"File config: {self.active_config_path}"), _apply_local()))

            if eng.OPENPYXL_AVAILABLE and not self.master_config:
                self._load_templates_safe(show_error=False)
            _apply_local()
            return _refresh

        # =====================================================================
        # MODUL 8: FIXED-WIDTH SPLITTER (MID)
        # =====================================================================
        def _build_m8_fw_splitter(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            tpl_card = self._make_card(page, "1. Template Fixed-Width (config_master.xlsx)")
            group_var = tk.StringVar()
            tpl_info_var = tk.StringVar(value="Klik 'Muat' untuk membaca template dari config_master.xlsx.")
            ttk.Label(tpl_card, textvariable=tpl_info_var, style="CardMuted.TLabel").pack(anchor="w")

            def _on_tpl_change() -> None:
                gid = group_var.get()
                g = self.master_config.get(gid)
                if g:
                    total = sum(r["length"] for r in g["kolom_rules"])
                    cols_str = ", ".join(f"{r['kolom']}({r['length']})" for r in g["kolom_rules"])
                    tpl_info_var.set(f"{g['nama_group']} — Total {total} karakter: {cols_str}")
                else:
                    tpl_info_var.set("Belum ada template dipilih.")

            self._build_template_picker(tpl_card, group_var, on_change=_on_tpl_change)

            src_card = self._make_card(page, "2. File Sumber & Pengaturan Potong")
            grid = ttk.Frame(src_card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar()
            src_col_var = tk.StringVar()
            single_raw_var = tk.BooleanVar(value=True)
            has_hdr_var = tk.BooleanVar(value=False)
            inc_orig_var = tk.BooleanVar(value=False)
            inc_hdr_var = tk.BooleanVar(value=True)
            trim_var = tk.BooleanVar(value=False)
            fmt_var = tk.StringVar(value=FORMAT_LABELS["XLSX"])
            out_name_var = tk.StringVar()
            out_dir_var = tk.StringVar(value=os.getcwd())
            s_cache: Dict[str, List[str]] = {}

            def _upd_src_cols() -> None:
                cols = s_cache.get(sheet_var.get(), [])
                cb_scol["values"] = cols
                if cols:
                    src_col_var.set(cols[0])

            def _load(path: str) -> None:
                try:
                    info = eng.inspect_file_sheets(path, has_header=has_hdr_var.get(), single_column_raw=single_raw_var.get())
                    s_cache.clear()
                    s_cache.update(info)
                    names = list(info.keys())
                    cb_sheet["values"] = names
                    if names:
                        sheet_var.set(names[0])
                    _upd_src_cols()
                    out_dir_var.set(os.path.dirname(path) or os.getcwd())
                except Exception as exc:
                    messagebox.showerror("Gagal Membaca File", str(exc))

            self._add_file_row(grid, "File Sumber", in_var, 0, on_pick=_load)
            ttk.Label(grid, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sheet = ttk.Combobox(grid, textvariable=sheet_var, state="readonly")
            cb_sheet.grid(row=1, column=1, sticky="ew", pady=4)
            cb_sheet.bind("<<ComboboxSelected>>", lambda _e: _upd_src_cols())
            ttk.Label(grid, text="Kolom String", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            cb_scol = ttk.Combobox(grid, textvariable=src_col_var, state="readonly")
            cb_scol.grid(row=2, column=1, sticky="ew", pady=4)

            opts = ttk.Frame(src_card, style="Card.TFrame")
            opts.pack(fill="x", pady=6)
            ttk.Checkbutton(opts, text="Mode Raw 1 Kolom (file TXT/DAT/PRN)", variable=single_raw_var, command=lambda: in_var.get() and _load(in_var.get())).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(opts, text="Ada Header", variable=has_hdr_var, command=lambda: in_var.get() and _load(in_var.get())).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(opts, text="Sertakan Kolom Asli", variable=inc_orig_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(opts, text="Tulis Header", variable=inc_hdr_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(opts, text="Trim Spasi Hasil", variable=trim_var).pack(side="left")

            og = ttk.Frame(src_card, style="Card.TFrame")
            og.pack(fill="x", pady=(4, 0))
            og.columnconfigure(1, weight=1)
            ttk.Label(og, text="Format Output", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Combobox(og, textvariable=fmt_var, values=list(FORMAT_LABELS.values()), state="readonly").grid(row=0, column=1, sticky="ew", pady=4)
            ttk.Label(og, text="Nama Output (opsional)", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(og, textvariable=out_name_var).grid(row=1, column=1, sticky="ew", pady=4)
            self._add_file_row(og, "Folder Output", out_dir_var, 2, is_dir=True)

            res_card = self._make_card(page, "Preview Hasil Potong (5 Baris Pertama)")
            log_box = self._make_log_box(res_card, height=8)

            def _run() -> None:
                gid = group_var.get()
                if not gid or gid not in self.master_config:
                    messagebox.showwarning("Template Belum Dipilih", "Klik 'Muat' lalu pilih template fixed-width.")
                    return
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                out_dir = out_dir_var.get().strip() or os.path.dirname(path)
                self.last_output_dir = out_dir
                rules = [dict(r) for r in self.master_config[gid]["kolom_rules"]]
                fmt = self._parse_fmt(fmt_var.get())
                self._run_bg(
                    "Memotong fixed-width...",
                    lambda _cb, ev: eng.split_fixed_width(
                        path, sheet_var.get() or None, src_col_var.get(), gid, rules, fmt,
                        out_dir, out_name_var.get().strip(),
                        has_header=has_hdr_var.get(), single_column_raw=single_raw_var.get(),
                        include_original=inc_orig_var.get(), include_header=inc_hdr_var.get(),
                        trim_parts=trim_var.get(), cancel_event=ev,
                    ),
                    on_success=lambda r: (
                        self.status_var.set(f"Selesai ({r['elapsed']:.2f} dtk): {r['total_rows']:,} baris dipotong."),
                        self._log_to_text(
                            log_box,
                            f"[OK] Output : {r['output_file']}\n"
                            f"[OK] Header : {' | '.join(r['headers'])}\n\n"
                            + "\n".join(f"  {i}. {' | '.join(repr(x) for x in row)}" for i, row in enumerate(r["preview"], 1)),
                        ),
                    ),
                    indeterminate=True,
                )

            ttk.Button(src_card, text="Pecah Fixed-Width Sekarang", style="Accent.TButton", command=_run).pack(anchor="e", pady=(10, 0))
            return page

        # =====================================================================
        # MODUL 9: FIXED-WIDTH BUILDER (CONCAT)
        # =====================================================================
        def _build_m9_fw_builder(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            tpl_card = self._make_card(page, "1. Template Fixed-Width (config_master.xlsx)")
            group_var = tk.StringVar()
            mapping_vars: List[Tuple[Dict[str, Any], tk.StringVar]] = []
            src_headers: List[str] = []

            map_holder = ttk.Frame(page, style="Main.TFrame")

            src_card = self._make_card(page, "2. File Sumber & Sheet")
            sg = ttk.Frame(src_card, style="Card.TFrame")
            sg.pack(fill="x")
            sg.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar()
            has_hdr_var = tk.BooleanVar(value=True)
            inc_orig_var = tk.BooleanVar(value=False)
            inc_hdr_var = tk.BooleanVar(value=False)
            fmt_var = tk.StringVar(value=FORMAT_LABELS["TXT"])
            out_name_var = tk.StringVar()
            out_dir_var = tk.StringVar(value=os.getcwd())
            s_cache: Dict[str, List[str]] = {}

            map_card = self._make_card(map_holder, "3. Pemetaan Kolom ke Template (CONCAT + Right-Padding Spasi)")
            map_grid = ttk.Frame(map_card, style="Card.TFrame")
            map_grid.pack(fill="x")
            map_holder.pack(fill="x")

            def _rebuild_mapping() -> None:
                for w in map_grid.winfo_children():
                    w.destroy()
                mapping_vars.clear()
                gid = group_var.get()
                g = self.master_config.get(gid)
                if not g:
                    ttk.Label(map_grid, text="Klik 'Muat' lalu pilih template untuk mengatur pemetaan kolom.", style="CardMuted.TLabel").pack(anchor="w")
                    return
                choices = ["(Kosong / Spasi)"] + src_headers
                for idx, rule in enumerate(g["kolom_rules"]):
                    var = tk.StringVar(value=rule["kolom"] if rule["kolom"] in src_headers else "(Kosong / Spasi)")
                    ttk.Label(map_grid, text=f"{idx + 1}. {rule['kolom']} ({rule['length']} kar)", style="Card.TLabel", width=28).grid(row=idx, column=0, sticky="w", pady=3, padx=(0, 8))
                    ttk.Combobox(map_grid, textvariable=var, values=choices, state="readonly", width=32).grid(row=idx, column=1, sticky="w", pady=3)
                    mapping_vars.append((rule, var))

            def _auto_map() -> None:
                for idx, (_rule, var) in enumerate(mapping_vars):
                    if idx < len(src_headers):
                        var.set(src_headers[idx])
                    else:
                        var.set("(Kosong / Spasi)")

            ttk.Button(map_card, text="Auto-Map Urut Kolom", command=_auto_map).pack(anchor="w", pady=(8, 0))

            self._build_template_picker(tpl_card, group_var, on_change=_rebuild_mapping)

            def _upd_headers() -> None:
                nonlocal src_headers
                src_headers = list(s_cache.get(sheet_var.get(), []))
                _rebuild_mapping()

            def _load(path: str) -> None:
                hdr = has_hdr_var.get()

                def _on_ok(info: Dict[str, List[str]]) -> None:
                    s_cache.clear()
                    s_cache.update(info)
                    names = list(info.keys())
                    cb_sheet["values"] = names
                    if names:
                        sheet_var.set(names[0])
                    _upd_headers()
                    out_dir_var.set(os.path.dirname(path) or os.getcwd())
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_on_ok,
                )

            self._add_file_row(sg, "File Sumber", in_var, 0, on_pick=_load)
            ttk.Label(sg, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sheet = ttk.Combobox(sg, textvariable=sheet_var, state="readonly")
            cb_sheet.grid(row=1, column=1, sticky="ew", pady=4)
            cb_sheet.bind("<<ComboboxSelected>>", lambda _e: _upd_headers())
            ttk.Checkbutton(sg, text="Ada Header", variable=has_hdr_var, command=lambda: in_var.get() and _load(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))

            out_card = self._make_card(page, "4. Format Output & Eksekusi")
            opts = ttk.Frame(out_card, style="Card.TFrame")
            opts.pack(fill="x", pady=(0, 6))
            ttk.Checkbutton(opts, text="Sertakan Kolom Asli", variable=inc_orig_var).pack(side="left", padx=(0, 14))
            ttk.Checkbutton(opts, text="Tulis Baris Header", variable=inc_hdr_var).pack(side="left")

            og = ttk.Frame(out_card, style="Card.TFrame")
            og.pack(fill="x")
            og.columnconfigure(1, weight=1)
            ttk.Label(og, text="Format Output", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Combobox(og, textvariable=fmt_var, values=list(FORMAT_LABELS.values()), state="readonly").grid(row=0, column=1, sticky="ew", pady=4)
            ttk.Label(og, text="Nama Output (opsional)", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(og, textvariable=out_name_var).grid(row=1, column=1, sticky="ew", pady=4)
            self._add_file_row(og, "Folder Output", out_dir_var, 2, is_dir=True)

            res_card = self._make_card(page, "Preview Hasil Gabung (5 Baris Pertama)")
            log_box = self._make_log_box(res_card, height=8)

            def _run() -> None:
                gid = group_var.get()
                if not gid or gid not in self.master_config:
                    messagebox.showwarning("Template Belum Dipilih", "Klik 'Muat' lalu pilih template.")
                    return
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                rules = [dict(r) for r, _v in mapping_vars]
                mapped_idx: List[Optional[int]] = []
                for _r, var in mapping_vars:
                    val = var.get()
                    mapped_idx.append(src_headers.index(val) if val in src_headers else None)
                out_dir = out_dir_var.get().strip() or os.path.dirname(path)
                self.last_output_dir = out_dir
                fmt = self._parse_fmt(fmt_var.get())

                self._run_bg(
                    "Menyusun string fixed-width...",
                    lambda _cb, ev: eng.build_fixed_width(
                        path, sheet_var.get() or None, gid, rules, mapped_idx, fmt,
                        out_dir, out_name_var.get().strip(),
                        has_header=has_hdr_var.get(), include_original=inc_orig_var.get(),
                        include_header=inc_hdr_var.get(), cancel_event=ev,
                    ),
                    on_success=lambda r: (
                        self.status_var.set(f"Selesai ({r['elapsed']:.2f} dtk): {r['total_rows']:,} baris × {r['line_length']} karakter."),
                        self._log_to_text(
                            log_box,
                            f"[OK] Output        : {r['output_file']}\n"
                            f"[OK] Panjang baris : {r['line_length']} karakter\n\n"
                            + "\n".join(f"  {i}. {repr(row[-1])}" for i, row in enumerate(r["preview"], 1)),
                        ),
                    ),
                    indeterminate=True,
                )

            ttk.Button(out_card, text="Bangun Fixed-Width Sekarang", style="Accent.TButton", command=_run).pack(anchor="e", pady=(10, 0))
            _rebuild_mapping()
            return page

        # =====================================================================
        # MODUL 10: FILE LOCKER (AES)
        # =====================================================================
        def _build_m10_locker(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "Enkripsi / Dekripsi File (PBKDF2-HMAC-SHA256 + Fernet AES)")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            mode_var = tk.StringVar(value="encrypt")
            pw_var = tk.StringVar()
            pw2_var = tk.StringVar()
            show_pw_var = tk.BooleanVar(value=False)

            self._add_file_row(grid, "Target File", in_var, 0, filetypes=[("All Files", "*.*")])

            mode_bar = ttk.Frame(grid, style="Card.TFrame")
            mode_bar.grid(row=1, column=1, sticky="w", pady=6)
            ttk.Radiobutton(mode_bar, text="Enkripsi (Kunci File)", value="encrypt", variable=mode_var).pack(side="left", padx=(0, 16))
            ttk.Radiobutton(mode_bar, text="Dekripsi (Buka File)", value="decrypt", variable=mode_var).pack(side="left")

            ttk.Label(grid, text="Sandi", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            pw_entry = ttk.Entry(grid, textvariable=pw_var, show="*")
            pw_entry.grid(row=2, column=1, sticky="ew", pady=4)

            ttk.Label(grid, text="Ulangi Sandi (enkripsi)", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
            pw2_entry = ttk.Entry(grid, textvariable=pw2_var, show="*")
            pw2_entry.grid(row=3, column=1, sticky="ew", pady=4)

            def _toggle_pw() -> None:
                ch = "" if show_pw_var.get() else "*"
                pw_entry.configure(show=ch)
                pw2_entry.configure(show=ch)

            ttk.Checkbutton(grid, text="Tampilkan sandi", variable=show_pw_var, command=_toggle_pw).grid(row=4, column=1, sticky="w", pady=(2, 6))

            ttk.Label(
                card,
                text="Penting: Kunci dibuat langsung dari sandi (tidak ada backdoor). Dilindungi header DPWLOCK1 & penulisan atomic agar file tidak rusak jika terputus.",
                style="CardMuted.TLabel",
            ).pack(anchor="w", pady=(4, 8))

            res_card = self._make_card(page, "Log Keamanan")
            log_box = self._make_log_box(res_card, height=6)

            def _run() -> None:
                path = in_var.get().strip()
                pw = pw_var.get()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih target file terlebih dahulu.")
                    return
                if not pw:
                    messagebox.showwarning("Sandi Kosong", "Masukkan sandi terlebih dahulu.")
                    return
                if mode_var.get() == "encrypt":
                    if pw != pw2_var.get():
                        messagebox.showwarning("Sandi Tidak Cocok", "Konfirmasi sandi harus sama dengan sandi.")
                        return
                    fn = lambda _cb, ev: eng.encrypt_file(path, pw, cancel_event=ev)
                    act_label = "Mengenkripsi file..."
                    ok_word = "Dienkripsi"
                else:
                    fn = lambda _cb, ev: eng.decrypt_file(path, pw, cancel_event=ev)
                    act_label = "Mendekripsi file..."
                    ok_word = "Didekripsi"

                def _done(r: Dict[str, Any]) -> None:
                    pw_var.set("")
                    pw2_var.set("")
                    self.last_output_dir = os.path.dirname(r["file"])
                    self.status_var.set(f"File berhasil {ok_word.lower()} dalam {r['elapsed']:.2f} dtk.")
                    self._log_to_text(
                        log_box,
                        f"[OK] Status : Berhasil {ok_word}\n"
                        f"[OK] File   : {r['file']}\n"
                        f"[OK] Ukuran : {r['size']:,} bytes\n"
                        f"[OK] Waktu  : {r['elapsed']:.2f} detik",
                    )

                self._run_bg(act_label, fn, on_success=_done, indeterminate=True)

            ttk.Button(card, text="Jalankan Enkripsi / Dekripsi", style="Accent.TButton", command=_run).pack(anchor="e")
            return page

        # =====================================================================
        # MODUL 11: DATA COMPARATOR / DIFF (BANDINGKAN 2 FILE)
        # =====================================================================
        def _build_m11_comparator(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "1. Pilih 2 File yang Akan Dibandingkan (Baseline vs Terbaru)")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            file_a_var = tk.StringVar()
            sheet_a_var = tk.StringVar()
            file_b_var = tk.StringVar()
            sheet_b_var = tk.StringVar()
            hdr_var = tk.BooleanVar(value=True)
            ignore_case_var = tk.BooleanVar(value=False)
            ignore_ws_var = tk.BooleanVar(value=True)
            export_xlsx_var = tk.BooleanVar(value=True)
            out_name_var = tk.StringVar(value="hasil_diff")
            out_dir_var = tk.StringVar(value=os.getcwd())

            cache_a: Dict[str, List[str]] = {}
            cache_b: Dict[str, List[str]] = {}

            def _refresh_common_keys() -> None:
                cols_a = cache_a.get(sheet_a_var.get(), [])
                cols_b = cache_b.get(sheet_b_var.get(), [])
                common = [c for c in cols_a if c in cols_b] if cols_b else list(cols_a)
                key_lb.delete(0, "end")
                for c in common:
                    key_lb.insert("end", c)

            def _load_a(path: str) -> None:
                hdr = hdr_var.get()

                def _ok(info: Dict[str, List[str]]) -> None:
                    cache_a.clear()
                    cache_a.update(info)
                    names = list(info.keys())
                    cb_sa["values"] = names
                    if names:
                        sheet_a_var.set(names[0])
                    _refresh_common_keys()
                    self.status_var.set(f"File A dimuat ({len(names)} sheet).")

                self._run_light_bg(
                    f"Memindai File A ({os.path.basename(path)})...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_ok,
                )

            def _load_b(path: str) -> None:
                hdr = hdr_var.get()

                def _ok(info: Dict[str, List[str]]) -> None:
                    cache_b.clear()
                    cache_b.update(info)
                    names = list(info.keys())
                    cb_sb["values"] = names
                    if names:
                        sheet_b_var.set(names[0])
                    out_dir_var.set(os.path.dirname(path) or os.getcwd())
                    _refresh_common_keys()
                    self.status_var.set(f"File B dimuat ({len(names)} sheet).")

                self._run_light_bg(
                    f"Memindai File B ({os.path.basename(path)})...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_ok,
                )

            self._add_file_row(grid, "File A (Lama / Baseline)", file_a_var, 0, on_pick=_load_a)
            ttk.Label(grid, text="Sheet File A", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sa = ttk.Combobox(grid, textvariable=sheet_a_var, state="readonly")
            cb_sa.grid(row=1, column=1, sticky="ew", pady=4)
            cb_sa.bind("<<ComboboxSelected>>", lambda _e: _refresh_common_keys())

            self._add_file_row(grid, "File B (Baru / Pembanding)", file_b_var, 2, on_pick=_load_b)
            ttk.Label(grid, text="Sheet File B", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
            cb_sb = ttk.Combobox(grid, textvariable=sheet_b_var, state="readonly")
            cb_sb.grid(row=3, column=1, sticky="ew", pady=4)
            cb_sb.bind("<<ComboboxSelected>>", lambda _e: _refresh_common_keys())

            ttk.Label(
                grid,
                text="Kolom Kunci (kosongkan = bandingkan baris per baris; pilih 1+ = Key-Based Diff):",
                style="CardMuted.TLabel",
            ).grid(row=4, column=0, columnspan=3, sticky="w", pady=(8, 2))
            key_lb = tk.Listbox(grid, selectmode="multiple", height=4, bg=CARD_ALT, fg=TEXT, selectbackground="#194350", bd=0, highlightthickness=1, highlightbackground=BORDER, exportselection=False)
            key_lb.grid(row=5, column=0, columnspan=3, sticky="ew", pady=(0, 6))

            opt_row = ttk.Frame(card, style="Card.TFrame")
            opt_row.pack(fill="x", pady=(2, 6))
            ttk.Checkbutton(opt_row, text="Ada Header", variable=hdr_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(opt_row, text="Abaikan Huruf Besar/Kecil", variable=ignore_case_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(opt_row, text="Abaikan Spasi Kiri/Kanan", variable=ignore_ws_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(opt_row, text="Ekspor Laporan Multi-Sheet .XLSX", variable=export_xlsx_var).pack(side="left")

            og = ttk.Frame(card, style="Card.TFrame")
            og.pack(fill="x")
            og.columnconfigure(1, weight=1)
            ttk.Label(og, text="Nama Output", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Entry(og, textvariable=out_name_var).grid(row=0, column=1, sticky="ew", pady=4)
            self._add_file_row(og, "Folder Output", out_dir_var, 1, is_dir=True)

            res_card = self._make_card(page, "Hasil Perbandingan (Diff)")
            summary_box = self._make_log_box(res_card, height=6)

            diff_tree = ttk.Treeview(res_card, columns=("kunci", "baris_a", "baris_b", "perubahan"), show="headings", height=9)
            for cid, text, w, anc in (
                ("kunci", "Kunci / Baris", 180, "w"),
                ("baris_a", "Baris A", 70, "center"),
                ("baris_b", "Baris B", 70, "center"),
                ("perubahan", "Detail Perubahan (Lama -> Baru)", 520, "w"),
            ):
                diff_tree.heading(cid, text=text)
                diff_tree.column(cid, width=w, anchor=anc)
            diff_tree.pack(fill="both", expand=True, pady=(8, 0))

            def _run() -> None:
                fa = file_a_var.get().strip()
                fb = file_b_var.get().strip()
                if not fa or not fb:
                    messagebox.showwarning("Input Kurang", "Pilih File A dan File B terlebih dahulu.")
                    return
                keys = [key_lb.get(i) for i in key_lb.curselection()]
                sa = sheet_a_var.get().strip() or None
                sb = sheet_b_var.get().strip() or None
                odir = out_dir_var.get().strip() or os.path.dirname(fb)
                self.last_output_dir = odir

                def _done(r: Dict[str, Any]) -> None:
                    for item in diff_tree.get_children():
                        diff_tree.delete(item)
                    for c in r["changed_preview"]:
                        diff_tree.insert("", "end", values=(c["key"], c["row_a"], c["row_b"], c["detail"]))
                    out_line = f"\n[OK] Laporan Excel : {r['output_file']}" if r.get("output_file") else ""
                    self._log_to_text(
                        summary_box,
                        f"[OK] Baris File A (Lama)      : {r['rows_a']:,}\n"
                        f"[OK] Baris File B (Baru)      : {r['rows_b']:,}\n"
                        f"[OK] Sama (Unchanged)         : {r['unchanged']:,}\n"
                        f"[WARN] Berubah (Changed)      : {r['changed']:,}\n"
                        f"[INFO] Ditambahkan (Added)    : {r['added']:,}\n"
                        f"[INFO] Dihapus (Removed)      : {r['removed']:,}\n"
                        f"[OK] Waktu proses             : {r['elapsed']:.2f} detik{out_line}",
                    )
                    self.status_var.set(
                        f"Diff selesai ({r['elapsed']:.2f} dtk): {r['changed']:,} berubah, {r['added']:,} ditambah, {r['removed']:,} dihapus."
                    )

                self._run_bg(
                    "Membandingkan 2 file...",
                    lambda cb, ev: eng.compare_files(
                        fa, sa, fb, sb,
                        key_cols=keys,
                        has_header=hdr_var.get(),
                        ignore_case=ignore_case_var.get(),
                        ignore_whitespace=ignore_ws_var.get(),
                        output_dir=odir,
                        output_name=out_name_var.get().strip() or "hasil_diff",
                        export_excel=export_xlsx_var.get(),
                        cancel_event=ev,
                        progress_cb=cb,
                    ),
                    on_success=_done,
                )

            ttk.Button(card, text="Bandingkan Sekarang", style="Accent.TButton", command=_run).pack(anchor="e", pady=(10, 0))
            return page

        # =====================================================================
        # MODUL 12: QUICK DEDUPLICATOR & FILTER
        # =====================================================================
        def _build_m12_dedupe_filter(self) -> ttk.Frame:
            page = ttk.Frame(self.page_container, style="Main.TFrame")
            card = self._make_card(page, "1. File Sumber & Pengaturan Deduplikasi / Filter")
            grid = ttk.Frame(card, style="Card.TFrame")
            grid.pack(fill="x")
            grid.columnconfigure(1, weight=1)

            in_var = tk.StringVar()
            sheet_var = tk.StringVar()
            hdr_var = tk.BooleanVar(value=True)
            dedupe_on_var = tk.BooleanVar(value=True)
            keep_var = tk.StringVar(value="first")
            export_dupes_var = tk.BooleanVar(value=True)
            ci_var = tk.BooleanVar(value=True)
            filter_col_var = tk.StringVar()
            filter_op_var = tk.StringVar(value=eng.FILTER_OPERATORS["none"])
            filter_val_var = tk.StringVar()
            fmt_var = tk.StringVar(value=FORMAT_LABELS["XLSX"])
            out_name_var = tk.StringVar(value="hasil_bersih")
            out_dir_var = tk.StringVar(value=os.getcwd())
            s_cache: Dict[str, List[str]] = {}

            def _upd_cols() -> None:
                cols = s_cache.get(sheet_var.get(), [])
                dedupe_lb.delete(0, "end")
                for c in cols:
                    dedupe_lb.insert("end", c)
                cb_fcol["values"] = cols
                if cols:
                    filter_col_var.set(cols[0])

            def _load(path: str) -> None:
                hdr = hdr_var.get()

                def _ok(info: Dict[str, List[str]]) -> None:
                    s_cache.clear()
                    s_cache.update(info)
                    names = list(info.keys())
                    cb_sheet["values"] = names
                    if names:
                        sheet_var.set(names[0])
                    _upd_cols()
                    out_dir_var.set(os.path.dirname(path) or os.getcwd())
                    self.status_var.set(f"Memuat {len(names)} sheet dari {os.path.basename(path)}.")

                self._run_light_bg(
                    f"Memindai sheet {os.path.basename(path)}...",
                    lambda: eng.inspect_file_sheets(path, has_header=hdr),
                    on_success=_ok,
                )

            self._add_file_row(grid, "File Sumber", in_var, 0, on_pick=_load)
            ttk.Label(grid, text="Sheet", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            cb_sheet = ttk.Combobox(grid, textvariable=sheet_var, state="readonly")
            cb_sheet.grid(row=1, column=1, sticky="ew", pady=4)
            cb_sheet.bind("<<ComboboxSelected>>", lambda _e: _upd_cols())
            ttk.Checkbutton(grid, text="Ada Header", variable=hdr_var, command=lambda: in_var.get() and _load(in_var.get())).grid(row=1, column=2, sticky="w", padx=(8, 0))

            # Bagian Deduplikasi
            d_card = self._make_card(page, "2. Hapus Duplikat (Deduplicator)")
            d_top = ttk.Frame(d_card, style="Card.TFrame")
            d_top.pack(fill="x", pady=(0, 6))
            ttk.Checkbutton(d_top, text="Aktifkan Hapus Duplikat", variable=dedupe_on_var).pack(side="left", padx=(0, 14))
            ttk.Radiobutton(d_top, text="Simpan Baris Pertama (Keep First)", value="first", variable=keep_var).pack(side="left", padx=(0, 12))
            ttk.Radiobutton(d_top, text="Simpan Baris Terakhir (Keep Last)", value="last", variable=keep_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(d_top, text="Ekspor Log Duplikat Dibuang (.XLSX)", variable=export_dupes_var).pack(side="left")

            ttk.Label(d_card, text="Kolom Kunci Duplikat (kosongkan = cek seluruh kolom; pilih 1+ = cek kolom terpilih):", style="CardMuted.TLabel").pack(anchor="w", pady=(0, 2))
            dedupe_lb = tk.Listbox(d_card, selectmode="multiple", height=4, bg=CARD_ALT, fg=TEXT, selectbackground="#194350", bd=0, highlightthickness=1, highlightbackground=BORDER, exportselection=False)
            dedupe_lb.pack(fill="x")

            # Bagian Filter Cepat
            f_card = self._make_card(page, "3. Filter Baris Cepat (Opsional)")
            fg = ttk.Frame(f_card, style="Card.TFrame")
            fg.pack(fill="x")
            fg.columnconfigure(3, weight=1)
            ttk.Label(fg, text="Kolom", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=4)
            cb_fcol = ttk.Combobox(fg, textvariable=filter_col_var, state="readonly", width=22)
            cb_fcol.grid(row=0, column=1, sticky="w", padx=(0, 8), pady=4)
            ttk.Combobox(fg, textvariable=filter_op_var, values=list(eng.FILTER_OPERATORS.values()), state="readonly", width=28).grid(row=0, column=2, sticky="w", padx=(0, 8), pady=4)
            ttk.Entry(fg, textvariable=filter_val_var).grid(row=0, column=3, sticky="ew", pady=4)
            ttk.Checkbutton(f_card, text="Abaikan huruf besar/kecil (Case-Insensitive)", variable=ci_var).pack(anchor="w", pady=(4, 0))

            # Output
            out_card = self._make_card(page, "4. Output & Hasil Eksekusi")
            og = ttk.Frame(out_card, style="Card.TFrame")
            og.pack(fill="x")
            og.columnconfigure(1, weight=1)
            ttk.Label(og, text="Format Output", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Combobox(og, textvariable=fmt_var, values=list(FORMAT_LABELS.values()), state="readonly").grid(row=0, column=1, sticky="ew", pady=4)
            ttk.Label(og, text="Nama Output", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(og, textvariable=out_name_var).grid(row=1, column=1, sticky="ew", pady=4)
            self._add_file_row(og, "Folder Output", out_dir_var, 2, is_dir=True)

            log_box = self._make_log_box(out_card, height=6)

            def _resolve_op(label: str) -> str:
                for k, v in eng.FILTER_OPERATORS.items():
                    if label == v or label == k:
                        return k
                return "none"

            def _run() -> None:
                path = in_var.get().strip()
                if not path:
                    messagebox.showwarning("Input Kurang", "Pilih file sumber terlebih dahulu.")
                    return
                f_op = _resolve_op(filter_op_var.get())
                if not dedupe_on_var.get() and f_op == "none":
                    messagebox.showwarning("Tidak Ada Operasi", "Aktifkan Hapus Duplikat atau pilih operator Filter terlebih dahulu.")
                    return
                odir = out_dir_var.get().strip() or os.path.dirname(path)
                self.last_output_dir = odir
                dcols = [dedupe_lb.get(i) for i in dedupe_lb.curselection()]

                def _done(r: Dict[str, Any]) -> None:
                    self._log_to_text(
                        log_box,
                        f"[OK] Baris input       : {r['total_input']:,}\n"
                        f"[OK] Tersaring filter  : {r['filtered_out']:,}\n"
                        f"[OK] Duplikat dibuang  : {r['duplicates_removed']:,}\n"
                        f"[OK] Baris bersih      : {r['total_output']:,}\n"
                        f"[OK] Waktu proses      : {r['elapsed']:.2f} detik\n"
                        + "\n".join(f"[OK] Output            : {p}" for p in r["output_files"]),
                    )
                    self.status_var.set(
                        f"Selesai ({r['elapsed']:.2f} dtk): {r['total_output']:,} baris bersih, {r['duplicates_removed']:,} duplikat dibuang."
                    )

                self._run_bg(
                    "Menjalankan deduplikasi & filter...",
                    lambda cb, ev: eng.deduplicate_and_filter(
                        path,
                        sheet_var.get().strip() or None,
                        odir,
                        out_name_var.get().strip() or "hasil_bersih",
                        fmt=self._parse_fmt(fmt_var.get()),
                        has_header=hdr_var.get(),
                        dedupe_enabled=dedupe_on_var.get(),
                        dedupe_cols=dcols,
                        keep_mode=keep_var.get(),
                        export_removed_dupes=export_dupes_var.get(),
                        filter_col=filter_col_var.get().strip() or None,
                        filter_op=f_op,
                        filter_val=filter_val_var.get().strip(),
                        case_insensitive=ci_var.get(),
                        cancel_event=ev,
                        progress_cb=cb,
                    ),
                    on_success=_done,
                )

            ttk.Button(out_card, text="Jalankan Deduplikasi & Filter", style="Accent.TButton", command=_run).pack(anchor="e", pady=(10, 0))
            return page

    root = tk.Tk()
    DataWorkstationGUI(root)
    root.mainloop()
    return 0


def main() -> int:
    flag_code = handle_cli_flags(sys.argv[1:])
    if flag_code is not None:
        return flag_code
    return launch_gui()


if __name__ == "__main__":
    sys.exit(main())
