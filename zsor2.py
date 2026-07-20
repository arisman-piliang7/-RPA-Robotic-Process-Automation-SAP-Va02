"""
SAP VA01 Order Automation Tool
Membaca data dari Excel, otomasi input SAP, dan ekspor hasil ke Excel.
ID element disesuaikan dari rekaman VBS asli.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import subprocess
import sys
import os
import re
import datetime


# Auto-install dependencies
def _pip(pkg):
    try:
        __import__(pkg)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "-q"])


_pip("openpyxl")
_pip("pandas")

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────
REQUIRED_COLUMNS = [
    "Soldtoparty",
    "Shiptoparty",
    "Kode Material",
    "Order Qty",
    "Plant",
    "Description",
    "Amount",
    "Delivery Date",
]
OUTPUT_COLUMNS = REQUIRED_COLUMNS + ["SO Number", "Status", "Keterangan"]

SAP_CONFIG = {
    "order_type": "ZSOR",
    "sales_org": "2205",
    "distr_channel": "80",
    "division": "80",
    "sales_office": "2251",
}

# Shorthand SAP paths (persis dari rekaman VBS)
_SUB = "wnd[0]/usr/subSUBSCREEN_HEADER:SAPMV45A:4021/subPART-SUB:SAPMV45A:4701"
_TBL = (
    "wnd[0]/usr/tabsTAXI_TABSTRIP_OVERVIEW/tabpT\\02"
    "/ssubSUBSCREEN_BODY:SAPMV45A:4401"
    "/subSUBSCREEN_TC:SAPMV45A:4900"
    "/tblSAPMV45ATCTRL_U_ERF_AUFTRAG"
)
_BTN_PKON = (
    _TBL.replace("tblSAPMV45ATCTRL_U_ERF_AUFTRAG", "")
    + "subSUBSCREEN_BUTTONS:SAPMV45A:4050/btnBT_PKON"
)
_COND = (
    "wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\07"
    "/ssubSUBSCREEN_BODY:SAPLV69A:6201"
    "/tblSAPLV69ATCTRL_KONDITIONEN/txtKOMV-KBETR[3,0]"
)

C = {
    "bg": "#F0F7FF",
    "card": "#FFFFFF",
    "pri": "#1A73E8",
    "pri_dk": "#1557B0",
    "ok": "#34A853",
    "warn": "#FBBC04",
    "err": "#EA4335",
    "text": "#1F2D3D",
    "sub": "#5F6B7A",
    "border": "#D0E4FF",
    "r_even": "#F0F7FF",
    "r_odd": "#FFFFFF",
}
FT = ("Segoe UI", 20, "bold")
FH = ("Segoe UI", 11, "bold")
FB = ("Segoe UI", 10)
FS = ("Segoe UI", 9)
FM = ("Consolas", 9)


# ─────────────────────────────────────────────
# SO NUMBER EXTRACTOR
# ─────────────────────────────────────────────
def extract_so(text: str) -> str:
    """Ambil SO number (diawali angka 4, min 9 digit) dari status bar SAP."""
    matches = re.findall(r"\b4\d{8,}\b", text)
    return matches[0] if matches else ""


# ─────────────────────────────────────────────
# EXCEL EXPORT
# ─────────────────────────────────────────────
def export_result_excel(results: list, output_path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hasil Otomasi SAP"

    thin = Side(style="thin", color="D0E4FF")
    brd = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    hdr_fill = PatternFill("solid", fgColor="1A73E8")
    ok_fill = PatternFill("solid", fgColor="E6F4EA")
    err_fill = PatternFill("solid", fgColor="FCE8E6")
    even_fill = PatternFill("solid", fgColor="F0F7FF")
    odd_fill = PatternFill("solid", fgColor="FFFFFF")

    # ── Header row ──
    ws.row_dimensions[1].height = 32
    for ci, col in enumerate(OUTPUT_COLUMNS, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.font = Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
        c.fill = hdr_fill
        c.alignment = center
        c.border = brd

    # ── Data rows ──
    for ri, rec in enumerate(results, 2):
        is_ok = rec.get("Status") == "BERHASIL"
        base = (
            ok_fill
            if is_ok
            else (
                err_fill
                if rec.get("Status") == "GAGAL"
                else (even_fill if ri % 2 == 0 else odd_fill)
            )
        )
        ws.row_dimensions[ri].height = 22
        for ci, col in enumerate(OUTPUT_COLUMNS, 1):
            val = rec.get(col, "")
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = base
            c.border = brd
            if col == "Status":
                c.font = Font(
                    name="Segoe UI",
                    size=10,
                    bold=True,
                    color="1E7E34" if is_ok else "C62828",
                )
                c.alignment = center
            elif col == "SO Number":
                c.font = Font(
                    name="Segoe UI",
                    size=10,
                    bold=True,
                    color="1557B0" if is_ok else "9E9E9E",
                )
                c.alignment = center
            elif col in ("Order Qty", "Amount", "Plant", "Soldtoparty", "Shiptoparty"):
                c.font = Font(name="Segoe UI", size=10)
                c.alignment = center
            else:
                c.font = Font(name="Segoe UI", size=10)
                c.alignment = left

    # ── Column widths ──
    widths = {
        "Soldtoparty": 14,
        "Shiptoparty": 14,
        "Kode Material": 18,
        "Order Qty": 12,
        "Plant": 10,
        "Description": 38,
        "Amount": 18,
        "Delivery Date": 16,
        "SO Number": 18,
        "Status": 12,
        "Keterangan": 50,
    }
    for ci, col in enumerate(OUTPUT_COLUMNS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = widths.get(col, 16)

    ws.freeze_panes = "A2"

    # ── Ringkasan sheet ──
    ws2 = wb.create_sheet("Ringkasan")
    total = len(results)
    berhasil = sum(1 for r in results if r.get("Status") == "BERHASIL")
    gagal = total - berhasil
    pct = f"{berhasil/total*100:.1f}%" if total else "0%"

    ws2.column_dimensions["A"].width = 24
    ws2.column_dimensions["B"].width = 32
    ws2.cell(row=1, column=1, value="RINGKASAN HASIL OTOMASI SAP VA01").font = Font(
        bold=True, size=13, color="1A73E8", name="Segoe UI"
    )
    ws2.merge_cells("A1:B1")

    summary = [
        ("Tanggal Proses", datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
        ("Total Baris", total),
        ("Berhasil", berhasil),
        ("Gagal", gagal),
        ("Success Rate", pct),
    ]
    colors = {"Berhasil": "1E7E34", "Gagal": "C62828"}
    for ri, (lbl, val) in enumerate(summary, 3):
        lc = ws2.cell(row=ri, column=1, value=lbl)
        vc = ws2.cell(row=ri, column=2, value=val)
        lc.font = Font(bold=True, name="Segoe UI", size=10)
        vc.font = Font(name="Segoe UI", size=10, color=colors.get(lbl, "1F2D3D"))
        for cell in (lc, vc):
            cell.fill = PatternFill("solid", fgColor="F0F7FF")
            cell.alignment = Alignment(vertical="center", horizontal="left")
            cell.border = Border(
                left=Side(style="thin", color="D0E4FF"),
                right=Side(style="thin", color="D0E4FF"),
                top=Side(style="thin", color="D0E4FF"),
                bottom=Side(style="thin", color="D0E4FF"),
            )
        ws2.row_dimensions[ri].height = 24

    wb.save(output_path)


# ─────────────────────────────────────────────
# SAP AUTOMATION CORE  — sesuai rekaman VBS
# ─────────────────────────────────────────────
def run_sap_automation(df: pd.DataFrame, log_cb, result_cb, done_cb):
    """
    Tiap baris: coba proses SAP. Jika error → catat GAGAL, skip, lanjut.
    Alur persis dari rekaman VBS:
      va01 → header → sold/ship → material/qty/plant → sendVKey(0)
      → select row → description → btnBT_PKON → isi amount
      → sendVKey(0) → btn[11] (save) → sbar.doubleClick
    """
    try:
        import win32com.client
    except ImportError:
        log_cb("⚠  pywin32 tidak ditemukan. Install: pip install pywin32", "warn")
        for idx, _ in df.iterrows():
            result_cb(idx, "", "GAGAL", "pywin32 tidak tersedia")
        done_cb(success=False)
        return

    try:
        sap_gui = win32com.client.GetObject("SAPGUI")
        app = sap_gui.GetScriptingEngine
        conn = app.Children(0)
        session = conn.Children(0)
    except Exception as e:
        log_cb(f"❌ Koneksi SAP gagal: {e}", "error")
        for idx, _ in df.iterrows():
            result_cb(idx, "", "GAGAL", f"Koneksi SAP gagal: {e}")
        done_cb(success=False)
        return

    total = len(df)
    any_ok = False

    for idx, row in df.iterrows():
        row_num = idx + 1
        so_num = ""
        status = "GAGAL"
        keterangan = ""
        log_cb(f"▶  Baris {row_num}/{total} — {row['Kode Material']}", "info")

        try:
            s = session  # alias pendek

            # 1. Reset ke layar bersih — paksa close popup/dialog jika ada
            #    lalu navigasi /nva01 (buka VA01 di tab baru tanpa confirm)
            for _esc in range(3):
                try:
                    s.findById("wnd[1]").sendVKey(12)  # ESC popup jika ada
                except Exception:
                    break
            s.findById("wnd[0]").maximize()
            s.findById("wnd[0]/tbar[0]/okcd").text = "/nva01"
            s.findById("wnd[0]").sendVKey(0)

            # 2. Isi tipe order & org
            s.findById("wnd[0]/usr/ctxtVBAK-AUART").text = SAP_CONFIG["order_type"]
            s.findById("wnd[0]/usr/ctxtVBAK-VKORG").text = SAP_CONFIG["sales_org"]
            s.findById("wnd[0]/usr/ctxtVBAK-VTWEG").text = SAP_CONFIG["distr_channel"]
            s.findById("wnd[0]/usr/ctxtVBAK-SPART").text = SAP_CONFIG["division"]
            s.findById("wnd[0]/usr/ctxtVBAK-VKBUR").text = SAP_CONFIG["sales_office"]
            s.findById("wnd[0]/usr/ctxtVBAK-VKBUR").setFocus()
            s.findById("wnd[0]/usr/ctxtVBAK-VKBUR").caretPosition = 4
            s.findById("wnd[0]").sendVKey(0)

            # 3. Sold-to & Ship-to Party
            s.findById(f"{_SUB}/ctxtKUAGV-KUNNR").text = str(row["Soldtoparty"])
            s.findById(f"{_SUB}/ctxtKUWEV-KUNNR").text = str(row["Shiptoparty"])

            # 4. Material, Qty, Plant
            s.findById(f"{_TBL}/ctxtRV45A-MABNR[1,0]").text = str(row["Kode Material"])
            s.findById(f"{_TBL}/txtRV45A-KWMENG[2,0]").text = str(int(row["Order Qty"]))
            s.findById(f"{_TBL}/ctxtVBAP-WERKS[12,0]").text = str(row["Plant"])
            s.findById(f"{_TBL}/ctxtVBAP-WERKS[12,0]").setFocus()
            s.findById(f"{_TBL}/ctxtVBAP-WERKS[12,0]").caretPosition = 4
            s.findById("wnd[0]").sendVKey(0)

            # 5. Pilih baris & isi Description
            s.findById(_TBL).getAbsoluteRow(0).selected = True
            s.findById(f"{_TBL}/txtVBAP-ARKTX[5,0]").text = str(row["Description"])
            s.findById(f"{_TBL}/txtVBAP-POSNR[0,0]").setFocus()
            s.findById(f"{_TBL}/txtVBAP-POSNR[0,0]").caretPosition = 4

            # 6. Buka kondisi harga (btnBT_PKON)
            s.findById(_BTN_PKON).press()

            # 7. Isi Amount
            s.findById(_COND).text = str(row["Amount"])
            s.findById(_COND).setFocus()
            s.findById(_COND).caretPosition = len(str(row["Amount"]))
            s.findById("wnd[0]").sendVKey(0)

            # 8. Save — btn[11] persis rekaman VBS
            s.findById("wnd[0]/tbar[0]/btn[11]").press()

            # 9. Tangani popup konfirmasi jika muncul (wnd[1])
            #    Contoh: "Do you want to save?" → tekan Enter / Yes
            import time

            time.sleep(0.4)
            try:
                popup = s.findById("wnd[1]")
                # Coba tekan Enter (konfirmasi default)
                popup.sendVKey(0)
                time.sleep(0.3)
            except Exception:
                pass  # tidak ada popup, lanjut

            # 10. Baca SO dari status bar
            sbar_text = s.findById("wnd[0]/sbar").text
            so_num = extract_so(sbar_text)

            if not so_num:
                # Fallback: doubleClick sbar seperti rekaman VBS asli
                try:
                    s.findById("wnd[0]/sbar").doubleClick()
                    time.sleep(0.2)
                    sbar_text = s.findById("wnd[0]/sbar").text
                    so_num = extract_so(sbar_text)
                except Exception:
                    pass

            if so_num:
                status = "BERHASIL"
                keterangan = sbar_text
                any_ok = True
                log_cb(f"   ✔  SO: {so_num} — {sbar_text}", "success")
            else:
                status = "GAGAL"
                keterangan = f"SO tidak ditemukan. Status bar: {sbar_text}"
                log_cb(f"   ✘  SO tidak ditemukan — {sbar_text}", "error")

        except Exception as e:
            keterangan = str(e)
            log_cb(f"   ✘  Error: {e}", "error")
            log_cb(f"      → Skip ke baris berikutnya", "warn")
            # Recovery: tutup semua popup lalu paksa kembali ke menu awal
            import time

            for _try in range(3):
                try:
                    session.findById("wnd[1]").sendVKey(12)  # ESC popup
                    time.sleep(0.2)
                except Exception:
                    break
            try:
                session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
                session.findById("wnd[0]").sendVKey(0)
                time.sleep(0.3)
            except Exception:
                pass

        result_cb(idx, so_num, status, keterangan)

    done_cb(success=any_ok)


# ─────────────────────────────────────────────
# GUI APPLICATION
# ─────────────────────────────────────────────
class SAPAutoApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SAP VA01 Automation")
        self.configure(bg=C["bg"])
        self.geometry("1150x760")
        self.minsize(950, 620)
        self.df = None
        self.results = []
        self._input_path = ""
        self._done_count = 0
        self._build_ui()

    # ════════════════════════════════════════
    # BUILD UI
    # ════════════════════════════════════════
    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self._build_header()
        self._build_body()
        self._build_footer()

    def _build_header(self):
        hdr = tk.Frame(self, bg=C["pri"], padx=24, pady=14)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.columnconfigure(1, weight=1)
        tk.Label(hdr, text="⚡", font=("Segoe UI", 22), bg=C["pri"], fg="#FFFFFF").grid(
            row=0, column=0, padx=(0, 10)
        )
        tk.Label(
            hdr,
            text="SAP VA01 Order Automation",
            font=FT,
            bg=C["pri"],
            fg="#FFFFFF",
            anchor="w",
        ).grid(row=0, column=1, sticky="w")
        tk.Label(
            hdr,
            text="Upload Excel  →  Preview  →  Run  →  Export Hasil",
            font=FS,
            bg=C["pri"],
            fg="#A8C8FF",
            anchor="w",
        ).grid(row=1, column=1, sticky="w")

    def _build_body(self):
        body = tk.Frame(self, bg=C["bg"])
        body.grid(row=1, column=0, sticky="nsew", padx=20, pady=14)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        self._build_toolbar(body)
        self._build_table(body)
        self._build_log(body)

    def _build_toolbar(self, parent):
        bar = self._card(parent)
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        bar.configure(padx=16, pady=12)

        self.btn_upload = self._mkbtn(
            bar, "📂  Pilih File Excel", self._open_file, bg=C["pri"]
        )
        self.btn_upload.pack(side="left", padx=(0, 10))

        self.lbl_file = tk.Label(
            bar, text="Belum ada file dipilih", font=FS, bg=C["card"], fg=C["sub"]
        )
        self.lbl_file.pack(side="left", padx=8)

        self.btn_export = self._mkbtn(
            bar,
            "💾  Export Hasil",
            self._export_results,
            bg="#5C6BC0",
            state="disabled",
        )
        self.btn_export.pack(side="right", padx=(10, 0))

        self.btn_run = self._mkbtn(
            bar,
            "▶  Jalankan Otomasi",
            self._run_automation,
            bg=C["ok"],
            state="disabled",
        )
        self.btn_run.pack(side="right", padx=(10, 0))

        self.lbl_count = tk.Label(bar, text="", font=FS, bg=C["card"], fg=C["sub"])
        self.lbl_count.pack(side="right", padx=8)

    def _build_table(self, parent):
        card = self._card(parent)
        card.grid(row=1, column=0, sticky="nsew", pady=(0, 10))
        card.columnconfigure(0, weight=1)
        card.rowconfigure(1, weight=1)

        tk.Label(
            card,
            text="📋  Preview Data",
            font=FH,
            bg=C["card"],
            fg=C["text"],
            anchor="w",
            padx=16,
            pady=10,
        ).grid(row=0, column=0, sticky="ew")

        self.tree = ttk.Treeview(
            card, columns=OUTPUT_COLUMNS, show="headings", height=10
        )
        self._style_tree()
        self._set_cols(OUTPUT_COLUMNS)

        vsb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=1, column=0, sticky="nsew", padx=(12, 0))
        vsb.grid(row=1, column=1, sticky="ns")
        hsb.grid(row=2, column=0, sticky="ew", padx=(12, 0))

    def _set_cols(self, cols):
        self.tree["columns"] = cols
        col_w = {
            "Soldtoparty": 10,
            "Shiptoparty": 10,
            "Kode Material": 12,
            "Order Qty": 9,
            "Plant": 8,
            "Description": 24,
            "Amount": 12,
            "Delivery Date": 12,
            "SO Number": 13,
            "Status": 9,
            "Keterangan": 30,
        }
        # convert "units" → pixels approx
        for col in cols:
            w = col_w.get(col, 10) * 9
            self.tree.heading(col, text=col)
            self.tree.column(col, width=w, anchor="center", minwidth=60)

    def _style_tree(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(
            "Treeview",
            background=C["card"],
            foreground=C["text"],
            rowheight=26,
            fieldbackground=C["card"],
            font=FB,
        )
        s.configure(
            "Treeview.Heading",
            background=C["pri"],
            foreground="#FFFFFF",
            font=FH,
            relief="flat",
            padding=5,
        )
        s.map("Treeview.Heading", background=[("active", C["pri_dk"])])
        s.map(
            "Treeview",
            background=[("selected", C["pri"])],
            foreground=[("selected", "#FFFFFF")],
        )
        self.tree.tag_configure("even", background=C["r_even"])
        self.tree.tag_configure("odd", background=C["r_odd"])
        self.tree.tag_configure("ok_row", background="#E6F4EA")
        self.tree.tag_configure("fail_row", background="#FCE8E6")

    def _build_log(self, parent):
        card = self._card(parent)
        card.grid(row=2, column=0, sticky="ew")
        card.columnconfigure(0, weight=1)

        hdr = tk.Frame(card, bg=C["card"])
        hdr.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 4))
        tk.Label(hdr, text="📟  Log Proses", font=FH, bg=C["card"], fg=C["text"]).pack(
            side="left"
        )
        self._mkbtn(
            hdr, "🗑  Bersihkan", self._clear_log, bg="#ECEFF1", fg=C["sub"], font=FS
        ).pack(side="right")

        self.log_box = tk.Text(
            card,
            height=7,
            state="disabled",
            bg="#F8FAFF",
            fg=C["text"],
            font=FM,
            relief="flat",
            padx=12,
            pady=8,
            wrap="word",
        )
        self.log_box.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 12))
        self.log_box.tag_config("info", foreground=C["pri"])
        self.log_box.tag_config("success", foreground=C["ok"])
        self.log_box.tag_config("warn", foreground="#E37400")
        self.log_box.tag_config("error", foreground=C["err"])

    def _build_footer(self):
        tk.Frame(self, bg=C["border"], height=1).grid(row=2, column=0, sticky="ew")
        bar = tk.Frame(self, bg=C["bg"], pady=8)
        bar.grid(row=3, column=0, sticky="ew", padx=20)

        self.progress = ttk.Progressbar(bar, mode="determinate", length=380)
        self.progress.pack(side="left", padx=(0, 12))
        self.lbl_status = tk.Label(bar, text="Siap", font=FS, bg=C["bg"], fg=C["sub"])
        self.lbl_status.pack(side="left")
        self.lbl_fail = tk.Label(
            bar, text="✘ 0 Gagal", font=FS, bg=C["bg"], fg=C["err"]
        )
        self.lbl_fail.pack(side="right", padx=6)
        self.lbl_ok = tk.Label(
            bar, text="✔ 0 Berhasil", font=FS, bg=C["bg"], fg=C["ok"]
        )
        self.lbl_ok.pack(side="right", padx=6)

    # ════════════════════════════════════════
    # HELPERS
    # ════════════════════════════════════════
    def _card(self, parent):
        return tk.Frame(
            parent, bg=C["card"], highlightbackground=C["border"], highlightthickness=1
        )

    def _mkbtn(
        self, parent, text, cmd, bg=C["pri"], fg="white", font=FB, state="normal"
    ):
        lbl = tk.Label(
            parent,
            text=text,
            font=font,
            bg=bg,
            fg=fg,
            padx=14,
            pady=7,
            relief="flat",
            cursor="hand2" if state != "disabled" else "arrow",
        )
        if state == "disabled":
            lbl.configure(bg="#B0BEC5", fg="#ECEFF1", cursor="arrow")
        else:
            lbl.bind("<Button-1>", lambda e: cmd())
            lbl.bind("<Enter>", lambda e: lbl.configure(bg=self._dk(bg)))
            lbl.bind("<Leave>", lambda e: lbl.configure(bg=bg))
        lbl._bg = bg
        lbl._cmd = cmd
        return lbl

    def _enable(self, lbl, bg=None):
        bg = bg or lbl._bg
        lbl.configure(bg=bg, fg="white", cursor="hand2")
        lbl.bind("<Button-1>", lambda e: lbl._cmd())
        lbl.bind("<Enter>", lambda e: lbl.configure(bg=self._dk(bg)))
        lbl.bind("<Leave>", lambda e: lbl.configure(bg=bg))

    def _disable(self, lbl):
        lbl.configure(bg="#B0BEC5", fg="#ECEFF1", cursor="arrow")
        for ev in ("<Button-1>", "<Enter>", "<Leave>"):
            lbl.unbind(ev)

    @staticmethod
    def _dk(h, a=22):
        h = h.lstrip("#")
        r, g, b = (int(h[i : i + 2], 16) for i in (0, 2, 4))
        return f"#{max(0,r-a):02X}{max(0,g-a):02X}{max(0,b-a):02X}"

    def _log(self, msg, level="info"):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n", level)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _log_t(self, msg, level="info"):
        self.after(0, lambda: self._log(msg, level))

    def _clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    # ════════════════════════════════════════
    # ACTIONS
    # ════════════════════════════════════════
    def _open_file(self):
        path = filedialog.askopenfilename(
            title="Pilih File Excel",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
        )
        if not path:
            return
        try:
            df = pd.read_excel(path)
            df.columns = [c.strip() for c in df.columns]
            missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
            if missing:
                messagebox.showerror(
                    "Kolom Tidak Lengkap",
                    f"Kolom berikut tidak ada di file:\n\n{', '.join(missing)}\n\n"
                    "Pastikan header Excel sesuai format.",
                )
                return
            self.df = df[REQUIRED_COLUMNS].copy()
            self._input_path = path
            self.results = []
            self._populate_table("input")
            self.lbl_file.configure(text=f"📄 {os.path.basename(path)}", fg=C["ok"])
            self.lbl_count.configure(text=f"{len(self.df)} baris")
            self._enable(self.btn_run, bg=C["ok"])
            self._disable(self.btn_export)
            self._log(f"File: {path}", "info")
            self._log(f"Total {len(self.df)} baris siap diproses.", "success")
        except Exception as e:
            messagebox.showerror("Gagal Membaca File", str(e))
            self._log(f"Error: {e}", "error")

    def _populate_table(self, mode="input"):
        self.tree.delete(*self.tree.get_children())
        if mode == "input":
            self._set_cols(REQUIRED_COLUMNS)
            for i, (_, row) in enumerate(self.df.iterrows()):
                tag = "even" if i % 2 == 0 else "odd"
                self.tree.insert(
                    "",
                    "end",
                    values=[str(row[c]) for c in REQUIRED_COLUMNS],
                    tags=(tag,),
                )
        else:
            self._set_cols(OUTPUT_COLUMNS)
            for rec in self.results:
                tag = "ok_row" if rec["Status"] == "BERHASIL" else "fail_row"
                self.tree.insert(
                    "",
                    "end",
                    values=[str(rec.get(c, "")) for c in OUTPUT_COLUMNS],
                    tags=(tag,),
                )

    def _run_automation(self):
        if self.df is None or len(self.df) == 0:
            messagebox.showwarning("Data Kosong", "Upload file Excel terlebih dahulu.")
            return
        if not messagebox.askyesno(
            "Konfirmasi",
            f"Akan memproses {len(self.df)} baris ke SAP.\n\n"
            "Pastikan SAP GUI sudah terbuka & login ke sistem.\n\nLanjutkan?",
        ):
            return

        # Inisialisasi results
        self.results = []
        for _, row in self.df.iterrows():
            rec = {c: row[c] for c in REQUIRED_COLUMNS}
            rec.update({"SO Number": "", "Status": "PENDING", "Keterangan": ""})
            self.results.append(rec)

        self._disable(self.btn_run)
        self._disable(self.btn_upload)
        self._disable(self.btn_export)
        self.progress["maximum"] = len(self.df)
        self.progress["value"] = 0
        self._done_count = 0
        self.lbl_ok.configure(text="✔ 0 Berhasil")
        self.lbl_fail.configure(text="✘ 0 Gagal")
        self._log("── Memulai Otomasi SAP VA01 ──", "info")
        self.lbl_status.configure(text="Berjalan...")

        threading.Thread(
            target=run_sap_automation,
            args=(self.df, self._log_t, self._on_row_result, self._on_done),
            daemon=True,
        ).start()

    def _on_row_result(self, idx, so_num, status, keterangan):
        def _upd():
            self.results[idx]["SO Number"] = so_num
            self.results[idx]["Status"] = status
            self.results[idx]["Keterangan"] = keterangan
            self._done_count += 1
            self.progress["value"] = self._done_count
            ok = sum(1 for r in self.results if r["Status"] == "BERHASIL")
            fail = sum(1 for r in self.results if r["Status"] == "GAGAL")
            pct = int(self._done_count / max(len(self.df), 1) * 100)
            self.lbl_status.configure(
                text=f"Baris {self._done_count}/{len(self.df)} ({pct}%)"
            )
            self.lbl_ok.configure(text=f"✔ {ok} Berhasil")
            self.lbl_fail.configure(text=f"✘ {fail} Gagal")

        self.after(0, _upd)

    def _on_done(self, success=True):
        def _finish():
            self._enable(self.btn_upload, bg=C["pri"])
            self._enable(self.btn_run, bg=C["ok"])
            self._enable(self.btn_export, bg="#5C6BC0")
            self._populate_table("result")
            ok = sum(1 for r in self.results if r["Status"] == "BERHASIL")
            fail = sum(1 for r in self.results if r["Status"] == "GAGAL")
            self.lbl_status.configure(text="✔  Selesai")
            self._log(
                f"── Selesai: {ok} Berhasil, {fail} Gagal ──",
                "success" if fail == 0 else "warn",
            )
            messagebox.showinfo(
                "Proses Selesai",
                f"Otomasi selesai!\n\n"
                f"✔ Berhasil : {ok}\n"
                f"✘ Gagal    : {fail}\n\n"
                "Klik '💾 Export Hasil' untuk simpan ke Excel.",
            )

        self.after(0, _finish)

    def _export_results(self):
        if not self.results:
            messagebox.showwarning(
                "Belum Ada Hasil", "Jalankan otomasi terlebih dahulu."
            )
            return
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"Hasil_SAP_VA01_{ts}.xlsx"
        out_path = filedialog.asksaveasfilename(
            title="Simpan Hasil Excel",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")],
        )
        if not out_path:
            return
        try:
            export_result_excel(self.results, out_path)
            self._log(f"✔  Tersimpan: {out_path}", "success")
            messagebox.showinfo(
                "Export Berhasil", f"File berhasil disimpan:\n{out_path}"
            )
        except Exception as e:
            messagebox.showerror("Export Gagal", str(e))
            self._log(f"Error export: {e}", "error")


# ─────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = SAPAutoApp()
    app.mainloop()
