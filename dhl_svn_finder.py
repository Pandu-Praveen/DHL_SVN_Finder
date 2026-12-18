"""DHL Map Data SVN Finder - Python port (standard library only).

Build to exe (on Windows):
    pip install pyinstaller
    pyinstaller --onefile --windowed --name DHL_SVN_Finder dhl_svn_finder.py
"""
import os
import re
import shutil
import subprocess
import sys
import threading
import zipfile
from datetime import datetime
from urllib.parse import quote
from xml.sax.saxutils import escape
import tkinter as tk
from tkinter import filedialog, messagebox

# DHL theme colours
DHL_YELLOW = "#FFCC00"
DHL_RED = "#D40511"
DHL_WHITE = "#FFFFFF"
DHL_LIGHT_GRAY = "#F5F5F5"
DHL_DARK_GRAY = "#333333"
DHL_GREEN = "#008000"

BASE_URL = "https://esi-sourcecontrol.dhl.com/svn/"
EXCLUDED = {".dbe", ".mtx", ".bak", ".mdg", ".mmc", ".tmp", ".i01", ".i02", ".i03",
            ".o01", ".o02", ".o03", ".o04", ".o05", ".fnl", ".mme", ".mopt", ".mprof",
            ".xlsx"}
TREE_EXT = {".json", ".mtt", ".xsd"}
RANK = {"MAP": 0, "TREE": 1, "DATA": 2, "FILE": 3}

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def enc(s):
    """Equivalent of [Uri]::EscapeDataString."""
    return quote(s, safe="")


def get_desktop():
    if sys.platform == "win32":
        try:
            import ctypes
            from ctypes import wintypes
            buf = ctypes.create_unicode_buffer(wintypes.MAX_PATH)
            # CSIDL_DESKTOPDIRECTORY = 0x10 (follows OneDrive redirection)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0 and buf.value:
                return buf.value
        except Exception:
            pass
    d = os.path.join(os.path.expanduser("~"), "Desktop")
    return d if os.path.isdir(d) else os.path.expanduser("~")


def svn_revision(svn_exe, path):
    if not svn_exe:
        return "NA"
    try:
        r = subprocess.run([svn_exe, "info", "--show-item", "revision", "--", path],
                           capture_output=True, text=True, creationflags=NO_WINDOW)
        out = r.stdout.strip()
        if r.returncode == 0 and re.fullmatch(r"\d+", out):
            return out
    except Exception:
        pass
    return "NA"


def find_files(root, map_number):
    root = os.path.abspath(root).rstrip("\\/")
    partner = os.path.basename(root)
    needle = map_number.lower()
    svn_exe = shutil.which("svn.exe") or shutil.which("svn")
    rows = []
    for dirpath, _dirs, files in os.walk(root):
        rel_dir = os.path.relpath(dirpath, root)
        segments = [] if rel_dir == "." else rel_dir.replace("/", "\\").split("\\")
        is_data = any(s.lower() == "data" for s in segments)
        for name in files:
            ext = os.path.splitext(name)[1].lower()
            if needle not in name.lower() or ext in EXCLUDED:
                continue
            full = os.path.join(dirpath, name)
            parts = segments + [name]
            url = BASE_URL + enc(partner) + "/" + "/".join(enc(p) for p in parts)
            if ext == ".mms":
                typ = "MAP"
            elif is_data:
                typ = "DATA"
            elif ext in TREE_EXT:
                typ = "TREE"
            else:
                typ = "FILE"
            rows.append((typ, name, url, svn_revision(svn_exe, full)))
    rows.sort(key=lambda r: (RANK[r[0]], r[1].lower()))
    return rows


def write_xlsx(path, rows):
    """Write a real XLSX using raw Open XML (no Excel / openpyxl needed)."""
    header = ("Type", "Name", "SVN Link", "WC Revision")
    all_rows = [header] + rows
    sh = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
          '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
          '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
          '</sheetView></sheetViews>'
          '<cols><col min="1" max="1" width="14" customWidth="1"/>'
          '<col min="2" max="2" width="48" customWidth="1"/>'
          '<col min="3" max="3" width="95" customWidth="1"/>'
          '<col min="4" max="4" width="18" customWidth="1"/></cols><sheetData>']
    for i, values in enumerate(all_rows, start=1):
        sh.append(f'<row r="{i}">')
        for c, col in enumerate("ABCD"):
            style = ' s="1"' if i == 1 else (' s="2"' if c == 2 else "")
            sh.append(f'<c r="{col}{i}" t="inlineStr"{style}><is><t>{escape(str(values[c]))}</t></is></c>')
        sh.append("</row>")
    sh.append(f'</sheetData><autoFilter ref="A1:D{len(all_rows)}"/>')
    if rows:
        sh.append("<hyperlinks>")
        for i in range(len(rows)):
            sh.append(f'<hyperlink ref="C{i + 2}" r:id="rId{i + 1}"/>')
        sh.append("</hyperlinks>")
    sh.append("</worksheet>")

    rels = ['<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for i, r in enumerate(rows):
        rels.append(f'<Relationship Id="rId{i + 1}" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                    f'Target="{escape(r[2], {chr(34): "&quot;"})}" TargetMode="External"/>')
    rels.append("</Relationships>")

    parts = {
        "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        "_rels/.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="SVN Results" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font><font><u/><color rgb="FF0563C1"/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF174A78"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>',
        "xl/worksheets/sheet1.xml": "".join(sh),
        "xl/worksheets/_rels/sheet1.xml.rels": "".join(rels),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in parts.items():
            z.writestr(name, content.encode("utf-8"))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DHL Map Data SVN Finder")
        self.geometry("710x310")
        self.minsize(610, 310)
        self.configure(bg=DHL_WHITE)
        self.option_add("*Font", ("Segoe UI", 10))

        tk.Label(self, text="DHL Map Data SVN Finder", font=("Segoe UI", 16, "bold"),
                 fg=DHL_RED, bg=DHL_WHITE, anchor="w").grid(row=0, column=0, columnspan=3,
                                                           sticky="ew", padx=20, pady=(15, 10))

        tk.Label(self, text="Partner folder", bg=DHL_WHITE, fg=DHL_DARK_GRAY,
                 anchor="w").grid(row=1, column=0, sticky="w", padx=(20, 5), pady=10)
        self.folder = self._entry()
        self.folder.grid(row=1, column=1, sticky="ew", ipady=3)
        self.browse = self._button("Browse...", self.on_browse, width=10)
        self.browse.grid(row=1, column=2, padx=(10, 20))

        tk.Label(self, text="Map number", bg=DHL_WHITE, fg=DHL_DARK_GRAY,
                 anchor="w").grid(row=2, column=0, sticky="w", padx=(20, 5), pady=10)
        self.map = self._entry()
        self.map.grid(row=2, column=1, sticky="w", ipady=3)
        self.map.configure(width=28)

        self.generate = self._button("Generate Excel Report", self.on_generate, width=22)
        self.generate.grid(row=3, column=1, sticky="w", pady=15, ipady=5)

        self.status = tk.Label(self, text="", bg=DHL_WHITE, fg=DHL_RED, anchor="nw",
                               justify="left", font=("Segoe UI", 9, "bold"), wraplength=650)
        self.status.grid(row=4, column=0, columnspan=3, sticky="ew", padx=20)
        self.bind("<Configure>", lambda e: self.status.configure(wraplength=max(200, self.winfo_width() - 40)))
        self.columnconfigure(1, weight=1)

    def _entry(self):
        return tk.Entry(self, bg=DHL_LIGHT_GRAY, fg=DHL_DARK_GRAY, relief="solid", bd=1)

    def _button(self, text, cmd, width):
        return tk.Button(self, text=text, command=cmd, bg=DHL_YELLOW, fg=DHL_RED,
                         activebackground=DHL_YELLOW, activeforeground=DHL_RED,
                         relief="flat", bd=0, cursor="hand2", width=width,
                         font=("Segoe UI", 10, "bold"))

    def on_browse(self):
        d = filedialog.askdirectory(title="Select the partner folder")
        if d:
            self.folder.delete(0, tk.END)
            self.folder.insert(0, os.path.normpath(d))

    def on_generate(self):
        folder = self.folder.get().strip().strip('"')
        map_number = self.map.get().strip()
        if not os.path.isdir(folder):
            messagebox.showwarning("Invalid folder", "Select an existing partner folder.")
            return
        if not map_number:
            messagebox.showwarning("Missing map number", "Enter a map number.")
            return
        self.generate.configure(state="disabled")
        self.status.configure(text="Searching files and generating Excel report...", fg=DHL_YELLOW)
        threading.Thread(target=self.worker, args=(folder, map_number), daemon=True).start()

    def worker(self, folder, map_number):
        try:
            rows = find_files(folder, map_number)
            dest = os.path.join(get_desktop(), "SVNLinks")
            os.makedirs(dest, exist_ok=True)
            safe = re.sub(r"[^a-zA-Z0-9_-]", "_", map_number)[:80]
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
            out = os.path.join(dest, f"{safe}_SVN_Report_With_WCRevision_{stamp}.xlsx")
            write_xlsx(out, rows)
            self.after(0, self.done, len(rows), out)
        except Exception as e:
            self.after(0, self.failed, str(e))

    def done(self, count, out):
        self.status.configure(text=f"Completed: {count} files. {out}", fg=DHL_GREEN)
        self.generate.configure(state="normal")
        if messagebox.askyesno("Report generated",
                               f"Found {count} matching files.\n\nSaved to:\n{out}\n\nOpen the report now?"):
            try:
                os.startfile(out)
            except AttributeError:
                pass

    def failed(self, msg):
        self.status.configure(text="Report generation failed.", fg=DHL_RED)
        self.generate.configure(state="normal")
        messagebox.showerror("Error", msg)


if __name__ == "__main__":
    App().mainloop()
