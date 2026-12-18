"""DHL Map Data SVN Finder: Python/Tkinter version of the PowerShell GUI."""
import os
import re
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from urllib.parse import quote

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

DHL_YELLOW = '#FFCC00'
DHL_RED = '#D40511'
DHL_WHITE = '#FFFFFF'
DHL_LIGHT_GRAY = '#F5F5F5'
DHL_DARK_GRAY = '#333333'
DHL_GREEN = '#008000'
BASE_URL = 'https://esi-sourcecontrol.dhl.com/svn'
EXCLUDED = {'.dbe', '.mtx', '.bak', '.mdg', '.mmc', '.tmp', '.i01', '.i02', '.i03',
            '.o01', '.o02', '.o03', '.o04', '.o05', '.fnl', '.mme', '.mopt', '.mprof', '.xlsx'}
RANK = {'MAP': 0, 'TREE': 1, 'DATA': 2, 'FILE': 3}


def get_revision(path):
    """Read the working-copy revision using the Subversion CLI, if available."""
    try:
        kwargs = {'capture_output': True, 'text': True, 'timeout': 15}
        if sys.platform == 'win32':
            kwargs['creationflags'] = subprocess.CREATE_NO_WINDOW
        result = subprocess.run(['svn', 'info', '--show-item', 'revision', '--', str(path)], **kwargs)
        revision = result.stdout.strip()
        return revision if result.returncode == 0 and revision.isdigit() else 'NA'
    except (FileNotFoundError, OSError, subprocess.TimeoutExpired):
        return 'NA'


def find_matches(folder, map_number):
    root = Path(folder).resolve()
    rows = []
    for current, directories, filenames in os.walk(root):
        directories[:] = [d for d in directories if d.lower() != '.svn']
        for filename in filenames:
            path = Path(current) / filename
            ext = path.suffix.lower()
            if map_number.casefold() not in filename.casefold() or ext in EXCLUDED:
                continue
            relative = path.relative_to(root)
            if ext == '.mms':
                kind = 'MAP'
            elif any(part.casefold() == 'data' for part in relative.parts[:-1]):
                kind = 'DATA'
            elif ext in {'.json', '.mtt', '.xsd'}:
                kind = 'TREE'
            else:
                kind = 'FILE'
            svn_link = (BASE_URL + '/' + quote(root.name, safe='') + '/' +
                        '/'.join(quote(part, safe='') for part in relative.parts))
            rows.append((kind, filename, svn_link, get_revision(path)))
    return sorted(rows, key=lambda row: (RANK[row[0]], row[1].casefold()))


def save_excel(rows, map_number):
    desktop = Path.home() / 'Desktop'
    if sys.platform == 'win32':
        desktop = Path(os.environ.get('USERPROFILE', str(Path.home()))) / 'Desktop'
    if not desktop.is_dir():
        desktop = Path.home()
    destination = desktop / 'SVNLinks'
    destination.mkdir(parents=True, exist_ok=True)
    safe_number = re.sub(r'[^A-Za-z0-9_-]', '_', map_number)[:80]
    output = destination / f'{safe_number}_SVN_Report_With_WCRevision_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'SVN Results'
    sheet.append(['Type', 'Name', 'SVN Link', 'WC Revision'])
    for row in rows:
        sheet.append(list(row))
    for cell in sheet[1]:
        cell.fill = PatternFill('solid', fgColor='FFCC00')
        cell.font = Font(name='Calibri', bold=True, color='D40511')
    for i, width in enumerate((14, 48, 95, 18), 1):
        sheet.column_dimensions[get_column_letter(i)].width = width
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = sheet.dimensions
    for row in sheet.iter_rows(min_row=2):
        link_cell = row[2]
        link_cell.hyperlink = link_cell.value
        link_cell.font = Font(color='0563C1', underline='single')
    workbook.save(output)
    return output


class FinderApp:
    def __init__(self, root):
        self.root = root
        root.title('DHL Map Data SVN Finder')
        root.geometry('710x310')
        root.minsize(610, 310)
        root.configure(bg=DHL_WHITE)
        self.folder = tk.StringVar()
        self.map_number = tk.StringVar()
        self.status = tk.StringVar(value='')

        tk.Label(root, text='DHL Map Data SVN Finder', font=('Segoe UI', 16, 'bold'),
                 fg=DHL_RED, bg=DHL_WHITE).place(x=20, y=15)
        tk.Label(root, text='Partner folder', font=('Segoe UI', 10),
                 fg=DHL_DARK_GRAY, bg=DHL_WHITE).place(x=20, y=72)
        self.folder_entry = tk.Entry(root, textvariable=self.folder, font=('Segoe UI', 10),
                                     bg=DHL_LIGHT_GRAY, fg=DHL_DARK_GRAY, relief='solid', bd=1)
        self.folder_entry.place(x=145, y=70, width=420, height=28)
        self.browse_button = tk.Button(root, text='Browse...', command=self.browse,
                                       bg=DHL_YELLOW, fg=DHL_RED, font=('Segoe UI', 10, 'bold'),
                                       relief='flat', cursor='hand2')
        self.browse_button.place(x=575, y=69, width=100, height=30)
        tk.Label(root, text='Map number', font=('Segoe UI', 10),
                 fg=DHL_DARK_GRAY, bg=DHL_WHITE).place(x=20, y=120)
        tk.Entry(root, textvariable=self.map_number, font=('Segoe UI', 10),
                 bg=DHL_LIGHT_GRAY, fg=DHL_DARK_GRAY, relief='solid', bd=1).place(
                     x=145, y=118, width=240, height=28)
        self.generate_button = tk.Button(root, text='Generate Excel Report', command=self.generate,
                                         bg=DHL_YELLOW, fg=DHL_RED, font=('Segoe UI', 10, 'bold'),
                                         relief='flat', cursor='hand2')
        self.generate_button.place(x=145, y=166, width=210, height=40)
        self.status_label = tk.Label(root, textvariable=self.status, font=('Segoe UI', 9, 'bold'),
                                     fg=DHL_RED, bg=DHL_WHITE, anchor='w', justify='left',
                                     wraplength=660)
        self.status_label.place(x=20, y=225, width=660, height=42)
        root.bind('<Configure>', self.resize)

    def resize(self, event):
        if event.widget is self.root:
            width = max(610, event.width)
            self.folder_entry.place_configure(width=width-290)
            self.browse_button.place_configure(x=width-135)
            self.status_label.place_configure(width=width-50, wraplength=width-50)

    def browse(self):
        path = filedialog.askdirectory(title='Select the partner folder')
        if path:
            self.folder.set(path)

    def generate(self):
        folder = self.folder.get().strip().strip('"')
        number = self.map_number.get().strip()
        if not Path(folder).is_dir():
            messagebox.showwarning('Invalid folder', 'Select an existing partner folder.')
            return
        if not number:
            messagebox.showwarning('Missing map number', 'Enter a map number.')
            return
        self.generate_button.config(state='disabled')
        self.status_label.config(fg=DHL_RED)
        self.status.set('Searching files and generating Excel report...')
        threading.Thread(target=self.work, args=(folder, number), daemon=True).start()

    def work(self, folder, number):
        try:
            rows = find_matches(folder, number)
            output = save_excel(rows, number)
            self.root.after(0, self.success, len(rows), output)
        except Exception as exc:
            self.root.after(0, self.failure, str(exc))

    def success(self, count, output):
        self.generate_button.config(state='normal')
        self.status_label.config(fg=DHL_GREEN)
        self.status.set(f'Completed: {count} files. {output}')
        if messagebox.askyesno('Report generated',
                               f'Found {count} matching files.\n\nSaved to:\n{output}\n\nOpen the report now?'):
            try:
                os.startfile(str(output))
            except OSError as exc:
                messagebox.showerror('Open report failed', str(exc))

    def failure(self, error):
        self.generate_button.config(state='normal')
        self.status_label.config(fg=DHL_RED)
        self.status.set('Report generation failed.')
        messagebox.showerror('Error', error)


if __name__ == '__main__':
    root = tk.Tk()
    FinderApp(root)
    root.mainloop()
