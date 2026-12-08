"""Balance Dashboard - CPL Balance + Leave Uplifter (Servis Tyres).
Same look as Enroll Sync (blue accent, Segoe UI, white cards).

Run alone to see it:      python balance_dashboard.py
Use inside Enroll Sync:   from balance_dashboard import BalanceDashboard
                          tab_bal = tk.Frame(nb, bg=BG); nb.add(tab_bal, text='CPL / Uplift')
                          BAL = BalanceDashboard(tab_bal, reader=iter_rows, process=my_process, verify=my_verify)

Flow (as in the sketch):
  Download Template -> fill it -> Choose File ->
    [1] CPL Balance Created        (CPL balance was created, selection + posting is automatic)
    [2] CPL Rejections             (balance NOT created - reason shown, rejection file downloads from here)
    [3] Leave Uplifter             (successful CPL rows wait here, uplift happens after verification)
    [4] Leave Uplifter Rejections  (rows rejected after verification)
Every box: tick rows (or none = all) -> Download Excel File.
"""
import csv, os, re
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# ---- colours / fonts: copied from Enroll Sync
PRIMARY, PRIMARY_D, INK, MUTED, LINE, BG = '#1565c0', '#0d47a1', '#1a1a1a', '#6b6b6b', '#e3e3e3', '#ffffff'
GREEN, ERROR_RED, PURPLE, AMBER = '#1a7f37', '#c8000f', '#6a1b9a', '#e08a00'
FN, FB = ('Segoe UI', 10), ('Segoe UI', 10, 'bold')

TEMPLATE_COLS = ['Employee ID', 'Employee Name', 'CPL Date', 'Hours', 'Remarks']
OK, NO = '\u2611', '\u2610'                      # checked / unchecked box shown in the first column


# ---------------------------------------------------------------- file helpers
def _norm(s): return re.sub(r'[^a-z0-9]', '', str(s if s is not None else '').lower())


def default_reader(path):
    """-> list of rows (lists). Used only when no reader (e.g. Enroll Sync's iter_rows) is passed in."""
    if path.lower().endswith('.csv'):
        with open(path, newline='', encoding='utf-8-sig') as f: return [r for r in csv.reader(f)]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    return [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]


def write_excel(path, headers, rows, sheet='Data'):
    """Excel with a blue header row (same blue as the exe). Falls back to CSV if openpyxl is missing."""
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        path = os.path.splitext(path)[0] + '.csv'
        with open(path, 'w', newline='', encoding='utf-8-sig') as f:
            w = csv.writer(f); w.writerow(headers); w.writerows(rows)
        return path
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1565C0'); c.alignment = Alignment(horizontal='center')
    for r in rows: ws.append(list(r))
    for i, h in enumerate(headers, 1):
        width = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if i - 1 < len(r)]) + 3
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(max(width, 12), 48)
    ws.freeze_panes = 'A2'
    wb.save(path); return path


def _parse_date(v):
    if isinstance(v, datetime): return v
    s = str(v or '').strip()
    for f in ('%d-%b-%Y', '%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d.%m.%Y', '%Y-%m-%d %H:%M:%S'):
        try: return datetime.strptime(s, f)
        except ValueError: pass
    return None


def default_process(rows):
    """PLACEHOLDER rules - replace with the real CPL balance logic.
    rows: list of dicts keyed by TEMPLATE_COLS.
    returns (ok, rejected): ok = [dict + nothing], rejected = [(dict, reason)]"""
    ok, bad, seen = [], [], set()
    for r in rows:
        emp, d, hrs = str(r['Employee ID']).strip(), _parse_date(r['CPL Date']), r['Hours']
        try: hrs = float(hrs)
        except (TypeError, ValueError): hrs = None
        key = (emp, d.date() if d else None)
        if not emp: bad.append((r, 'Employee ID is empty'))
        elif d is None: bad.append((r, 'CPL Date is missing / not a valid date'))
        elif hrs is None or hrs <= 0: bad.append((r, 'Hours must be a number above 0'))
        elif key in seen: bad.append((r, 'Duplicate row for the same employee and date'))
        else: seen.add(key); ok.append(r)
    return ok, bad


def default_verify(row):
    """PLACEHOLDER: verification before the uplift. return (True, '') or (False, 'reason')."""
    return True, ''


# ---------------------------------------------------------------- one result box
class Box(tk.Frame):
    """A card with title, description, a list with tick boxes, counter and 'Download Excel File'."""

    def __init__(self, parent, title, desc, color, cols, widths, file_stub):
        super().__init__(parent, bg=LINE)
        self.cols, self.file_stub, self.color = cols, file_stub, color
        self.items = {}                                   # iid -> (checked, values)
        inner = tk.Frame(self, bg='white'); inner.pack(fill='both', expand=True, padx=1, pady=1)
        tk.Frame(inner, bg=color, width=5).pack(side='left', fill='y')
        body = tk.Frame(inner, bg='white'); body.pack(side='left', fill='both', expand=True, padx=14, pady=12)

        top = tk.Frame(body, bg='white'); top.pack(fill='x')
        tk.Label(top, text=title, font=('Segoe UI', 12, 'bold'), fg=INK, bg='white').pack(side='left')
        self.badge = tk.Label(top, text='0', font=FB, fg='white', bg=color, padx=10, pady=1); self.badge.pack(side='right')
        tk.Label(body, text=desc, font=('Segoe UI', 9), fg=MUTED, bg='white', justify='left', anchor='w', wraplength=430).pack(fill='x', pady=(4, 8))

        tw = tk.Frame(body, bg='white'); tw.pack(fill='both', expand=True)
        self.tree = ttk.Treeview(tw, columns=('chk',) + tuple(cols), show='headings', height=6, selectmode='none')
        self.tree.heading('chk', text=NO, command=self.toggle_all); self.tree.column('chk', width=34, anchor='center', stretch=False)
        for c, w in zip(cols, widths): self.tree.heading(c, text=c); self.tree.column(c, width=w, anchor='w')
        sb = ttk.Scrollbar(tw, orient='vertical', command=self.tree.yview); self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side='left', fill='both', expand=True); sb.pack(side='right', fill='y')
        self.tree.tag_configure('odd', background='#f7f9fc')
        self.tree.bind('<Button-1>', self._click)

        bot = tk.Frame(body, bg='white'); bot.pack(fill='x', pady=(10, 0))
        self.info = tk.Label(bot, text='No data yet', font=('Segoe UI', 9), fg=MUTED, bg='white'); self.info.pack(side='left')
        self.btn = ttk.Button(bot, text='\u2b07  Download Excel File', style='Primary.TButton', command=self.download); self.btn.pack(side='right')
        self.btn.state(['disabled'])

    # -- data
    def clear(self):
        self.tree.delete(*self.tree.get_children()); self.items.clear(); self._refresh()

    def add(self, values):
        iid = self.tree.insert('', 'end', values=(NO,) + tuple(values), tags=('odd',) if len(self.items) % 2 else ())
        self.items[iid] = [False, list(values)]; self._refresh(); return iid

    def remove(self, iid):
        if iid in self.items: self.tree.delete(iid); del self.items[iid]; self._refresh()

    def set_value(self, iid, col, val):
        i = self.cols.index(col); self.items[iid][1][i] = val; self.tree.set(iid, col, val)

    # -- ticks
    def _click(self, e):
        if self.tree.identify_region(e.x, e.y) != 'cell' or self.tree.identify_column(e.x) != '#1': return
        iid = self.tree.identify_row(e.y)
        if iid: self._set(iid, not self.items[iid][0]); self._refresh()

    def _set(self, iid, on): self.items[iid][0] = on; self.tree.set(iid, 'chk', OK if on else NO)

    def toggle_all(self):
        on = not all(v[0] for v in self.items.values()) if self.items else False
        for iid in self.items: self._set(iid, on)
        self._refresh()

    def _refresh(self):
        n, t = sum(1 for v in self.items.values() if v[0]), len(self.items)
        self.badge.config(text=str(t)); self.tree.heading('chk', text=OK if t and n == t else NO)
        self.info.config(text='No data yet' if not t else (f'{n} of {t} selected' if n else f'{t} row(s) - nothing ticked = all rows'))
        self.btn.state(['!disabled'] if t else ['disabled'])

    def download(self):
        rows = [v[1] for v in self.items.values() if v[0]] or [v[1] for v in self.items.values()]
        if not rows: return
        path = filedialog.asksaveasfilename(parent=self, title='Save Excel file', defaultextension='.xlsx', initialfile=f'{self.file_stub}_{datetime.now():%Y%m%d_%H%M}.xlsx', filetypes=[('Excel', '*.xlsx')])
        if not path: return
        try: path = write_excel(path, self.cols, rows, self.file_stub[:30])
        except Exception as e: messagebox.showerror('Download', f'File could not be saved:\n{e}', parent=self); return
        messagebox.showinfo('Download', f'{len(rows)} row(s) saved:\n{path}', parent=self)


# ---------------------------------------------------------------- the dashboard
class BalanceDashboard:
    def __init__(self, parent, reader=None, process=None, verify=None, log=None):
        self.reader, self.process, self.verify, self.log = reader or default_reader, process or default_process, verify or default_verify, log or (lambda m: None)
        self.parent = parent
        if parent.winfo_toplevel() is parent: parent.configure(bg=BG)
        self._style()

        # ---- top bar: Download Template | Choose File
        bar = tk.Frame(parent, bg=BG); bar.pack(fill='x', padx=16, pady=(14, 4))
        ttk.Button(bar, text='\U0001f4e5  Download Template', command=self.download_template).pack(side='left')
        self.file_lbl = tk.Label(bar, text='No file chosen', font=('Segoe UI', 9), fg=MUTED, bg=BG); self.file_lbl.pack(side='right', padx=(10, 0))
        ttk.Button(bar, text='\U0001f4c2  Choose File', style='Primary.TButton', command=self.choose_file).pack(side='right')
        self.status = tk.Label(parent, text='Step 1: download the template, fill it, then choose the file.', font=('Segoe UI', 9), fg=MUTED, bg=BG, anchor='w')
        self.status.pack(fill='x', padx=16, pady=(0, 6))
        tk.Frame(parent, bg=LINE, height=1).pack(fill='x', padx=16, pady=(0, 8))

        # ---- 2 x 2 boxes
        grid = tk.Frame(parent, bg=BG); grid.pack(fill='both', expand=True, padx=16, pady=(0, 14))
        for i in (0, 1): grid.columnconfigure(i, weight=1, uniform='c'); grid.rowconfigure(i, weight=1, uniform='r')
        ccols, cw = ['Employee ID', 'Name', 'CPL Date', 'Hours'], [90, 130, 90, 60]
        self.b_cpl = Box(grid, 'CPL Balance Created', 'Employees whose CPL balance was created. Selection and posting happen automatically; the progress file can be downloaded from here.', GREEN, ccols + ['Status'], cw + [90], 'CPL_Balance_Created')
        self.b_cplx = Box(grid, 'CPL Rejections', 'Employees whose CPL balance was NOT created. The reason for every rejection is listed here and the rejection file downloads from here.', ERROR_RED, ccols + ['Reason'], cw + [170], 'CPL_Rejections')
        self.b_up = Box(grid, 'Leave Uplifter', 'Successful CPL rows move here. The leave uplift is done after verification.', PRIMARY, ccols + ['Status'], cw + [110], 'Leave_Uplifter')
        self.b_upx = Box(grid, 'Leave Uplifter Rejections', 'Rows rejected during verification, before the uplift, are listed here with the reason.', AMBER, ccols + ['Reason'], cw + [170], 'Leave_Uplifter_Rejections')
        for b, r, c in ((self.b_cpl, 0, 0), (self.b_cplx, 0, 1), (self.b_up, 1, 0), (self.b_upx, 1, 1)): b.grid(row=r, column=c, sticky='nsew', padx=6, pady=6)
        self.up_ids = {}                                                      # (emp, date) -> iid in the Leave Uplifter box

    def _style(self):
        s = ttk.Style()
        try: s.theme_use('clam')
        except tk.TclError: pass
        s.configure('TButton', font=FB, padding=(14, 7), background='#f2f2f2', foreground='#111111', bordercolor='#d0d0d0', lightcolor='#f2f2f2', darkcolor='#f2f2f2', relief='flat', focusthickness=0)
        s.map('TButton', background=[('pressed', '#d8d8d8'), ('active', '#e2e2e2')], foreground=[('disabled', '#a8a8a8')])
        s.configure('Primary.TButton', background=PRIMARY, foreground='white', bordercolor=PRIMARY, lightcolor=PRIMARY, darkcolor=PRIMARY)
        s.map('Primary.TButton', background=[('disabled', '#9bb8e0'), ('pressed', '#0a3d91'), ('active', PRIMARY_D)], foreground=[('disabled', 'white')])
        s.configure('Treeview', rowheight=24, fieldbackground='white', background='white', bordercolor=LINE, font=('Segoe UI', 9))
        s.configure('Treeview.Heading', font=FB, background='#f1f1f1', foreground=INK, relief='flat', padding=(6, 5))
        s.map('Treeview', background=[('selected', '#e3eefb')], foreground=[('selected', INK)])
        s.configure('Vertical.TScrollbar', background='#c9c9c9', troughcolor=BG, bordercolor=BG, lightcolor='#c9c9c9', darkcolor='#c9c9c9', arrowcolor=INK, gripcount=0)

    # -- actions
    def download_template(self):
        path = filedialog.asksaveasfilename(parent=self.parent, title='Save template', defaultextension='.xlsx', initialfile='CPL_Template.xlsx', filetypes=[('Excel', '*.xlsx')])
        if not path: return
        try: path = write_excel(path, TEMPLATE_COLS, [['404473', 'Example Name', '01-Dec-2026', 8, 'Worked on holiday']], 'CPL')
        except Exception as e: messagebox.showerror('Template', f'Template could not be saved:\n{e}', parent=self.parent); return
        self.status.config(text=f'Template saved: {path}', fg=GREEN)

    def choose_file(self):
        path = filedialog.askopenfilename(parent=self.parent, title='Choose the filled template', filetypes=[('Excel / CSV', '*.xlsx *.xls *.csv'), ('All files', '*.*')])
        if not path: return
        try: self.load_file(path)
        except Exception as e:
            self.status.config(text=f'File could not be read: {e}', fg=ERROR_RED); messagebox.showerror('Choose File', f'The file could not be read:\n{e}', parent=self.parent)

    def load_file(self, path):
        raw = [list(r) for r in self.reader(path)]
        head = next((i for i, r in enumerate(raw) if {_norm(c) for c in r} >= {_norm(c) for c in TEMPLATE_COLS[:4]}), None)
        if head is None: raise ValueError('header row not found - use the template (Employee ID, Employee Name, CPL Date, Hours)')
        idx = {_norm(c): i for i, c in enumerate(raw[head])}
        rows = []
        for r in raw[head + 1:]:
            if not any(str(x or '').strip() for x in r): continue
            rows.append({c: (r[idx[_norm(c)]] if _norm(c) in idx and idx[_norm(c)] < len(r) else '') for c in TEMPLATE_COLS})
        for b in (self.b_cpl, self.b_cplx, self.b_up, self.b_upx): b.clear()
        self.up_ids.clear()
        ok, bad = self.process(rows)
        for r in ok:
            self.b_cpl.add(self._v(r) + ['Created'])
            self.up_ids[(str(r['Employee ID']).strip(), self._d(r))] = self.b_up.add(self._v(r) + ['Awaiting verification'])
        for r, why in bad: self.b_cplx.add(self._v(r) + [why])
        self.file_lbl.config(text=os.path.basename(path), fg=INK)
        self.status.config(text=f'{len(rows)} row(s) read: {len(ok)} CPL balance created, {len(bad)} rejected.', fg=GREEN if not bad else INK)
        self.log(f'CPL file {os.path.basename(path)}: {len(ok)} created, {len(bad)} rejected')

    # -- verification result: call from the exe once Decibel has checked a row
    def run_verification(self):
        """Runs verify(row) for every row waiting in Leave Uplifter -> uplifted stays, rejected moves to the rejection box."""
        for iid in list(self.b_up.items):
            vals = self.b_up.items[iid][1]
            ok, why = self.verify(dict(zip(TEMPLATE_COLS, vals)))
            if ok: self.b_up.set_value(iid, 'Status', 'Uplifted')
            else: self.b_upx.add(vals[:4] + [why or 'Verification failed']); self.b_up.remove(iid)

    @staticmethod
    def _d(r): d = _parse_date(r['CPL Date']); return d.strftime('%d-%b-%Y') if d else str(r['CPL Date'])
    def _v(self, r): return [str(r['Employee ID']).strip(), r['Employee Name'], self._d(r), r['Hours']]


# ---------------------------------------------------------------- stand-alone window (same header as the exe)
def main():
    root = tk.Tk(); root.title('Enroll Sync - CPL / Leave Uplifter'); root.configure(bg=BG); root.geometry('1120x760'); root.minsize(980, 640)
    hd = tk.Frame(root, bg='white'); hd.pack(fill='x')
    tb = tk.Frame(hd, bg='white'); tb.pack(side='left', padx=18, pady=6)
    tk.Label(tb, text='CPL & Leave Uplifter', font=('Segoe UI', 21, 'bold'), fg=INK, bg='white').pack(anchor='w')
    tk.Label(tb, text='Servis Tyres  |  CPL balance posting and leave uplift', font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w')
    tk.Frame(root, bg=PRIMARY, height=4).pack(fill='x')
    BalanceDashboard(root)
    root.mainloop()


if __name__ == '__main__':
    main()
