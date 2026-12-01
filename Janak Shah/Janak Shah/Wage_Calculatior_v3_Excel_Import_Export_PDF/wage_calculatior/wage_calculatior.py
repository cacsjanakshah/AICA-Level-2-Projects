"""Wage Calculatior — offline desktop payroll and attendance tracking.
Requires Python 3.10+; uses only the Python standard library.
"""
from __future__ import annotations

import calendar
import shutil
from datetime import timezone
from wage_reports import export_xlsx, import_xlsx, normalize_headers, excel_date, excel_time, export_pdf
import csv
import os
import sqlite3
import sys
from datetime import date, datetime, time, timedelta
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

APP_NAME = "Wage Calculatior"
BG = "#F3F6FB"
NAV = "#14233D"
NAV_HOVER = "#233957"
PRIMARY = "#3B63F1"
TEXT = "#1C2A43"
MUTED = "#66758E"
BORDER = "#E0E7F2"
WHITE = "#FFFFFF"
GREEN = "#087D60"
RED = "#C9384B"
FONT = "Segoe UI"


def data_folder() -> Path:
    """Store writable data outside the EXE's temporary bundle."""
    if os.name == 'nt':
        root = Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'WageCalculatior'
    else:
        root = Path.home() / '.wage_calculatior'
    root.mkdir(parents=True, exist_ok=True)
    return root


def parse_date(value: str) -> date:
    return date.fromisoformat(value.strip())


def parse_time(value: str) -> time:
    return datetime.strptime(value.strip(), '%H:%M').time()


def is_locked(day: date, today: date | None = None) -> bool:
    """A month becomes read-only on the 11th of the following month."""
    today = today or date.today()
    next_y = day.year + (1 if day.month == 12 else 0)
    next_m = 1 if day.month == 12 else day.month + 1
    return today >= date(next_y, next_m, 11)


def month_range(year: int, month: int) -> tuple[str, str]:
    return f'{year:04d}-{month:02d}-01', f'{year:04d}-{month:02d}-{calendar.monthrange(year, month)[1]:02d}'


def duration_minutes(day: date, start: str, end: str, break_minutes: int = 0) -> int:
    t1, t2 = parse_time(start), parse_time(end)
    a = datetime.combine(day, t1)
    b = datetime.combine(day, t2)
    if b <= a:
        b += timedelta(days=1)  # overnight shifts, maximum 24 hours
    total = int((b - a).total_seconds() // 60) - break_minutes
    if total <= 0 or total > 1440:
        raise ValueError('Working duration after break must be above 0 and at most 24 hours.')
    return total


def as_money(value) -> str:
    return f'{Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP):,.2f}'


def calculate_wage(minutes: int, monthly_one_hour_rate: str, days_in_month: int) -> Decimal:
    """Monthly 1h/day rate × actual hours / calendar days in month."""
    wage = Decimal(str(monthly_one_hour_rate)) * Decimal(minutes) / (Decimal(60) * Decimal(days_in_month))
    return wage.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)


class TimeInput(ttk.Entry):
    """Digits-only 24h time input; 0930 displays as 09:30."""
    def __init__(self, parent, value='09:00', width=10):
        self.value = tk.StringVar()
        super().__init__(parent, textvariable=self.value, width=width, font=(FONT, 10))
        self.set(value)
        self.bind('<KeyPress>', self._key)
        self.bind('<<Paste>>', self._paste)

    def set(self, value):
        digits = ''.join(ch for ch in str(value) if ch.isdigit())[:4]
        self._show(digits)

    def get(self):
        text = self.value.get()
        if len(text) != 5 or text[2] != ':':
            raise ValueError('Enter four time digits, for example 0930 for 09:30.')
        parse_time(text)
        return text

    def _show(self, digits):
        self.value.set(digits[:2] + (':' + digits[2:] if len(digits) > 2 else ''))
        self.icursor(tk.END)

    def _key(self, event):
        if event.keysym in ('Tab', 'ISO_Left_Tab', 'Return', 'Escape', 'Left', 'Right', 'Home', 'End'):
            return None
        if event.state & 0x4:  # allow copy, select-all and paste shortcut
            if event.keysym.lower() in ('c', 'a', 'v'):
                if event.keysym.lower() == 'a':
                    self.selection_range(0, tk.END)
                    return 'break'
                if event.keysym.lower() == 'v':
                    self._paste()
                    return 'break'
                return None
        digits = ''.join(ch for ch in self.value.get() if ch.isdigit())
        if event.keysym in ('BackSpace', 'Delete'):
            self._show(digits[:-1])
        elif event.char and event.char.isascii() and event.char.isdigit():
            if self.selection_present():
                digits = ''
            self._show((digits + event.char)[:4])
        return 'break'

    def _paste(self, event=None):
        try:
            content = self.clipboard_get()
        except tk.TclError:
            return 'break'
        self.set(content)
        return 'break'


class CalendarPicker(tk.Frame):
    """Read-only date field with a standard-library calendar popup."""
    def __init__(self, parent, variable, width=15):
        super().__init__(parent, bg=WHITE)
        self.variable = variable
        field = ttk.Entry(self, textvariable=variable, width=width, state='readonly', font=(FONT, 10))
        field.pack(side='left')
        tk.Button(self, text='▦', command=self.open_calendar, font=(FONT, 12),
                  bg='#EAF0FB', fg=TEXT, bd=0, cursor='hand2', padx=10).pack(side='left', padx=(5, 0))

    def open_calendar(self):
        try:
            selected = date.fromisoformat(self.variable.get())
        except ValueError:
            selected = date.today()
        popup = tk.Toplevel(self)
        popup.title('Select attendance date')
        popup.configure(bg=WHITE)
        popup.resizable(False, False)
        popup.transient(self.winfo_toplevel())
        popup.grab_set()
        display = [selected.year, selected.month]
        head = tk.Frame(popup, bg=WHITE, padx=12, pady=12)
        head.pack(fill='x')
        tk.Label(head, text='Select Date', bg=WHITE, fg=TEXT, font=(FONT, 12, 'bold')).pack(anchor='w')
        grid = tk.Frame(popup, bg=WHITE, padx=12, pady=4)
        grid.pack()
        month_title = tk.Label(grid, bg=WHITE, fg=TEXT, font=(FONT, 12, 'bold'))
        month_title.grid(row=0, column=1, columnspan=5, pady=10)

        def change(delta):
            current = date(display[0], display[1], 1)
            index = current.year * 12 + current.month - 1 + delta
            display[0], display[1] = divmod(index, 12)
            display[1] += 1
            redraw()

        tk.Button(grid, text='◀', command=lambda: change(-1), bg=WHITE, bd=0,
                  cursor='hand2').grid(row=0, column=0)
        tk.Button(grid, text='▶', command=lambda: change(1), bg=WHITE, bd=0,
                  cursor='hand2').grid(row=0, column=6)
        days_frame = tk.Frame(grid, bg=WHITE)
        days_frame.grid(row=1, column=0, columnspan=7)

        def choose(day):
            self.variable.set(date(display[0], display[1], day).isoformat())
            popup.destroy()

        def redraw():
            month_title.configure(text=f'{calendar.month_name[display[1]]} {display[0]}')
            for widget in days_frame.winfo_children():
                widget.destroy()
            for i, label in enumerate(('Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun')):
                tk.Label(days_frame, text=label, bg=WHITE, fg=MUTED, width=5,
                         font=(FONT, 9, 'bold')).grid(row=0, column=i, pady=(0, 8))
            for r, week in enumerate(calendar.monthcalendar(*display), start=1):
                for c, day in enumerate(week):
                    if day:
                        chosen = date(*display, day)
                        active = chosen == selected
                        tk.Button(days_frame, text=str(day), width=4,
                                  command=lambda n=day: choose(n), relief='flat',
                                  bg=PRIMARY if active else WHITE,
                                  fg=WHITE if active else (RED if is_locked(chosen) else TEXT),
                                  cursor='hand2').grid(row=r, column=c, padx=2, pady=2)
        redraw()
        popup.update_idletasks()
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height() + 3
        popup.geometry(f'+{x}+{y}')


class WageDB:
    def __init__(self, path: Path | str):
        self.path = Path(path)
        self.db = sqlite3.connect(str(path))
        self.db.row_factory = sqlite3.Row
        self.db.execute('PRAGMA foreign_keys=ON')
        self.db.execute('PRAGMA busy_timeout=5000')
        self.db.executescript('''
            CREATE TABLE IF NOT EXISTS employees (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                department TEXT NOT NULL,
                monthly_one_hour_rate TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            );
            CREATE TABLE IF NOT EXISTS attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                employee_id INTEGER NOT NULL REFERENCES employees(id),
                work_date TEXT NOT NULL,
                in_time TEXT NOT NULL,
                out_time TEXT NOT NULL,
                break_minutes INTEGER NOT NULL DEFAULT 0,
                worked_minutes INTEGER NOT NULL,
                rate_snapshot TEXT NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                modified_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(employee_id, work_date)
            );
            CREATE INDEX IF NOT EXISTS idx_attendance_day ON attendance(work_date);
            CREATE TABLE IF NOT EXISTS special_attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                employee_id INTEGER NOT NULL REFERENCES employees(id),
                work_date TEXT NOT NULL,
                in_time TEXT NOT NULL,
                out_time TEXT NOT NULL,
                break_minutes INTEGER NOT NULL DEFAULT 0,
                worked_minutes INTEGER NOT NULL,
                hourly_rate TEXT NOT NULL,
                remarks TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                modified_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            );
            CREATE INDEX IF NOT EXISTS idx_special_day ON special_attendance(work_date);
            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                event_time TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                action TEXT NOT NULL,
                details TEXT NOT NULL
            );
        ''')
        self.db.commit()

    def log(self, action: str, details: str):
        self.db.execute('INSERT INTO audit_log(action, details) VALUES (?, ?)', (action, details))

    def add_employee(self, name: str, department: str, rate: str):
        name, department = name.strip(), department.strip()
        if not name or not department:
            raise ValueError('Employee name and department are required.')
        num = Decimal(rate)
        if not num.is_finite() or num < 0:
            raise ValueError('Wage rate must be a non-negative number.')
        with self.db:
            cur = self.db.execute('INSERT INTO employees(name, department, monthly_one_hour_rate) VALUES (?, ?, ?)',
                                  (name, department, str(num)))
            self.log('ADD_EMPLOYEE', f'Employee #{cur.lastrowid}: {name}; department={department}; rate={num}')

    def update_employee(self, emp_id: int, name: str, department: str, rate: str, active: bool):
        name, department = name.strip(), department.strip()
        if not name or not department:
            raise ValueError('Employee name and department are required.')
        num = Decimal(rate)
        if not num.is_finite() or num < 0:
            raise ValueError('Wage rate must be a non-negative number.')
        with self.db:
            self.db.execute('UPDATE employees SET name=?, department=?, monthly_one_hour_rate=?, active=? WHERE id=?',
                            (name, department, str(num), int(active), emp_id))
            self.log('UPDATE_EMPLOYEE', f'Employee #{emp_id}: {name}; department={department}; rate={num}; active={active}')

    def employees(self, active_only=False):
        q = 'SELECT * FROM employees' + (' WHERE active=1' if active_only else '') + ' ORDER BY name COLLATE NOCASE, id'
        return self.db.execute(q).fetchall()

    def employee(self, emp_id: int):
        return self.db.execute('SELECT * FROM employees WHERE id=?', (emp_id,)).fetchone()

    def save_attendance(self, emp_id: int, day: date, start: str, end: str, break_min: int):
        if is_locked(day):
            raise ValueError(f'{day:%B %Y} is frozen. Entries cannot be added or changed after the 10th of the next month.')
        if day > date.today():
            raise ValueError('Future-dated attendance is not permitted.')
        if break_min < 0 or break_min >= 1440:
            raise ValueError('Break must be between 0 and 1,439 minutes.')
        worked = duration_minutes(day, start, end, break_min)
        emp = self.employee(emp_id)
        if emp is None:
            raise ValueError('Employee not found.')
        if not emp['active']:
            raise ValueError('Inactive employee cannot have new attendance entries.')
        existing = self.db.execute('SELECT * FROM attendance WHERE employee_id=? AND work_date=?',
                                   (emp_id, day.isoformat())).fetchone()
        with self.db:
            if existing:
                # Keep original rate snapshot when editing an attendance entry.
                self.db.execute('''UPDATE attendance SET in_time=?, out_time=?, break_minutes=?, worked_minutes=?,
                                   modified_at=CURRENT_TIMESTAMP WHERE id=?''', (start, end, break_min, worked, existing['id']))
                self.log('EDIT_ATTENDANCE', f'Employee #{emp_id}; {day}; {start}-{end}; break={break_min}')
            else:
                self.db.execute('''INSERT INTO attendance(employee_id, work_date, in_time, out_time,
                                   break_minutes, worked_minutes, rate_snapshot) VALUES (?, ?, ?, ?, ?, ?, ?)''',
                                (emp_id, day.isoformat(), start, end, break_min, worked, emp['monthly_one_hour_rate']))
                self.log('ADD_ATTENDANCE', f'Employee #{emp_id}; {day}; {start}-{end}; break={break_min}')

    def delete_attendance(self, att_id: int):
        row = self.db.execute('SELECT * FROM attendance WHERE id=?', (att_id,)).fetchone()
        if row is None:
            raise ValueError('Attendance record not found.')
        if is_locked(parse_date(row['work_date'])):
            raise ValueError('This month is frozen and its entries cannot be deleted.')
        with self.db:
            self.db.execute('DELETE FROM attendance WHERE id=?', (att_id,))
            self.log('DELETE_ATTENDANCE', f"Employee #{row['employee_id']}; {row['work_date']}; entry #{att_id}")

    def attendance(self, year: int, month: int, emp_id: int | None = None):
        start, end = month_range(year, month)
        sql = '''SELECT a.*, e.name, e.department FROM attendance a JOIN employees e ON e.id=a.employee_id
                 WHERE a.work_date BETWEEN ? AND ?'''
        args = [start, end]
        if emp_id is not None:
            sql += ' AND a.employee_id=?'
            args.append(emp_id)
        sql += ' ORDER BY a.work_date DESC, e.name COLLATE NOCASE'
        return self.db.execute(sql, args).fetchall()

    def special_attendance(self, year: int, month: int):
        start, end = month_range(year, month)
        return self.db.execute('''SELECT s.*, e.name, e.department FROM special_attendance s
                                  JOIN employees e ON e.id=s.employee_id
                                  WHERE s.work_date BETWEEN ? AND ?
                                  ORDER BY s.work_date DESC, e.name COLLATE NOCASE, s.id DESC''', (start, end)).fetchall()

    def save_special(self, emp_id: int, day: date, start: str, end: str,
                     break_min: int, hourly_rate: str, remarks: str, entry_id=None):
        if is_locked(day):
            raise ValueError(f'{day:%B %Y} is frozen after the 10th of the following month.')
        if day > date.today():
            raise ValueError('Future attendance is not permitted.')
        if not 0 <= break_min < 1440:
            raise ValueError('Break must be between 0 and 1439 minutes.')
        minutes = duration_minutes(day, start, end, break_min)
        rate = Decimal(hourly_rate)
        if not rate.is_finite() or rate < 0:
            raise ValueError('Special hourly rate must be a non-negative number.')
        emp = self.employee(emp_id)
        if emp is None or not emp['active']:
            raise ValueError('Select an active employee.')
        values = (emp_id, day.isoformat(), start, end, break_min, minutes, str(rate), remarks.strip())
        with self.db:
            if entry_id is None:
                self.db.execute('''INSERT INTO special_attendance(employee_id, work_date, in_time, out_time,
                    break_minutes, worked_minutes, hourly_rate, remarks)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)''', values)
                self.log('ADD_SPECIAL', f'Employee #{emp_id}; {day}; hourly rate={rate}')
            else:
                old = self.db.execute('SELECT * FROM special_attendance WHERE id=?', (entry_id,)).fetchone()
                if old is None:
                    raise ValueError('Special entry not found.')
                if is_locked(parse_date(old['work_date'])):
                    raise ValueError('Existing entry belongs to a frozen month.')
                self.db.execute('''UPDATE special_attendance SET employee_id=?, work_date=?, in_time=?,
                    out_time=?, break_minutes=?, worked_minutes=?, hourly_rate=?, remarks=?,
                    modified_at=CURRENT_TIMESTAMP WHERE id=?''', values + (entry_id,))
                self.log('EDIT_SPECIAL', f'Special entry #{entry_id}; employee #{emp_id}; {day}; rate={rate}')

    def delete_special(self, entry_id: int):
        old = self.db.execute('SELECT * FROM special_attendance WHERE id=?', (entry_id,)).fetchone()
        if old is None:
            raise ValueError('Special entry not found.')
        if is_locked(parse_date(old['work_date'])):
            raise ValueError('Cannot delete a frozen-month entry.')
        with self.db:
            self.db.execute('DELETE FROM special_attendance WHERE id=?', (entry_id,))
            self.log('DELETE_SPECIAL', f'Special entry #{entry_id}')

    def payroll(self, year: int, month: int):
        ndays = calendar.monthrange(year, month)[1]
        result = {}
        for emp in self.employees():
            result[emp['id']] = {'id': emp['id'], 'name': emp['name'], 'department': emp['department'],
                                'current_rate': emp['monthly_one_hour_rate'], 'days': 0,
                                'minutes': 0, 'regular_minutes': 0, 'special_minutes': 0,
                                'regular_wage': Decimal('0'), 'special_wage': Decimal('0'),
                                'wage': Decimal('0'), '_dates': set(), '_by_rate': {}, '_special_rates': {}}
        for att in self.attendance(year, month):
            r = result[att['employee_id']]
            r['_dates'].add(att['work_date'])
            r['minutes'] += att['worked_minutes']
            r['regular_minutes'] += att['worked_minutes']
            rate = att['rate_snapshot']
            r['_by_rate'][rate] = r['_by_rate'].get(rate, 0) + att['worked_minutes']
        for att in self.special_attendance(year, month):
            r = result[att['employee_id']]
            r['_dates'].add(att['work_date'])
            r['minutes'] += att['worked_minutes']
            r['special_minutes'] += att['worked_minutes']
            rate = att['hourly_rate']
            r['_special_rates'][rate] = r['_special_rates'].get(rate, 0) + att['worked_minutes']
        for r in result.values():
            # Round each wage component once; avoid rounding each individual shift.
            regular = sum((Decimal(rate) * Decimal(mins) / (60 * ndays)
                           for rate, mins in r['_by_rate'].items()), Decimal(0))
            special = sum((Decimal(rate) * Decimal(mins) / 60
                           for rate, mins in r['_special_rates'].items()), Decimal(0))
            r['regular_wage'] = regular.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
            r['special_wage'] = special.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
            r['wage'] = r['regular_wage'] + r['special_wage']
            r['days'] = len(r['_dates'])
            del r['_dates'], r['_by_rate'], r['_special_rates']
        return sorted(result.values(), key=lambda x: (x['department'].lower(), x['name'].lower()))

    def close(self):
        self.db.close()


EMP_HEADERS = ['Employee ID', 'Employee Name', 'Department', 'Monthly Rate', 'Active']
REG_HEADERS = ['Employee ID', 'Employee Name', 'Date', 'In Time', 'Out Time', 'Break Minutes']
SPECIAL_HEADERS = ['Employee ID', 'Employee Name', 'Date', 'In Time', 'Out Time', 'Break Minutes', 'Special Hourly Rate', 'Remarks']
PAY_HEADERS = ['Employee ID', 'Employee Name', 'Department', 'Days Attended', 'Total Hours',
               'Monthly Rate (INR)', 'Regular Hours', 'Special Hours', 'Regular Wages (INR)',
               'Special Wages (INR)', 'Total Wages (INR)']


class WageApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f'{APP_NAME}  |  Attendance & Payroll')
        self.geometry('1250x770')
        self.minsize(1040, 660)
        self.configure(bg=BG)
        try:
            self.iconbitmap(str(Path(__file__).with_name('app.ico')))
        except Exception:
            pass
        self.store = WageDB(data_folder() / 'wages.db')
        self.selected_employee_id = None
        self.selected_att_id = None
        self.now = date.today()
        self.year = tk.StringVar(value=str(self.now.year))
        self.month = tk.StringVar(value=str(self.now.month))
        self.page = 'dashboard'
        self.setup_styles()
        self.build_shell()
        self.show('dashboard')
        self.protocol('WM_DELETE_WINDOW', self.exit_app)

    def exit_app(self):
        self.store.close()
        self.destroy()

    def setup_styles(self):
        style = ttk.Style(self)
        style.theme_use('clam')
        style.configure('Treeview', background=WHITE, fieldbackground=WHITE, foreground=TEXT,
                        rowheight=37, borderwidth=0, font=(FONT, 10))
        style.configure('Treeview.Heading', background='#EAF0FB', foreground=TEXT,
                        font=(FONT, 10, 'bold'), padding=(9, 12), relief='flat')
        style.map('Treeview', background=[('selected', '#DDE8FF')], foreground=[('selected', NAV)])
        style.configure('TCombobox', padding=7, fieldbackground=WHITE, background=WHITE)
        style.configure('TEntry', padding=7, fieldbackground=WHITE)

    def build_shell(self):
        self.sidebar = tk.Frame(self, bg=NAV, width=235)
        self.sidebar.pack(side='left', fill='y')
        self.sidebar.pack_propagate(False)
        tk.Label(self.sidebar, text='◈', fg='#A8BEFF', bg=NAV, font=(FONT, 34, 'bold')).pack(anchor='w', padx=27, pady=(26, 0))
        tk.Label(self.sidebar, text='WAGE', fg=WHITE, bg=NAV, font=(FONT, 22, 'bold')).pack(anchor='w', padx=28)
        tk.Label(self.sidebar, text='CALCULATIOR', fg='#A8BEFF', bg=NAV, font=(FONT, 12, 'bold')).pack(anchor='w', padx=29, pady=(0, 35))
        self.nav_buttons = {}
        for p, label in [('dashboard', '▦   Dashboard'), ('employees', '♙   Employee Master'),
                         ('attendance', '◷   Daily Attendance'), ('special', '★   Special Rate Attendance'), ('payroll', '▤   Monthly Payroll'), ('exchange', '⇅   Excel Import / Export')]:
            b = tk.Button(self.sidebar, text=label, font=(FONT, 11), anchor='w', fg='#DBE6FF',
                          bg=NAV, bd=0, activebackground=NAV_HOVER, activeforeground=WHITE,
                          cursor='hand2', padx=26, pady=15, command=lambda page=p: self.show(page))
            b.pack(fill='x', padx=10, pady=3)
            self.nav_buttons[p] = b
        tk.Label(self.sidebar, text='OFFLINE • LOCAL DATABASE', bg=NAV, fg='#8296B7', font=(FONT, 8, 'bold')).pack(side='bottom', pady=25)
        self.main = tk.Frame(self, bg=BG)
        self.main.pack(fill='both', expand=True)
        self.header = tk.Frame(self.main, bg=BG)
        self.header.pack(fill='x', padx=35, pady=(28, 12))
        self.heading = tk.Label(self.header, text='', bg=BG, fg=TEXT, font=(FONT, 23, 'bold'))
        self.heading.pack(side='left')
        self.content = tk.Frame(self.main, bg=BG)
        self.content.pack(fill='both', expand=True, padx=35, pady=(8, 22))

    def show(self, page):
        self.page = page
        for key, b in self.nav_buttons.items():
            b.configure(bg=NAV_HOVER if page == key else NAV, fg=WHITE if page == key else '#DBE6FF')
        for child in self.content.winfo_children():
            child.destroy()
        self.heading.configure(text={'dashboard': 'Dashboard', 'employees': 'Employee Master',
                                     'attendance': 'Daily Attendance', 'special': 'Special Rate Attendance', 'payroll': 'Monthly Payroll', 'exchange': 'Excel Import / Export'}[page])
        {'dashboard': self.build_dashboard, 'employees': self.build_employees,
         'attendance': self.build_attendance, 'special': self.build_special, 'payroll': self.build_payroll, 'exchange': self.build_exchange}[page]()

    def panel(self, parent, padding=20):
        f = tk.Frame(parent, bg=WHITE, highlightbackground=BORDER, highlightthickness=1, padx=padding, pady=padding)
        return f

    def label(self, parent, text, size=10, bold=False, color=MUTED, bg=WHITE):
        return tk.Label(parent, text=text, bg=bg, fg=color, font=(FONT, size, 'bold' if bold else 'normal'))

    def entry(self, parent, var, width=20):
        return ttk.Entry(parent, textvariable=var, width=width, font=(FONT, 10))

    def button(self, parent, text, action, color=PRIMARY):
        return tk.Button(parent, text=text, command=action, bg=color, fg=WHITE, activebackground=color,
                         activeforeground=WHITE, relief='flat', cursor='hand2', padx=18, pady=9,
                         font=(FONT, 10, 'bold'))

    def month_picker(self, parent, refresh):
        f = tk.Frame(parent, bg=BG)
        self.label(f, 'Month', bg=BG).pack(side='left', padx=(0, 5))
        month_values = [f'{i:02d} · {calendar.month_abbr[i]}' for i in range(1, 13)]
        picker = ttk.Combobox(f, values=month_values, width=11, state='readonly', font=(FONT, 10))
        picker.current(int(self.month.get()) - 1)
        picker.pack(side='left', padx=(0, 12))
        picker.bind('<<ComboboxSelected>>', lambda _: (self.month.set(str(picker.current() + 1)), refresh()))
        self.label(f, 'Year', bg=BG).pack(side='left', padx=(0, 5))
        years = [str(y) for y in range(self.now.year - 12, self.now.year + 2)]
        year_combo = ttk.Combobox(f, textvariable=self.year, values=years, width=7, state='readonly', font=(FONT, 10))
        year_combo.pack(side='left')
        year_combo.bind('<<ComboboxSelected>>', lambda _: refresh())
        return f

    def build_dashboard(self):
        y, m = int(self.year.get()), int(self.month.get())
        rows = self.store.payroll(y, m)
        active = sum(1 for e in self.store.employees(active_only=True))
        total_hours = sum(x['minutes'] for x in rows) / 60
        total_wages = sum((x['wage'] for x in rows), Decimal(0))
        self.label(self.content, 'Your attendance and salary overview', 11, bg=BG).pack(anchor='w', pady=(0, 14))
        self.month_picker(self.content, lambda: self.show('dashboard')).pack(anchor='w', pady=(0, 20))
        cards = tk.Frame(self.content, bg=BG)
        cards.pack(fill='x')
        stats = [('ACTIVE EMPLOYEES', str(active), '👤'), ('HOURS WORKED', f'{total_hours:,.2f} h', '◷'),
                 ('MONTHLY WAGES', f'₹ {as_money(total_wages)}', '₹')]
        for col, (k, value, ico) in enumerate(stats):
            cards.grid_columnconfigure(col, weight=1, uniform='cards')
            card = self.panel(cards, 22)
            card.grid(row=0, column=col, sticky='nsew', padx=(0 if col == 0 else 8, 8 if col < 2 else 0))
            self.label(card, k, 9, True).pack(anchor='w')
            self.label(card, value, 23, True, TEXT).pack(anchor='w', pady=(10, 4))
        details = self.panel(self.content, 22)
        details.pack(fill='x', pady=24)
        target = date(y, m, 1)
        frozen = is_locked(target)
        self.label(details, 'Payroll period', 14, True, TEXT).pack(anchor='w')
        self.label(details, f'{calendar.month_name[m]} {y}   •   {"FROZEN — READ ONLY" if frozen else "OPEN FOR ENTRY"}',
                   11, True, RED if frozen else GREEN).pack(anchor='w', pady=(9, 6))
        self.label(details, 'A month closes automatically on the 11th of the following month. '
                            'For example, October is editable through 10 November.', 10).pack(anchor='w')
        self.label(details, 'Wages = (monthly wage for 1 hour/day × total worked hours) ÷ calendar days in the month.',
                   10, color=TEXT).pack(anchor='w', pady=(12, 0))
        actions = tk.Frame(self.content, bg=BG)
        actions.pack(anchor='w')
        self.button(actions, '+ Add Attendance', lambda: self.show('attendance')).pack(side='left', padx=(0, 12))
        self.button(actions, 'View Payroll', lambda: self.show('payroll'), NAV).pack(side='left')

    def build_employees(self):
        self.selected_employee_id = None
        outer = tk.Frame(self.content, bg=BG)
        outer.pack(fill='both', expand=True)
        form = self.panel(outer, 18)
        form.pack(fill='x', pady=(0, 16))
        self.label(form, 'Add / Edit Employee', 13, True, TEXT).grid(row=0, column=0, columnspan=5, sticky='w', pady=(0, 12))
        self.emp_name = tk.StringVar()
        self.emp_dept = tk.StringVar()
        self.emp_rate = tk.StringVar()
        self.emp_active = tk.BooleanVar(value=True)
        for i, (title, var, width) in enumerate([('Employee Name', self.emp_name, 27), ('Department', self.emp_dept, 21),
                                                  ('Monthly Wage for 1h/day (₹)', self.emp_rate, 21)]):
            self.label(form, title, 9, True).grid(row=1, column=i, sticky='w', padx=(0, 15))
            self.entry(form, var, width).grid(row=2, column=i, sticky='w', padx=(0, 15), pady=(5, 10))
        ttk.Checkbutton(form, text='Active employee', variable=self.emp_active).grid(row=1, column=3, rowspan=2, padx=15)
        self.button(form, 'Save Employee', self.save_employee).grid(row=2, column=4, padx=8)
        self.button(form, 'Clear', self.clear_employee, NAV).grid(row=2, column=5)
        self.label(outer, 'Employee Directory  •  Select a row to edit', 11, True, TEXT, BG).pack(anchor='w', pady=(0, 8))
        self.emp_tree = self.tree(outer, [('id', 'ID', 55), ('name', 'EMPLOYEE NAME', 240),
                                          ('department', 'DEPARTMENT', 190), ('rate', 'MONTHLY RATE (₹)', 180),
                                          ('status', 'STATUS', 110)])
        self.emp_tree.bind('<<TreeviewSelect>>', self.select_employee)
        self.load_employees()

    def tree(self, parent, columns):
        frame = self.panel(parent, 0)
        frame.pack(fill='both', expand=True)
        ids = [c[0] for c in columns]
        view = ttk.Treeview(frame, columns=ids, show='headings', selectmode='browse')
        for key, title, width in columns:
            view.heading(key, text=title)
            view.column(key, width=width, minwidth=65, anchor='w')
        scroll = ttk.Scrollbar(frame, orient='vertical', command=view.yview)
        view.configure(yscrollcommand=scroll.set)
        view.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')
        return view

    def load_employees(self):
        for item in self.emp_tree.get_children():
            self.emp_tree.delete(item)
        for e in self.store.employees():
            self.emp_tree.insert('', 'end', iid=str(e['id']),
                                 values=(e['id'], e['name'], e['department'], as_money(e['monthly_one_hour_rate']),
                                         'Active' if e['active'] else 'Inactive'))

    def select_employee(self, _=None):
        selection = self.emp_tree.selection()
        if not selection:
            return
        emp = self.store.employee(int(selection[0]))
        self.selected_employee_id = emp['id']
        self.emp_name.set(emp['name'])
        self.emp_dept.set(emp['department'])
        self.emp_rate.set(emp['monthly_one_hour_rate'])
        self.emp_active.set(bool(emp['active']))

    def clear_employee(self):
        self.selected_employee_id = None
        self.emp_name.set('')
        self.emp_dept.set('')
        self.emp_rate.set('')
        self.emp_active.set(True)
        for selection in self.emp_tree.selection():
            self.emp_tree.selection_remove(selection)

    def save_employee(self):
        try:
            if self.selected_employee_id is None:
                self.store.add_employee(self.emp_name.get(), self.emp_dept.get(), self.emp_rate.get())
            else:
                self.store.update_employee(self.selected_employee_id, self.emp_name.get(), self.emp_dept.get(),
                                           self.emp_rate.get(), self.emp_active.get())
            self.load_employees()
            self.clear_employee()
            messagebox.showinfo('Saved', 'Employee details saved successfully.')
        except (ValueError, InvalidOperation) as ex:
            messagebox.showerror('Invalid employee details', str(ex))

    def build_attendance(self):
        self.selected_att_id = None
        form = self.panel(self.content, 18)
        form.pack(fill='x', pady=(0, 12))
        self.label(form, 'Record Daily Working Hours', 13, True, TEXT).grid(row=0, column=0, columnspan=5, sticky='w', pady=(0, 12))
        employees = self.store.employees(active_only=True)
        self.att_employee = ttk.Combobox(form, state='readonly', width=26, font=(FONT, 10))
        self.employee_keys = {f"{e['name']}  [#{e['id']}]": e['id'] for e in employees}
        self.att_employee['values'] = list(self.employee_keys)
        self.att_date = tk.StringVar(value=date.today().isoformat())
        self.att_in = tk.StringVar(value='09:00')
        self.att_out = tk.StringVar(value='18:00')
        self.att_break = tk.StringVar(value='0')
        fields = [('Employee', self.att_employee), ('Work Date (calendar)', CalendarPicker(form, self.att_date, 12)),
                  ('In Time (4 digits)', TimeInput(form, '09:00', 10)),
                  ('Out Time (4 digits)', TimeInput(form, '18:00', 10)),
                  ('Unpaid Break (minutes)', self.entry(form, self.att_break, 10))]
        self.att_in_control = fields[2][1]
        self.att_out_control = fields[3][1]
        for i, (name, control) in enumerate(fields):
            self.label(form, name, 9, True).grid(row=1, column=i, sticky='w', padx=(0, 12))
            control.grid(row=2, column=i, sticky='w', padx=(0, 12), pady=(5, 12))
        self.button(form, 'Save Attendance', self.save_attendance).grid(row=3, column=0, sticky='w')
        self.button(form, 'Clear', self.clear_attendance, NAV).grid(row=3, column=1, sticky='w')
        self.button(form, 'Delete Selected', self.delete_attendance, RED).grid(row=3, column=2, sticky='w')
        self.label(form, 'Out time before or equal to in time is treated as a shift ending the next day.', 9).grid(row=4, column=0, columnspan=5, sticky='w', pady=(12, 0))
        toolbar = tk.Frame(self.content, bg=BG)
        toolbar.pack(fill='x', pady=(7, 12))
        self.month_picker(toolbar, lambda: self.load_attendance()).pack(side='left')
        self.att_status = self.label(toolbar, '', 10, True, bg=BG)
        self.att_status.pack(side='right')
        self.att_tree = self.tree(self.content, [('id', 'ID', 50), ('date', 'DATE', 118), ('name', 'EMPLOYEE', 210),
                                                 ('department', 'DEPARTMENT', 140), ('in', 'IN', 75), ('out', 'OUT', 75),
                                                 ('break', 'BREAK', 70), ('hours', 'HOURS', 85)])
        self.att_tree.bind('<<TreeviewSelect>>', self.select_attendance)
        self.load_attendance()

    def load_attendance(self):
        if not hasattr(self, 'att_tree') or not self.att_tree.winfo_exists():
            return
        for item in self.att_tree.get_children():
            self.att_tree.delete(item)
        year, month = int(self.year.get()), int(self.month.get())
        rows = self.store.attendance(year, month)
        for r in rows:
            self.att_tree.insert('', 'end', iid=str(r['id']),
                                 values=(r['id'], r['work_date'], r['name'], r['department'], r['in_time'],
                                         r['out_time'], r['break_minutes'], f"{r['worked_minutes']/60:.2f}"))
        self.att_status.config(text=f'{len(rows)} entries   •   ' + ('FROZEN' if is_locked(date(year, month, 1)) else 'OPEN'),
                               fg=RED if is_locked(date(year, month, 1)) else GREEN)

    def select_attendance(self, _=None):
        selected = self.att_tree.selection()
        if not selected:
            return
        row = self.store.db.execute('SELECT * FROM attendance WHERE id=?', (int(selected[0]),)).fetchone()
        if not row:
            return
        self.selected_att_id = row['id']
        for key, emp_id in self.employee_keys.items():
            if emp_id == row['employee_id']:
                self.att_employee.set(key)
                break
        self.att_date.set(row['work_date'])
        self.att_in_control.set(row['in_time'])
        self.att_out_control.set(row['out_time'])
        self.att_break.set(str(row['break_minutes']))

    def clear_attendance(self):
        self.selected_att_id = None
        self.att_employee.set('')
        self.att_date.set(date.today().isoformat())
        self.att_in_control.set('09:00')
        self.att_out_control.set('18:00')
        self.att_break.set('0')
        for s in self.att_tree.selection():
            self.att_tree.selection_remove(s)

    def save_attendance(self):
        try:
            key = self.att_employee.get()
            if key not in self.employee_keys:
                raise ValueError('Select an active employee.')
            d = parse_date(self.att_date.get())
            eid = self.employee_keys[key]
            if self.selected_att_id is not None:
                previous = self.store.db.execute('SELECT employee_id, work_date FROM attendance WHERE id=?',
                                                 (self.selected_att_id,)).fetchone()
                if previous and (previous['employee_id'] != eid or previous['work_date'] != d.isoformat()):
                    raise ValueError('To change employee/date, delete the selected entry and add a new one.')
            self.store.save_attendance(eid, d, self.att_in_control.get(), self.att_out_control.get(), int(self.att_break.get()))
            self.year.set(str(d.year))
            self.month.set(str(d.month))
            self.show('attendance')
            messagebox.showinfo('Saved', 'Attendance recorded successfully.')
        except (ValueError, InvalidOperation) as ex:
            messagebox.showerror('Cannot save attendance', str(ex))

    def delete_attendance(self):
        if self.selected_att_id is None:
            messagebox.showwarning('Select entry', 'Select an attendance entry to delete.')
            return
        if not messagebox.askyesno('Confirm deletion', 'Delete the selected attendance entry?'):
            return
        try:
            self.store.delete_attendance(self.selected_att_id)
            self.clear_attendance()
            self.load_attendance()
        except ValueError as ex:
            messagebox.showerror('Cannot delete', str(ex))

    def build_special(self):
        self.selected_special_id = None
        form = self.panel(self.content, 15)
        form.pack(fill='x', pady=(0, 12))
        self.label(form, 'Special Hourly Rate Entry', 13, True, TEXT).grid(row=0, column=0, columnspan=6, sticky='w', pady=(0, 12))
        emps = self.store.employees(active_only=True)
        self.sp_keys = {f"{e['name']} [#{e['id']}]": e['id'] for e in emps}
        self.sp_emp = ttk.Combobox(form, state='readonly', values=list(self.sp_keys), width=21)
        self.sp_date = tk.StringVar(value=date.today().isoformat())
        self.sp_start = TimeInput(form, '09:00')
        self.sp_end = TimeInput(form, '18:00')
        self.sp_break = tk.StringVar(value='0')
        self.sp_rate = tk.StringVar()
        self.sp_remarks = tk.StringVar()
        fields = [('Employee', self.sp_emp), ('Work Date', CalendarPicker(form, self.sp_date, 12)),
                  ('In Time (4 digits)', self.sp_start), ('Out Time (4 digits)', self.sp_end),
                  ('Unpaid Break (min)', self.entry(form, self.sp_break, 8)),
                  ('Special Rate (₹/hour)', self.entry(form, self.sp_rate, 13))]
        for i, (name, ctrl) in enumerate(fields):
            self.label(form, name, 9, True).grid(row=1, column=i, sticky='w', padx=(0, 9))
            ctrl.grid(row=2, column=i, sticky='w', padx=(0, 9), pady=(4, 10))
        self.label(form, 'Remarks (optional)', 9, True).grid(row=3, column=0, sticky='w')
        self.entry(form, self.sp_remarks, 45).grid(row=4, column=0, columnspan=3, sticky='w', pady=(4, 10))
        self.button(form, 'Save Special Entry', self.save_special).grid(row=4, column=3, sticky='w')
        self.button(form, 'Clear', self.clear_special, NAV).grid(row=4, column=4, sticky='w')
        self.button(form, 'Delete Selected', self.delete_special, RED).grid(row=4, column=5, sticky='w')
        self.label(form, 'Special pay = (hours worked × specific hourly rate). Multiple entries per day are allowed.',
                   9).grid(row=5, column=0, columnspan=6, sticky='w', pady=(5, 0))
        toolbar = tk.Frame(self.content, bg=BG)
        toolbar.pack(fill='x', pady=(5, 10))
        self.month_picker(toolbar, self.load_special).pack(side='left')
        self.sp_status = self.label(toolbar, '', 10, True, bg=BG)
        self.sp_status.pack(side='right')
        self.sp_tree = self.tree(self.content, [('id', 'ID', 45), ('date', 'DATE', 105),
                         ('name', 'EMPLOYEE', 145), ('in', 'IN', 55), ('out', 'OUT', 55),
                         ('hours', 'HOURS', 75), ('rate', '₹/HOUR', 80), ('pay', 'PAY (₹)', 100),
                         ('remarks', 'REMARKS', 145)])
        self.sp_tree.bind('<<TreeviewSelect>>', self.select_special)
        self.load_special()

    def load_special(self):
        if not hasattr(self, 'sp_tree') or not self.sp_tree.winfo_exists():
            return
        self.sp_tree.delete(*self.sp_tree.get_children())
        y, m = int(self.year.get()), int(self.month.get())
        rows = self.store.special_attendance(y, m)
        total = Decimal('0')
        for r in rows:
            pay = (Decimal(r['worked_minutes']) * Decimal(r['hourly_rate']) / 60).quantize(
                Decimal('0.01'), rounding=ROUND_HALF_UP)
            total += pay
            self.sp_tree.insert('', 'end', iid=str(r['id']), values=(
                r['id'], r['work_date'], r['name'], r['in_time'], r['out_time'],
                f"{r['worked_minutes']/60:.2f}", as_money(r['hourly_rate']),
                as_money(pay), r['remarks']))
        frozen = is_locked(date(y, m, 1))
        self.sp_status.configure(text=f'{len(rows)} entries • ₹ {as_money(total)} • ' +
                                 ('FROZEN' if frozen else 'OPEN'), fg=RED if frozen else GREEN)

    def select_special(self, _=None):
        selection = self.sp_tree.selection()
        if not selection:
            return
        row = self.store.db.execute('SELECT * FROM special_attendance WHERE id=?', (int(selection[0]),)).fetchone()
        if row is None:
            return
        self.selected_special_id = row['id']
        for key, empid in self.sp_keys.items():
            if empid == row['employee_id']:
                self.sp_emp.set(key)
                break
        self.sp_date.set(row['work_date'])
        self.sp_start.set(row['in_time'])
        self.sp_end.set(row['out_time'])
        self.sp_break.set(str(row['break_minutes']))
        self.sp_rate.set(row['hourly_rate'])
        self.sp_remarks.set(row['remarks'])

    def clear_special(self):
        self.selected_special_id = None
        self.sp_emp.set('')
        self.sp_date.set(date.today().isoformat())
        self.sp_start.set('09:00')
        self.sp_end.set('18:00')
        self.sp_break.set('0')
        self.sp_rate.set('')
        self.sp_remarks.set('')
        for selection in self.sp_tree.selection():
            self.sp_tree.selection_remove(selection)

    def save_special(self):
        try:
            key = self.sp_emp.get()
            if key not in self.sp_keys:
                raise ValueError('Select an active employee.')
            d = parse_date(self.sp_date.get())
            self.store.save_special(self.sp_keys[key], d, self.sp_start.get(), self.sp_end.get(),
                                    int(self.sp_break.get()), self.sp_rate.get(),
                                    self.sp_remarks.get(), self.selected_special_id)
            self.year.set(str(d.year))
            self.month.set(str(d.month))
            self.show('special')
            messagebox.showinfo('Saved', 'Special hourly-rate entry saved successfully.')
        except (ValueError, InvalidOperation) as ex:
            messagebox.showerror('Cannot save special entry', str(ex))

    def delete_special(self):
        if self.selected_special_id is None:
            messagebox.showwarning('Select entry', 'Select a special entry to delete.')
            return
        if not messagebox.askyesno('Confirm deletion', 'Delete the selected special-rate entry?'):
            return
        try:
            self.store.delete_special(self.selected_special_id)
            self.clear_special()
            self.load_special()
        except ValueError as ex:
            messagebox.showerror('Cannot delete', str(ex))

    def payroll_filtered(self):
        year, month = int(self.year.get()), int(self.month.get())
        department = self.pay_department.get() if hasattr(self, 'pay_department') else 'All Departments'
        employee = self.pay_employee.get().strip().lower() if hasattr(self, 'pay_employee') else ''
        rows = [r for r in self.store.payroll(year, month) if r['days'] > 0]
        if department != 'All Departments':
            rows = [r for r in rows if r['department'] == department]
        if employee:
            rows = [r for r in rows if employee in r['name'].lower() or employee in str(r['id'])]
        return rows

    def payroll_table_values(self, data):
        return [[r['id'], r['name'], r['department'], r['days'],
                 round(r['minutes']/60, 2), Decimal(r['current_rate']),
                 round(r['regular_minutes']/60, 2), round(r['special_minutes']/60, 2),
                 r['regular_wage'], r['special_wage'], r['wage']] for r in data]

    def build_payroll(self):
        toolbar = tk.Frame(self.content, bg=BG)
        toolbar.pack(fill='x', pady=(0, 10))
        self.month_picker(toolbar, lambda: self.show('payroll')).pack(side='left')
        self.button(toolbar, 'Export PDF', self.export_payroll_pdf, RED).pack(side='right', padx=(8, 0))
        self.button(toolbar, 'Export Excel', self.export_payroll_excel).pack(side='right')
        filters = self.panel(self.content, 12)
        filters.pack(fill='x', pady=(0, 12))
        self.label(filters, 'Department', 9, True).pack(side='left', padx=(0, 7))
        departments = ['All Departments'] + sorted({x['department'] for x in self.store.employees()}, key=str.lower)
        self.pay_department = tk.StringVar(value=getattr(self, 'saved_pay_department', 'All Departments'))
        if self.pay_department.get() not in departments:
            self.pay_department.set('All Departments')
        department_picker = ttk.Combobox(filters, textvariable=self.pay_department, state='readonly', values=departments, width=22)
        department_picker.pack(side='left', padx=(0, 20))
        department_picker.bind('<<ComboboxSelected>>', lambda _event: self.refresh_payroll())
        self.label(filters, 'Employee name / ID', 9, True).pack(side='left', padx=(0, 7))
        self.pay_employee = tk.StringVar(value=getattr(self, 'saved_pay_employee', ''))
        query = ttk.Entry(filters, textvariable=self.pay_employee, width=23)
        query.pack(side='left', padx=(0, 10))
        query.bind('<KeyRelease>', lambda _event: self.refresh_payroll())
        self.button(filters, 'Clear Filters', self.clear_payroll_filters, NAV).pack(side='left')
        period = date(int(self.year.get()), int(self.month.get()), 1)
        self.label(self.content, f'{period:%B %Y}  •  ' + ('FROZEN / FINAL' if is_locked(period) else 'OPEN / PROVISIONAL') +
                   '   •   Exports respect the department and employee filters.', 10, True,
                   RED if is_locked(period) else GREEN, BG).pack(anchor='w', pady=(0, 12))
        self.pay_tree = self.tree(self.content, [('id', 'ID', 45), ('name', 'EMPLOYEE', 180),
                  ('department', 'DEPARTMENT', 130), ('days', 'DAYS', 65), ('hours', 'TOTAL HOURS', 90),
                  ('regular', 'REGULAR (₹)', 115), ('special', 'SPECIAL (₹)', 115), ('wages', 'TOTAL (₹)', 120)])
        self.pay_footer = self.panel(self.content, 12)
        self.pay_footer.pack(fill='x', pady=(12, 0))
        self.pay_total_label = self.label(self.pay_footer, '', 14, True, TEXT)
        self.pay_total_label.pack(anchor='e')
        self.label(self.content, 'Gross wages only; statutory deductions and overtime premiums are not included.',
                   9, bg=BG).pack(anchor='w', pady=(8, 0))
        self.refresh_payroll()

    def refresh_payroll(self):
        self.saved_pay_department = self.pay_department.get()
        self.saved_pay_employee = self.pay_employee.get()
        data = self.payroll_filtered()
        self.pay_tree.delete(*self.pay_tree.get_children())
        for r in data:
            self.pay_tree.insert('', 'end', values=(r['id'], r['name'], r['department'], r['days'],
                f"{r['minutes']/60:.2f}", as_money(r['regular_wage']),
                as_money(r['special_wage']), as_money(r['wage'])))
        mins = sum(x['minutes'] for x in data)
        wages = sum((x['wage'] for x in data), Decimal('0'))
        self.pay_total_label.config(text=f'{len(data)} employees     Hours: {mins/60:,.2f}     TOTAL PAYABLE: ₹ {as_money(wages)}')

    def clear_payroll_filters(self):
        self.pay_department.set('All Departments')
        self.pay_employee.set('')
        self.refresh_payroll()

    def export_payroll_excel(self):
        y, m = int(self.year.get()), int(self.month.get())
        path = filedialog.asksaveasfilename(title='Save Filtered Wage Sheet in Excel', defaultextension='.xlsx',
                  initialfile=f'Wages_{y}_{m:02d}.xlsx', filetypes=[('Excel Workbook', '*.xlsx')])
        if not path:
            return
        try:
            data = self.payroll_filtered()
            status = 'FINAL - FROZEN' if is_locked(date(y, m, 1)) else 'PROVISIONAL - OPEN'
            summary = f'{calendar.month_name[m]} {y} | {status} | Department: {self.pay_department.get()} | Employee: {self.pay_employee.get() or "All"}'
            export_xlsx(path, PAY_HEADERS, self.payroll_table_values(data), 'WAGE CALCULATIOR  /  MONTHLY WAGES', summary,
                        money_cols=(5,8,9,10), widths=[14,28,23,17,17,24,17,17,23,23,23])
            messagebox.showinfo('Excel exported', f'{len(data)} employee wage rows exported to:\n{path}')
        except Exception as ex:
            messagebox.showerror('Export failed', str(ex))

    def export_payroll_pdf(self):
        y, m = int(self.year.get()), int(self.month.get())
        path = filedialog.asksaveasfilename(title='Save Filtered Wage Sheet as PDF', defaultextension='.pdf',
                  initialfile=f'Wages_{y}_{m:02d}.pdf', filetypes=[('PDF Document', '*.pdf')])
        if not path:
            return
        try:
            data = self.payroll_filtered()
            status = 'FROZEN / FINAL' if is_locked(date(y, m, 1)) else 'OPEN / PROVISIONAL'
            subtitle = f'{calendar.month_name[m]} {y} | {status} | Department: {self.pay_department.get()} | Employee: {self.pay_employee.get() or "All"}'
            vals = self.payroll_table_values(data)
            printable = [[f'{v:.2f}' if isinstance(v, (float, Decimal)) else str(v) for v in row] for row in vals]
            totals = f'Employees: {len(data)}   |   Total Hours: {sum(r["minutes"] for r in data)/60:,.2f}   |   Total Wages: Rs. {as_money(sum((r["wage"] for r in data), Decimal("0")))}'
            export_pdf(path, 'WAGE CALCULATIOR  /  MONTHLY WAGE SHEET', subtitle,
                ['ID', 'Employee', 'Department', 'Days', 'Hours', 'Rate', 'Regular Hrs', 'Special Hrs', 'Regular Pay', 'Special Pay', 'Total Pay'],
                printable, totals)
            messagebox.showinfo('PDF exported', f'Filtered monthly wage sheet exported to:\n{path}')
        except Exception as ex:
            messagebox.showerror('Export failed', str(ex))

    def build_exchange(self):
        self.label(self.content, 'Bulk upload and download  •  Excel (.xlsx)', 11, bg=BG).pack(anchor='w', pady=(0, 14))
        self.month_picker(self.content, lambda: self.show('exchange')).pack(anchor='w', pady=(0, 17))
        templates = self.panel(self.content, 18)
        templates.pack(fill='x', pady=(0, 14))
        self.label(templates, '1   Download Excel Templates', 13, True, TEXT).pack(anchor='w', pady=(0, 12))
        rb = tk.Frame(templates, bg=WHITE)
        rb.pack(anchor='w')
        for typ, label in [('employees', 'Employee Master Template'), ('regular', 'Regular Attendance Template'),
                           ('special', 'Special Rate Template')]:
            self.button(rb, label, lambda k=typ: self.export_template(k), NAV).pack(side='left', padx=(0, 10))
        self.label(templates, 'Keep the header names unchanged. Employee ID is recommended for attendance imports.\n'
                              'Dates: YYYY-MM-DD or DD/MM/YYYY; times: 0930 or 09:30; special hourly rate is per hour.', 9).pack(anchor='w', pady=(12, 0))
        imports = self.panel(self.content, 18)
        imports.pack(fill='x', pady=(0, 14))
        self.label(imports, '2   Import Excel Data', 13, True, TEXT).pack(anchor='w', pady=(0, 12))
        ri = tk.Frame(imports, bg=WHITE)
        ri.pack(anchor='w')
        for typ, label in [('employees', 'Import Employee Master'), ('regular', 'Import Regular Attendance'),
                           ('special', 'Import Special Attendance')]:
            self.button(ri, label, lambda k=typ: self.import_excel(k)).pack(side='left', padx=(0, 10))
        self.label(imports, 'All rows are checked before any changes. Failed import = no records changed.\n'
                            'Existing regular attendance is updated by Employee + Date. Identical special entries are skipped.\n'
                            'Attendance imports obey the monthly lock (frozen after the 10th of the next month).', 9).pack(anchor='w', pady=(12, 0))
        exports = self.panel(self.content, 18)
        exports.pack(fill='x')
        self.label(exports, '3   Export Existing Data', 13, True, TEXT).pack(anchor='w', pady=(0, 12))
        re = tk.Frame(exports, bg=WHITE)
        re.pack(anchor='w')
        for typ, label in [('employees', 'Export Employee Master'), ('regular', 'Export Regular Attendance'),
                           ('special', 'Export Special Attendance')]:
            self.button(re, label, lambda k=typ: self.export_data(k)).pack(side='left', padx=(0, 10))
        self.label(exports, 'Attendance exports use the selected month/year above. The employee master export includes all employees.\n'
                            'For filtered monthly wages, use Monthly Payroll → Department / Employee filters → Excel or PDF.', 9).pack(anchor='w', pady=(12, 0))

    def export_template(self, typ):
        headings = {'employees': EMP_HEADERS, 'regular': REG_HEADERS, 'special': SPECIAL_HEADERS}[typ]
        path = filedialog.asksaveasfilename(title='Save Excel Template', defaultextension='.xlsx',
                    initialfile=f'{typ}_import_template.xlsx', filetypes=[('Excel Workbook', '*.xlsx')])
        if path:
            try:
                export_xlsx(path, headings, [], 'WAGE CALCULATIOR  /  IMPORT TEMPLATE',
                            'Complete rows below the blue header. Do not change column names.')
                messagebox.showinfo('Template saved', f'Template saved to:\n{path}')
            except Exception as ex:
                messagebox.showerror('Export error', str(ex))

    def export_data(self, typ):
        y,m=int(self.year.get()),int(self.month.get())
        path=filedialog.asksaveasfilename(title='Export Excel Data', defaultextension='.xlsx',
             initialfile=f'{typ}_export_{y}_{m:02d}.xlsx', filetypes=[('Excel Workbook', '*.xlsx')])
        if not path:
            return
        try:
            if typ=='employees':
                headers=EMP_HEADERS
                rows=[[r['id'],r['name'],r['department'],Decimal(r['monthly_one_hour_rate']),
                      'Yes' if r['active'] else 'No'] for r in self.store.employees()]
                subtitle='All employees, including inactive employees'
            elif typ=='regular':
                headers=REG_HEADERS+['Worked Hours','Rate Snapshot']
                rows=[[r['employee_id'],r['name'],r['work_date'],r['in_time'],r['out_time'],
                       r['break_minutes'],round(r['worked_minutes']/60,2),Decimal(r['rate_snapshot'])]
                      for r in self.store.attendance(y,m)]
                subtitle=f'{calendar.month_name[m]} {y} | Normal attendance'
            else:
                headers=SPECIAL_HEADERS+['Worked Hours','Calculated Wages']
                rows=[[r['employee_id'],r['name'],r['work_date'],r['in_time'],r['out_time'],
                       r['break_minutes'],Decimal(r['hourly_rate']),r['remarks'],
                       round(r['worked_minutes']/60,2),
                       (Decimal(r['hourly_rate'])*Decimal(r['worked_minutes'])/60).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)]
                      for r in self.store.special_attendance(y,m)]
                subtitle=f'{calendar.month_name[m]} {y} | Special attendance'
            export_xlsx(path, headers, rows, 'WAGE CALCULATIOR  /  '+typ.upper(), subtitle)
            messagebox.showinfo('Export successful', f'{len(rows)} rows exported to:\n{path}')
        except Exception as ex:
            messagebox.showerror('Export error', str(ex))

    def import_excel(self, typ):
        path=filedialog.askopenfilename(title=f'Import {typ.title()} Excel', filetypes=[('Excel Workbook','*.xlsx')])
        if not path:
            return
        try:
            raw=import_xlsx(path)
            required = (['employee name','department','monthly rate'] if typ=='employees' else
                        ['date','in time','out time']+(['special hourly rate'] if typ=='special' else []))
            entries=normalize_headers(raw,required)
            if not entries:
                raise ValueError('No data rows found. Fill in the template first.')
            prepared=self.prepare_import(typ,entries)
            if not messagebox.askyesno('Confirm Bulk Import',
                f'{len(prepared)} rows validated for {typ} import.\n\n'
                'The software will create a database backup and commit all records together. Continue?'):
                return
            backup=data_folder()/f'wages_backup_before_{typ}_{datetime.now():%Y%m%d_%H%M%S}.db'
            with sqlite3.connect(str(backup)) as back:
                self.store.db.backup(back)
            count, skipped=self.commit_import(typ,prepared)
            messagebox.showinfo('Import successful',
                f'{count} records imported or updated. {skipped} duplicates skipped.\n\nBackup: {backup}')
            self.show('exchange')
        except Exception as ex:
            messagebox.showerror('Import rejected - no records changed',str(ex))

    def import_employee_id(self, row, line):
        empid=str(row.get('employee id','')).strip()
        if empid:
            try:
                eid=int(float(empid))
            except ValueError:
                raise ValueError(f'Excel row {line}: Employee ID must be a whole number.')
            employee=self.store.employee(eid)
            if employee is None:
                raise ValueError(f'Excel row {line}: Employee ID {eid} not found in master.')
            return eid
        name=str(row.get('employee name','')).strip()
        if not name:
            raise ValueError(f'Excel row {line}: Employee ID or Employee Name is required.')
        matches=[r for r in self.store.employees() if r['name'].casefold()==name.casefold()]
        if len(matches)!=1:
            raise ValueError(f'Excel row {line}: Employee name {name!r} has {len(matches)} matches. Specify Employee ID.')
        return matches[0]['id']

    def prepare_import(self, typ, entries):
        prepared=[]
        existing_ids=set()
        regular_keys=set()
        for line, row in entries:
            try:
                if typ=='employees':
                    eid_raw=str(row.get('employee id','')).strip()
                    eid=None
                    if eid_raw:
                        eid=int(eid_raw)
                        if not self.store.employee(eid):
                            raise ValueError(f'Employee ID #{eid} does not exist. Leave ID blank to add a new employee.')
                        if eid in existing_ids:
                            raise ValueError('Repeated Employee ID in the same file.')
                        existing_ids.add(eid)
                    name=str(row.get('employee name','')).strip()
                    dept=str(row.get('department','')).strip()
                    if not name or not dept:
                        raise ValueError('Employee name and department are required.')
                    rate=Decimal(str(row.get('monthly rate','')).strip())
                    if not rate.is_finite() or rate<0:
                        raise ValueError('Monthly rate must be non-negative.')
                    status=str(row.get('active','Yes')).strip().lower()
                    if status not in ('yes','no','active','inactive','1','0','true','false',''):
                        raise ValueError('Active must be Yes / No.')
                    active=status not in ('no','inactive','0','false')
                    prepared.append((eid,name,dept,str(rate),int(active)))
                else:
                    eid=self.import_employee_id(row,line)
                    emp=self.store.employee(eid)
                    if not emp['active']:
                        raise ValueError(f'Employee #{eid} is inactive.')
                    day=excel_date(row.get('date',''))
                    if day>date.today():
                        raise ValueError('Future attendance is not permitted.')
                    if is_locked(day):
                        raise ValueError(f'{day:%B %Y} is frozen (after 10th of following month).')
                    tin=excel_time(row.get('in time',''))
                    tout=excel_time(row.get('out time',''))
                    break_raw=str(row.get('break minutes','0')).strip() or '0'
                    b=int(float(break_raw))
                    if float(break_raw)!=b or b<0 or b>=1440:
                        raise ValueError('Break must be a whole number between 0 and 1439.')
                    mins=duration_minutes(day,tin,tout,b)
                    if typ=='regular':
                        key=(eid,day.isoformat())
                        if key in regular_keys:
                            raise ValueError(f'Duplicate regular attendance for employee #{eid} on {day}.')
                        regular_keys.add(key)
                        prepared.append((eid,day.isoformat(),tin,tout,b,mins))
                    else:
                        rate=Decimal(str(row.get('special hourly rate','')).strip())
                        if not rate.is_finite() or rate<0:
                            raise ValueError('Special hourly rate must be non-negative.')
                        remark=str(row.get('remarks','')).strip()
                        prepared.append((eid,day.isoformat(),tin,tout,b,mins,str(rate),remark))
            except Exception as ex:
                raise ValueError(f'Excel row {line}: {ex}') from ex
        return prepared

    def commit_import(self, typ, prepared):
        count=0
        skipped=0
        with self.store.db:
            if typ=='employees':
                for eid,name,dept,rate,active in prepared:
                    if eid is None:
                        self.store.db.execute('INSERT INTO employees(name,department,monthly_one_hour_rate,active) VALUES (?,?,?,?)',
                                              (name,dept,rate,active))
                    else:
                        self.store.db.execute('UPDATE employees SET name=?,department=?,monthly_one_hour_rate=?,active=? WHERE id=?',
                                              (name,dept,rate,active,eid))
                    count+=1
            elif typ=='regular':
                for eid,day,tin,tout,b,mins in prepared:
                    old=self.store.db.execute('SELECT id FROM attendance WHERE employee_id=? AND work_date=?',(eid,day)).fetchone()
                    if old:
                        self.store.db.execute('UPDATE attendance SET in_time=?,out_time=?,break_minutes=?,worked_minutes=?,modified_at=CURRENT_TIMESTAMP WHERE id=?',
                                              (tin,tout,b,mins,old['id']))
                    else:
                        emp=self.store.employee(eid)
                        self.store.db.execute('INSERT INTO attendance(employee_id,work_date,in_time,out_time,break_minutes,worked_minutes,rate_snapshot) VALUES (?,?,?,?,?,?,?)',
                                              (eid,day,tin,tout,b,mins,emp['monthly_one_hour_rate']))
                    count+=1
            else:
                # Same record repeated in file or previously imported is skipped, not duplicated.
                seen={(r['employee_id'],r['work_date'],r['in_time'],r['out_time'],r['break_minutes'],
                      Decimal(r['hourly_rate']),r['remarks']) for r in self.store.db.execute('SELECT * FROM special_attendance')}
                for eid,day,tin,tout,b,mins,rate,remark in prepared:
                    key=(eid,day,tin,tout,b,Decimal(rate),remark)
                    if key in seen:
                        skipped+=1
                        continue
                    seen.add(key)
                    self.store.db.execute('INSERT INTO special_attendance(employee_id,work_date,in_time,out_time,break_minutes,worked_minutes,hourly_rate,remarks) VALUES (?,?,?,?,?,?,?,?)',
                                         (eid,day,tin,tout,b,mins,rate,remark))
                    count+=1
            self.store.log('BULK_IMPORT_'+typ.upper(),f'Rows {count}; skipped {skipped}')
        return count,skipped


if __name__ == '__main__':
    app = WageApp()
    app.mainloop()
