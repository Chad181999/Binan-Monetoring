import os
import shutil
import sys
import tkinter as tk
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import messagebox, ttk

from openpyxl import Workbook, load_workbook


BASE_DIR = Path(__file__).resolve().parent
APP_DATA_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "BinanMonitoring"
APP_DATA_DIR.mkdir(parents=True, exist_ok=True)
EXCEL_FILE = APP_DATA_DIR / "daily_monitoring_records.xlsx"

RIVER_FIELDS = ["River 1", "River 2", "River 3", "River 4", "River 5"]
INCIDENT_FIELDS = ["Daily Incidents"]
CRIME_FIELDS = ["Daily Crimes"]
DASHBOARD_PERIOD_FIELDS = ["LAST MONTH", "LAST WEEK", "YESTERDAY", "TODAY"]

DARK_BACKGROUND = "#07111f"
DARK_PANEL = "#101d32"
DARK_PANEL_ALT = "#14243b"
DARK_BORDER = "#264c70"
CYAN = "#38d5ff"
LIGHT_TEXT = "#f4f8ff"
MUTED_TEXT = "#b6c7d9"


def ensure_workbook():
    if not EXCEL_FILE.exists():
        source_workbook = BASE_DIR / "daily_monitoring_records.xlsx"
        if getattr(sys, "frozen", False):
            source_workbook = None
        if source_workbook and source_workbook.exists():
            try:
                shutil.copy2(source_workbook, EXCEL_FILE)
            except OSError:
                pass

    if EXCEL_FILE.exists():
        try:
            workbook = load_workbook(EXCEL_FILE)
            if "Daily Records" in workbook.sheetnames:
                sheet = workbook["Daily Records"]
                new_headers = ["Date", "River 1", "River 2", "River 3", "River 4", "River 5",
                               "Daily Incidents", "Daily Crimes"]
                current_headers = [cell.value for cell in sheet[1]]
                if current_headers[:8] != new_headers:
                    for row_number in range(2, sheet.max_row + 1):
                        current_row = [sheet.cell(row=row_number, column=column).value for column in range(1, sheet.max_column + 1)]
                        river = (current_row[1:6] if len(current_row) > 1 else []) + [0] * 5
                        incident_today = current_row[9] if len(current_row) > 9 else 0
                        crime_today = current_row[13] if len(current_row) > 13 else 0
                        migrated = (current_row[:1] if current_row else [None]) + river[:5] + [incident_today, crime_today]
                        for column, value in enumerate(migrated, start=1):
                            sheet.cell(row=row_number, column=column).value = value
                    for column, header in enumerate(new_headers, start=1):
                        sheet.cell(row=1, column=column).value = header
                    if sheet.max_column > 8:
                        sheet.delete_cols(9, sheet.max_column - 8)
                    workbook.save(EXCEL_FILE)
                return workbook
        except Exception:
            pass

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Daily Records"
    headers = [
        "Date",
        "River 1",
        "River 2",
        "River 3",
        "River 4",
        "River 5",
        "Daily Incidents",
        "Daily Crimes",
    ]
    sheet.append(headers)
    for column in sheet.columns:
        column[0].font = column[0].font.copy(bold=True)
    workbook.save(EXCEL_FILE)
    return workbook


def load_records():
    workbook = ensure_workbook()
    sheet = workbook["Daily Records"]
    records = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        raw_date = row[0]
        if isinstance(raw_date, datetime):
            record_date = raw_date.date()
        elif isinstance(raw_date, date):
            record_date = raw_date
        else:
            try:
                record_date = datetime.strptime(str(raw_date), "%Y-%m-%d").date()
            except ValueError:
                continue
        values = [int(value) if isinstance(value, (int, float)) else 0 for value in row[1:8]]
        records.append({
            "date": record_date,
            "river": values[0:5],
            "incident": [values[5] if len(values) > 5 else 0],
            "crime": [values[6] if len(values) > 6 else 0],
        })
    return sorted(records, key=lambda record: record["date"], reverse=True)


def save_record(record_date, river, incident, crime):
    workbook = ensure_workbook()
    sheet = workbook["Daily Records"]

    target_row = None
    for row_number in range(2, sheet.max_row + 1):
        value = sheet.cell(row=row_number, column=1).value
        existing_date = None
        if isinstance(value, datetime):
            existing_date = value.date()
        elif isinstance(value, date):
            existing_date = value
        elif value:
            try:
                existing_date = datetime.strptime(str(value), "%Y-%m-%d").date()
            except ValueError:
                pass
        if existing_date == record_date:
            target_row = row_number
            break

    if target_row is None:
        target_row = sheet.max_row + 1

    values = [record_date.strftime("%Y-%m-%d")] + river + incident + crime
    for column, value in enumerate(values, start=1):
        sheet.cell(row=target_row, column=column).value = value

    workbook.save(EXCEL_FILE)


def average_or_zero(records, section, index):
    if not records:
        return 0
    return round(sum(record[section][index] for record in records) / len(records))


def sum_or_zero(records, section, index):
    return sum(record[section][index] for record in records)


class MonitoringDashboard(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("BIÑAN Monitoring Dashboard")
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        self.geometry(f"{min(1280, max(960, screen_width - 80))}x{min(720, max(620, screen_height - 80))}")
        self.minsize(960, 620)
        self.configure(bg=DARK_BACKGROUND)
        self.period = "Day"
        self.records = load_records()
        self.build_ui()
        self.show_dashboard()

    def build_ui(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TNotebook", background=DARK_BACKGROUND, borderwidth=0)
        style.configure("TNotebook.Tab", padding=(12, 7), font=("Segoe UI", 9))
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#17324d")],
            foreground=[("selected", "white"), ("!selected", "#52677b")],
        )

        content = tk.Frame(self, bg=DARK_BACKGROUND)
        content.pack(fill="both", expand=True)

        header = tk.Frame(content, bg="#0d1a2b", highlightbackground=DARK_BORDER, highlightthickness=1, height=68)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text="BIÑAN CITY - COMMAND CENTER / SITUATION REPORT", bg="#0d1a2b", fg=LIGHT_TEXT,
                 font=("Segoe UI", 17, "bold")).pack(side="left", padx=24, pady=16)

        self.admin_button = tk.Button(
            header, text="Admin", command=self.show_admin, bg=DARK_PANEL_ALT, fg=CYAN,
            relief="flat", font=("Segoe UI", 10, "bold"), padx=16, pady=7,
        )
        self.admin_button.pack(side="right", padx=22)

        self.period_frame = tk.Frame(header, bg="#0d1a2b")
        self.period_frame.pack(side="right", padx=4)
        self.period_buttons = {}
        for name in ("Day", "Week", "Month"):
            button = tk.Button(
                self.period_frame, text=name, command=lambda value=name: self.set_period(value),
                relief="flat", font=("Segoe UI", 9, "bold"), padx=10, pady=5,
            )
            button.pack(side="left", padx=2)
            self.period_buttons[name] = button

        body = tk.Frame(content, bg=DARK_BACKGROUND)
        body.pack(fill="both", expand=True, padx=20, pady=16)

        self.dashboard_view = tk.Frame(body, bg=DARK_BACKGROUND)
        self.admin_view = tk.Frame(body, bg=DARK_BACKGROUND)
        self.create_dashboard_view()
        self.create_admin_view()

    def set_period(self, period):
        self.period = period
        for name, button in self.period_buttons.items():
            if name == period:
                button.configure(bg=CYAN, fg="#07111f")
            else:
                button.configure(bg="#1a3553", fg=LIGHT_TEXT)
        if self.dashboard_view.winfo_manager() == "pack":
            self.refresh_dashboard()

    def show_dashboard(self):
        self.admin_view.pack_forget()
        self.dashboard_view.pack(fill="both", expand=True)
        self.admin_button.configure(text="Admin", command=self.show_admin)
        self.period_frame.pack(side="right", padx=4)
        self.set_period(self.period)

    def show_admin(self):
        self.dashboard_view.pack_forget()
        self.admin_view.pack(fill="both", expand=True)
        self.admin_button.configure(text="Dashboard", command=self.show_dashboard)
        self.period_frame.pack_forget()
        self.load_admin_date()

    def create_dashboard_view(self):
        self.dashboard_view.columnconfigure(0, weight=58)
        self.dashboard_view.columnconfigure(1, weight=42)
        self.dashboard_view.rowconfigure(0, weight=1)

        left = tk.Frame(self.dashboard_view, bg=DARK_BACKGROUND)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        right = tk.Frame(self.dashboard_view, bg=DARK_BACKGROUND)
        right.grid(row=0, column=1, sticky="nsew")
        for row in range(3):
            right.rowconfigure(row, weight=1)
        right.columnconfigure(0, weight=1)

        tk.Label(left, text="Command Center City Operations Monitoring Report",
                 bg=DARK_BACKGROUND, fg=MUTED_TEXT, anchor="w", font=("Segoe UI", 9)
                 ).pack(fill="x", pady=(0, 10))

        self.river_cards = self.create_card_group(left, "WATER LEVELS / CCTV", "red",
                                                  ["Site #1", "Site #2", "Site #3", "Site #4", "Site #5"], "Water Level")
        self.incident_cards = self.create_card_group(left, "INCIDENT / CDRRMO MONITORING DATA", "blue",
                                                     DASHBOARD_PERIOD_FIELDS, "No. of incidents")
        self.crime_cards = self.create_card_group(left, "REPORTED CRIMES / PNP BIÑAN RATE DATA", "green",
                                                  DASHBOARD_PERIOD_FIELDS, "No. of crimes")

        self.trend_canvas = tk.Canvas(
            left,
            bg=DARK_PANEL,
            highlightbackground=DARK_BORDER,
            highlightthickness=1,
        )
        self.trend_canvas.pack(fill="both", expand=True, pady=(0, 8))
        self.trend_canvas.bind("<Configure>", lambda event: self.after_idle(self.refresh_dashboard))
        self.trend_canvas.bind("<Motion>", self.show_trend_hover)
        self.trend_canvas.bind("<Leave>", lambda event: self.draw_trend_chart())

        tk.Label(left, text="Values are calculated from dated Excel daily records",
                 bg=DARK_BACKGROUND, fg=MUTED_TEXT, anchor="w", font=("Segoe UI", 8)
                 ).pack(side="bottom", fill="x", pady=(12, 0))

        self.graphs = {
            "river": self.create_graph(right, "RIVER LEVEL TREND"),
            "incident": self.create_graph(right, "INCIDENT COUNT"),
            "crime": self.create_graph(right, "CRIME COUNT"),
        }
        for canvas in self.graphs.values():
            canvas.bind("<Configure>", lambda event: self.after_idle(self.refresh_dashboard))

    def create_card_group(self, parent, title, color, labels, description):
        title_colors = {"red": "#ff7b72", "blue": CYAN, "green": "#66e0a3"}
        accents = {"red": "#1d2638", "blue": "#17243a", "green": "#172d35"}
        frame = tk.Frame(parent, bg=DARK_PANEL, highlightbackground=DARK_BORDER, highlightthickness=1)
        frame.pack(fill="x", pady=(0, 9))
        tk.Label(frame, text=title, bg=DARK_PANEL, fg=title_colors[color],
                 font=("Segoe UI", 10, "bold"), anchor="w"
                 ).pack(fill="x", padx=12, pady=(8, 6))
        row = tk.Frame(frame, bg=DARK_PANEL)
        row.pack(fill="x", padx=10, pady=(0, 10))
        cards = []
        for index, label in enumerate(labels):
            card = tk.Frame(row, bg=accents[color])
            card.grid(row=0, column=index, sticky="nsew", padx=(0 if index == 0 else 5, 0))
            row.columnconfigure(index, weight=1)
            tk.Label(card, text=label, bg=accents[color], fg=LIGHT_TEXT,
                     font=("Segoe UI", 8, "bold")).pack(pady=(7, 1))
            tk.Label(card, text=description, bg=accents[color], fg=MUTED_TEXT,
                     font=("Segoe UI", 7)).pack(pady=(0, 2))
            value = tk.Label(card, text="0", bg=accents[color], fg=LIGHT_TEXT,
                             font=("Segoe UI", 14, "bold"))
            value.pack(pady=(0, 7))
            cards.append(value)
        return cards

    def create_graph(self, parent, title):
        box = tk.Frame(parent, bg=DARK_PANEL, highlightbackground=DARK_BORDER, highlightthickness=1)
        graph_index = len(parent.grid_slaves())
        box.grid(row=graph_index, column=0, sticky="nsew", padx=(0, 0), pady=(0, 8))
        box.rowconfigure(2, weight=1)
        box.columnconfigure(0, weight=1)
        title_label = tk.Label(box, text=f"{title} - {self.period.upper()} VIEW",
                               bg=DARK_PANEL, fg=LIGHT_TEXT, anchor="w",
                               font=("Segoe UI", 9, "bold"))
        title_label.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 2))
        legend_items = (("Low / Normal", "#2d9b73"), ("Moderate / Alert", "#e0a936"),
                        ("High / Critical", "#d75f5a"))
        legend_frame = tk.Frame(box, bg=DARK_PANEL)
        legend_frame.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 2))
        for label, color in legend_items:
            tk.Frame(legend_frame, bg=color, width=8, height=8).pack(side="left", pady=2)
            tk.Label(legend_frame, text=f"  {label}", bg=DARK_PANEL, fg=MUTED_TEXT,
                     font=("Segoe UI", 7)).pack(side="left", padx=(0, 8), pady=2)
        canvas = tk.Canvas(box, bg=DARK_PANEL, highlightthickness=0)
        canvas.grid(row=2, column=0, sticky="nsew", padx=5, pady=(0, 5))
        canvas.title_label = title_label
        canvas.title_text = title
        return canvas

    def get_period_records(self):
        today = date.today()
        if self.period == "Day":
            for record in self.records:
                if record["date"] == today:
                    return [record]
            return self.records[:1] if self.records else []
        if self.period == "Week":
            start = today - timedelta(days=6)
            return [record for record in self.records if start <= record["date"] <= today]
        start = today.replace(day=1)
        return [record for record in self.records if start <= record["date"] <= today]

    def refresh_dashboard(self):
        selected = self.get_period_records()
        if self.period == "Day":
            values = selected[0] if selected else None
            river = values["river"] if values else [0] * 5
        elif self.period == "Week":
            river = [average_or_zero(selected, "river", index) for index in range(5)]
        else:
            river = [average_or_zero(selected, "river", index) for index in range(5)]

        today = date.today()
        yesterday = today - timedelta(days=1)
        first_this_month = today.replace(day=1)
        first_last_month = (first_this_month - timedelta(days=1)).replace(day=1)
        last_day_last_month = first_this_month - timedelta(days=1)

        records_by_date = {record["date"]: record for record in self.records}
        previous_week_records = [
            record for record in self.records
            if today - timedelta(days=6) <= record["date"] <= today
        ]
        last_month_records = [
            record for record in self.records
            if first_last_month <= record["date"] <= last_day_last_month
        ]

        def calculated_counts(section):
            month_total = sum(record[section][0] for record in last_month_records)
            week_total = sum(record[section][0] for record in previous_week_records)
            yesterday_total = records_by_date[yesterday][section][0] if yesterday in records_by_date else 0
            today_total = records_by_date[today][section][0] if today in records_by_date else 0
            return [month_total, week_total, yesterday_total, today_total]

        incident = calculated_counts("incident")
        crime = calculated_counts("crime")

        for label, value in zip(self.river_cards, river):
            label.configure(text=str(value))
        for label, value in zip(self.incident_cards, incident):
            label.configure(text=str(value))
        for label, value in zip(self.crime_cards, crime):
            label.configure(text=str(value))

        self.draw_trend_chart()

        for canvas in self.graphs.values():
            canvas.delete("all")
        self.draw_bars(self.graphs["river"], river,
                       RIVER_FIELDS, 20)
        self.draw_bars(self.graphs["incident"], incident,
                       ["Month", "Week", "Yesterday", "Today"],
                       max(40, max(incident) + 10 if incident else 40))
        self.draw_bars(self.graphs["crime"], crime,
                       ["Month", "Week", "Yesterday", "Today"],
                       max(40, max(crime) + 10 if crime else 40))
        for canvas in self.graphs.values():
            canvas.title_label.configure(text=f"{canvas.title_text} - {self.period.upper()} VIEW")

    def draw_trend_chart(self, hover_index=None):
        canvas = self.trend_canvas
        canvas.update_idletasks()
        canvas.delete("all")

        width = max(360, canvas.winfo_width())
        height = max(180, canvas.winfo_height())
        left, right, top, bottom = 42, 18, 38, 34
        chart_width = width - left - right
        chart_height = height - top - bottom

        today = date.today()
        dates = [today - timedelta(days=offset) for offset in reversed(range(7))]
        records_by_date = {record["date"]: record for record in self.records}
        daily = [records_by_date.get(day) for day in dates]

        series = [
            ("River 1", "#d75f5a", [record["river"][0] if record else 0 for record in daily]),
            ("River 2", "#e0a936", [record["river"][1] if record else 0 for record in daily]),
            ("River 3", "#397ea8", [record["river"][2] if record else 0 for record in daily]),
            ("River 4", "#805ad5", [record["river"][3] if record else 0 for record in daily]),
            ("River 5", "#2d9b73", [record["river"][4] if record else 0 for record in daily]),
            ("Incident", "#38d5ff", [record["incident"][0] if record else 0 for record in daily]),
            ("Crime", "#ff6b6b", [record["crime"][0] if record else 0 for record in daily]),
        ]

        maximum = max(
            20,
            max((value for _, _, values in series for value in values), default=0) + 5,
        )

        canvas.create_text(left, 10, text="7-DAY REPORTS", anchor="w",
                           fill=LIGHT_TEXT, font=("Segoe UI", 9, "bold"))

        legend_x = left
        legend_y = 24
        for name, color, _ in series:
            canvas.create_line(legend_x, legend_y + 3, legend_x + 10, legend_y + 3,
                               fill=color, width=2)
            canvas.create_text(legend_x + 14, legend_y, text=name, anchor="w",
                               fill=MUTED_TEXT, font=("Segoe UI", 7))
            legend_x += 54

        for step in range(5):
            y = top + chart_height * step / 4
            canvas.create_line(left, y, width - right, y, fill="#35506d")
            value = int(maximum - maximum * step / 4)
            canvas.create_text(left - 8, y, text=str(value), anchor="e",
                               fill=MUTED_TEXT, font=("Segoe UI", 7))

        x_positions = []
        for index in range(7):
            x = left + (chart_width * index / 6)
            x_positions.append(x)
            canvas.create_text(x, height - 12,
                               text=dates[index].strftime("%m/%d"),
                               anchor="n", fill=MUTED_TEXT,
                               font=("Segoe UI", 7))

        self.trend_points = []
        for index, x in enumerate(x_positions):
            for name, color, values in series:
                y = top + chart_height - chart_height * (values[index] / maximum)
                self.trend_points.append((x, y, name, values[index], dates[index], color))

        for name, color, values in series:
            points = []
            for index, x in enumerate(x_positions):
                y = top + chart_height - chart_height * (values[index] / maximum)
                points.extend((x, y))
                canvas.create_oval(x - 3, y - 3, x + 3, y + 3,
                                   fill=color, outline="white", width=1)
            if len(points) >= 4:
                canvas.create_line(*points, fill=color, width=2, smooth=False)

        if hover_index is not None:
            index = max(0, min(6, hover_index))
            x = x_positions[index]
            canvas.create_line(x, top, x, top + chart_height,
                               fill=CYAN, width=1, dash=(3, 3))

            record = daily[index]
            tooltip_lines = [dates[index].strftime("%m/%d/%Y")]
            for name, _, values in series:
                tooltip_lines.append(f"{name}: {values[index]}")

            box_width = 118
            box_height = 18 + 14 * len(tooltip_lines)
            box_x = x + 10 if x + box_width + 10 < width else x - box_width - 10
            box_y = top + 8
            canvas.create_rectangle(box_x, box_y, box_x + box_width, box_y + box_height,
                                    fill="#0d1a2b", outline=CYAN)
            canvas.create_text(box_x + 8, box_y + 7, text=tooltip_lines[0],
                               anchor="nw", fill="white",
                               font=("Segoe UI", 8, "bold"))
            for line_index, line in enumerate(tooltip_lines[1:], start=1):
                canvas.create_text(box_x + 8, box_y + 7 + line_index * 14,
                                   text=line, anchor="nw", fill="white",
                                   font=("Segoe UI", 7))

    def show_trend_hover(self, event):
        if not hasattr(self, "trend_points"):
            return
        canvas = self.trend_canvas
        width = max(360, canvas.winfo_width())
        left, right = 42, 18
        chart_width = width - left - right
        x = max(left, min(width - right, event.x))
        index = round((x - left) / (chart_width / 6))
        index = max(0, min(6, index))
        self.draw_trend_chart(hover_index=index)

    def draw_bars(self, canvas, values, labels, maximum):
        canvas.update_idletasks()
        width = max(220, canvas.winfo_width())
        height = max(100, canvas.winfo_height())
        left, right, top, bottom = 38, 12, 12, 28
        chart_width = width - left - right
        chart_height = height - top - bottom

        for step in range(5):
            y = top + chart_height * step / 4
            canvas.create_line(left, y, width - right, y, fill="#35506d")
            value = int(maximum - maximum * step / 4)
            canvas.create_text(left - 7, y, text=str(value), anchor="e",
                               fill=MUTED_TEXT, font=("Segoe UI", 7))

        slot = chart_width / len(values)
        bar_width = min(slot * 0.48, 32)
        for index, value in enumerate(values):
            x = left + slot * index + slot / 2
            bar_height = chart_height * (value / maximum)
            y = top + chart_height - bar_height
            if canvas.title_text == "RIVER LEVEL TREND":
                color = "#2d9b73" if value <= 3 else "#e0a936" if value <= 6 else "#d75f5a"
            else:
                color = "#2d9b73" if value <= 4 else "#e0a936" if value <= 9 else "#d75f5a"
            canvas.create_rectangle(x - bar_width / 2, y, x + bar_width / 2,
                                    top + chart_height, fill=color, outline=color)
            canvas.create_text(x, max(top + 7, y - 7), text=str(value),
                               fill=LIGHT_TEXT, font=("Segoe UI", 7, "bold"))
            canvas.create_text(x, height - 14, text=labels[index], anchor="n",
                               fill=MUTED_TEXT, font=("Segoe UI", 7))

    def create_admin_view(self):
        tk.Label(self.admin_view, text="Daily Data Entry", bg=DARK_BACKGROUND, fg=LIGHT_TEXT,
                 font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(0, 12))

        date_row = tk.Frame(self.admin_view, bg=DARK_BACKGROUND)
        date_row.pack(fill="x", pady=(0, 10))
        tk.Label(date_row, text="Record date", bg=DARK_BACKGROUND, fg=MUTED_TEXT,
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        self.date_entry = tk.Entry(date_row, width=12, justify="center",
                                   font=("Segoe UI", 10), relief="solid", bd=1)
        self.date_entry.pack(side="left", padx=8)
        tk.Button(date_row, text="Load Date", command=self.load_selected_admin_date,
                  bg=DARK_PANEL_ALT, fg=CYAN, relief="flat",
                  font=("Segoe UI", 9), padx=10, pady=4).pack(side="left")

        columns = tk.Frame(self.admin_view, bg=DARK_BACKGROUND)
        columns.pack(fill="both", expand=True)
        for index in range(3):
            columns.columnconfigure(index, weight=1)
        self.admin_entries = {}
        self.create_admin_section(columns, 0, "River Status", "river", RIVER_FIELDS)
        self.create_admin_section(columns, 1, "Incident Monitoring", "incident", INCIDENT_FIELDS)
        self.create_admin_section(columns, 2, "Crime Rate", "crime", CRIME_FIELDS)

        actions = tk.Frame(self.admin_view, bg=DARK_BACKGROUND)
        actions.pack(fill="x", pady=(12, 0))
        tk.Button(actions, text="Save / Update Record", command=self.save_admin,
                  bg="#176b87", fg=LIGHT_TEXT, relief="flat",
                  font=("Segoe UI", 10, "bold"), padx=18, pady=8).pack(side="left")
        tk.Button(actions, text="Open Excel File",
                  command=lambda: __import__("subprocess").Popen(["cmd", "/c", "start", "", str(EXCEL_FILE)]),
                  bg=DARK_PANEL_ALT, fg=CYAN, relief="flat",
                  font=("Segoe UI", 10), padx=14, pady=8).pack(side="left", padx=8)

    def create_admin_section(self, parent, column, title, section, labels):
        frame = tk.Frame(parent, bg=DARK_PANEL, highlightbackground=DARK_BORDER, highlightthickness=1)
        frame.grid(row=0, column=column, sticky="nsew",
                   padx=(0 if column == 0 else 8, 0 if column == 2 else 8))
        tk.Label(frame, text=title, bg=DARK_PANEL, fg=LIGHT_TEXT,
                 font=("Segoe UI", 11, "bold")).pack(pady=(10, 8))
        for index, label in enumerate(labels):
            row = tk.Frame(frame, bg=DARK_PANEL)
            row.pack(fill="x", padx=12, pady=7)
            tk.Label(row, text=label, bg=DARK_PANEL, fg=MUTED_TEXT, width=14, anchor="w",
                     font=("Segoe UI", 9)).pack(side="left")
            entry = tk.Entry(row, width=8, justify="center", font=("Segoe UI", 10),
                             relief="solid", bd=1)
            entry.insert(0, "0")
            entry.pack(side="right")
            self.admin_entries[(section, index)] = entry

    def load_admin_date(self):
        selected_date = date.today()
        self.date_entry.delete(0, "end")
        self.date_entry.insert(0, selected_date.strftime("%Y-%m-%d"))
        selected_record = next(
            (record for record in self.records if record["date"] == selected_date),
            None,
        )
        for section in ("river", "incident", "crime"):
            count = 5 if section == "river" else 1
            for index in range(count):
                entry = self.admin_entries[(section, index)]
                entry.delete(0, "end")
                entry.insert(0, str(selected_record[section][index] if selected_record else 0))

    def load_selected_admin_date(self):
        try:
            selected_date = datetime.strptime(self.date_entry.get().strip(), "%Y-%m-%d").date()
        except ValueError:
            messagebox.showerror("Invalid date", "Enter a date in YYYY-MM-DD format.")
            return

        selected_record = next(
            (record for record in self.records if record["date"] == selected_date),
            None,
        )
        for section in ("river", "incident", "crime"):
            count = 5 if section == "river" else 1
            for index in range(count):
                entry = self.admin_entries[(section, index)]
                entry.delete(0, "end")
                entry.insert(0, str(selected_record[section][index] if selected_record else 0))

    def save_admin(self):
        try:
            record_date = datetime.strptime(self.date_entry.get().strip(), "%Y-%m-%d").date()
            river = [int(self.admin_entries[("river", index)].get()) for index in range(5)]
            incident = [int(self.admin_entries[("incident", 0)].get())]
            crime = [int(self.admin_entries[("crime", 0)].get())]
            if any(value < 0 for value in river + incident + crime):
                raise ValueError
            save_record(record_date, river, incident, crime)
            self.records = load_records()
            self.refresh_dashboard()
            messagebox.showinfo("Saved", f"Daily record saved for {record_date.strftime('%Y-%m-%d')}.")
        except ValueError:
            messagebox.showerror("Invalid data",
                                 "Use YYYY-MM-DD for date and whole numbers of 0 or greater.")


if __name__ == "__main__":
    app = MonitoringDashboard()
    app.mainloop()
