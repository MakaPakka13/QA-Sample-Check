import ctypes
import io
import json
import math
import queue
import socket
import subprocess
import sys
import threading
from datetime import datetime
from pathlib import Path
from time import perf_counter
from tkinter import filedialog, ttk

import customtkinter as ctk
from PIL import Image, ImageDraw, ImageFont, ImageTk

from .idle_save import IdleSaveController
from .rules import parse_scan_code
from .storage import ScanRepository


class ScannerApp(ctk.CTk):
    POLARITIES = ("Anoda", "Katoda")
    PROCESSES = ("Coating", "Roll Press", "Slitting")
    APP_BG_COLOR = "#1f2630"
    POLARITY_COLORS = {
        "Anoda": {
            "selected_color": "#b87333",
            "selected_hover_color": "#9c5f29",
            "unselected_color": "#7a4d24",
            "unselected_hover_color": "#8c592b",
        },
        "Katoda": {
            "selected_color": "#1f6aa5",
            "selected_hover_color": "#144870",
            "unselected_color": "#14375e",
            "unselected_hover_color": "#1a4f7a",
        },
    }

    def __init__(self):
        super().__init__()
        self.title("QA Sample Scanner")
        self.geometry("1200x760")
        self.minsize(1000, 650)

        app_dir = Path(__file__).resolve().parent.parent
        # Use Documents folder for data storage (persists even if app folder is moved/deleted)
        docs_dir = Path.home() / "Documents" / "QA Sample Check"
        docs_dir.mkdir(parents=True, exist_ok=True)
        
        # Migrate old database if it exists
        self._migrate_legacy_data(app_dir, docs_dir)
        
        self.repository = ScanRepository(str(docs_dir / "scans.xlsx"))

        # Tell Windows this is its own app (not Python) so taskbar shows our icon
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("QATeam.QASampleCheck.1.0")
        except Exception:
            pass

        # Set window icon — must be deferred so customtkinter doesn't override it
        try:
            icon_path = str(app_dir / "assets" / "icons" / "app.ico")
            self.after(100, lambda p=icon_path: self._apply_window_icon(p))
        except Exception:
            pass
        self._settings_path = docs_dir / "settings.json"

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")
        self.configure(fg_color=self.APP_BG_COLOR)
        self.config(bg=self.APP_BG_COLOR)

        self.current_polarity = self.POLARITIES[0]
        self.current_process = self.PROCESSES[0]
        self._transition_running = False
        self._flash_sequences = {}
        self._toasts = []
        self._toast_margin = 18
        self._toast_gap = 10
        self._toast_relayout_job = None
        # tooltip / group hover state
        self._group_tooltip_job = None
        self._group_tooltip_win = None
        self._group_tooltip_target = (None, None)  # (row_id, col_index)
        self._scan_sanitize_lock = False
        self._process_palette = dict(self.POLARITY_COLORS[self.current_polarity])
        self._scanner_mode_enabled = False
        self._scanner_helper_process = None
        self._scanner_helper_thread = None
        self._scanner_server_socket = None
        self._scanner_server_thread = None
        self._scanner_server_stop_event = threading.Event()
        self._scanner_helper_stop_event = threading.Event()
        self._scanner_queue = queue.Queue()
        self._scanner_server_port = None
        self._scanner_status = "Wyłączony"
        self._scanner_status_color = "#94a3b8"
        self._scanner_connected = False
        self._last_scanner_value = "---"
        self._entry_has_focus = False
        self._table_font_size = 12
        self._display_chunk_size = 40
        self._toast_font_size = 20
        self._toast_size_label = None
        self._toast_preview_job = None
        self._preview_toast = None
        self._settings_window = None
        self._table_size_label = None
        self._scanner_status_label = None
        self._last_scan_frame = None
        self._last_scan_prefix_label = None
        self._last_scan_value_label = None
        # Job id for last-scan typing animation so we can cancel it when needed
        self._last_scan_anim_job = None
        self._scanner_restart_button = None
        self._search_button = None
        self._groups_button = None
        self._settings_button = None
        self._search_icon_image = None
        self._groups_icon_image = None
        self._settings_icon_image = None
        self._toolbar_button_default_color = "#334155"
        self._toolbar_button_hover_color = "#475569"
        self._toolbar_button_active_color = "#1f6aa5"
        self._toolbar_button_active_hover_color = "#1e5f93"
        self._is_search_button_active = False
        self._is_groups_button_active = False
        self._is_settings_button_active = False
        self._search_window = None
        self._groups_window = None
        self._groups_table = None
        self._groups_edit_button = None
        self._groups_delete_button = None
        self._groups_selected_id = None
        self._group_editor_window = None
        self._group_editor_values_table = None
        self._group_editor_values_entry = None
        self._group_editor_name_entry = None
        self._group_editor_expiry_entry = None
        self._group_editor_color_hex = "#F59E0B"
        self._group_editor_color_preview = None
        self._search_input = None
        self._search_status_label = None
        self._search_results_table = None
        self._search_results_map = {}
        self._search_last_query = ""
        self._scan_entry_clear_job = None
        self._scan_auto_submit_job = None
        self._scan_auto_poll_job = None
        self._last_auto_submitted_code = None
        self._global_scan_in_progress = False
        self._idle_save_controller = IdleSaveController(
            idle_seconds=30,
            callback=self._perform_idle_save,
        )
        self._idle_save_job = None
        # global click handler to dismiss popups (bound once)
        try:
            self.bind_all("<Button-1>", self._global_click_handler, add="+")
        except Exception:
            pass
        self._row_drop_running = False
        self._pending_row_drop_animations = 0
        self._table_resize_job = None
        self._show_scanner_diagnostics = False
        self._last_save_timestamp = None  # Will be set after first save
        self._last_save_label = None
        self._newly_added_row_id = None  # ID of most recently added row for highlighting
        self._new_row_highlight_job = None  # Job to remove highlight after delay
        self._slitting_prereq_icon_cache = {}
        self._slitting_prereq_map = {}
        # Cache for recent large lots: key=(polarity, process) -> set
        self._recent_large_lots_cache: dict[tuple[str, str], set[str]] = {}
        self._load_settings()
        # set for row ids currently being inserted/animated to avoid race inserts
        self._pending_row_inserts: set[str] = set()
        # mapowanie id wiersza -> aktualny kolor tła (hex)
        self._row_color_map: dict[str, str] = {}
        self._row_context_menu = None
        self._row_context_item_id = None
        self._column_weight_map = {
            "scanned_at": 230,
            "scan_code": 230,
            "large_lot": 190,
            "occurrence": 140,
        }
        self._column_min_width_map = {
            "scanned_at": 180,
            "scan_code": 180,
            "large_lot": 160,
            "occurrence": 120,
        }
        self._load_toolbar_icons()

        self._build_ui()
        self._refresh_current_table()
        self.bind("<Configure>", self._on_window_configure)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._start_scanner_server()
        self.after(120, self._fit_table_columns_to_width)
        self.after(50, self._poll_scanner_queue)
        self.after(80, self._enable_fullscreen)
        self.after(1000, self._start_idle_save_monitor)
        # Preheat repository caches in background (avoid lag on first scan)
        self.after(200, self._preheat_repository_cache)

    def _start_idle_save_monitor(self) -> None:
        self._schedule_idle_save_check()

    def _schedule_idle_save_check(self) -> None:
        if not self.winfo_exists():
            return
        if self._idle_save_job is not None:
            self.after_cancel(self._idle_save_job)
        self._idle_save_job = self.after(1000, self._check_idle_save)

    def _check_idle_save(self) -> None:
        self._idle_save_job = None
        if not self.winfo_exists():
            return
        self._idle_save_controller.check_idle()
        self._schedule_idle_save_check()

    def _perform_idle_save(self) -> None:
        try:
            self._save_settings()
        except Exception:
            pass

    def _mark_app_activity(self) -> None:
        try:
            self._idle_save_controller.mark_activity()
        except Exception:
            pass

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        header = ctk.CTkFrame(self, corner_radius=16)
        header.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        header.grid_columnconfigure(0, weight=1)
        header.grid_columnconfigure(1, weight=0)
        # allow header row 0 to expand so centered label can fill its height
        header.grid_rowconfigure(0, weight=1)

        # Title removed per request (leave placeholder to preserve layout)
        # No separate title widget; we'll use the left side of the header for the
        # prominent 'Ostatni skan' label so header controls stay on the right.

        header_controls = ctk.CTkFrame(header, fg_color="transparent")
        header_controls.grid(row=0, column=1, padx=18, pady=10, sticky="e")

        self._settings_button = ctk.CTkButton(
            header_controls,
            text="",
            image=self._settings_icon_image,
            width=46,
            height=46,
            corner_radius=12,
            fg_color=self._toolbar_button_default_color,
            hover_color=self._toolbar_button_hover_color,
            command=self._toggle_settings_window,
        )
        self._settings_button.pack(side="right", padx=(0, 0))

        self._groups_button = ctk.CTkButton(
            header_controls,
            text="",
            image=self._groups_icon_image,
            width=46,
            height=46,
            corner_radius=12,
            fg_color=self._toolbar_button_default_color,
            hover_color=self._toolbar_button_hover_color,
            command=self._toggle_groups_window,
        )
        self._groups_button.pack(side="right", padx=(0, 8))

        self._search_button = ctk.CTkButton(
            header_controls,
            text="",
            image=self._search_icon_image,
            width=46,
            height=46,
            corner_radius=12,
            fg_color=self._toolbar_button_default_color,
            hover_color=self._toolbar_button_hover_color,
            command=self._toggle_search_window,
        )
        self._search_button.pack(side="right", padx=(0, 18))

        self.scanner_mode_switch = ctk.CTkSwitch(
            header_controls,
            text="Tryb skanera",
            command=self._on_scanner_mode_toggle,
        )
        self.scanner_mode_switch.deselect()
        self.scanner_mode_switch.pack(side="right", padx=(0, 10))

        self._scanner_status_label = ctk.CTkLabel(
            header_controls,
            text="Skaner: Wyłączony",
            text_color=self._scanner_status_color,
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self._scanner_status_label.pack(side="right", padx=(0, 12))

        # Left header: static prefix + dynamic value label (typing animation will update value only)
        self._last_scan_frame = ctk.CTkFrame(header, fg_color="transparent")
        self._last_scan_frame.grid(row=0, column=0, padx=18, pady=0, sticky="w")

        self._last_scan_prefix_label = ctk.CTkLabel(
            self._last_scan_frame,
            text="Ostatni skan:",
            text_color="#cbd5e1",
            font=ctk.CTkFont(size=32, weight="bold"),
        )
        self._last_scan_prefix_label.grid(row=0, column=0, sticky="w")

        self._last_scan_value_label = ctk.CTkLabel(
            self._last_scan_frame,
            text="---",
            text_color="#cbd5e1",
            font=ctk.CTkFont(size=32, weight="bold"),
            width=260,
            anchor="w",
        )
        # small horizontal gap so the value appears closer to the prefix; fixed width prevents layout shift
        self._last_scan_value_label.grid(row=0, column=1, sticky="w", padx=(12, 0))

        scan_panel = ctk.CTkFrame(self, corner_radius=16)
        # use asymmetric pady so the gap between the tabs and the scan entry
        # equals the gap between polarity buttons and process tabs (12px)
        scan_panel.grid(row=1, column=0, padx=16, pady=(8, 4), sticky="ew")
        scan_panel.grid_columnconfigure(0, weight=1)

        self.scan_entry = ctk.CTkEntry(
            scan_panel,
            placeholder_text="Tutaj wprowadź Lot ID i naciśnij Enter",
            height=68,
            font=ctk.CTkFont(size=28, weight="bold"),
        )
        self.scan_entry.grid(row=0, column=0, padx=18, pady=16, sticky="ew")
        # Ensure clicks always focus the entry (works around focus stealers)
        try:
            self.scan_entry.bind("<Button-1>", self._on_scan_entry_click, add="+")
        except Exception:
            pass
        self.scan_entry.bind("<Return>", self._on_scan_event)
        self.scan_entry.bind("<KeyRelease>", self._on_scan_key_release)
        self.scan_entry.bind("<<Paste>>", self._on_scan_paste)
        self.scan_entry.bind("<FocusIn>", self._on_scan_entry_focus_in)
        self.scan_entry.bind("<FocusOut>", self._on_scan_entry_focus_out)

        content = ctk.CTkFrame(self, corner_radius=16)
        content.grid(row=2, column=0, padx=16, pady=(8, 16), sticky="nsew")
        content.grid_columnconfigure(0, weight=1)
        content.grid_rowconfigure(2, weight=1)

        self.polarity_bar = ctk.CTkFrame(content, fg_color="transparent")
        self.polarity_bar.grid(row=0, column=0, padx=14, pady=(14, 8), sticky="ew")
        self.polarity_bar.grid_columnconfigure(0, weight=1)
        self.polarity_bar.grid_columnconfigure(1, weight=1)

        self.polarity_buttons = {}
        for index, polarity in enumerate(self.POLARITIES):
            button = ctk.CTkButton(
                self.polarity_bar,
                text=polarity,
                command=lambda value=polarity: self._on_polarity_change(value),
                height=62,
                font=ctk.CTkFont(size=27, weight="bold"),
                corner_radius=12,
            )
            button.grid(row=0, column=index, padx=6, sticky="ew")
            self.polarity_buttons[polarity] = button

        self.process_tabs = ctk.CTkSegmentedButton(
            content,
            values=list(self.PROCESSES),
            command=self._on_process_change,
            height=56,
            font=ctk.CTkFont(size=22, weight="bold"),
            selected_color="#1f6aa5",
            selected_hover_color="#144870",
            unselected_color="#14375e",
            unselected_hover_color="#1a4f7a",
        )
        self.process_tabs.grid(row=1, column=0, padx=14, pady=(4, 10), sticky="ew")
        self.process_tabs.set(self.current_process)

        self.table_host = ctk.CTkFrame(content, corner_radius=14)
        self.table_host.grid(row=2, column=0, padx=0, pady=0, sticky="nsew")
        self.table_host.grid_columnconfigure(0, weight=1)
        self.table_host.grid_rowconfigure(0, weight=1)

        self.table_container = ctk.CTkFrame(self.table_host, corner_radius=0)
        self.table_container.place(x=0, y=0, relwidth=1, relheight=1)

        # create table inside container; _create_table will create a separate header and rows host
        self.table = self._create_table(self.table_container)
        self._refresh_polarity_buttons()

        self.scan_entry.focus_set()

    def _load_toolbar_icons(self) -> None:
        icon_size = 24
        app_dir = Path(__file__).resolve().parent.parent
        search_png_path = app_dir / "assets" / "icons" / "search.png"
        groups_png_path = app_dir / "assets" / "icons" / "groups.png"
        settings_png_path = app_dir / "assets" / "icons" / "settings.png"
        search_svg_path = app_dir / "assets" / "icons" / "search.svg"
        groups_svg_path = app_dir / "assets" / "icons" / "groups.svg"
        settings_svg_path = app_dir / "assets" / "icons" / "settings.svg"
        self._search_icon_image = self._load_icon_or_fallback(
            png_path=search_png_path,
            svg_path=search_svg_path,
            icon_name="search",
            icon_size=icon_size,
        )
        self._groups_icon_image = self._load_icon_or_fallback(
            png_path=groups_png_path,
            svg_path=groups_svg_path,
            icon_name="groups",
            icon_size=icon_size,
        )
        self._settings_icon_image = self._load_icon_or_fallback(
            png_path=settings_png_path,
            svg_path=settings_svg_path,
            icon_name="settings",
            icon_size=icon_size,
        )

    def _load_icon_or_fallback(self, png_path: Path, svg_path: Path, icon_name: str, icon_size: int):
        try:
            if png_path.exists():
                image = Image.open(png_path).convert("RGBA")
                return ctk.CTkImage(light_image=image, dark_image=image, size=(icon_size, icon_size))
        except Exception:
            pass

        try:
            import cairosvg

            png_data = cairosvg.svg2png(url=str(svg_path), output_width=icon_size, output_height=icon_size)
            image = Image.open(io.BytesIO(png_data)).convert("RGBA")
            return ctk.CTkImage(light_image=image, dark_image=image, size=(icon_size, icon_size))
        except Exception:
            image = self._draw_fallback_icon(icon_name, icon_size)
            return ctk.CTkImage(light_image=image, dark_image=image, size=(icon_size, icon_size))

    @staticmethod
    def _draw_fallback_icon(icon_name: str, icon_size: int) -> Image.Image:
        scale = 4
        large_size = icon_size * scale
        image = Image.new("RGBA", (large_size, large_size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        color = (226, 232, 240, 255)

        if icon_name == "search":
            margin = 3 * scale
            draw.ellipse((margin, margin, large_size - 7 * scale, large_size - 7 * scale), outline=color, width=2 * scale)
            draw.line(
                (large_size - 7 * scale, large_size - 7 * scale, large_size - 2 * scale, large_size - 2 * scale),
                fill=color,
                width=2 * scale,
            )
        elif icon_name == "settings":
            center = large_size // 2
            r_outer = 6 * scale
            r_inner = 3 * scale
            for angle in range(0, 360, 45):
                x1 = center + int((r_outer - 1) * math.cos(math.radians(angle)))
                y1 = center + int((r_outer - 1) * math.sin(math.radians(angle)))
                x2 = center + int((r_outer + 2) * math.cos(math.radians(angle)))
                y2 = center + int((r_outer + 2) * math.sin(math.radians(angle)))
                draw.line((x1, y1, x2, y2), fill=color, width=2 * scale)
            draw.ellipse((center - r_outer, center - r_outer, center + r_outer, center + r_outer), outline=color, width=2 * scale)
            draw.ellipse((center - r_inner, center - r_inner, center + r_inner, center + r_inner), outline=color, width=2 * scale)
        else:
            radius = 3 * scale
            spacing = 7 * scale
            start_x = (large_size - (2 * radius * 2 + spacing)) // 2
            y = large_size // 2
            for index in range(3):
                x = start_x + index * (2 * radius + spacing)
                draw.ellipse((x - radius, y - radius, x + radius, y + radius), fill=color)

        return image.resize((icon_size, icon_size), Image.Resampling.LANCZOS)

    def _get_slitting_prereq_icon(self, missing_coating: bool, missing_roll_press: bool):
        key = (bool(missing_coating), bool(missing_roll_press))
        cached = self._slitting_prereq_icon_cache.get(key)
        if cached is not None:
            return cached
        if not key[0] and not key[1]:
            self._slitting_prereq_icon_cache[key] = None
            return None

        final_w, final_h = 70, 36
        scale = 4
        w, h = final_w * scale, final_h * scale
        img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        red = (239, 68, 68, 255)
        white = (248, 250, 252, 255)

        font = None
        try:
            font = ImageFont.truetype("segoeui.ttf", 15 * scale)
        except Exception:
            try:
                font = ImageFont.load_default()
            except Exception:
                font = None

        items = []
        if key[0]:
            items.append("C")
        if key[1]:
            items.append("R")

        cx_base = (final_w // 2) * scale
        cy = (final_h // 2) * scale
        if len(items) == 1:
            centers = [(cx_base, cy)]
        else:
            delta = 17 * scale
            centers = [(cx_base - delta, cy), (cx_base + delta, cy)]

        radius = 16 * scale
        for letter, (cx, cy) in zip(items, centers):
            draw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=red)
            try:
                # Use Pillow's anchor parameter to center the text properly (middle-middle)
                draw.text((cx, cy), letter, fill=white, font=font, anchor="mm")
            except Exception:
                # Fallback if anchor isn't supported
                try:
                    bbox = draw.textbbox((0, 0), letter, font=font)
                    tw = bbox[2] - bbox[0]
                    th = bbox[3] - bbox[1]
                    draw.text((cx - tw / 2, cy - th / 2), letter, fill=white, font=font)
                except Exception:
                    draw.text((cx - 4 * scale, cy - 7 * scale), letter, fill=white, font=font)

        img = img.resize((final_w, final_h), Image.Resampling.LANCZOS)
        try:
            tk_img = ImageTk.PhotoImage(img)
        except Exception:
            tk_img = None
        self._slitting_prereq_icon_cache[key] = tk_img
        return tk_img

    def _create_table(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Treeview",
            rowheight=45,
            font=("Segoe UI", self._table_font_size),
            background="#1f2937",
            fieldbackground="#1f2937",
            foreground="#e5e7eb",
            borderwidth=2,
            relief="solid",
            lightcolor="#556b82",
            darkcolor="#0a0f15",
        )
        style.map("Treeview", background=[("selected", "#334155")], foreground=[("selected", "#f8fafc")])
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", self._table_font_size, "bold"),
            background="#2b3647",
            foreground="#f8fafc",
            borderwidth=2,
            relief="solid",
            lightcolor="#475569",
            darkcolor="#0f1724",
        )
        style.map("Treeview.Heading", background=[("active", "#334155")])
        style.configure(
            "Scanner.Vertical.TScrollbar",
            gripcount=0,
            background="#3b4a60",
            darkcolor="#3b4a60",
            lightcolor="#3b4a60",
            troughcolor="#17202b",
            bordercolor="#17202b",
            arrowcolor="#93a4ba",
        )
        style.map(
            "Scanner.Vertical.TScrollbar",
            background=[("active", "#4d607a")],
            arrowcolor=[("active", "#cbd5e1")],
        )

        table = ttk.Treeview(
            parent,
            columns=("scanned_at", "scan_code", "large_lot", "occurrence"),
            show="tree headings",
            selectmode="extended",
        )

        table.heading("scanned_at", text="Data i godzina")
        table.heading("scan_code", text="LOT ID")
        table.heading("large_lot", text="Large Lot")
        table.heading("occurrence", text="Która próbka z L/L")

        table.column("scanned_at", width=230, anchor="center")
        table.column("scan_code", width=230, anchor="center")
        table.column("large_lot", width=190, anchor="center")
        table.column("occurrence", width=140, anchor="center")
        table.column("scanned_at", minwidth=180, stretch=False)
        table.column("scan_code", minwidth=180, stretch=False)
        table.column("large_lot", minwidth=190, stretch=False)
        table.column("occurrence", minwidth=140, stretch=False)

        # configure the hidden tree column (#0) to be a small status column for icons
        table.column("#0", width=78, minwidth=78, stretch=False)
        table.heading("#0", text="")

        table.tag_configure(
            "first_occurrence_dim",
            background="#16a34a",
            foreground="#f8fafc",
            font=("Segoe UI", self._table_font_size, "bold"),
        )
        table.tag_configure(
            "duplicate",
            background="#fde047",
            foreground="#f8fafc",
            font=("Segoe UI", self._table_font_size, "bold"),
        )
        table.tag_configure(
            "duplicate_text",
            background="#fde047",
            foreground="#f8fafc",
            font=("Segoe UI", self._table_font_size, "bold"),
        )
        # temporary tag used to show a dimmed effect for selected rows
        table.tag_configure("selected_dim", background="#0f1724", foreground="#f8fafc")

        self._table_scrollbar = ttk.Scrollbar(parent, orient="vertical", style="Scanner.Vertical.TScrollbar")
        # Intercept yscroll to detect when user scrolls near bottom and load more rows
        table.configure(yscroll=self._on_table_scroll)
        self._table_scrollbar.configure(command=table.yview)

        table.grid(row=0, column=0, sticky="nsew")
        self._table_scrollbar.grid(row=0, column=1, sticky="ns")

        # store rows host reference for compatibility with animation code
        try:
            self._table_rows_host = parent
        except Exception:
            self._table_rows_host = parent
        table.bind("<Button-1>", self._on_table_pointer_down, add="+")
        table.bind("<B1-Motion>", self._on_table_pointer_drag, add="+")
        table.bind("<Button-3>", self._on_table_right_click, add="+")
        table.bind("<<TreeviewSelect>>", self._on_table_selection_change, add="+")
        table.bind("<Motion>", self._on_table_motion, add="+")
        table.bind("<Leave>", self._on_table_leave, add="+")
        table.bind("<Configure>", self._on_table_configure, add="+")

        return table

    def _on_scan_event(self, _event):
        self._handle_scan()

    def _on_polarity_change(self, value: str) -> None:
        if value == self.current_polarity:
            return

        direction = 1 if self.POLARITIES.index(value) > self.POLARITIES.index(self.current_polarity) else -1
        self.current_polarity = value
        self._refresh_polarity_buttons(animate_process=True)
        self._animate_view_switch(direction, on_complete=self._refresh_current_table)

    def _refresh_polarity_buttons(self, animate_process: bool = False) -> None:
        for polarity, button in self.polarity_buttons.items():
            colors = self.POLARITY_COLORS[polarity]
            is_selected = polarity == self.current_polarity

            button.configure(
                fg_color=colors["selected_color"] if is_selected else colors["unselected_color"],
                hover_color=colors["selected_hover_color"] if is_selected else colors["unselected_hover_color"],
                border_width=3 if is_selected else 0,
                border_color="#f8fafc" if is_selected else colors["unselected_color"],
            )

        process_colors = self.POLARITY_COLORS[self.current_polarity]
        if animate_process:
            self._animate_process_palette(process_colors)
        else:
            self.process_tabs.configure(
                selected_color=process_colors["selected_color"],
                selected_hover_color=process_colors["selected_hover_color"],
                unselected_color=process_colors["unselected_color"],
                unselected_hover_color=process_colors["unselected_hover_color"],
            )
            self._process_palette = dict(process_colors)

    def _on_process_change(self, value: str) -> None:
        if value == self.current_process:
            try:
                if self.process_tabs.get() != value:
                    self.process_tabs.set(value)
            except Exception:
                pass
            return

        direction = 1 if self.PROCESSES.index(value) > self.PROCESSES.index(self.current_process) else -1
        self.current_process = value
        try:
            if self.process_tabs.get() != value:
                self.process_tabs.set(value)
        except Exception:
            pass
        self._animate_view_switch(direction, on_complete=self._refresh_current_table)

    def _on_scan_key_release(self, _event) -> None:
        self._cancel_scan_entry_clear()
        self._sanitize_scan_entry()

    def _on_scan_paste(self, _event) -> None:
        self._cancel_scan_entry_clear()
        self.after(1, self._sanitize_scan_entry)

    def _on_scan_entry_focus_in(self, _event) -> None:
        self._cancel_scan_entry_clear()
        self._entry_has_focus = True

    def _on_scan_entry_focus_out(self, _event) -> None:
        self._entry_has_focus = False

    def _on_scan_entry_click(self, event) -> None:
        """Force focus to the scan entry on mouse click.

        Some popups or widgets may steal focus; ensure the entry receives it
        immediately when clicked.
        """
        try:
            if getattr(self, 'scan_entry', None) is not None:
                self.scan_entry.focus_set()
        except Exception:
            try:
                self.focus_force()
            except Exception:
                pass

    def _scan_entry_is_focused(self) -> bool:
        try:
            return self.focus_get() == self.scan_entry
        except Exception:
            return self._entry_has_focus

    def _on_scanner_mode_toggle(self) -> None:
        self._scanner_mode_enabled = bool(self.scanner_mode_switch.get())
        self._refresh_scanner_debug_text()
        if not self._scanner_mode_enabled:
            self._set_scanner_status("Wyłączony", "#94a3b8")
            self._stop_scanner_listener()
        else:
            self._set_scanner_status("Uruchamianie...", "#fbbf24")
            self._start_scanner_listener()

    def _restart_scanner_listener(self) -> None:
        if not self._scanner_mode_enabled:
            self._show_error_toast("⚠ Włącz najpierw tryb skanera")
            return

        self._set_scanner_status("Restartowanie...", "#fbbf24")
        self._stop_scanner_listener()
        self.after(120, self._start_scanner_listener)

    def _handle_scan(self):
        self._mark_app_activity()
        self._cancel_scan_auto_submit()
        raw_code = self.scan_entry.get().strip()
        if not raw_code:
            return

        self._process_scan_input(raw_code)
        self.scan_entry.focus_set()

        # track saved visual tags when applying dim effect on selection
        self._saved_visual_tags: dict[str, tuple[str, ...]] = {}

    def _try_auto_submit_scan(self) -> None:
        normalized_code = self.scan_entry.get().strip().upper()
        if self._global_scan_in_progress:
            return
        if len(normalized_code) != 10 or not normalized_code.isalnum():
            self._cancel_scan_auto_submit()
            return

        self._cancel_scan_auto_submit()
        self._scan_auto_submit_job = self.after(
            70,
            lambda expected=normalized_code: self._auto_submit_if_unchanged(expected),
        )

    def _auto_submit_if_unchanged(self, expected: str) -> None:
        self._scan_auto_submit_job = None
        current_value = self.scan_entry.get().strip().upper()
        if current_value != expected:
            return
        if len(current_value) != 10 or not current_value.isalnum():
            return
        self._handle_scan()

    def _cancel_scan_auto_submit(self) -> None:
        if self._scan_auto_submit_job is not None:
            self.after_cancel(self._scan_auto_submit_job)
            self._scan_auto_submit_job = None

    def _poll_scan_entry_for_auto_submit(self) -> None:
        if not self.winfo_exists():
            return

        current_value = self.scan_entry.get().strip().upper()
        self._entry_has_focus = self._scan_entry_is_focused()
        if len(current_value) == 10 and current_value.isalnum() and not self._global_scan_in_progress:
            if current_value != self._last_auto_submitted_code:
                self._last_auto_submitted_code = current_value
                self._handle_scan()
        elif len(current_value) < 10 or not current_value.isalnum():
            self._last_auto_submitted_code = None

        self._scan_auto_poll_job = self.after(60, self._poll_scan_entry_for_auto_submit)

    def _process_scan_input(
        self, raw_code: str, clear_delay_ms: int | None = 4000, preserve_entry: bool = False
    ) -> None:
        import time
        t0 = time.perf_counter()
        print(f"[DEBUG] _process_scan_input START raw_code={raw_code}")
        if not raw_code:
            return

        self._mark_app_activity()

        try:
            parsed = parse_scan_code(raw_code)
            print(f"[DEBUG] _process_scan_input parsed polarity={parsed.polarity} process={parsed.process} large_lot={parsed.large_lot}")

            t1 = time.perf_counter()
            try:
                existing_count = self.repository.count_scan_code_occurrences(parsed.scan_code)
            except Exception:
                existing_count = 0
            print(f"[DEBUG] count_scan_code_occurrences took {(time.perf_counter()-t1)*1000:.1f}ms")
            
            t2 = time.perf_counter()
            try:
                group_color = self.repository.get_group_color_by_value(parsed.scan_code)
            except Exception:
                group_color = None
            print(f"[DEBUG] get_group_color_by_value took {(time.perf_counter()-t2)*1000:.1f}ms")

            # Add scan quickly; expensive post-processing runs in background
            t3 = time.perf_counter()
            scan_data = self.repository.add_scan(raw_code, async_post=True)
            print(f"[DEBUG] add_scan took {(time.perf_counter()-t3)*1000:.1f}ms")
            
            # Invalidate cached recent large lots for this polarity (affects availability checks)
            try:
                keys_to_remove = [k for k in getattr(self, '_recent_large_lots_cache', {}) if k[0] == parsed.polarity]
                for k in keys_to_remove:
                    self._recent_large_lots_cache.pop(k, None)
            except Exception:
                pass

            color_for_last = None
            if group_color:
                color_for_last = group_color
            elif existing_count >= 1:
                color_for_last = "#fde047"
            elif int(scan_data["occurrence"]) == 1:
                color_for_last = "#16a34a"
            else:
                color_for_last = None

            # Validation (Slitting/Roll Press warnings) runs async to avoid blocking UI
            def _validate_async():
                try:
                    if parsed.process == "Slitting":
                        missing_roll_press = False
                        missing_coating = False
                        try:
                            ll = str(parsed.large_lot).strip().upper()
                            try:
                                missing_roll_press = not self.repository.has_large_lot(ll, parsed.polarity, "Roll Press", limit=200)
                            except Exception:
                                missing_roll_press = False
                            try:
                                missing_coating = not self.repository.has_large_lot(ll, parsed.polarity, "Coating", limit=200)
                            except Exception:
                                missing_coating = False
                        except Exception:
                            missing_roll_press = False
                            missing_coating = False

                        if missing_roll_press:
                            self._show_error_toast(
                                "Dany Large Lot nie został zeskanowany po procesie Roll Press. Zweryfikuj braki!"
                            )
                        if missing_coating:
                            self._show_error_toast(
                                "Dany Large Lot nie został zeskanowany po procesie Coating. Zweryfikuj braki!"
                            )
                    elif parsed.process == "Roll Press":
                        missing_coating = False
                        try:
                            ll = str(parsed.large_lot).strip().upper()
                            try:
                                missing_coating = not self.repository.has_large_lot(ll, parsed.polarity, "Coating", limit=200)
                            except Exception:
                                missing_coating = False
                        except Exception:
                            missing_coating = False

                        if missing_coating:
                            self._show_error_toast(
                                "Dany Large Lot nie został zeskanowany po procesie Coating. Zweryfikuj braki!"
                            )
                except Exception:
                    pass
            
            # Run validation in background thread
            try:
                t = threading.Thread(target=_validate_async, daemon=True)
                t.start()
            except Exception:
                _validate_async()

            t5 = time.perf_counter()
            transition_delay = self._navigate_to_scan_tabs(parsed.polarity, parsed.process)
            print(f"[DEBUG] _process_scan_input navigate delay={transition_delay} took {(time.perf_counter()-t5)*1000:.1f}ms")

            def complete_success():
                print("[DEBUG] complete_success scroll start")
                self._newly_added_row_id = scan_data["id"]
                self._scroll_table_to_top()
                print("[DEBUG] complete_success scroll done")

            if transition_delay > 0:
                # animation will trigger refresh; only scroll after it
                self.after(transition_delay + 40, complete_success)
            else:
                # No animation: insert the new row immediately at top instead of full refresh
                try:
                    # Only insert if we are viewing the same polarity/process
                    if parsed.polarity == self.current_polarity and parsed.process == self.current_process:
                        rid = str(scan_data["id"])
                        values = (scan_data["scanned_at"], scan_data["scan_code"], scan_data["large_lot"], scan_data["occurrence"])
                        try:
                            group_info_map = self.repository.get_scan_group_infos([int(rid)])
                        except Exception:
                            group_info_map = {}
                        self._animate_row_drop_from_header(
                            rid,
                            values,
                            is_first_occurrence=int(scan_data["occurrence"]) == 1,
                            group_info_map=group_info_map,
                            is_duplicate=existing_count >= 1,
                        )
                        # Keep in-memory list in sync
                        try:
                            self._current_rows.insert(0, {"id": scan_data["id"], "scanned_at": scan_data["scanned_at"], "scan_code": scan_data["scan_code"], "large_lot": scan_data["large_lot"], "occurrence": scan_data["occurrence"]})
                            self._displayed_row_count = min(getattr(self, '_displayed_row_count', 0) + 1, len(self._current_rows))
                        except Exception:
                            pass
                        self._newly_added_row_id = scan_data["id"]
                        self._scroll_table_to_top()
                except Exception:
                    # fallback to full refresh if insertion fails
                    self._refresh_current_table()

            self._animate_last_scan(parsed.scan_code, color=color_for_last)

            if existing_count >= 1:
                self._show_warning_toast("Duplikat")

            if not preserve_entry:
                self.scan_entry.delete(0, "end")

        except ValueError as e:
            self._show_error_toast(str(e))
            if not preserve_entry:
                self.scan_entry.delete(0, "end")
                self.scan_entry.insert(0, raw_code)
        except PermissionError:
            self._show_error_toast("Błąd dostępu: Zamknij plik scans.xlsx w Excelu przed skanowaniem!")

        if clear_delay_ms is not None and not preserve_entry:
            if self._scan_entry_clear_job:
                self.after_cancel(self._scan_entry_clear_job)
            self._scan_entry_clear_job = self.after(clear_delay_ms, self._clear_scan_entry)

    def _start_scanner_listener(self) -> None:
        if self._scanner_helper_thread is not None and self._scanner_helper_thread.is_alive():
            self._refresh_scanner_debug_text()
            return

        if self._scanner_server_port is None:
            self._start_scanner_server()

        # Use threading to run scanner helper in the same process
        try:
            from qa_scanner import scanner_helper as scanner_helper_module
            
            # Clear stop event to allow new thread to run
            self._scanner_helper_stop_event.clear()
            
            # Create a daemon thread that runs the scanner helper
            def run_scanner_in_thread():
                try:
                    scanner_helper_module.run(self._scanner_server_port, self._scanner_helper_stop_event)
                except Exception as e:
                    # Log error and notify main app
                    import time
                    from pathlib import Path
                    log_dir = Path(__file__).resolve().parent.parent / "data"
                    log_dir.mkdir(parents=True, exist_ok=True)
                    log_file = log_dir / "scanner_helper.log"
                    with open(log_file, "a", encoding="utf-8") as handle:
                        handle.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} | THREAD_ERROR: {e}\n")
                    # Try to send error message to main app
                    try:
                        self._scanner_queue.put(f"ERROR:{e}")
                    except Exception:
                        pass
            
            # Store thread reference so we can stop it later
            self._scanner_helper_thread = threading.Thread(target=run_scanner_in_thread, daemon=True)
            self._scanner_helper_thread.start()
            self._scanner_connected = False
            self._set_scanner_status("Uruchamianie...", "#fbbf24")
            self._refresh_scanner_debug_text()
        except Exception as error:
            self._scanner_helper_thread = None
            self._scanner_connected = False
            self._set_scanner_status("Błąd startu", "#ef4444")
            self._show_error_toast(f"⚠ Nie udało się uruchomić skanera: {error}")
            self._refresh_scanner_debug_text()

    def _check_scanner_thread_health(self) -> None:
        """Check if scanner thread is still alive and update status accordingly."""
        if not self._scanner_mode_enabled:
            return
        
        if self._scanner_helper_thread is not None and not self._scanner_helper_thread.is_alive():
            self._scanner_helper_thread = None
            self._scanner_connected = False
            self._set_scanner_status("Błąd", "#ef4444")
            self._refresh_scanner_debug_text()

    def _stop_scanner_listener(self) -> None:
        # Signal the scanner thread to stop
        self._scanner_helper_stop_event.set()
        
        # Unhook all keyboard hooks to stop capturing keystrokes
        try:
            import keyboard
            keyboard.unhook_all()
        except Exception:
            pass
        
        # Wait for scanner thread to finish (with timeout)
        if getattr(self, '_scanner_helper_thread', None) is not None:
            try:
                self._scanner_helper_thread.join(timeout=2.0)
            except Exception:
                pass
        
        self._scanner_helper_thread = None
        self._scanner_connected = False
        self._scanner_helper_stop_event.clear()
        self._set_scanner_status("Wyłączony", "#94a3b8")
        self._refresh_scanner_debug_text()

    def _start_scanner_server(self) -> None:
        if self._scanner_server_socket is not None:
            return

        self._scanner_server_stop_event.clear()
        server_socket = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        server_socket.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        server_socket.bind(("127.0.0.1", 0))
        server_socket.listen(5)
        server_socket.settimeout(0.5)

        self._scanner_server_socket = server_socket
        self._scanner_server_port = server_socket.getsockname()[1]
        self._scanner_server_thread = threading.Thread(target=self._scanner_server_loop, daemon=True)
        self._scanner_server_thread.start()
        self._refresh_scanner_debug_text()

    def _scanner_server_loop(self) -> None:
        while not self._scanner_server_stop_event.is_set():
            try:
                connection, _address = self._scanner_server_socket.accept()
            except socket.timeout:
                continue
            except OSError:
                break

            with connection:
                connection.settimeout(0.5)
                buffer = ""
                while not self._scanner_server_stop_event.is_set():
                    try:
                        chunk = connection.recv(1024)
                    except socket.timeout:
                        continue
                    except OSError:
                        break

                    if not chunk:
                        break

                    buffer += chunk.decode("utf-8", errors="ignore")
                    while "\n" in buffer:
                        message, buffer = buffer.split("\n", 1)
                        message = message.strip()
                        if message:
                            self._scanner_queue.put(message)

    def _poll_scanner_queue(self) -> None:
        while True:
            try:
                message = self._scanner_queue.get_nowait()
            except queue.Empty:
                break

            if message == "HELLO":
                self._scanner_connected = True
                self._set_scanner_status("Aktywny", "#22c55e")
                self._refresh_scanner_debug_text()
            elif message.startswith("ERROR:"):
                error_text = message.split(":", 1)[1].strip()
                self._scanner_connected = False
                self._set_scanner_status("Błąd", "#ef4444")
                self._refresh_scanner_debug_text()
                self._show_error_toast(f"⚠ Błąd skanera: {error_text}")
            elif message.startswith("SCAN:"):
                raw_code = message.split(":", 1)[1].strip().upper()
                try:
                    valid = len(raw_code) == 10 and raw_code.isalnum()
                    # Find matching group color by value (if any) so the immediate
                    # typing animation can use the correct color even before DB insert.
                    try:
                        group_color = self.repository.get_group_color_by_value(raw_code)
                    except Exception:
                        group_color = None
                    # Determine immediate color for the last-scan label:
                    # Priority: explicit group color > duplicate yellow > first-occurrence green > None
                    color_for_last = None
                    try:
                        if group_color:
                            color_for_last = group_color
                        else:
                            # count existing occurrences of this exact scan_code in DB
                            try:
                                existing_count = self.repository.count_scan_code_occurrences(raw_code)
                            except Exception:
                                existing_count = 0
                            if existing_count >= 1:
                                # same Lot ID already exists -> duplicate -> yellow
                                color_for_last = "#fde047"
                            else:
                                try:
                                    parsed = parse_scan_code(raw_code)
                                    ll_count = self.repository.count_large_lot(parsed.large_lot)
                                except Exception:
                                    ll_count = 0
                                if ll_count == 0:
                                    color_for_last = "#16a34a"
                                else:
                                    color_for_last = None
                    except Exception:
                        color_for_last = group_color

                    # animate last-scan immediately for quick feedback, use resolved color
                    self._animate_last_scan(raw_code, color=color_for_last, is_valid=valid)
                except Exception:
                    try:
                        self._set_last_scan_value(raw_code)
                    except Exception:
                        pass
                if valid:
                    self._process_global_scan(raw_code)
                else:
                    self._show_error_toast(f"⚠ Odrzucony skan: {raw_code}")

        if self._scanner_mode_enabled and self._scanner_helper_thread is not None:
            # Check if thread is still alive
            if not self._scanner_helper_thread.is_alive():
                self._scanner_helper_thread = None
                self._scanner_connected = False
                self._set_scanner_status("Błąd", "#ef4444")
                self._refresh_scanner_debug_text()

        self.after(50, self._poll_scanner_queue)

    def _set_scanner_status(self, text: str, color: str) -> None:
        self._scanner_status = text
        self._scanner_status_color = color
        if self._scanner_status_label is not None and self._scanner_status_label.winfo_exists():
            self._scanner_status_label.configure(text=f"Skaner: {text}", text_color=color)

    def _refresh_scanner_debug_text(self) -> None:
        if self._scanner_status_label is None or not self._scanner_status_label.winfo_exists():
            return

        if not self._show_scanner_diagnostics:
            self._scanner_status_label.configure(
                text=f"Skaner: {self._scanner_status}",
                text_color=self._scanner_status_color,
            )
            return

        process_pid = "---"
        if getattr(self, '_scanner_helper_thread', None) is not None and self._scanner_helper_thread.is_alive():
            process_pid = f"thread:{self._scanner_helper_thread.native_id}"

        port_text = str(self._scanner_server_port) if self._scanner_server_port is not None else "---"
        mode_text = "ON" if self._scanner_mode_enabled else "OFF"
        connected_text = "TAK" if self._scanner_connected else "NIE"

        self._scanner_status_label.configure(
            text=(
                f"Skaner: {self._scanner_status}\n"
                f"mode={mode_text} | połączony={connected_text} | port={port_text} | pid={process_pid}"
            ),
            text_color=self._scanner_status_color,
            justify="left",
        )


    def _set_last_scan_value(self, value: str, color: str | None = None) -> None:
        """
        Update the last scan label text and optionally set its font color.
        `color` should be a hex string like "#rrggbb". If None, default color is used.
        """
        self._last_scanner_value = value
        if self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists():
            try:
                # update only the value label; prefix remains static
                text = f"{value}"
                if color:
                    c = f"#{str(color).lstrip('#')}"
                    self._last_scan_value_label.configure(text=text, text_color=c)
                else:
                    self._last_scan_value_label.configure(text=text, text_color="#cbd5e1")
            except Exception:
                try:
                    self._last_scan_value_label.configure(text=f"{value}")
                except Exception:
                    pass

    def _animate_last_scan(self, value: str, color: str | None = None, is_valid: bool = True) -> None:
        """Animate the last-scan label by typing the scanned value character-by-character.

        During typing the label shows the prefix "Ostatni skan: " and the value is
        appended one character at a time. When typing completes the label's text
        color is set to `color` (or red for invalid scans, or default if None).
        """
        if not (self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists()):
            try:
                self._set_last_scan_value(value, color=color)
            except Exception:
                pass
            return

        # Cancel any in-progress typing animation
        if getattr(self, '_last_scan_anim_job', None) is not None:
            try:
                self.after_cancel(self._last_scan_anim_job)
            except Exception:
                pass
            self._last_scan_anim_job = None

        default_ok = "#cbd5e1"
        default_invalid = "#ef4444"
        end_color = color if color else (default_ok if is_valid else default_invalid)
        # normalize color to '#rrggbb' format
        try:
            if end_color:
                end_color = f"#{str(end_color).lstrip('#')}"
        except Exception:
            pass

        prefix = "Ostatni skan: "
        try:
            # start with just the prefix and clear value
            if self._last_scan_prefix_label is not None and self._last_scan_prefix_label.winfo_exists():
                self._last_scan_prefix_label.configure(text=prefix, text_color=default_ok)
            # show the (empty) value text but color it immediately to the resolved end_color
            if self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists():
                self._last_scan_value_label.configure(text="", text_color=end_color)
        except Exception:
            pass

        # typing parameters
        char_delay = 60
        length = len(value or "")

        def type_step(i: int) -> None:
            # set current text to prefix + first i characters
            try:
                if self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists():
                    self._last_scan_value_label.configure(text=(value[:i] if i > 0 else ""))
            except Exception:
                pass

            if i >= length:
                # finished typing -> set final color and clear job id
                try:
                    if self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists():
                        self._last_scan_value_label.configure(text_color=end_color)
                except Exception:
                    pass
                self._last_scan_anim_job = None
                return

            # schedule next character
            try:
                job = self.after(char_delay, lambda i=i: type_step(i + 1))
                self._last_scan_anim_job = job
            except Exception:
                try:
                    # on failure set final color immediately
                    if self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists():
                        self._last_scan_value_label.configure(text=value, text_color=end_color)
                except Exception:
                    pass

        # start typing (first character after a small delay)
        try:
            # if empty value, finalize immediately
            if length == 0:
                if self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists():
                    self._last_scan_value_label.configure(text="", text_color=end_color)
                self._last_scan_anim_job = None
            else:
                # kick off with i=0 -> will schedule i=1
                type_step(0)
        except Exception:
            try:
                if self._last_scan_value_label is not None and self._last_scan_value_label.winfo_exists():
                    self._last_scan_value_label.configure(text=value, text_color=end_color)
            except Exception:
                pass

    def _process_global_scan(self, raw_code: str) -> None:
        self._bring_window_to_front()
        normalized_code = raw_code.strip().upper()
        self._global_scan_in_progress = True

        def continue_scan_flow() -> None:
            transition_delay = 0
            try:
                parsed = parse_scan_code(normalized_code)
                transition_delay = self._navigate_to_scan_tabs(parsed.polarity, parsed.process)
            except ValueError:
                transition_delay = 0

            self.after(transition_delay + 40, lambda: self._display_scanned_code(normalized_code))
            self.after(
                transition_delay + 120,
                lambda value=normalized_code: self._finalize_global_scan(value),
            )

        self.after(100, continue_scan_flow)

    def _finalize_global_scan(self, normalized_code: str) -> None:
        self._last_auto_submitted_code = normalized_code
        self._process_scan_input(normalized_code, clear_delay_ms=None, preserve_entry=False)
        self.after(120, self._clear_global_scan_in_progress)

    def _clear_global_scan_in_progress(self) -> None:
        self._global_scan_in_progress = False

    def _display_scanned_code(self, code: str) -> None:
        self._cancel_scan_entry_clear()
        self.scan_entry.delete(0, "end")
        self.scan_entry.insert(0, code)
        self.scan_entry.icursor(len(code))
        self.update_idletasks()

    def _schedule_scan_entry_clear(self, delay_ms: int) -> None:
        self._cancel_scan_entry_clear()
        self._scan_entry_clear_job = self.after(delay_ms, self._clear_scan_entry)

    def _cancel_scan_entry_clear(self) -> None:
        if self._scan_entry_clear_job is not None:
            self.after_cancel(self._scan_entry_clear_job)
            self._scan_entry_clear_job = None

    def _clear_scan_entry(self) -> None:
        self._scan_entry_clear_job = None
        self.scan_entry.delete(0, "end")

    def _bring_window_to_front(self) -> None:
        try:
            self._enable_fullscreen()
            self.deiconify()
            self.lift()
            self.attributes("-topmost", True)
            self.after(150, lambda: self.attributes("-topmost", False))
            self.focus_force()

            user32 = ctypes.windll.user32
            hwnd = self.winfo_id()
            user32.ShowWindow(hwnd, 9)
            user32.SetForegroundWindow(hwnd)
        except Exception:
            pass

    def _preheat_repository_cache(self) -> None:
        """Preheat repository caches in background to avoid lag on first scan."""
        def _preheat():
            try:
                # Load scans cache
                if self.repository._all_scans_cache is None:
                    self.repository._rebuild_all_scans_cache()
            except Exception:
                pass
            try:
                # Load group value->color cache
                if self.repository._group_value_color_cache is None:
                    self.repository._rebuild_group_value_color_cache()
            except Exception:
                pass
        
        # Run in daemon thread to avoid blocking UI
        t = threading.Thread(target=_preheat, daemon=True)
        t.start()

    def _on_close(self) -> None:
        if self._idle_save_job is not None:
            self.after_cancel(self._idle_save_job)
            self._idle_save_job = None
        self._save_settings()
        self._hide_row_context_menu()
        self._close_group_editor_window()
        self._close_groups_window()
        self._close_search_window()
        self._close_settings_window()
        if self._scan_auto_poll_job is not None:
            self.after_cancel(self._scan_auto_poll_job)
            self._scan_auto_poll_job = None
        self._cancel_scan_auto_submit()
        self._stop_scanner_listener()
        self._scanner_server_stop_event.set()
        if self._scanner_server_socket is not None:
            try:
                self._scanner_server_socket.close()
            except OSError:
                pass
            self._scanner_server_socket = None
        self._refresh_scanner_debug_text()
        self.destroy()

    def _on_table_pointer_down(self, event):
        self._cancel_group_tooltip()
        self._hide_row_context_menu()
        region = self.table.identify_region(event.x, event.y)
        if region == "nothing":
            self.table.selection_set(())  # explicitly clear selection
        if region in {"heading", "separator"}:
            return "break"
        return None

    def _is_visual_tag(self, tag: str) -> bool:
        try:
            if not tag:
                return False
            if tag.startswith("group_"):
                return True
            if tag.startswith("rowcolor_"):
                return True
            if tag in ("duplicate", "duplicate_text", "first_occurrence_dim", "search_flash"):
                return True
            return False
        except Exception:
            return False

    def _on_table_selection_change(self, _event=None) -> None:
        """Apply a temporary darker overlay to selected rows while preserving
        their original visual tags. For each selected row we create a
        per-row tag `selected_dim_<id>` with a slightly darker color and add
        it to the row's tags; when deselected the per-row tag is removed.
        """
        try:
            selected = set(self.table.selection() or ())
        except Exception:
            selected = set()

        def _get_row_base_color(row_id: str, tags: tuple[str, ...]) -> str:
            try:
                if getattr(self, '_row_color_map', None) and row_id in self._row_color_map:
                    return self._row_color_map[row_id]
                for t in tags:
                    if t and t.startswith('group_'):
                        safe = t.split('_', 1)[1]
                        return f"#{safe}"
                if 'duplicate' in tags:
                    return '#fde047'
                if 'first_occurrence_dim' in tags:
                    return '#16a34a'
            except Exception:
                pass
            return '#1f2937'

        try:
            for child in list(self.table.get_children()):
                try:
                    tags = tuple(self.table.item(child).get('tags', ()))
                except Exception:
                    tags = ()

                if child in selected:
                    if child not in self._saved_visual_tags:
                        base = _get_row_base_color(child, tags)
                        try:
                            dark = self._interpolate_hex(base, '#000000', 0.18)
                        except Exception:
                            dark = '#0f1724'
                        sel_tag = f'selected_dim_{child}'
                        try:
                            self.table.tag_configure(sel_tag, background=dark, foreground=self._text_color_for_background(dark))
                        except Exception:
                            pass
                        try:
                            if sel_tag not in tags:
                                self.table.item(child, tags=(*tags, sel_tag))
                        except Exception:
                            pass
                        try:
                            self._saved_visual_tags[child] = sel_tag
                        except Exception:
                            pass
                else:
                    try:
                        sel_tag = self._saved_visual_tags.pop(child, None)
                        if sel_tag:
                            current_tags = tuple(self.table.item(child).get('tags', ()))
                            if sel_tag in current_tags:
                                new_tags = tuple(t for t in current_tags if t != sel_tag)
                                try:
                                    self.table.item(child, tags=new_tags)
                                except Exception:
                                    pass
                    except Exception:
                        pass
        except Exception:
            pass

    def _on_table_pointer_drag(self, event):
        region = self.table.identify_region(event.x, event.y)
        if region in {"heading", "separator"}:
            return "break"
        return None

    def _global_click_handler(self, event) -> None:
        """Hide the row context menu when clicking outside of it.
        Also clear table selection when clicking outside the table.

        Bound globally; checks whether the click target belongs to the menu's toplevel.
        """
        try:
            # Hide context menu first (original behavior)
            menu = getattr(self, '_row_context_menu', None)
            if menu is not None and getattr(menu, 'winfo_exists', lambda: False)():
                # determine which widget was clicked at root coordinates
                widget = self.winfo_containing(event.x_root, event.y_root)
                if widget is None:
                    # clicked on desktop/other app -> hide menu
                    self._hide_row_context_menu()
                else:
                    # if the clicked widget's toplevel is not the menu, hide the menu
                    try:
                        clicked_toplevel = widget.winfo_toplevel()
                    except Exception:
                        clicked_toplevel = None
                    if clicked_toplevel is not menu:
                        self._hide_row_context_menu()

            # Now clear table selection if clicking outside table
            widget = self.winfo_containing(event.x_root, event.y_root)
            if widget is not None:
                # Check if widget or any of its parents is the table
                current = widget
                is_inside_table = False
                while current:
                    if current == self.table:
                        is_inside_table = True
                        break
                    try:
                        current = current.master
                    except Exception:
                        break
                if not is_inside_table:
                    self.table.selection_set(())  # clear selection
            else:
                # Clicked outside app window
                self.table.selection_set(())
        except Exception:
            pass

    def _configure_popup_window(self, window, keep_topmost: bool = True) -> None:
        try:
            window.transient(self)
        except Exception:
            pass
        try:
            if keep_topmost:
                window.attributes("-topmost", True)
        except Exception:
            pass
        try:
            window.lift()
        except Exception:
            pass

    def _set_toolbar_button_active(self, button, is_active: bool) -> None:
        if button is None:
            return
        button.configure(
            fg_color=self._toolbar_button_active_color if is_active else self._toolbar_button_default_color,
            hover_color=self._toolbar_button_active_hover_color if is_active else self._toolbar_button_hover_color,
        )

    def _toggle_search_window(self) -> None:
        if self._search_window is not None and self._search_window.winfo_exists():
            self._close_search_window()
            return
        self._open_search_window()

    @staticmethod
    def _migrate_legacy_data(app_dir: Path, docs_dir: Path) -> None:
        """Migrate database and settings from old app folder location to Documents."""
        old_data_dir = app_dir / "data"
        if not old_data_dir.exists():
            return
        
        # Migrate scans.db
        old_db = old_data_dir / "scans.db"
        if old_db.exists():
            new_db = docs_dir / "scans.db"
            if not new_db.exists():
                try:
                    import shutil
                    shutil.copy2(old_db, new_db)
                except Exception:
                    pass
        
        # Migrate scans_archive.csv
        old_csv = old_data_dir / "scans_archive.csv"
        if old_csv.exists():
            new_csv = docs_dir / "scans_archive.csv"
            if not new_csv.exists():
                try:
                    import shutil
                    shutil.copy2(old_csv, new_csv)
                except Exception:
                    pass
        
        # Migrate settings.json
        old_settings = old_data_dir / "settings.json"
        if old_settings.exists():
            new_settings = docs_dir / "settings.json"
            if not new_settings.exists():
                try:
                    import shutil
                    shutil.copy2(old_settings, new_settings)
                except Exception:
                    pass

    def _apply_window_icon(self, icon_path: str) -> None:
        runtime_ico = self._settings_path.parent / "runtime_app_icon.ico"
        try:
            src = Image.open(icon_path).convert("RGBA")
            side = max(src.width, src.height)
            if side <= 0:
                raise ValueError("Invalid icon size")

            # Keep aspect ratio and center on a square transparent canvas.
            square = Image.new("RGBA", (side, side), (0, 0, 0, 0))
            offset_x = (side - src.width) // 2
            offset_y = (side - src.height) // 2
            square.paste(src, (offset_x, offset_y), src)

            square.save(
                runtime_ico,
                format="ICO",
                sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (24, 24), (16, 16)],
            )
        except Exception:
            runtime_ico = Path(icon_path)

        try:
            self.iconbitmap(str(runtime_ico))
        except Exception:
            pass

        try:
            base = Image.open(str(runtime_ico)).convert("RGBA")
            icon_32 = ImageTk.PhotoImage(base.resize((32, 32), Image.LANCZOS))
            icon_16 = ImageTk.PhotoImage(base.resize((16, 16), Image.LANCZOS))
            self._window_icon_photo = [icon_32, icon_16]
            self.iconphoto(True, icon_32, icon_16)
        except Exception:
            pass

    def _load_settings(self) -> None:
        try:
            with open(self._settings_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self._table_font_size = int(data.get("table_font_size", self._table_font_size))
            self._toast_font_size = int(data.get("toast_font_size", self._toast_font_size))
            self._show_scanner_diagnostics = bool(data.get("show_scanner_diagnostics", self._show_scanner_diagnostics))
            self._last_save_timestamp = data.get("last_save_timestamp", None)
        except (FileNotFoundError, json.JSONDecodeError, KeyError, TypeError, ValueError):
            pass

    def _save_settings(self) -> None:
        try:
            self._settings_path.parent.mkdir(parents=True, exist_ok=True)
            self._last_save_timestamp = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
            data = {
                "table_font_size": self._table_font_size,
                "toast_font_size": self._toast_font_size,
                "show_scanner_diagnostics": self._show_scanner_diagnostics,
                "last_save_timestamp": self._last_save_timestamp,
            }
            with open(self._settings_path, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
            # Update label in settings window if it's open
            if self._last_save_label is not None and self._last_save_label.winfo_exists():
                self._last_save_label.configure(text=f"Ostatni zapis: {self._last_save_timestamp}")
        except Exception:
            pass

    def _toggle_settings_window(self) -> None:
        if self._settings_window is not None and self._settings_window.winfo_exists():
            self._close_settings_window()
            return
        self._open_settings()

    def _toggle_groups_window(self) -> None:
        if self._groups_window is not None and self._groups_window.winfo_exists():
            self._close_groups_window()
            return
        self._open_groups_window()

    def _on_table_right_click(self, event):
        self._cancel_group_tooltip()
        self._hide_row_context_menu()
        row_id = self.table.identify_row(event.y)
        if not row_id:
            return "break"

        current_selection = self.table.selection()
        if row_id not in current_selection:
            self.table.selection_set(row_id)
        self._row_context_item_id = row_id
        self._show_row_context_menu(event.x_root, event.y_root)
        return "break"

    def _show_row_context_menu(self, x_root: int, y_root: int) -> None:
        menu = ctk.CTkToplevel(self)
        menu.overrideredirect(True)
        self._configure_popup_window(menu, keep_topmost=True)
        menu.configure(fg_color="#1f2630")

        container = ctk.CTkFrame(menu, corner_radius=12, fg_color="#273244")
        container.pack(fill="both", expand=True, padx=2, pady=2)

        actions = [
            ("Usuń wiersz", self._delete_selected_row),
            ("Skopiuj wiersz", self._copy_selected_row),
            ("Skopiuj datę i godzinę", self._copy_selected_datetime),
            ("Skopiuj Lot ID", self._copy_selected_lot_id),
            ("Skopiuj large lot", self._copy_selected_large_lot),
        ]

        for text, command in actions:
            button = ctk.CTkButton(
                container,
                text=text,
                height=34,
                corner_radius=8,
                fg_color="#334155",
                hover_color="#475569",
                command=command,
            )
            button.pack(fill="x", padx=10, pady=(10, 0))

        close_button = ctk.CTkButton(
            container,
            text="Zamknij",
            height=32,
            corner_radius=8,
            fg_color="#1e293b",
            hover_color="#334155",
            command=self._hide_row_context_menu,
        )
        close_button.pack(fill="x", padx=10, pady=(10, 10))

        menu.update_idletasks()
        try:
            # Use virtual desktop bounds so popup placement works on multi-monitor setups.
            min_x = int(self.winfo_vrootx())
            min_y = int(self.winfo_vrooty())
            max_x = min_x + int(self.winfo_vrootwidth()) - menu.winfo_reqwidth() - 6
            max_y = min_y + int(self.winfo_vrootheight()) - menu.winfo_reqheight() - 6
            menu_x = max(min_x, min(int(x_root), max_x))
            menu_y = max(min_y, min(int(y_root), max_y))
        except Exception:
            # Fallback for environments without virtual-root metrics.
            menu_x = int(x_root)
            menu_y = int(y_root)
        menu.geometry(f"+{menu_x}+{menu_y}")
        menu.bind("<FocusOut>", lambda _event: self._hide_row_context_menu())
        menu.bind("<Escape>", lambda _event: self._hide_row_context_menu())
        self._row_context_menu = menu

    def _hide_row_context_menu(self) -> None:
        try:
            menu = getattr(self, '_row_context_menu', None)
            if menu is not None and getattr(menu, 'winfo_exists', lambda: False)():
                try:
                    # release any grab the menu may have set
                    try:
                        menu.grab_release()
                    except Exception:
                        pass
                    menu.destroy()
                except Exception:
                    try:
                        menu.destroy()
                    except Exception:
                        pass
        except Exception:
            pass
        self._row_context_menu = None
        # Aggressively restore focus to scan entry with multiple methods and delay
        self.after(50, self._force_scan_entry_focus)

    def _force_scan_entry_focus(self) -> None:
        """Aggressively restore focus to scan_entry, using multiple methods if needed."""
        try:
            # First, release any grabs that might be blocking the focus
            try:
                self.grab_release()
            except Exception:
                pass
            
            # Try to set focus to the entry
            if getattr(self, 'scan_entry', None) is not None:
                self.scan_entry.focus_force()
                self.scan_entry.focus_set()
        except Exception:
            try:
                self.focus_force()
            except Exception:
                pass
        try:
            # allow UI to process pending events so focus changes take effect
            self.update_idletasks()
        except Exception:
            pass
        # also schedule a short delayed focus_set to ensure focus returns after event processing
        try:
            if getattr(self, 'scan_entry', None) is not None:
                self.after(40, lambda: (getattr(self, 'scan_entry', None) and self.scan_entry.focus_set()))
        except Exception:
            pass
        # clear keyboard focus on the table (so clicks on entry will be accepted)
        try:
            if getattr(self, 'table', None) is not None:
                try:
                    # remove focus from treeview without clearing selection
                    self.table.focus("")
                except Exception:
                    try:
                        # fallback: clear selection if focus clearing isn't supported
                        for sel in list(self.table.selection()):
                            self.table.selection_remove(sel)
                    except Exception:
                        pass
        except Exception:
            pass

    def _get_selected_row_payloads(self) -> list[tuple[str, tuple]]:
        row_ids = list(self.table.selection())
        if not row_ids:
            fallback_row_id = self._row_context_item_id or self.table.focus()
            if fallback_row_id:
                row_ids = [fallback_row_id]

        payloads = []
        for row_id in row_ids:
            item = self.table.item(row_id)
            values = item.get("values", ())
            if values and len(values) >= 4:
                payloads.append((str(row_id), tuple(values)))

        return payloads

    def _get_selected_row_payload(self) -> tuple[str, tuple] | None:
        payloads = self._get_selected_row_payloads()
        if not payloads:
            return None
        return payloads[0]

    def _copy_to_clipboard(self, text: str) -> None:
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update_idletasks()

    def _delete_selected_row(self) -> None:
        payloads = self._get_selected_row_payloads()
        if not payloads:
            self._hide_row_context_menu()
            return

        last_error = None
        try:
            for row_id, _values in payloads:
                self.repository.delete_scan(int(row_id))
                if self.table.exists(row_id):
                    self.table.delete(row_id)
            self._refresh_current_table()
        except Exception as error:
            last_error = error
        finally:
            if last_error is not None:
                self._show_error_toast(f"⚠ Nie udało się usunąć części wierszy: {last_error}")
            self._hide_row_context_menu()

    def _copy_selected_row(self) -> None:
        payloads = self._get_selected_row_payloads()
        if not payloads:
            self._hide_row_context_menu()
            return

        rows_text = []
        for _row_id, values in payloads:
            rows_text.append(
                f"Data i godzina: {values[0]} | Lot ID: {values[1]} | Large Lot: {values[2]} | Która próbka z L/L: {values[3]}"
            )
        row_text = "\n".join(rows_text)
        self._copy_to_clipboard(row_text)
        self._hide_row_context_menu()
        self.after(100, self._force_scan_entry_focus)

    def _copy_selected_datetime(self) -> None:
        payloads = self._get_selected_row_payloads()
        if not payloads:
            self._hide_row_context_menu()
            return

        data = "\n".join(str(values[0]) for _row_id, values in payloads)
        self._copy_to_clipboard(data)
        self._hide_row_context_menu()
        self.after(100, self._force_scan_entry_focus)

    def _copy_selected_lot_id(self) -> None:
        payloads = self._get_selected_row_payloads()
        if not payloads:
            self._hide_row_context_menu()
            return

        lot_ids = "\n".join(str(values[1]) for _row_id, values in payloads)
        self._copy_to_clipboard(lot_ids)
        self._hide_row_context_menu()
        self.after(100, self._force_scan_entry_focus)

    def _copy_selected_large_lot(self) -> None:
        payloads = self._get_selected_row_payloads()
        if not payloads:
            self._hide_row_context_menu()
            return

        large_lots = "\n".join(str(values[2]) for _row_id, values in payloads)
        self._copy_to_clipboard(large_lots)
        self._hide_row_context_menu()
        self.after(100, self._force_scan_entry_focus)

    def _open_groups_window(self) -> None:
        if self._groups_window is not None and self._groups_window.winfo_exists():
            self._groups_window.focus()
            self._configure_popup_window(self._groups_window, keep_topmost=True)
            return

        self._is_groups_button_active = True
        self._set_toolbar_button_active(self._groups_button, True)
        self._groups_selected_id = None

        self._groups_window = ctk.CTkToplevel(self)
        self._groups_window.grab_set()
        self._groups_window.title("Grupy")
        self._groups_window.geometry("860x500")
        self._groups_window.resizable(False, False)
        self._groups_window.configure(fg_color="#222b37")
        self._configure_popup_window(self._groups_window, keep_topmost=True)
        self._groups_window.bind("<Escape>", lambda _event: self._close_groups_window())

        container = ctk.CTkFrame(self._groups_window, corner_radius=12)
        container.pack(fill="both", expand=True, padx=14, pady=14)
        container.grid_columnconfigure(0, weight=1)
        container.grid_columnconfigure(1, weight=0)
        container.grid_rowconfigure(0, weight=1)

        table_host = ctk.CTkFrame(container, corner_radius=10, fg_color="#1f2630")
        table_host.grid(row=0, column=0, padx=(14, 10), pady=14, sticky="nsew")
        table_host.grid_columnconfigure(0, weight=1)
        table_host.grid_rowconfigure(0, weight=1)

        self._groups_table = ttk.Treeview(
            table_host,
            columns=("name", "expires", "color", "status", "values", "matches"),
            show="headings",
            selectmode="browse",
            style="Groups.Treeview"
        )
        style = ttk.Style()
        style.configure("Groups.Treeview", font=("Segoe UI", 11), rowheight=28)
        style.configure("Groups.Treeview.Heading", font=("Segoe UI", 11, "bold"))
        self._groups_table.heading("name", text="Nazwa")
        self._groups_table.heading("expires", text="Ważna do")
        self._groups_table.heading("color", text="Kolor")
        self._groups_table.heading("status", text="Status")
        self._groups_table.heading("values", text="Wartości")
        self._groups_table.heading("matches", text="Dopasowania")
        self._groups_table.column("name", width=220, anchor="w", stretch=False)
        self._groups_table.column("expires", width=100, anchor="center", stretch=False)
        self._groups_table.column("color", width=90, anchor="center", stretch=False)
        self._groups_table.column("status", width=90, anchor="center", stretch=False)
        self._groups_table.column("values", width=90, anchor="center", stretch=False)
        self._groups_table.column("matches", width=110, anchor="center", stretch=False)

        groups_scroll = ttk.Scrollbar(table_host, orient="vertical", command=self._groups_table.yview)
        self._groups_table.configure(yscroll=groups_scroll.set)
        self._groups_table.grid(row=0, column=0, sticky="nsew")
        groups_scroll.grid(row=0, column=1, sticky="ns")
        self._groups_table.bind("<<TreeviewSelect>>", self._on_groups_selection_changed)

        actions = ctk.CTkFrame(container, corner_radius=10, fg_color="#1f2630")
        actions.grid(row=0, column=1, padx=(0, 14), pady=14, sticky="ns")

        add_button = ctk.CTkButton(actions, text="Dodaj grupę", width=170, command=self._open_add_group_dialog)
        add_button.pack(fill="x", padx=12, pady=(12, 8))

        self._groups_edit_button = ctk.CTkButton(actions, text="Edytuj grupę", width=170, command=self._open_edit_group_dialog)
        self._groups_edit_button.pack(fill="x", padx=12, pady=8)

        self._groups_delete_button = ctk.CTkButton(actions, text="Usuń grupę", width=170, command=self._delete_selected_group)
        self._groups_delete_button.pack(fill="x", padx=12, pady=(8, 12))

        close_button = ctk.CTkButton(actions, text="Zamknij", width=170, command=self._close_groups_window)
        close_button.pack(fill="x", padx=12, pady=(8, 12))

        self._groups_window.protocol("WM_DELETE_WINDOW", self._close_groups_window)
        self._refresh_groups_table()

    def _close_groups_window(self) -> None:
        self._close_group_editor_window()
        if self._groups_window is not None and self._groups_window.winfo_exists():
            self._groups_window.destroy()
        self._groups_window = None
        self._groups_table = None
        self._groups_edit_button = None
        self._groups_delete_button = None
        self._groups_selected_id = None
        self._is_groups_button_active = False
        self._set_toolbar_button_active(self._groups_button, False)

    def _refresh_groups_table(self) -> None:
        if self._groups_table is None or not self._groups_table.winfo_exists():
            return

        for item in self._groups_table.get_children():
            self._groups_table.delete(item)

        rows = self.repository.get_groups()
        for row in rows:
            status_text = "Aktywna" if int(row["is_active"]) == 1 else "Wygasła"
            group_id = str(row["id"])
            self._groups_table.insert(
                "",
                "end",
                iid=group_id,
                values=(
                    row["name"],
                    row["expires_at"],
                    row["color_hex"],
                    status_text,
                    row["values_count"],
                    row["matches_count"],
                ),
            )

        self._groups_selected_id = None
        self._update_groups_action_buttons_state()

    def _on_groups_selection_changed(self, _event=None) -> None:
        if self._groups_table is None:
            return
        selected = self._groups_table.selection()
        self._groups_selected_id = int(selected[0]) if selected else None
        self._update_groups_action_buttons_state()

    def _update_groups_action_buttons_state(self) -> None:
        has_selection = self._groups_selected_id is not None
        if self._groups_edit_button is not None and self._groups_edit_button.winfo_exists():
            self._groups_edit_button.configure(state="normal" if has_selection else "disabled")
        if self._groups_delete_button is not None and self._groups_delete_button.winfo_exists():
            self._groups_delete_button.configure(state="normal" if has_selection else "disabled")

    def _open_add_group_dialog(self) -> None:
        self._open_group_editor(group_id=None)

    def _open_edit_group_dialog(self) -> None:
        if self._groups_selected_id is None:
            return
        self._open_group_editor(group_id=self._groups_selected_id)

    def _delete_selected_group(self) -> None:
        if self._groups_selected_id is None:
            return
        try:
            self.repository.delete_group(self._groups_selected_id)
            self._refresh_groups_table()
            self._refresh_current_table()
        except Exception as error:
            self._show_error_toast(f"⚠ Nie udało się usunąć grupy: {error}")

    def _open_group_editor(self, group_id: int | None) -> None:
        # Utwórz okno modalne
        if self._group_editor_window is not None and self._group_editor_window.winfo_exists():
            self._group_editor_window.focus()
            self._configure_popup_window(self._group_editor_window, keep_topmost=True)
            return

        mode_edit = group_id is not None
        title = "Edytuj grupę" if mode_edit else "Dodaj grupę"
        self._group_editor_window = ctk.CTkToplevel(self)
        self._group_editor_window.grab_set()
        self._group_editor_window.title(title)
        self._group_editor_window.geometry("700x560")
        self._group_editor_window.resizable(False, False)
        self._group_editor_window.configure(fg_color="#222b37")
        self._group_editor_window.lift()
        self._group_editor_window.attributes("-topmost", True)
        self._group_editor_window.grab_set()  # MODAL
        self._configure_popup_window(self._group_editor_window, keep_topmost=True)

        container = ctk.CTkFrame(self._group_editor_window, corner_radius=12)
        container.grid(row=0, column=0, sticky="nsew", padx=14, pady=14)
        self._group_editor_window.grid_rowconfigure(0, weight=1)
        self._group_editor_window.grid_columnconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)
        container.grid_columnconfigure(1, weight=0)
        # Wiersz z tabelą wartości rozciąga się, reszta nie
        container.grid_rowconfigure(9, weight=1)

        ctk.CTkLabel(container, text="Nazwa grupy").grid(row=0, column=0, padx=14, pady=(14, 4), sticky="w")
        self._group_editor_name_entry = ctk.CTkEntry(container, placeholder_text="Np. Krytyczne L/L")
        self._group_editor_name_entry.grid(row=1, column=0, columnspan=2, padx=14, pady=(0, 10), sticky="ew")

        # Nowoczesny wybór daty ważności (od–do) z kalendarzem
        from tkcalendar import DateEntry
        date_width = 12
        date_row = ctk.CTkFrame(container, fg_color="transparent")
        date_row.grid(row=2, column=0, columnspan=2, padx=14, pady=(0, 4), sticky="w")
        ctk.CTkLabel(date_row, text="Data ważności od:").pack(side="left", padx=(0, 6))
        self._group_editor_expiry_from = DateEntry(date_row, date_pattern="yyyy-mm-dd", background="#222b37", foreground="#f8fafc", borderwidth=2, width=date_width, locale="pl_PL")
        self._group_editor_expiry_from.pack(side="left")
        ctk.CTkLabel(date_row, text="do:").pack(side="left", padx=(12, 6))
        self._group_editor_expiry_to = DateEntry(date_row, date_pattern="yyyy-mm-dd", background="#222b37", foreground="#f8fafc", borderwidth=2, width=date_width, locale="pl_PL")
        self._group_editor_expiry_to.pack(side="left")

        # Własny panel wyboru koloru otwierany po kliknięciu próbki.
        color_row = ctk.CTkFrame(container, fg_color="transparent")
        color_row.grid(row=3, column=0, columnspan=2, padx=14, pady=(0, 10), sticky="w")
        ctk.CTkLabel(color_row, text="Kolor grupy:").pack(side="left", padx=(0, 8))
        self._group_editor_color_hex = getattr(self, '_group_editor_color_hex', "#F59E0B")

        color_palette = [
            "#FF6B6B", "#FF8E72", "#FFA94D", "#FFD43B", "#94D82D", "#51CF66", "#20C997", "#22B8CF", "#339AF0", "#5C7CFA", "#845EF7", "#CC5DE8",
            "#FA5252", "#FF922B", "#FCC419", "#82C91E", "#40C057", "#12B886", "#15AABF", "#228BE6", "#4C6EF5", "#7950F2", "#BE4BDB", "#F06595",
            "#E03131", "#F76707", "#F59F00", "#74B816", "#37B24D", "#0CA678", "#1098AD", "#1C7ED6", "#4263EB", "#7048E8", "#AE3EC9", "#D6336C",
            "#C92A2A", "#E8590C", "#E67700", "#66A80F", "#2F9E44", "#099268", "#0B7285", "#1971C2", "#3B5BDB", "#6741D9", "#9C36B5", "#C2255C",
            "#A61E4D", "#862E9C", "#5F3DC4", "#364FC7", "#1864AB", "#0B7285", "#087F5B", "#2B8A3E", "#5C940D", "#B08900", "#D9480F", "#495057",
            "#FFFFFF", "#F8F9FA", "#E9ECEF", "#DEE2E6", "#CED4DA", "#ADB5BD", "#868E96", "#495057", "#343A40", "#212529", "#111827", "#000000",
        ]

        def set_color(hex_color):
            self._group_editor_color_hex = hex_color
            self._apply_group_editor_color_preview()
            if hasattr(self, '_color_palette_window') and self._color_palette_window is not None:
                self._color_palette_window.destroy()
                self._color_palette_window = None

        def close_palette_window() -> None:
            palette = getattr(self, '_color_palette_window', None)
            if palette is not None and palette.winfo_exists():
                palette.destroy()
            self._color_palette_window = None

        def show_palette(_event=None):
            if hasattr(self, '_color_palette_window') and self._color_palette_window is not None:
                return

            self._color_palette_window = ctk.CTkToplevel(self._group_editor_window)
            self._color_palette_window.title("Wybierz kolor")
            self._color_palette_window.geometry("560x330")
            self._color_palette_window.resizable(False, False)
            self._color_palette_window.transient(self._group_editor_window)
            self._color_palette_window.grab_set()
            self._color_palette_window.configure(fg_color="#1f2937")
            self._color_palette_window.bind("<Escape>", lambda _event: close_palette_window())
            self._color_palette_window.protocol("WM_DELETE_WINDOW", close_palette_window)

            host = ctk.CTkFrame(self._color_palette_window, corner_radius=12, fg_color="#111827")
            host.pack(fill="both", expand=True, padx=12, pady=12)

            title_label = ctk.CTkLabel(
                host,
                text="Wybierz kolor grupy",
                font=ctk.CTkFont(size=16, weight="bold"),
                text_color="#e5e7eb",
            )
            title_label.pack(anchor="w", padx=12, pady=(10, 8))

            swatches_frame = ctk.CTkFrame(host, fg_color="transparent")
            swatches_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))

            for row_index in range(6):
                row_frame = ctk.CTkFrame(swatches_frame, fg_color="transparent")
                row_frame.pack(side="top", pady=3)
                row_colors = color_palette[row_index * 12:(row_index + 1) * 12]
                for hex_color in row_colors:
                    button = ctk.CTkButton(
                        row_frame,
                        width=34,
                        height=34,
                        corner_radius=10,
                        border_width=2,
                        border_color="#0b1220",
                        fg_color=hex_color,
                        hover_color=hex_color,
                        text="",
                        command=lambda c=hex_color: set_color(c),
                    )
                    button.pack(side="left", padx=4)

            footer = ctk.CTkFrame(host, fg_color="transparent")
            footer.pack(fill="x", padx=12, pady=(0, 10))

            ctk.CTkLabel(
                footer,
                text=f"Aktualny: {self._group_editor_color_hex}",
                text_color="#cbd5e1",
                font=ctk.CTkFont(size=12, weight="bold"),
            ).pack(side="left")

            ctk.CTkButton(
                footer,
                text="Zamknij",
                width=90,
                command=close_palette_window,
            ).pack(side="right")

        self._group_editor_color_preview = ctk.CTkFrame(color_row, width=34, height=34, corner_radius=8, fg_color=self._group_editor_color_hex)
        self._group_editor_color_preview.pack(side="left", padx=(0, 8))
        self._group_editor_color_preview.bind("<Button-1>", show_palette)
        ctk.CTkLabel(color_row, text="Kliknij próbkę, aby wybrać kolor", text_color="#94a3b8").pack(side="left")
        def _apply_color_preview():
            if self._group_editor_color_preview is not None and self._group_editor_color_preview.winfo_exists():
                self._group_editor_color_preview.configure(fg_color=self._group_editor_color_hex)
        self._apply_group_editor_color_preview = _apply_color_preview
        self._apply_group_editor_color_preview()
        # Minimalny rozmiar okna modalnego, by przyciski były widoczne
        self._group_editor_window.update_idletasks()
        min_height = 720
        min_width = 760
        w = self._group_editor_window.winfo_width()
        h = self._group_editor_window.winfo_height()
        if h < min_height or w < min_width:
            self._group_editor_window.geometry(f"{max(w, min_width)}x{max(h, min_height)}")
        self._group_editor_window.minsize(min_width, min_height)
        self._group_editor_window.bind("<Escape>", lambda e: self._close_group_editor_window())
        # Grid: ostatni wiersz (przyciski) zawsze na dole
        self._group_editor_window.grid_rowconfigure(11, weight=0)
        self._group_editor_window.grid_rowconfigure(9, weight=1)

        # Pole komentarza pod kolorem
        ctk.CTkLabel(container, text="Komentarz do grupy:").grid(row=4, column=0, columnspan=2, padx=14, pady=(0, 4), sticky="w")
        self._group_editor_comment_entry = ctk.CTkEntry(container, placeholder_text="Opcjonalny komentarz")
        self._group_editor_comment_entry.grid(row=5, column=0, columnspan=2, padx=14, pady=(0, 8), sticky="ew")

        # Procesy do wyboru (checkboxy) – tylko w oknie Dodaj grupę, nad tabelą wartości
        process_frame = ctk.CTkFrame(container, fg_color="transparent")
        process_frame.grid(row=6, column=0, columnspan=2, padx=14, pady=(0, 4), sticky="w")
        self._group_editor_process_vars = [ctk.BooleanVar(value=True) for _ in range(3)]
        self._group_editor_process_names = ["Coating", "Roll Press", "Slitting"]
        for i, name in enumerate(self._group_editor_process_names):
            ctk.CTkCheckBox(process_frame, text=name, variable=self._group_editor_process_vars[i]).pack(side="left", padx=(0, 16))

        ctk.CTkLabel(container, text="Wartości grupy (6-10 znaków, A-Z/0-9)").grid(row=7, column=0, columnspan=2, padx=14, pady=(0, 4), sticky="w")

        values_controls = ctk.CTkFrame(container, fg_color="transparent")
        values_controls.grid(row=8, column=0, columnspan=2, padx=14, pady=(0, 8), sticky="ew")
        values_controls.grid_columnconfigure(0, weight=1)
        self._group_editor_values_entry = ctk.CTkEntry(values_controls, placeholder_text="Wpisz wartość i kliknij Dodaj lub wklej wiele")
        self._group_editor_values_entry.grid(row=0, column=0, padx=(0, 8), pady=0, sticky="ew")
        self._group_editor_values_entry.bind("<Return>", lambda _event: self._add_group_editor_value())
        self._group_editor_values_entry.bind("<<Paste>>", self._on_group_editor_paste)
        # Blokada długości wpisu (6-10 znaków)
        def on_validate(P):
            return len(P) <= 10
        vcmd = self._group_editor_values_entry.register(on_validate)
        self._group_editor_values_entry.configure(validate="key", validatecommand=(vcmd, '%P'))
        ctk.CTkButton(values_controls, text="Dodaj", width=80, command=self._add_group_editor_value).grid(row=0, column=1, padx=(0, 8), pady=0)
        ctk.CTkButton(values_controls, text="Usuń zazn.", width=100, command=self._remove_group_editor_value).grid(row=0, column=2, pady=0)

        # Tabela wartości grupy – zawsze widoczna
        values_host = ctk.CTkFrame(container, corner_radius=10, fg_color="#1f2630")
        values_host.grid(row=9, column=0, columnspan=2, padx=14, pady=(0, 10), sticky="nsew")
        values_host.grid_columnconfigure(0, weight=1)
        values_host.grid_rowconfigure(0, weight=1)

        self._group_editor_values_table = ttk.Treeview(values_host, columns=("value",), show="headings", selectmode="extended", style="Scanner.Treeview")
        self._group_editor_values_table.heading("value", text="Wartość")
        self._group_editor_values_table.column("value", width=600, anchor="w")
        values_scroll = ttk.Scrollbar(values_host, orient="vertical", command=self._group_editor_values_table.yview, style="Scanner.Vertical.TScrollbar")
        self._group_editor_values_table.configure(yscroll=values_scroll.set)
        self._group_editor_values_table.grid(row=0, column=0, sticky="nsew")
        values_scroll.grid(row=0, column=1, sticky="ns")
        self._group_editor_values_table.bind("<Double-1>", self._on_group_editor_value_double_click)

        # Inline error label (hidden when empty) shown above buttons
        self._group_editor_error_label = ctk.CTkLabel(container, text="", text_color="#f87171")
        self._group_editor_error_label.grid(row=10, column=0, columnspan=2, padx=14, pady=(0, 6), sticky="w")

        # Przycisk Zapisz/Dodaj grupę i Anuluj zawsze na dole okna
        actions = ctk.CTkFrame(container, fg_color="transparent")
        actions.grid(row=11, column=0, columnspan=2, padx=14, pady=(0, 14), sticky="ew")
        btn_label = "Zapisz" if group_id is not None else "Dodaj grupę"
        btn_font = ctk.CTkFont(size=16, weight="bold")
        btn_width = 180
        btn_height = 36
        ctk.CTkButton(actions, text=btn_label, width=btn_width, height=btn_height, font=btn_font, command=lambda gid=group_id: self._save_group_editor(gid)).grid(row=0, column=0, padx=(0, 16), pady=0, sticky="w")
        ctk.CTkButton(actions, text="Anuluj", width=btn_width, height=btn_height, font=btn_font, command=self._close_group_editor_window).grid(row=0, column=1, padx=0, pady=0, sticky="e")
        actions.grid_columnconfigure(0, weight=1)
        actions.grid_columnconfigure(1, weight=1)
        # Domyślne daty: od dziś do 30 dni w przód
        import datetime
        today = datetime.date.today()
        in_30_days = today + datetime.timedelta(days=30)
        self._group_editor_expiry_from.set_date(today)
        self._group_editor_expiry_to.set_date(in_30_days)

        if mode_edit and group_id is not None:
            group_row = self.repository.get_group(group_id)
            if group_row is None:
                self._show_error_toast("⚠ Nie znaleziono grupy do edycji.")
                self._close_group_editor_window()
                return

            group_name = str(group_row["name"]) if group_row["name"] is not None else ""
            expires_at = str(group_row["expires_at"]) if group_row["expires_at"] is not None else ""
            color_hex = str(group_row["color_hex"]).upper() if group_row["color_hex"] is not None else "#F59E0B"
            group_comment = str(group_row["comment"]) if "comment" in group_row.keys() and group_row["comment"] is not None else ""

            self._group_editor_name_entry.delete(0, "end")
            self._group_editor_name_entry.insert(0, group_name)

            if expires_at:
                try:
                    self._group_editor_expiry_to.set_date(expires_at)
                except Exception:
                    pass

            self._group_editor_color_hex = color_hex if color_hex.startswith("#") else f"#{color_hex.lstrip('#')}"
            self._apply_group_editor_color_preview()

            if hasattr(self, "_group_editor_comment_entry") and self._group_editor_comment_entry is not None:
                self._group_editor_comment_entry.delete(0, "end")
                self._group_editor_comment_entry.insert(0, group_comment)

            existing_values = self.repository.get_group_values(group_id)
            for value in existing_values:
                self._group_editor_values_table.insert("", "end", values=(value,))
        # Dodajemy pusty wiersz, który rozciąga się razem z tabelą
        # Przycisk zawsze w ostatnim wierszu
        # Przycisk Zapisz/Anuluj zawsze widoczny
        # Obsługa usuwania wartości z tabeli klawiszem Delete
        def on_delete_key(event):
            selected = self._group_editor_values_table.selection()
            for item in selected:
                self._group_editor_values_table.delete(item)
        self._group_editor_values_table.bind("<Delete>", on_delete_key)

        # Undo/Redo dla tabeli wartości (Ctrl+Z / Ctrl+Y)
        self._group_editor_undo_stack = []
        self._group_editor_redo_stack = []
        def snapshot():
            values = [self._group_editor_values_table.item(i)['values'][0] for i in self._group_editor_values_table.get_children()]
            self._group_editor_undo_stack.append(values)
            if len(self._group_editor_undo_stack) > 100:
                self._group_editor_undo_stack.pop(0)
            self._group_editor_redo_stack.clear()
        def restore_from_stack(stack):
            if not stack:
                return
            values = stack.pop()
            self._group_editor_values_table.delete(*self._group_editor_values_table.get_children())
            for v in values:
                self._group_editor_values_table.insert("", "end", values=(v,))
        def on_ctrl_z(event):
            if self._group_editor_undo_stack:
                self._group_editor_redo_stack.append([self._group_editor_values_table.item(i)['values'][0] for i in self._group_editor_values_table.get_children()])
                restore_from_stack(self._group_editor_undo_stack)
        def on_ctrl_y(event):
            if self._group_editor_redo_stack:
                self._group_editor_undo_stack.append([self._group_editor_values_table.item(i)['values'][0] for i in self._group_editor_values_table.get_children()])
                restore_from_stack(self._group_editor_redo_stack)
        self._group_editor_values_table.bind("<Control-z>", on_ctrl_z)
        self._group_editor_values_table.bind("<Control-y>", on_ctrl_y)
        # Snapshot po każdej zmianie
        orig_insert = self._group_editor_values_table.insert
        def insert_and_snapshot(*args, **kwargs):
            res = orig_insert(*args, **kwargs)
            snapshot()
            return res
        self._group_editor_values_table.insert = insert_and_snapshot
        orig_delete = self._group_editor_values_table.delete
        def delete_and_snapshot(*args, **kwargs):
            res = orig_delete(*args, **kwargs)
            snapshot()
            return res
        self._group_editor_values_table.delete = delete_and_snapshot
    def _on_group_editor_value_double_click(self, event):
        if self._group_editor_values_table is None:
            return
        region = self._group_editor_values_table.identify("region", event.x, event.y)
        if region != "cell":
            return
        row_id = self._group_editor_values_table.identify_row(event.y)
        column = self._group_editor_values_table.identify_column(event.x)
        if not row_id or column != "#1":
            return
        x, y, width, height = self._group_editor_values_table.bbox(row_id, column)
        old_value = self._group_editor_values_table.item(row_id, "values")[0]
        # Utwórz pole edycji w miejscu kliknięcia
        entry = ctk.CTkEntry(self._group_editor_values_table, width=width)
        entry.insert(0, old_value)
        entry.place(x=x, y=y, width=width, height=height)
        entry.focus()

        def save_edit(event=None):
            new_value = entry.get().strip().upper()
            if not (6 <= len(new_value) <= 10 and new_value.isalnum()):
                self._show_error_toast("⚠ Wartość grupy musi mieć 6-10 znaków A-Z/0-9.")
                entry.focus()
                return
            # Sprawdź duplikaty
            existing_values = {str(self._group_editor_values_table.item(item_id).get("values", ("",))[0]) for item_id in self._group_editor_values_table.get_children() if item_id != row_id}
            if new_value in existing_values:
                self._show_error_toast("⚠ Taka wartość już istnieje w tej grupie.")
                entry.focus()
                return
            self._group_editor_values_table.item(row_id, values=(new_value,))
            entry.destroy()

        def cancel_edit(event=None):
            entry.destroy()

        entry.bind("<Return>", save_edit)
        entry.bind("<FocusOut>", save_edit)
        entry.bind("<Escape>", cancel_edit)

    def _on_group_editor_paste(self, event=None):
        if self._group_editor_values_entry is None or self._group_editor_values_table is None:
            return
        try:
            pasted = self.clipboard_get()
        except Exception:
            return
        # Rozdziel po liniach, tabulatorach, przecinkach i spacjach
        import re
        values = re.split(r'[\n\r\t,; ]+', pasted)
        values = [v.strip().upper() for v in values if v.strip()]
        existing_values = {str(self._group_editor_values_table.item(item_id).get("values", ("",))[0]) for item_id in self._group_editor_values_table.get_children()}
        added = 0
        for value in values:
            if 6 <= len(value) <= 10 and value.isalnum() and value not in existing_values:
                self._group_editor_values_table.insert("", "end", values=(value,))
                existing_values.add(value)
                added += 1
        self._group_editor_values_entry.delete(0, "end")
        if added == 0:
            self._show_error_toast("⚠ Żadna z wklejonych wartości nie została dodana (duplikaty lub niepoprawny format).")
        return

    def _close_group_editor_window(self) -> None:
        palette = getattr(self, '_color_palette_window', None)
        if palette is not None and palette.winfo_exists():
            palette.destroy()
        self._color_palette_window = None
        if self._group_editor_window is not None and self._group_editor_window.winfo_exists():
            self._group_editor_window.destroy()
        self._group_editor_window = None
        self._group_editor_values_table = None
        self._group_editor_values_entry = None
        self._group_editor_name_entry = None
        self._group_editor_expiry_entry = None
        self._group_editor_color_preview = None
        self._group_editor_color_hex = "#F59E0B"

    def _apply_group_editor_color_preview(self) -> None:
        if self._group_editor_color_preview is not None and self._group_editor_color_preview.winfo_exists():
            self._group_editor_color_preview.configure(fg_color=self._group_editor_color_hex)

    def _add_group_editor_value(self) -> None:
        if self._group_editor_values_entry is None or self._group_editor_values_table is None:
            return
        raw_value = self._group_editor_values_entry.get().strip().upper()
        if not raw_value:
            return
        if len(raw_value) < 6 or len(raw_value) > 10 or not raw_value.isalnum():
            self._show_error_toast("⚠ Wartość grupy musi mieć 6-10 znaków A-Z/0-9.")
            return

        existing_values = {str(self._group_editor_values_table.item(item_id).get("values", ("",))[0]) for item_id in self._group_editor_values_table.get_children()}
        if raw_value in existing_values:
            self._group_editor_values_entry.delete(0, "end")
            return

        self._group_editor_values_table.insert("", "end", values=(raw_value,))
        self._group_editor_values_entry.delete(0, "end")

    def _remove_group_editor_value(self) -> None:
        if self._group_editor_values_table is None:
            return
        for item_id in self._group_editor_values_table.selection():
            self._group_editor_values_table.delete(item_id)

    def _save_group_editor(self, group_id: int | None) -> None:
        # basic widget presence check (expiry uses DateEntry widgets)
        if (
            self._group_editor_name_entry is None
            or getattr(self, '_group_editor_expiry_to', None) is None
            or self._group_editor_values_table is None
        ):
            self._show_error_toast("⚠ Brak wymaganych pól edytora grup.")
            return

        name = self._group_editor_name_entry.get().strip()
        # Get expiry date from DateEntry (to)
        try:
            expires_to = self._group_editor_expiry_to.get_date().isoformat()
        except Exception:
            expires_to = ""
        values = [self._group_editor_values_table.item(item_id).get('values', ('',))[0] for item_id in self._group_editor_values_table.get_children()]
        comment = self._group_editor_comment_entry.get().strip() if hasattr(self, '_group_editor_comment_entry') else ""
        try:
            if group_id is None:
                self.repository.create_group(name=name, expires_at=expires_to, color_hex=self._group_editor_color_hex, values=values, comment=comment)
            else:
                self.repository.update_group(group_id=group_id, name=name, expires_at=expires_to, color_hex=self._group_editor_color_hex, values=values, comment=comment)
        except ValueError as error:
            # Show inline error inside the group editor and do not close the window
            try:
                if getattr(self, '_group_editor_error_label', None) is not None and self._group_editor_error_label.winfo_exists():
                    self._group_editor_error_label.configure(text=f"⚠ Błąd: {error}")
                else:
                    self._show_error_toast(f"Błąd zapisu grupy: {error}")
            except Exception:
                try:
                    self._show_error_toast(f"Błąd zapisu grupy: {error}")
                except Exception:
                    pass
            return

        # success: clear any inline error and close
        try:
            if getattr(self, '_group_editor_error_label', None) is not None and self._group_editor_error_label.winfo_exists():
                self._group_editor_error_label.configure(text="")
        except Exception:
            pass

        self._close_group_editor_window()
        self._refresh_groups_table()
        self._refresh_current_table()
        # Automatyczne przełączenie na widok grup
        if not (self._groups_window and self._groups_window.winfo_exists()):
            self._open_groups_window()
        else:
            self._groups_window.lift()

    def _open_search_window(self) -> None:
        if self._search_window is not None and self._search_window.winfo_exists():
            self._search_window.focus()
            self._configure_popup_window(self._search_window, keep_topmost=True)
            return

        self._is_search_button_active = True
        self._set_toolbar_button_active(self._search_button, True)

        self._search_window = ctk.CTkToplevel(self)
        self._search_window.grab_set()
        self._search_window.title("Szukaj")
        self._search_window.geometry("760x430")
        self._search_window.resizable(False, False)
        self._search_window.configure(fg_color="#222b37")
        self._configure_popup_window(self._search_window, keep_topmost=True)
        self._search_window.bind("<Escape>", lambda _event: self._close_search_window())

        container = ctk.CTkFrame(self._search_window, corner_radius=12)
        container.pack(fill="both", expand=True, padx=14, pady=14)
        container.grid_columnconfigure(0, weight=1)
        container.grid_rowconfigure(3, weight=1)

        self._search_input = ctk.CTkEntry(container, placeholder_text="Wpisz wartość do wyszukania")
        self._search_input.grid(row=0, column=0, padx=14, pady=(14, 10), sticky="ew")
        self._search_input.bind("<Return>", lambda _event: self._find_next_in_table())

        find_button = ctk.CTkButton(container, text="Szukaj", command=self._find_next_in_table)
        find_button.grid(row=0, column=1, padx=(8, 14), pady=(14, 10), sticky="e")

        self._search_status_label = ctk.CTkLabel(container, text="", text_color="#cbd5e1")
        self._search_status_label.grid(row=1, column=0, columnspan=2, padx=14, pady=(0, 8), sticky="w")

        hint_label = ctk.CTkLabel(
            container,
            text="Szukamy jednocześnie po LOT ID i Large Lot. Minimalnie 6 znaków.",
            text_color="#94a3b8",
            font=ctk.CTkFont(size=12),
        )
        hint_label.grid(row=2, column=0, columnspan=2, padx=14, pady=(0, 8), sticky="w")

        results_host = ctk.CTkFrame(container, fg_color="#1f2630", corner_radius=10)
        results_host.grid(row=3, column=0, columnspan=2, padx=14, pady=(0, 10), sticky="nsew")
        results_host.grid_columnconfigure(0, weight=1)
        results_host.grid_rowconfigure(0, weight=1)

        self._search_results_table = ttk.Treeview(
            results_host,
            columns=("match_field", "value", "polarity", "process", "scanned_at"),
            show="headings",
            selectmode="browse",
            height=9,
            style="Search.Treeview"
        )
        # Wymuszamy najmniejszą czcionkę dla tabeli wyszukiwania
        style = ttk.Style()
        style.configure("Search.Treeview", font=("Segoe UI", 11), rowheight=28)
        style.configure("Search.Treeview.Heading", font=("Segoe UI", 11, "bold"))
        self._search_results_table.heading("match_field", text="Gdzie")
        self._search_results_table.heading("value", text="Wartość")
        self._search_results_table.heading("polarity", text="Polaryzacja")
        self._search_results_table.heading("process", text="Proces")
        self._search_results_table.heading("scanned_at", text="Data i godzina")

        self._search_results_table.column("match_field", width=130, anchor="center", stretch=False)
        self._search_results_table.column("value", width=220, anchor="w", stretch=False)
        self._search_results_table.column("polarity", width=100, anchor="center", stretch=False)
        self._search_results_table.column("process", width=120, anchor="center", stretch=False)
        self._search_results_table.column("scanned_at", width=170, anchor="center", stretch=False)

        results_scroll = ttk.Scrollbar(results_host, orient="vertical", command=self._search_results_table.yview)
        self._search_results_table.configure(yscroll=results_scroll.set)
        self._search_results_table.grid(row=0, column=0, sticky="nsew")
        results_scroll.grid(row=0, column=1, sticky="ns")

        self._search_results_table.bind("<<TreeviewSelect>>", self._on_search_result_selected)
        self._search_results_table.bind("<Double-1>", self._on_search_result_selected)

        close_button = ctk.CTkButton(container, text="Zamknij", command=self._close_search_window)
        close_button.grid(row=4, column=1, padx=14, pady=(0, 14), sticky="e")

        self._search_window.protocol("WM_DELETE_WINDOW", self._close_search_window)
        self._search_input.focus_set()
        self._search_results_map = {}

    def _close_search_window(self) -> None:
        if self._search_window is not None and self._search_window.winfo_exists():
            self._search_window.destroy()
        self._search_window = None
        self._search_input = None
        self._search_status_label = None
        self._search_results_table = None
        self._search_results_map = {}
        self._search_last_query = ""
        self._is_search_button_active = False
        self._set_toolbar_button_active(self._search_button, False)

    def _find_next_in_table(self) -> None:
        if self._search_input is None or self._search_results_table is None:
            return

        query = self._search_input.get().strip().upper()
        if not query:
            if self._search_status_label is not None and self._search_status_label.winfo_exists():
                self._search_status_label.configure(text="Wpisz wartość do wyszukania.", text_color="#f59e0b")
            return
        if len(query) < 6:
            if self._search_status_label is not None and self._search_status_label.winfo_exists():
                self._search_status_label.configure(text="Minimalna długość wyszukiwania to 6 znaków.", text_color="#f59e0b")
            return

        self._search_last_query = query
        rows = self.repository.search_scans(query, limit=300)
        for item_id in self._search_results_table.get_children():
            self._search_results_table.delete(item_id)
        self._search_results_map = {}

        if not rows:
            if self._search_status_label is not None and self._search_status_label.winfo_exists():
                self._search_status_label.configure(text="Brak wyników.", text_color="#f87171")
            return

        for row in rows:
            match_field = str(row["match_field"])
            value = str(row["scan_code"]) if "LOT ID" in match_field else str(row["large_lot"])
            result_iid = str(row["id"])
            self._search_results_table.insert(
                "",
                "end",
                iid=result_iid,
                values=(match_field, value, row["polarity"], row["process"], row["scanned_at"]),
            )
            self._search_results_map[result_iid] = {
                "id": int(row["id"]),
                "polarity": str(row["polarity"]),
                "process": str(row["process"]),
            }

        if self._search_status_label is not None and self._search_status_label.winfo_exists():
            self._search_status_label.configure(
                text=f"Znaleziono: {len(rows)}",
                text_color="#86efac",
            )

    def _on_search_result_selected(self, _event=None) -> None:
        if self._search_results_table is None:
            return
        selected = self._search_results_table.selection()
        if not selected:
            return

        selected_iid = str(selected[0])
        payload = self._search_results_map.get(selected_iid)
        if payload is None:
            return

        self._navigate_to_search_result(payload)

    def _navigate_to_search_result(self, payload: dict) -> None:
        target_polarity = payload["polarity"]
        target_process = payload["process"]
        target_row_id = str(payload["id"])

        transition_delay = self._navigate_to_scan_tabs(target_polarity, target_process)

        def focus_row() -> None:
            # Table is already refreshed by _animate_view_switch's completion callback
            if not self.table.exists(target_row_id):
                self._show_error_toast("⚠ Wynik nie jest już widoczny w aktualnym zakresie tabeli.")
                return
            self.table.selection_set(target_row_id)
            self.table.focus(target_row_id)
            self.table.see(target_row_id)
            self._flash_row_highlight(target_row_id)

        self.after(transition_delay + 40, focus_row)

    def _flash_row_highlight(self, row_id: str) -> None:
        if not self.table.exists(row_id):
            return

        existing_tags = tuple(self.table.item(row_id).get("tags", ()))
        tags = list(existing_tags)
        if "search_flash" not in tags:
            tags.append("search_flash")
        self.table.tag_configure("search_flash", background="#fbbf24", foreground="#222b37")
        self.table.item(row_id, tags=tuple(tags))

        def restore_tags() -> None:
            if not self.table.exists(row_id):
                return
            self.table.item(row_id, tags=existing_tags)

        self.after(420, restore_tags)

    def _navigate_to_scan_tabs(self, polarity: str, process: str) -> int:
        # Wymuś przełączenie polaryzacji i procesu.
        # Returns an estimated transition delay (ms) when a view-switch animation is started,
        # so callers can schedule follow-up actions after the animation completes.
        needs_polarity_change = polarity in self.POLARITIES and polarity != self.current_polarity
        needs_process_change = process in self.PROCESSES and process != self.current_process
        
        # If both need to change, do it in ONE animation to avoid double-refresh bug
        if needs_polarity_change and needs_process_change:
            # Save old values for direction calculation
            old_process = self.current_process
            # Change both immediately without individual animations
            self.current_polarity = polarity
            self.current_process = process
            # Update UI elements
            self._refresh_polarity_buttons(animate_process=False)
            try:
                if self.process_tabs.get() != process:
                    self.process_tabs.set(process)
            except Exception:
                pass
            # Single animation for both changes - calculate direction based on old process
            direction = 1 if self.PROCESSES.index(process) > self.PROCESSES.index(old_process) else -1
            print(f"[DEBUG] navigate_to_scan_tabs ANIMATE both polarity={polarity} process={process} direction={direction}")
            self._animate_view_switch(direction, on_complete=self._refresh_current_table)
            return 260
        elif needs_polarity_change:
            self.current_polarity = polarity
            self._refresh_polarity_buttons(animate_process=False)
            direction = 1 if self.POLARITIES.index(polarity) > self.POLARITIES.index(self.current_polarity) else -1
            print(f"[DEBUG] navigate_to_scan_tabs ANIMATE polarity={polarity} direction={direction}")
            self._animate_view_switch(direction, on_complete=self._refresh_current_table)
            return 260
        elif needs_process_change:
            self.current_process = process
            try:
                if self.process_tabs.get() != process:
                    self.process_tabs.set(process)
            except Exception:
                pass
            direction = 1 if self.PROCESSES.index(process) > self.PROCESSES.index(self.current_process) else -1
            print(f"[DEBUG] navigate_to_scan_tabs ANIMATE process={process} direction={direction}")
            self._animate_view_switch(direction, on_complete=self._refresh_current_table)
            return 260
        
        return 0

    def _enable_fullscreen(self) -> None:
        try:
            self.state("zoomed")
        except Exception:
            try:
                self.attributes("-fullscreen", True)
            except Exception:
                pass

    def _sanitize_scan_entry(self) -> None:
        if self._scan_sanitize_lock:
            return

        current_value = self.scan_entry.get()
        sanitized_value = "".join(character for character in current_value if character.isalnum()).upper()[:10]

        if sanitized_value == current_value:
            return

        self._scan_sanitize_lock = True
        cursor_position = min(self.scan_entry.index("insert"), len(sanitized_value))
        self.scan_entry.delete(0, "end")
        self.scan_entry.insert(0, sanitized_value)
        self.scan_entry.icursor(cursor_position)
        self._scan_sanitize_lock = False

    def _show_stacked_toast(
        self,
        message: str,
        fg_color: str,
        text_color: str,
        duration_ms: int,
        kind: str,
        *,
        corner_radius: int = 0,
        font_size: int | None = None,
    ) -> None:
        self.update_idletasks()
        normalized_message = str(message).strip()
        if not normalized_message:
            return

        existing_toast = None
        for toast in self._toasts:
            if toast.get("kind") != kind:
                continue
            if str(toast.get("message", "")).strip() == normalized_message:
                existing_toast = toast
                break

        if existing_toast is not None:
            existing_toast["count"] = int(existing_toast.get("count", 1)) + 1
            existing_toast["message"] = normalized_message
            frame = existing_toast["frame"]
            frame.configure(
                text=f"({existing_toast['count']}x) {normalized_message}",
                fg_color=fg_color,
                bg_color=self.APP_BG_COLOR,
                corner_radius=corner_radius,
                text_color=text_color,
                font=ctk.CTkFont(size=font_size or (self._toast_font_size + 2), weight="bold"),
                padx=18,
                pady=12,
                justify="left",
                anchor="w",
            )
            max_width = max(320, min(int(self.winfo_width() * 0.5), 640))
            wrap_width = max(260, max_width - 24)
            max_height = max(120, int(self.winfo_height() * 0.5))
            frame.configure(wraplength=wrap_width)
            frame.update_idletasks()
            while True:
                frame.update_idletasks()
                measured_width = min(frame.winfo_reqwidth(), max_width)
                measured_height = frame.winfo_reqheight()
                if measured_height <= max_height or wrap_width <= 180:
                    break
                wrap_width -= 40
                frame.configure(wraplength=wrap_width)
            existing_toast["width"] = measured_width
            existing_toast["height"] = min(measured_height, max_height)
            if existing_toast.get("dismiss_job") is not None:
                self.after_cancel(existing_toast["dismiss_job"])
                existing_toast["dismiss_job"] = None
            self._layout_toasts(animate=True)
            existing_toast["dismiss_job"] = self.after(duration_ms, lambda current_toast=existing_toast: self._dismiss_toast(current_toast))
            return

        toast_widget = ctk.CTkLabel(
            self,
            text=normalized_message,
            fg_color=fg_color,
            bg_color=self.APP_BG_COLOR,
            corner_radius=corner_radius,
            text_color=text_color,
            font=ctk.CTkFont(size=font_size or (self._toast_font_size + 2), weight="bold"),
            padx=18,
            pady=12,
            justify="left",
            anchor="w",
        )

        max_width = max(320, min(int(self.winfo_width() * 0.5), 640))
        wrap_width = max(260, max_width - 24)
        max_height = max(120, int(self.winfo_height() * 0.5))
        toast_widget.configure(wraplength=wrap_width)
        toast_widget.update_idletasks()

        while True:
            toast_widget.update_idletasks()
            measured_width = min(toast_widget.winfo_reqwidth(), max_width)
            measured_height = toast_widget.winfo_reqheight()
            if measured_height <= max_height or wrap_width <= 180:
                break
            wrap_width -= 40
            toast_widget.configure(wraplength=wrap_width)

        toast_x_start = self.winfo_width() + 8
        toast = {
            "frame": toast_widget,
            "width": measured_width,
            "height": min(measured_height, max_height),
            "x": toast_x_start,
            "y": self._toast_margin,
            "target_x": toast_x_start,
            "target_y": self._toast_margin,
            "dismiss_job": None,
            "anim_job": None,
            "anim_token": 0,
            "kind": kind,
            "message": normalized_message,
            "count": 1,
        }

        toast_widget.place(x=toast_x_start, y=self._toast_margin)
        self._toasts.insert(0, toast)
        self._layout_toasts(animate=True)
        toast["dismiss_job"] = self.after(duration_ms, lambda current_toast=toast: self._dismiss_toast(current_toast))

    def _show_error_toast(self, message: str) -> None:
        self._show_stacked_toast(
            message,
            fg_color="#dc2626",
            text_color="#ffffff",
            duration_ms=5000,
            kind="error",
            corner_radius=0,
        )

    def _show_warning_toast(self, message: str) -> None:
        self._show_stacked_toast(
            message,
            fg_color="#fde047",
            text_color="#ffffff",
            duration_ms=5000,
            kind="warning",
            corner_radius=0,
        )

    def _show_group_notice(self, group_name: str, color_hex: str | None, comment: str | None) -> None:
        """Show a brief colored notice/toast indicating that a scanned value belongs to a group."""
        try:
            self.update_idletasks()
            text = f"Lot ID należy do grupy \"{group_name}\"\n\nKomentarz:\n{comment or ''}"
            bg = color_hex if color_hex else "#F59E0B"
            self._show_stacked_toast(
                text,
                fg_color=bg,
                text_color=self._text_color_for_background(bg) if bg else "#ffffff",
                duration_ms=4500,
                kind="group",
                corner_radius=6,
                font_size=self._toast_font_size,
            )
        except Exception:
            try:
                self._show_error_toast(f"Lot ID należy do grupy \"{group_name}\"")
            except Exception:
                pass

    def _on_table_motion(self, event) -> None:
        try:
            row_id = self.table.identify_row(event.y)
            if not row_id:
                self._cancel_group_tooltip(reset_target=True)
                return

            column = None
            try:
                column = self.table.identify_column(event.x)
            except Exception:
                column = None

            current_target = (row_id, column)
            if current_target != self._group_tooltip_target:
                self._cancel_group_tooltip(reset_target=False)
                self._group_tooltip_target = current_target
                try:
                    self._show_table_tooltip(row_id, column, event.x_root, event.y_root)
                except Exception:
                    self._group_tooltip_job = None
            else:
                try:
                    if getattr(self, '_group_tooltip_win', None) is not None and self._group_tooltip_win.winfo_exists():
                        self._group_tooltip_win.geometry(f"+{int(event.x_root) + 14}+{int(event.y_root) + 18}")
                except Exception:
                    pass
        except Exception:
            pass

    def _show_table_tooltip(self, row_id: str, column: str | None, x_root: int, y_root: int) -> None:
        try:
            if column == "#0":
                if self._show_slitting_prereq_tooltip(row_id, x_root, y_root):
                    return
            self._show_group_tooltip(row_id, x_root, y_root)
        except Exception:
            pass

    def _show_slitting_prereq_tooltip(self, row_id: str, x_root: int, y_root: int) -> bool:
        try:
            if self.current_process not in {"Slitting", "Roll Press"}:
                return False
            missing = None
            try:
                missing = self._slitting_prereq_map.get(str(row_id))
            except Exception:
                missing = None
            if not missing:
                return False

            missing_coating, missing_roll_press = bool(missing[0]), bool(missing[1])
            if not missing_coating and not missing_roll_press:
                return False

            lines = []
            if self.current_process == "Slitting" and missing_roll_press:
                lines.append("Dany Large Lot nie został zeskanowany po procesie Roll Press. Zweryfikuj braki!")
            if missing_coating:
                lines.append("Dany Large Lot nie został zeskanowany po procesie Coating. Zweryfikuj braki!")
            message = "\n".join(lines)

            self._hide_group_tooltip()
            tooltip_x = int(x_root) + 14
            tooltip_y = int(y_root) + 18
            win = ctk.CTkToplevel(self)
            win.overrideredirect(True)
            win.attributes("-topmost", True)

            panel = ctk.CTkFrame(
                win,
                fg_color="#0f172a",
                corner_radius=0,
                border_width=1,
                border_color="#475569",
            )
            panel.pack(fill="both", expand=True)

            accent = ctk.CTkFrame(
                panel,
                fg_color="#ef4444",
                corner_radius=0,
                height=4,
            )
            accent.pack(fill="x", padx=0, pady=0)

            lbl_title = ctk.CTkLabel(
                panel,
                text="Braki procesu",
                font=ctk.CTkFont(size=12, weight='bold'),
                text_color="#f8fafc",
                anchor="w",
            )
            lbl_title.pack(fill='x', padx=10, pady=(8, 4))

            lbl_comment = ctk.CTkLabel(
                panel,
                text=message,
                font=ctk.CTkFont(size=11),
                text_color="#cbd5e1",
                wraplength=360,
                justify='left',
                anchor="w",
            )
            lbl_comment.pack(fill='both', padx=10, pady=(0, 10))

            win.update_idletasks()
            try:
                min_x = int(self.winfo_vrootx())
                min_y = int(self.winfo_vrooty())
                max_x = min_x + int(self.winfo_vrootwidth()) - win.winfo_reqwidth() - 8
                max_y = min_y + int(self.winfo_vrootheight()) - win.winfo_reqheight() - 8
                tooltip_x = max(min_x, min(tooltip_x, max_x))
                tooltip_y = max(min_y, min(tooltip_y, max_y))
            except Exception:
                pass
            win.geometry(f"+{tooltip_x}+{tooltip_y}")
            self._group_tooltip_win = win
            self._start_group_tooltip_follow()
            return True
        except Exception:
            return False

    def _on_table_leave(self, _event) -> None:
        self._cancel_group_tooltip(reset_target=True)

    def _cancel_group_tooltip(self, reset_target: bool = True) -> None:
        try:
            if getattr(self, '_group_tooltip_job', None) is not None:
                try:
                    self.after_cancel(self._group_tooltip_job)
                except Exception:
                    pass
                self._group_tooltip_job = None
            if getattr(self, '_group_tooltip_follow_job', None) is not None:
                try:
                    self.after_cancel(self._group_tooltip_follow_job)
                except Exception:
                    pass
                self._group_tooltip_follow_job = None
        finally:
            try:
                self._hide_group_tooltip()
            except Exception:
                pass
            if reset_target:
                self._group_tooltip_target = (None, None)

    def _show_group_tooltip(self, row_id: str, x_root: int, y_root: int) -> None:
        """Show a small Toplevel tooltip with group name and comment near cursor for hovered row."""
        try:
            self._group_tooltip_job = None

            if not row_id:
                return

            info = None
            try:
                info_map = self.repository.get_scan_group_infos([int(row_id)])
                info = info_map.get(int(row_id))
            except Exception:
                info = None

            # Fallback: try by row values (scan_code / large_lot)
            if not info:
                try:
                    item = self.table.item(row_id)
                    values = item.get('values', ())
                    if values and len(values) >= 3:
                        info = self.repository.get_group_info_by_value(str(values[1]))
                        if not info:
                            info = self.repository.get_group_info_by_value(str(values[2]))
                except Exception:
                    info = None

            if not info:
                return

            # create tooltip window
            try:
                self._hide_group_tooltip()
                tooltip_x = int(x_root) + 14
                tooltip_y = int(y_root) + 18
                win = ctk.CTkToplevel(self)
                win.overrideredirect(True)
                win.attributes("-topmost", True)
                group_color = info.get('color_hex') or '#F59E0B'

                panel = ctk.CTkFrame(
                    win,
                    fg_color="#0f172a",
                    corner_radius=0,
                    border_width=1,
                    border_color="#475569",
                )
                panel.pack(fill="both", expand=True)

                accent = ctk.CTkFrame(
                    panel,
                    fg_color=group_color,
                    corner_radius=0,
                    height=4,
                )
                accent.pack(fill="x", padx=0, pady=0)

                title = f"Grupa: {info.get('group_name') or ''}"
                lbl_title = ctk.CTkLabel(
                    panel,
                    text=title,
                    font=ctk.CTkFont(size=12, weight='bold'),
                    text_color="#f8fafc",
                    anchor="w",
                )
                lbl_title.pack(fill='x', padx=10, pady=(8, 4))

                comment = info.get('comment') or 'Brak komentarza'
                lbl_comment = ctk.CTkLabel(
                    panel,
                    text=comment,
                    font=ctk.CTkFont(size=11),
                    text_color="#cbd5e1",
                    wraplength=320,
                    justify='left',
                    anchor="w",
                )
                lbl_comment.pack(fill='both', padx=10, pady=(0, 10))

                win.update_idletasks()
                try:
                    min_x = int(self.winfo_vrootx())
                    min_y = int(self.winfo_vrooty())
                    max_x = min_x + int(self.winfo_vrootwidth()) - win.winfo_reqwidth() - 8
                    max_y = min_y + int(self.winfo_vrootheight()) - win.winfo_reqheight() - 8
                    tooltip_x = max(min_x, min(tooltip_x, max_x))
                    tooltip_y = max(min_y, min(tooltip_y, max_y))
                except Exception:
                    pass
                win.geometry(f"+{tooltip_x}+{tooltip_y}")
                self._group_tooltip_win = win
                self._start_group_tooltip_follow()
            except Exception:
                try:
                    self._show_error_toast(f"Grupa: {info.get('group_name')}")
                except Exception:
                    pass
        except Exception:
            pass

    def _is_widget_inside(self, widget, parent) -> bool:
        current = widget
        while current is not None:
            if current == parent:
                return True
            try:
                current = current.master
            except Exception:
                break
        return False

    def _start_group_tooltip_follow(self) -> None:
        try:
            if getattr(self, '_group_tooltip_follow_job', None) is not None:
                try:
                    self.after_cancel(self._group_tooltip_follow_job)
                except Exception:
                    pass
                self._group_tooltip_follow_job = None

            def step() -> None:
                self._group_tooltip_follow_job = None
                win = getattr(self, '_group_tooltip_win', None)
                if win is None or not win.winfo_exists():
                    return

                try:
                    pointer_x = int(self.winfo_pointerx())
                    pointer_y = int(self.winfo_pointery())
                    widget = self.winfo_containing(pointer_x, pointer_y)
                except Exception:
                    return

                try:
                    over_table = widget is not None and self._is_widget_inside(widget, self.table)
                    over_tooltip = widget is not None and self._is_widget_inside(widget, win)
                except Exception:
                    over_table = False
                    over_tooltip = False

                if not over_table and not over_tooltip:
                    self._cancel_group_tooltip(reset_target=True)
                    return

                tooltip_x = pointer_x + 14
                tooltip_y = pointer_y + 18
                try:
                    min_x = int(self.winfo_vrootx())
                    min_y = int(self.winfo_vrooty())
                    max_x = min_x + int(self.winfo_vrootwidth()) - win.winfo_reqwidth() - 8
                    max_y = min_y + int(self.winfo_vrootheight()) - win.winfo_reqheight() - 8
                    tooltip_x = max(min_x, min(tooltip_x, max_x))
                    tooltip_y = max(min_y, min(tooltip_y, max_y))
                except Exception:
                    pass

                try:
                    win.geometry(f"+{tooltip_x}+{tooltip_y}")
                except Exception:
                    return

                try:
                    self._group_tooltip_follow_job = self.after(16, step)
                except Exception:
                    self._group_tooltip_follow_job = None

            self._group_tooltip_follow_job = self.after(16, step)
        except Exception:
            self._group_tooltip_follow_job = None

    def _hide_group_tooltip(self) -> None:
        try:
            if getattr(self, '_group_tooltip_win', None) is not None and self._group_tooltip_win.winfo_exists():
                try:
                    self._group_tooltip_win.destroy()
                except Exception:
                    pass
            self._group_tooltip_win = None
        except Exception:
            pass

    def _on_window_configure(self, _event) -> None:
        if self._table_resize_job is not None:
            self.after_cancel(self._table_resize_job)
        self._table_resize_job = self.after(90, self._fit_table_columns_to_width)

        if self._toast_relayout_job is not None:
            self.after_cancel(self._toast_relayout_job)
        self._toast_relayout_job = self.after(100, lambda: self._layout_toasts(animate=False))

    def _on_table_configure(self, _event) -> None:
        # Minimal configure handler: debounce table resize requests.
        if self._table_resize_job is not None:
            try:
                self.after_cancel(self._table_resize_job)
            except Exception:
                pass
        try:
            self._table_resize_job = self.after(90, self._fit_table_columns_to_width)
        except Exception:
            # fallback: no-op
            try:
                self._table_resize_job = self.after(90, lambda: None)
            except Exception:
                self._table_resize_job = None

    def _animate(self, duration_ms: int, update_frame, on_complete=None) -> None:
        """Generic animator: calls `update_frame(progress)` repeatedly using an
        ease-out cubic curve and calls `on_complete()` when finished.
        """
        try:
            start = perf_counter()

            def ease_out_cubic(x: float) -> float:
                return 1 - pow(1 - x, 3)

            def step() -> None:
                try:
                    elapsed = (perf_counter() - start) * 1000.0
                    t = min(1.0, elapsed / max(1.0, float(duration_ms)))
                    progress = ease_out_cubic(max(0.0, t))
                    try:
                        update_frame(progress)
                    except Exception:
                        pass
                    if t >= 1.0:
                        if on_complete is not None:
                            try:
                                on_complete()
                            except Exception:
                                pass
                        return
                    self.after(16, step)
                except Exception:
                    try:
                        update_frame(1.0)
                    except Exception:
                        pass
                    if on_complete is not None:
                        try:
                            on_complete()
                        except Exception:
                            pass

            step()
        except Exception:
            try:
                update_frame(1.0)
            except Exception:
                pass
            if on_complete is not None:
                try:
                    on_complete()
                except Exception:
                    pass

    def _layout_toasts(self, animate: bool) -> None:
        self.update_idletasks()
        max_bottom = self.winfo_height() - self._toast_margin
        next_y = self._toast_margin

        active_toasts = []
        for toast in self._toasts:
            frame = toast["frame"]
            if frame.winfo_exists():
                active_toasts.append(toast)
        self._toasts = active_toasts

        visible_toasts = []
        overflow_toasts = []
        for toast in self._toasts:
            toast_height = toast["height"]
            if next_y + toast_height > max_bottom:
                overflow_toasts.append(toast)
                continue

            toast["target_y"] = next_y
            max_width = max(0, self.winfo_width() - 2 * self._toast_margin)
            toast_width = min(toast["width"], max_width)
            toast["width"] = toast_width
            toast["target_x"] = min(
                max(self.winfo_width() - toast_width - self._toast_margin, self._toast_margin),
                max(self._toast_margin, self.winfo_width() - toast_width - self._toast_margin),
            )
            visible_toasts.append(toast)
            next_y += toast_height + self._toast_gap

        for toast in overflow_toasts:
            self._remove_toast(toast, destroy_immediately=True)

        for toast in visible_toasts:
            if animate:
                self._animate_toast_position(toast, duration_ms=260)
            else:
                toast["x"] = toast["target_x"]
                toast["y"] = toast["target_y"]
                toast["frame"].place(x=toast["x"], y=toast["y"])

    def _fit_table_columns_to_width(self) -> None:
        """Adjust table column widths based on available space and configured weights.

        This function is a lightweight replacement: it uses the configured
        `_column_weight_map` and `_column_min_width_map` to distribute available
        width among columns while respecting minimum widths.
        """
        try:
            if not hasattr(self, 'table') or self.table is None:
                return
            total_width = max(self.table_host.winfo_width(), 600)
            # subtract width for scrollbar and small margins
            total_inner = max(300, total_width - 40)
            # collect columns in order
            cols = ['scanned_at', 'scan_code', 'large_lot', 'occurrence']
            # compute weights and min widths
            weights = [self._column_weight_map.get(c, 1) for c in cols]
            min_widths = [self._column_min_width_map.get(c, 80) for c in cols]
            weight_sum = sum(weights) if sum(weights) > 0 else len(cols)
            # initial allocation based on weights
            alloc = [max(min_w, int(total_inner * (w / weight_sum))) for w, min_w in zip(weights, min_widths)]
            # if allocation doesn't fill space, distribute extra pixels
            current_sum = sum(alloc)
            i = 0
            while current_sum < total_inner:
                alloc[i % len(alloc)] += 1
                current_sum += 1
                i += 1
            # apply to table
            try:
                for col, w in zip(cols, alloc):
                    try:
                        self.table.column(col, width=w)
                    except Exception:
                        pass
            except Exception:
                pass
        except Exception:
            pass

    def _animate_toast_position(self, toast: dict, duration_ms: int) -> None:
        frame = toast["frame"]
        if not frame.winfo_exists():
            return

        toast["anim_token"] = toast.get("anim_token", 0) + 1
        token = toast["anim_token"]

        start_x = toast.get("x", toast["target_x"])
        start_y = toast.get("y", toast["target_y"])
        delta_x = toast["target_x"] - start_x
        delta_y = toast["target_y"] - start_y

        if delta_x == 0 and delta_y == 0:
            frame.place(x=toast["target_x"], y=toast["target_y"])
            return

        def update(progress: float) -> None:
            if not frame.winfo_exists():
                return
            if toast.get("anim_token") != token:
                return

            current_x = int(start_x + delta_x * progress)
            current_y = int(start_y + delta_y * progress)
            toast["x"] = current_x
            toast["y"] = current_y
            frame.place(x=current_x, y=current_y)

        def done() -> None:
            if toast.get("anim_token") == token:
                toast["anim_job"] = None

        self._animate(duration_ms=duration_ms, update_frame=update, on_complete=done)

    def _dismiss_toast(self, toast: dict) -> None:
        if toast not in self._toasts:
            return

        frame = toast["frame"]
        if not frame.winfo_exists():
            self._remove_toast(toast, destroy_immediately=True)
            return

        if toast["dismiss_job"] is not None:
            self.after_cancel(toast["dismiss_job"])
            toast["dismiss_job"] = None

        toast["target_x"] = self.winfo_width() + 8
        toast["target_y"] = toast.get("y", self._toast_margin)

        def finalize() -> None:
            self._remove_toast(toast, destroy_immediately=True)
            self._layout_toasts(animate=True)

        self._animate_toast_position(toast, duration_ms=220)
        self.after(220, finalize)

    def _remove_toast(self, toast: dict, destroy_immediately: bool) -> None:
        if toast["dismiss_job"] is not None:
            self.after_cancel(toast["dismiss_job"])
            toast["dismiss_job"] = None

        toast["anim_token"] = toast.get("anim_token", 0) + 1

        if toast in self._toasts:
            self._toasts.remove(toast)

        frame = toast["frame"]
        if destroy_immediately and frame.winfo_exists():
            frame.destroy()

    def _open_settings(self) -> None:
        if self._settings_window is not None and self._settings_window.winfo_exists():
            self._settings_window.focus()
            self._configure_popup_window(self._settings_window, keep_topmost=True)
            return

        self._is_settings_button_active = True
        self._set_toolbar_button_active(self._settings_button, True)

        self._settings_window = ctk.CTkToplevel(self)
        self._settings_window.grab_set()
        self._settings_window.title("Ustawienia")
        self._settings_window.geometry("420x500")
        self._settings_window.resizable(False, False)
        self._settings_window.configure(fg_color="#222b37")
        self._configure_popup_window(self._settings_window, keep_topmost=True)

        container = ctk.CTkFrame(self._settings_window, corner_radius=12)
        container.pack(fill="both", expand=True, padx=14, pady=14)

        self._scanner_restart_button = ctk.CTkButton(
            container,
            text="Restart skanera",
            command=self._restart_scanner_listener,
        )
        self._scanner_restart_button.pack(fill="x", padx=14, pady=(14, 10))

        export_button = ctk.CTkButton(container, text="Eksport CSV", command=self._export_csv)
        export_button.pack(fill="x", padx=14, pady=(0, 10))

        label = ctk.CTkLabel(container, text="Wielkość tekstu tabeli", font=ctk.CTkFont(size=14, weight="bold"))
        label.pack(anchor="w", padx=14, pady=(6, 4))

        slider = ctk.CTkSlider(
            container,
            from_=12,
            to=24,
            number_of_steps=12,
            command=self._on_table_size_change,
        )
        slider.set(self._table_font_size)
        slider.pack(fill="x", padx=14, pady=(0, 6))

        self._table_size_label = ctk.CTkLabel(container, text=f"Aktualny rozmiar: {self._table_font_size}")
        self._table_size_label.pack(anchor="w", padx=14, pady=(0, 14))

        notif_label = ctk.CTkLabel(container, text="Wielkość powiadomienia", font=ctk.CTkFont(size=14, weight="bold"))
        notif_label.pack(anchor="w", padx=14, pady=(6, 4))

        notif_slider = ctk.CTkSlider(
            container,
            from_=20,
            to=50,
            number_of_steps=30,
            command=self._on_toast_size_change,
        )
        notif_slider.set(self._toast_font_size)
        notif_slider.pack(fill="x", padx=14, pady=(0, 6))
        notif_slider.bind("<FocusOut>", lambda _e: self._dismiss_preview_toast())
        notif_slider.bind("<ButtonRelease-1>", lambda _e: self.after(100, self._dismiss_preview_toast))

        self._toast_size_label = ctk.CTkLabel(container, text=f"Aktualny rozmiar: {self._toast_font_size}")
        self._toast_size_label.pack(anchor="w", padx=14, pady=(0, 14))

        diag_label = ctk.CTkLabel(container, text="Diagnostyka skanera", font=ctk.CTkFont(size=14, weight="bold"))
        diag_label.pack(anchor="w", padx=14, pady=(6, 4))

        diag_switch = ctk.CTkSwitch(
            container,
            text="Pokaż diagnostykę",
            command=self._on_diagnostics_toggle,
        )
        if self._show_scanner_diagnostics:
            diag_switch.select()
        else:
            diag_switch.deselect()
        diag_switch.pack(anchor="w", padx=14, pady=(0, 10))

        # Bottom footer with last save timestamp and creator info
        separator = ctk.CTkFrame(container, height=1, fg_color="#475569")
        separator.pack(fill="x", padx=14, pady=(10, 0))

        footer_frame = ctk.CTkFrame(container, fg_color="transparent")
        footer_frame.pack(fill="x", padx=14, pady=(8, 6))

        save_time = self._last_save_timestamp or "Brak"
        self._last_save_label = ctk.CTkLabel(
            footer_frame,
            text=f"Ostatni zapis: {save_time}",
            font=ctk.CTkFont(size=10),
            text_color="#94a3b8"
        )
        self._last_save_label.pack(side="left", anchor="w")

        creator_label = ctk.CTkLabel(
            footer_frame,
            text="Created by Eryk Witkowski",
            font=ctk.CTkFont(size=10),
            text_color="#94a3b8"
        )
        creator_label.pack(side="right", anchor="e")

        self._settings_window.protocol("WM_DELETE_WINDOW", self._close_settings_window)

    def _close_settings_window(self) -> None:
        if self._settings_window is not None and self._settings_window.winfo_exists():
            self._settings_window.destroy()
        self._settings_window = None
        self._table_size_label = None
        self._toast_size_label = None
        self._last_save_label = None
        self._scanner_restart_button = None
        self._is_settings_button_active = False
        self._set_toolbar_button_active(self._settings_button, False)
        self._dismiss_preview_toast()

    def _on_table_size_change(self, value: float) -> None:
        new_size = int(round(value))
        if new_size < 12:
            new_size = 12

        if new_size == self._table_font_size:
            return

        self._table_font_size = new_size
        self._apply_table_size_style()

        if self._table_size_label is not None and self._table_size_label.winfo_exists():
            self._table_size_label.configure(text=f"Aktualny rozmiar: {self._table_font_size}")
        self._save_settings()

    def _on_toast_size_change(self, value: float) -> None:
        new_size = int(round(value))
        new_size = max(20, min(50, new_size))

        self._toast_font_size = new_size

        if self._toast_size_label is not None and self._toast_size_label.winfo_exists():
            self._toast_size_label.configure(text=f"Aktualny rozmiar: {self._toast_font_size}")

        # Update existing preview in-place, or create it for the first time.
        if self._preview_toast is not None:
            try:
                widget = self._preview_toast["frame"]
                if widget.winfo_exists():
                    widget.configure(font=ctk.CTkFont(size=self._toast_font_size, weight="bold"))
                    widget.update_idletasks()
                    new_w = min(widget.winfo_reqwidth(), max(280, int(self.winfo_width() * 0.35)))
                    new_h = widget.winfo_reqheight()
                    self._preview_toast["width"] = new_w
                    self._preview_toast["height"] = new_h
                    self._layout_toasts(animate=False)
                    return
            except Exception:
                self._preview_toast = None

        self._show_preview_toast()
        self._save_settings()

    def _show_preview_toast(self) -> None:
        """Create the persistent preview toast (no auto-dismiss — stays until FocusOut)."""
        # Remove any leftover previews first
        for t in list(self._toasts):
            if t.get("is_preview"):
                self._remove_toast(t, destroy_immediately=True)
        self._preview_toast = None

        try:
            self.update_idletasks()
            preview_text = (
                "Przykładowe powiadomienie\n"
                "Lot ID: AB-20240415-XY9\n"
                "Należy do grupy: Produkcja A"
            )
            bg = "#F59E0B"
            toast_widget = ctk.CTkLabel(
                self,
                text=preview_text,
                fg_color=bg,
                bg_color=self.APP_BG_COLOR,
                corner_radius=6,
                text_color=self._text_color_for_background(bg),
                font=ctk.CTkFont(size=self._toast_font_size, weight="bold"),
                padx=12,
                pady=10,
                anchor="w",
            )
            toast_widget.update_idletasks()
            toast_width = min(toast_widget.winfo_reqwidth(), max(280, int(self.winfo_width() * 0.35)))
            toast_height = toast_widget.winfo_reqheight()
            toast_x_start = self.winfo_width() + 8
            toast = {
                "frame": toast_widget,
                "width": toast_width,
                "height": toast_height,
                "x": toast_x_start,
                "y": self._toast_margin,
                "target_x": toast_x_start,
                "target_y": self._toast_margin,
                "dismiss_job": None,
                "anim_job": None,
                "anim_token": 0,
                "is_preview": True,
            }
            toast_widget.place(x=toast_x_start, y=self._toast_margin)
            self._toasts.insert(0, toast)
            self._layout_toasts(animate=True)
            self._preview_toast = toast
        except Exception:
            pass

    def _dismiss_preview_toast(self) -> None:
        """Dismiss the preview toast (called on slider FocusOut / ButtonRelease)."""
        t = self._preview_toast
        self._preview_toast = None
        if t is not None:
            try:
                self._dismiss_toast(t)
            except Exception:
                pass

    def _on_diagnostics_toggle(self) -> None:
        self._show_scanner_diagnostics = not self._show_scanner_diagnostics
        self._refresh_scanner_debug_text()
        self._save_settings()

    def _apply_table_size_style(self) -> None:
        style = ttk.Style()
        row_height = 45 + max(0, self._table_font_size - 12) * 2
        style.configure("Treeview", font=("Segoe UI", self._table_font_size), rowheight=row_height)
        style.configure("Treeview.Heading", font=("Segoe UI", self._table_font_size, "bold"))

        if hasattr(self, "table") and self.table.winfo_exists():
            self.table.tag_configure(
                "first_occurrence_dim",
                background="#16a34a",
                foreground="#f8fafc",
                font=("Segoe UI", self._table_font_size, "bold"),
            )

    @staticmethod
    def _text_color_for_background(color_hex: str) -> str:
        cleaned = color_hex.lstrip("#")
        red = int(cleaned[0:2], 16)
        green = int(cleaned[2:4], 16)
        blue = int(cleaned[4:6], 16)
        luminance = (0.299 * red + 0.587 * green + 0.114 * blue)
        return "#111827" if luminance > 160 else "#f8fafc"

    def _build_group_tag(self, color_hex: str) -> str:
        normalized = color_hex.strip().upper()
        safe = normalized.replace("#", "")
        tag = f"group_{safe}"
        self.table.tag_configure(tag, background=normalized, foreground=self._text_color_for_background(normalized))
        return tag

    def _get_recent_large_lots(self, polarity: str, process: str, limit: int = 200) -> set[str]:
        """Return cached recent large lots for polarity+process, loading once per session.

        Cache is invalidated when a new scan is added for the same polarity+process.
        """
        key = (polarity, process)
        cached = self._recent_large_lots_cache.get(key)
        if cached is not None:
            return cached
        try:
            lots = self.repository.get_large_lots(polarity, process, limit=limit)
            self._recent_large_lots_cache[key] = set(lots)
            return self._recent_large_lots_cache[key]
        except Exception:
            return set()

    def _build_row_tags(self, row_id: str, is_first_occurrence: bool, group_color_map: dict[int, str], is_duplicate: bool = False) -> tuple[str, ...]:
        tags = []
        try:
            scan_id = int(row_id)
        except ValueError:
            scan_id = None

        # Determine group color (support both legacy and new info map)
        color_hex = None
        if scan_id is not None:
            try:
                val = group_color_map.get(scan_id)
                if isinstance(val, dict):
                    color_hex = val.get("color_hex")
                else:
                    color_hex = val
            except Exception:
                color_hex = None

        # If this row belongs to a group, prefer group color over first-occurrence green.
        if color_hex:
            tags.append(self._build_group_tag(color_hex))
        else:
            # First occurrence for this LargeLot -> green emphasised tag (only if no group color)
            if is_first_occurrence:
                tags.append("first_occurrence_dim")

        if is_duplicate:
            if str(getattr(self, "_newly_added_row_id", "")) == str(row_id):
                tags.append("duplicate")
            else:
                tags.append("duplicate_text")

        return tuple(tags)

    def _append_row_if_visible(self, row):
        if row["polarity"] != self.current_polarity or row["process"] != self.current_process:
            return

        def try_animate():
            if getattr(self, '_transition_running', False):
                self.after(80, try_animate)
                return
            is_first_occurrence = int(row["occurrence"]) == 1
            # Determine if this scan_code appears more than once (duplicate Lot ID)
            try:
                dup_count = self.repository.count_scan_code_occurrences(row["scan_code"])
            except Exception:
                dup_count = 0
            is_duplicate = dup_count > 1
            occurrence_value = row["occurrence"]
            row_values = (
                row["scanned_at"],
                row["scan_code"],
                row["large_lot"],
                occurrence_value,
            )
            row_id = str(row["id"])
            group_info_map = self.repository.get_scan_group_infos([int(row_id)])
            self._animate_row_drop_from_header(row_id, row_values, is_first_occurrence, group_info_map, is_duplicate=is_duplicate)

        try_animate()

    def _scroll_table_to_top(self, row_id: str | None = None) -> None:
        try:
            self.table.yview_moveto(0.0)
        except Exception:
            return

        if not row_id:
            return

        try:
            if self.table.exists(row_id):
                self.table.focus(row_id)
                self.table.see(row_id)
        except Exception:
            pass

    def _animate_row_drop_from_header(
        self,
        row_id: str,
        row_values: tuple,
        is_first_occurrence: bool,
        group_info_map: dict[int, object],
        is_duplicate: bool = False,
    ) -> None:
        # Animation-free insertion: insert the row immediately and apply tags.
        try:
            # Build tags (support group_info_map values being dicts)
            row_tags = self._build_row_tags(row_id, is_first_occurrence, group_info_map, is_duplicate=is_duplicate)
        except Exception:
            row_tags = ()

        try:
            if self.table.exists(row_id):
                # item exists already; do not modify previous row's color/tags when a later duplicate appears
                # (we only mark duplicates on the newly inserted rows via the badge/image)
                base_tags = self.table.item(row_id, "tags")
                try:
                    self.table.item(row_id, tags=base_tags)
                except Exception:
                    pass
            else:
                try:
                    # insert new row; include duplicate tag in row_tags when is_duplicate
                    if is_duplicate:
                        # ensure duplicate tag present
                        row_tags = (*row_tags, "duplicate") if "duplicate" not in row_tags else row_tags
                    self.table.insert("", 0, iid=row_id, values=row_values, tags=row_tags)
                except Exception:
                    try:
                        # fallback: append to end
                        if is_duplicate:
                            row_tags = (*row_tags, "duplicate") if "duplicate" not in row_tags else row_tags
                        self.table.insert("", "end", iid=row_id, values=row_values, tags=row_tags)
                    except Exception:
                        pass

            # Immediately apply persistent color for first occurrences (no animation)
            try:
                if is_first_occurrence:
                    # emulate previous animated behavior by setting a persistent tag
                    # compute group color if present
                    for t in row_tags:
                        if t and t.startswith("group_"):
                            safe = t.split("_", 1)[1]
                            color = f"#{safe}"
                            tag_name = f"rowcolor_{row_id}"
                            try:
                                self.table.tag_configure(tag_name, background=color, foreground=self._text_color_for_background(color))
                                self.table.item(row_id, tags=(*row_tags, tag_name))
                                # persist color map
                                try:
                                    self._row_color_map[row_id] = color
                                except Exception:
                                    pass
                            except Exception:
                                pass
                            break
            except Exception:
                pass
            # If this inserted row belongs to a group, show a short coloured notice
            try:
                try:
                    info = None
                    scan_int = int(row_id)
                    if isinstance(group_info_map, dict):
                        info = group_info_map.get(scan_int)
                except Exception:
                    info = None
                if info:
                    try:
                        self._show_group_notice(info.get('group_name', ''), info.get('color_hex', ''), info.get('comment', ''))
                    except Exception:
                        pass
            except Exception:
                pass
        except Exception:
            pass

    def _refresh_current_table(self):
        print(f"[DEBUG] _refresh_current_table START polarity={self.current_polarity} process={self.current_process} rows={len(getattr(self, '_current_rows', []))}")
        # Chunked refresh: prepare rows and insert only initial chunk; further rows
        # are inserted on-demand when the user scrolls near the bottom.
        
        # Batch delete all rows at once (much faster than deleting one by one)
        all_items = self.table.get_children()
        if all_items:
            self.table.delete(*all_items)

        rows = self.repository.get_scans(self.current_polarity, self.current_process)
        scan_ids = [int(row["id"]) for row in rows]
        group_color_map = self.repository.get_scan_group_colors(scan_ids)
        self._slitting_prereq_map = {}
        
        # LAZY EVALUATION: Don't load slitting prereqs yet - load only for visible chunk
        # This avoids loading 200 rows when only 12 are visible on screen
        self._need_slitting_prereqs = self.current_process in {"Slitting", "Roll Press"}
        self._slitting_prereqs_loaded = False
        self._current_coating_lots = None
        self._current_roll_press_lots = None

        # Pre-compute scan code counts for duplicate detection (lazy evaluation)
        per_row_duplicate: dict[str, bool] = {}
        try:
            code_counts: dict[str, int] = {}
            for r in rows:
                code = str(r["scan_code"]).upper()
                code_counts[code] = code_counts.get(code, 0) + 1
            self._code_counts = code_counts
        except Exception:
            self._code_counts = {}

        # Store full row list and reset displayed counter
        self._current_rows = rows
        self._displayed_row_count = 0
        self._current_group_color_map = group_color_map
        self._current_per_row_duplicate = per_row_duplicate

        # Insert initial chunk
        self._load_more_rows()
        print(f"[DEBUG] _refresh_current_table AFTER load rows={len(rows)} displayed={self._displayed_row_count}")

        # Deselect all rows so newly added scan is not automatically selected
        self.table.selection_remove(self.table.selection())

        # Remove highlight from newly added row after 2.5 seconds
        if self._new_row_highlight_job is not None:
            self.after_cancel(self._new_row_highlight_job)
        if self._newly_added_row_id is not None:
            self._new_row_highlight_job = self.after(2500, self._remove_new_row_highlight)

    def _remove_new_row_highlight(self) -> None:
        """Remove the 'new_row' tag highlight from the newly added row after the delay expires."""
        self._new_row_highlight_job = None
        if self._newly_added_row_id is not None:
            try:
                if self.table.exists(self._newly_added_row_id):
                    tags = self.table.item(self._newly_added_row_id, "tags")
                    new_tags = tuple(t for t in tags if t != "new_row")
                    self.table.item(self._newly_added_row_id, tags=new_tags)
            except Exception:
                pass
            self._newly_added_row_id = None

    def _on_table_scroll(self, first: str, last: str) -> None:
        """Custom yscroll handler: update scrollbar and load more rows near bottom."""
        try:
            if self._table_scrollbar is not None:
                self._table_scrollbar.set(first, last)
        except Exception:
            pass

        try:
            if float(last) >= 0.95:
                # load next chunk if available
                if getattr(self, '_displayed_row_count', 0) < len(getattr(self, '_current_rows', [])):
                    self._load_more_rows()
        except Exception:
            pass

    def _load_more_rows(self) -> None:
        """Insert the next chunk of rows into the Treeview from cached `_current_rows`.
        
        Uses batch insert to reduce GUI blocking.
        """
        rows = getattr(self, '_current_rows', []) or []
        if not rows:
            return
        start = getattr(self, '_displayed_row_count', 0)
        chunk = getattr(self, '_display_chunk_size', 40)
        end = min(start + chunk, len(rows))

        group_color_map = getattr(self, '_current_group_color_map', {})
        code_counts = getattr(self, '_code_counts', {})
        
        # LAZY LOAD: Load slitting prereqs only once, on first call
        if getattr(self, '_need_slitting_prereqs', False) and not getattr(self, '_slitting_prereqs_loaded', False):
            coating_lots = None
            roll_press_lots = None
            try:
                coating_lots = self._get_recent_large_lots(self.current_polarity, "Coating", limit=200)
            except Exception:
                coating_lots = set()
            if self.current_process == "Slitting":
                try:
                    roll_press_lots = self._get_recent_large_lots(self.current_polarity, "Roll Press", limit=200)
                except Exception:
                    roll_press_lots = set()
            else:
                roll_press_lots = set()
            self._current_coating_lots = coating_lots
            self._current_roll_press_lots = roll_press_lots
            self._slitting_prereqs_loaded = True
        
        coating_lots = getattr(self, '_current_coating_lots', None)
        roll_press_lots = getattr(self, '_current_roll_press_lots', None)

        # Collect all items to insert before adding to table (reduces GUI updates)
        items_to_insert = []
        
        for idx in range(start, end):
            row = rows[idx]
            is_first_occurrence = int(row["occurrence"]) == 1
            code = str(row["scan_code"]).upper()
            is_duplicate = code_counts.get(code, 0) > 1
            occurrence_value = row["occurrence"]
            row_id = str(row["id"])
            tags = self._build_row_tags(row_id, is_first_occurrence, group_color_map, is_duplicate=is_duplicate)

            icon = None
            if coating_lots is not None and roll_press_lots is not None:
                try:
                    ll = str(row["large_lot"]).strip().upper()
                    missing_coating = ll not in coating_lots
                    missing_roll_press = self.current_process == "Slitting" and ll not in roll_press_lots
                    self._slitting_prereq_map[row_id] = (missing_coating, missing_roll_press)
                    icon = self._get_slitting_prereq_icon(missing_coating, missing_roll_press)
                except Exception:
                    self._slitting_prereq_map[row_id] = (False, False)
                    icon = None

            if row_id in getattr(self, '_row_color_map', {}):
                color = self._row_color_map[row_id]
                tag_name = f"rowcolor_{row_id}"
                try:
                    self.table.tag_configure(tag_name, background=color, foreground=self._text_color_for_background(color))
                except Exception:
                    pass
                tags = (*tags, tag_name)

            if row_id == self._newly_added_row_id and not is_duplicate:
                tags = (*tags, "new_row")

            items_to_insert.append((row_id, row, tags, icon, occurrence_value))

        # Now insert all items to table in one batch
        # This is much faster than inserting one by one
        for row_id, row, tags, icon, occurrence_value in items_to_insert:
            try:
                if icon is not None:
                    self.table.insert("", "end", iid=row_id, values=(row["scanned_at"], row["scan_code"], row["large_lot"], occurrence_value), tags=tags, image=icon)
                else:
                    self.table.insert("", "end", iid=row_id, values=(row["scanned_at"], row["scan_code"], row["large_lot"], occurrence_value), tags=tags)
            except Exception:
                try:
                    self.table.insert("", "end", iid=row_id, values=(row["scanned_at"], row["scan_code"], row["large_lot"], occurrence_value), tags=tags)
                except Exception:
                    pass

        self._displayed_row_count = end

    def _animate_view_switch(self, direction: int, on_complete: callable = None) -> None:
        if self._transition_running:
            self.after(80, lambda: self._animate_view_switch(direction, on_complete))
            return

        self._transition_running = True

        width = max(self.table_host.winfo_width(), 500)
        start_x = width if direction >= 0 else -width

        def frame(progress: float) -> None:
            x_position = int(start_x * (1 - progress))
            self.table_container.place(x=x_position, y=0, relwidth=1, relheight=1)

        def done() -> None:
            self.table_container.place(x=0, y=0, relwidth=1, relheight=1)
            self._transition_running = False
            # Refresh table after animation completes (asynchronously to avoid blocking)
            self.after(10, self._refresh_current_table)
            # Execute callback if provided (e.g., scroll to row, highlight)
            if on_complete is not None:
                try:
                    self.after(10, on_complete)
                except Exception:
                    pass

        # OPTIMIZED: Reduce animation duration from 260ms to 80ms
        # This keeps the UI responsive while still providing visual feedback
        self._animate(duration_ms=80, update_frame=frame, on_complete=done)

    def _animate_new_row(self, row_id: str, is_first_occurrence: bool, base_tags: tuple[str, ...]) -> None:
        # Non-animated: apply final colors immediately for the given group (if any)
        try:
            item = self.table.item(row_id)
        except Exception:
            return

        values = item.get("values", ())
        if not values or len(values) < 4:
            return

        large_lot = values[2]
        try:
            occurrence = int(values[3])
        except Exception:
            occurrence = 1

        # Find base group color from tags
        base_hex = None
        for t in base_tags:
            if t and t.startswith("group_"):
                safe = t.split("_", 1)[1]
                base_hex = f"#{safe}"
                break

        if not base_hex:
            return

        def darkened_for_occ(o: int) -> str:
            factor = min(max((o - 1) * 0.12, 0.0), 0.6)
            return self._interpolate_hex(base_hex, "#000000", factor)

        # Update all rows in the same large_lot immediately
        for child in self.table.get_children():
            child_vals = self.table.item(child).get("values", ())
            if not child_vals or len(child_vals) < 4:
                continue
            if child_vals[2] != large_lot:
                continue
            try:
                occ = int(child_vals[3])
            except Exception:
                occ = 1
            final_color = darkened_for_occ(occ)
            tag_name = f"rowcolor_{child}"
            try:
                self.table.tag_configure(tag_name, background=final_color, foreground=self._text_color_for_background(final_color))
            except Exception:
                pass
            existing_tags = tuple(t for t in self.table.item(child, "tags") if not (t or "").startswith("rowcolor_"))
            new_tags = (*existing_tags, tag_name)
            try:
                self.table.item(child, tags=new_tags)
            except Exception:
                pass
            try:
                self._row_color_map[child] = final_color
            except Exception:
                pass

    def _request_row_drop_animation(self) -> None:
        return

    def _run_row_drop_animation(self) -> None:
        if self._pending_row_drop_animations <= 0:
            self._row_drop_running = False
            return

        if self._transition_running:
            self.after(80, self._run_row_drop_animation)
            return

        self._pending_row_drop_animations -= 1
        self._row_drop_running = True
        start_offset = max(18, int(self._get_table_row_height() * 0.75))

        def frame(progress: float) -> None:
            y_position = int(-start_offset * (1 - progress))
            self.table_container.place(x=0, y=y_position, relwidth=1, relheight=1)

        def done() -> None:
            self.table_container.place(x=0, y=0, relwidth=1, relheight=1)
            self._row_drop_running = False
            if self._pending_row_drop_animations > 0:
                self.after(60, self._run_row_drop_animation)

        self._animate(duration_ms=440, update_frame=frame, on_complete=done)

    def _get_table_row_height(self) -> int:
        return 34 + max(0, self._table_font_size - 12) * 2

    @staticmethod
    def _hex_to_rgb(color: str) -> tuple[int, int, int]:
        cleaned = color.lstrip("#")
        return int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16)

    @staticmethod
    def _rgb_to_hex(red: int, green: int, blue: int) -> str:
        return f"#{red:02x}{green:02x}{blue:02x}"

    @classmethod
    def _interpolate_hex(cls, start: str, end: str, progress: float) -> str:
        sr, sg, sb = cls._hex_to_rgb(start)
        er, eg, eb = cls._hex_to_rgb(end)
        red = int(sr + (er - sr) * progress)
        green = int(sg + (eg - sg) * progress)
        blue = int(sb + (eb - sb) * progress)
        return cls._rgb_to_hex(red, green, blue)

    def _animate_process_palette(self, target_palette: dict) -> None:
        start_palette = dict(self._process_palette)

        def update(progress: float) -> None:
            self.process_tabs.configure(
                selected_color=self._interpolate_hex(start_palette["selected_color"], target_palette["selected_color"], progress),
                selected_hover_color=self._interpolate_hex(start_palette["selected_hover_color"], target_palette["selected_hover_color"], progress),
                unselected_color=self._interpolate_hex(start_palette["unselected_color"], target_palette["unselected_color"], progress),
                unselected_hover_color=self._interpolate_hex(start_palette["unselected_hover_color"], target_palette["unselected_hover_color"], progress),
            )

        def done() -> None:
            self._process_palette = dict(target_palette)

        self._animate(duration_ms=260, update_frame=update, on_complete=done)

    def _export_csv(self) -> None:
        file_path = filedialog.asksaveasfilename(
            parent=self,
            title="Zapisz eksport",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
        )

        if not file_path:
            return

        self.repository.export_csv(file_path)


def launch_app() -> None:
    app = ScannerApp()
    app.mainloop()
