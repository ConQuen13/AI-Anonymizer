import json
import os
import threading
from io import BytesIO
from pathlib import Path
from typing import Callable
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
from PIL import Image
from anonymizer import (
    PROVIDERS,
    NoTextLayerError,
    OperationCancelled,
    analyze_document,
    apply_anonymization,
    deanonymize_document,
    extract_document_images,
    fetch_available_models,
)
from locales import LANGUAGES, TRANSLATIONS, detect_system_language


CONFIG_PATH = Path(__file__).with_name("config.json")

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class CTkToolTip:
    def __init__(
        self,
        widget: tk.Widget,
        text_getter: Callable[[], str],
        delay: int = 400,
    ):
        self.widget = widget
        self.text_getter = text_getter
        self.delay = delay
        self._after_id = None
        self._window = None
        self._label = None
        widget.bind("<Enter>", self._schedule_show, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule_show(self, _event=None):
        self._cancel_scheduled_show()
        self._after_id = self.widget.after(self.delay, self._show)

    def _cancel_scheduled_show(self):
        if self._after_id is not None:
            try:
                self.widget.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None

    def _show(self):
        self._after_id = None
        if not self.widget.winfo_exists():
            return

        text = self.text_getter()
        if not text:
            return

        dark_mode = ctk.get_appearance_mode() == "Dark"
        background = "#2b2b2b" if dark_mode else "#f2f2f2"
        foreground = "#f2f2f2" if dark_mode else "#202020"
        border = "#555555" if dark_mode else "#c8c8c8"

        self._window = tk.Toplevel(self.widget.winfo_toplevel())
        self._window.wm_overrideredirect(True)
        self._window.attributes("-topmost", True)

        frame = tk.Frame(
            self._window,
            bg=background,
            highlightbackground=border,
            highlightthickness=1,
        )
        frame.pack(fill="both", expand=True)
        self._label = tk.Label(
            frame,
            text=text,
            bg=background,
            fg=foreground,
            justify="left",
            wraplength=280,
            padx=8,
            pady=6,
            font=("Segoe UI", 9),
        )
        self._label.pack()

        self._window.update_idletasks()
        x = self.widget.winfo_pointerx() + 14
        y = self.widget.winfo_pointery() + 16
        self._window.geometry(f"+{x}+{y}")

    def refresh_text(self):
        if self._window is not None and self._label is not None:
            self._label.configure(text=self.text_getter())
            self._window.update_idletasks()

    def _hide(self, _event=None):
        self._cancel_scheduled_show()
        if self._window is not None:
            self._window.destroy()
            self._window = None
            self._label = None


class AnonymizerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.lang_code = detect_system_language()
        w, h = 1280, 880
        x = (self.winfo_screenwidth() - w) // 2
        y = max(0, (self.winfo_screenheight() - h) // 2 - 30)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(1020, 680)
        self.resizable(True, True)

        self.selected_file: Path | None = None
        self.selected_json: Path | None = None
        self.selected_images_to_remove: set[str] | None = None
        self.processing_busy = False
        self.current_mode = "anon"  # "anon" oder "restore"
        self.cancel_event: threading.Event | None = None
        self.table_rows: list[
            tuple[ctk.CTkFrame, ctk.CTkEntry, ctk.CTkEntry, ctk.CTkLabel]
        ] = []
        self._table_row_order: dict[ctk.CTkFrame, int] = {}
        self._next_table_row_order = 0
        self._table_sort_modes: dict[str, str] = {}
        self._tooltips: list[CTkToolTip] = []

        # Top-Leiste mit Sprachauswahl
        top_bar = ctk.CTkFrame(self, fg_color="transparent")
        top_bar.pack(fill="x", padx=25, pady=(10, 0))

        self.combo_lang = ctk.CTkComboBox(
            top_bar,
            values=list(LANGUAGES.keys()),
            command=self.on_language_change,
            state="readonly",
            width=125,
            height=28,
        )
        initial_lang_name = next((name for name, code in LANGUAGES.items() if code == self.lang_code), "Deutsch")
        self.combo_lang.set(initial_lang_name)
        self.combo_lang.pack(side="right")

        self.lbl_lang = ctk.CTkLabel(top_bar, text="", text_color="gray")
        self.lbl_lang.pack(side="right", padx=(0, 8))

        # Header
        self.header = ctk.CTkLabel(self, text="", font=ctk.CTkFont(size=20, weight="bold"))
        self.header.pack(pady=(2, 2))

        self.sub = ctk.CTkLabel(self, text="", text_color="gray")
        self.sub.pack(pady=(0, 8))

        # Modus-Umschalter
        self.mode_switch = ctk.CTkSegmentedButton(
            self,
            values=["Anonymisieren", "Rückgängig machen (JSON)"],
            command=self.on_mode_change,
            height=34,
        )
        self.mode_switch.pack(fill="x", padx=25, pady=(0, 8))

        # Hauptbereich: Mit der Maus verschiebbarer Splitter (tk.PanedWindow)
        self.main_split = tk.PanedWindow(
            self,
            orient=tk.HORIZONTAL,
            sashwidth=6,
            sashrelief=tk.FLAT,
            bg="#2b2b2b",
            bd=0,
        )
        self.main_split.pack(fill="both", expand=True, padx=20, pady=(0, 4))

        # --- LINKE SPALTE (Container + Scrollbar) ---
        self.left_panel = ctk.CTkFrame(self.main_split, fg_color="transparent")
        self.main_split.add(self.left_panel, minsize=480, stretch="always")

        self.left_scroll = ctk.CTkScrollableFrame(self.left_panel, fg_color="transparent")
        self.left_scroll.pack(fill="both", expand=True)
        self.section_expanded = {
            "categories": True,
            "ai": True,
            "advanced": False,
            "redaction": False,
        }
        self.section_buttons: dict[str, ctk.CTkButton] = {}
        self.section_contents: dict[str, ctk.CTkFrame] = {}

        # 1. Dateiauswahl-Frame
        self.file_frame = ctk.CTkFrame(self.left_scroll)
        self.file_frame.pack(fill="x", padx=4, pady=5)

        row_doc = ctk.CTkFrame(self.file_frame, fg_color="transparent")
        row_doc.pack(fill="x", padx=12, pady=8)

        self.btn_browse = ctk.CTkButton(row_doc, text="", command=self.select_file, width=165)
        self.btn_browse.pack(side="left")

        self.lbl_file = ctk.CTkLabel(row_doc, text="", anchor="w")
        self.lbl_file.pack(side="left", fill="x", expand=True, padx=(10, 0))

        # JSON-Auswahlzeile (nur im Wiederherstellen-Modus sichtbar)
        self.row_json = ctk.CTkFrame(self.file_frame, fg_color="transparent")
        self.btn_browse_json = ctk.CTkButton(self.row_json, text="", command=self.select_json, width=165)
        self.btn_browse_json.pack(side="left")

        self.lbl_json = ctk.CTkLabel(self.row_json, text="", anchor="w")
        self.lbl_json.pack(side="left", fill="x", expand=True, padx=(10, 0))

        # 2. Kategorien & Bilder-Frame
        self.cat_frame = ctk.CTkFrame(self.left_scroll)
        self.cat_frame.pack(fill="x", padx=4, pady=5)

        cat_header = ctk.CTkFrame(self.cat_frame, fg_color="transparent")
        cat_header.pack(fill="x", padx=12, pady=(10, 4))

        self.section_buttons["categories"] = ctk.CTkButton(
            cat_header,
            text="▼",
            width=24,
            height=24,
            command=lambda: self._toggle_section("categories"),
        )
        self.section_buttons["categories"].pack(side="left", padx=(0, 6))

        self.lbl_cat_header = ctk.CTkLabel(cat_header, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_cat_header.pack(side="left")

        self.btn_none = ctk.CTkButton(
            cat_header, text="", width=60, height=24, fg_color="gray",
            command=lambda: self._toggle_all_categories(False)
        )
        self.btn_none.pack(side="right", padx=(6, 0))

        self.btn_all = ctk.CTkButton(
            cat_header, text="", width=60, height=24,
            command=lambda: self._toggle_all_categories(True)
        )
        self.btn_all.pack(side="right")

        grid_frame = ctk.CTkFrame(self.cat_frame, fg_color="transparent")
        self.section_contents["categories"] = grid_frame
        grid_frame.pack(fill="x", padx=12, pady=(4, 10))
        grid_frame.columnconfigure(0, weight=1)
        grid_frame.columnconfigure(1, weight=1)

        self.category_vars: dict[str, ctk.BooleanVar] = {}
        self.category_checks: dict[str, ctk.CTkCheckBox] = {}
        cat_keys = list(TRANSLATIONS["de"]["categories"].keys())

        for idx, key in enumerate(cat_keys):
            var = ctk.BooleanVar(value=True)
            self.category_vars[key] = var
            chk = ctk.CTkCheckBox(
                grid_frame, text="", variable=var, command=self._update_start_button_state
            )
            chk.grid(row=idx // 2, column=idx % 2, padx=4, pady=4, sticky="w")
            self.category_checks[key] = chk

        next_idx = len(cat_keys)
        self.var_remove_imgs = ctk.BooleanVar(value=True)
        self.chk_imgs = ctk.CTkCheckBox(
            grid_frame, text="", variable=self.var_remove_imgs,
            command=self._on_document_options_change,
        )
        image_row = next_idx // 2 + 1
        self.chk_imgs.grid(row=image_row, column=0, padx=4, pady=4, sticky="w")
        self.btn_select_images = ctk.CTkButton(
            grid_frame,
            text="",
            width=120,
            height=28,
            command=self.open_image_selection,
            state="disabled",
        )
        self.btn_select_images.grid(row=image_row, column=1, padx=4, pady=4, sticky="w")

        next_idx = (image_row + 1) * 2
        self.var_remove_watermarks = ctk.BooleanVar(value=False)
        self.chk_watermarks = ctk.CTkCheckBox(
            grid_frame, text="", variable=self.var_remove_watermarks,
            command=self._on_document_options_change,
        )
        self.chk_watermarks.grid(row=next_idx // 2, column=next_idx % 2, padx=4, pady=4, sticky="w")

        next_idx += 1
        self.var_remove_metadata = ctk.BooleanVar(value=True)
        self.chk_metadata = ctk.CTkCheckBox(
            grid_frame, text="", variable=self.var_remove_metadata,
            command=self._on_document_options_change,
        )
        self.chk_metadata.grid(row=next_idx // 2, column=next_idx % 2, padx=4, pady=4, sticky="w")

        # 3. KI-Plattform & Modell-Frame
        self.ai_frame = ctk.CTkFrame(self.left_scroll)
        self.ai_frame.pack(fill="x", padx=4, pady=5)

        ai_header = ctk.CTkFrame(self.ai_frame, fg_color="transparent")
        ai_header.pack(fill="x", padx=12, pady=(10, 6))
        self.section_buttons["ai"] = ctk.CTkButton(
            ai_header,
            text="▼",
            width=24,
            height=24,
            command=lambda: self._toggle_section("ai"),
        )
        self.section_buttons["ai"].pack(side="left", padx=(0, 6))
        self.lbl_ai_header = ctk.CTkLabel(ai_header, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_ai_header.pack(side="left")

        self.ai_content = ctk.CTkFrame(self.ai_frame, fg_color="transparent")
        self.section_contents["ai"] = self.ai_content
        self.ai_content.pack(fill="x")
        self.ai_content.columnconfigure(1, weight=1)

        self.lbl_provider = ctk.CTkLabel(self.ai_content, text="")
        self.lbl_provider.grid(row=1, column=0, padx=12, pady=5, sticky="w")
        self.combo_provider = ctk.CTkComboBox(
            self.ai_content,
            values=list(PROVIDERS.keys()),
            command=self.on_provider_change,
            state="readonly",
        )
        self.combo_provider.set("Ollama (Lokal)")
        self.combo_provider.grid(row=1, column=1, columnspan=2, padx=(0, 12), pady=5, sticky="ew")

        self.lbl_model = ctk.CTkLabel(self.ai_content, text="")
        self.lbl_model.grid(row=2, column=0, padx=12, pady=5, sticky="w")
        self.combo_model = ctk.CTkComboBox(self.ai_content, values=["..."])
        self.combo_model.grid(row=2, column=1, padx=(0, 6), pady=5, sticky="ew")

        self.btn_refresh = ctk.CTkButton(self.ai_content, text="↻", width=36, command=self.refresh_models)
        self.btn_refresh.grid(row=2, column=2, padx=(0, 12), pady=5)

        self.lbl_url = ctk.CTkLabel(self.ai_content, text="")
        self.lbl_url.grid(row=3, column=0, padx=12, pady=(5, 10), sticky="w")
        self.entry_url = ctk.CTkEntry(self.ai_content)
        self.entry_url.insert(0, PROVIDERS["Ollama (Lokal)"]["default_url"])
        self.entry_url.grid(row=3, column=1, columnspan=2, padx=(0, 12), pady=(5, 10), sticky="ew")

        self.lbl_key = ctk.CTkLabel(self.ai_content, text="")
        self.entry_key = ctk.CTkEntry(self.ai_content, show="*", placeholder_text="sk-...")

        # 3b. Erweiterte KI-Parameter-Frame
        self.adv_frame = ctk.CTkFrame(self.left_scroll)
        self.adv_frame.pack(fill="x", padx=4, pady=5)

        adv_header = ctk.CTkFrame(self.adv_frame, fg_color="transparent")
        adv_header.pack(fill="x", padx=12, pady=(8, 4))
        self.section_buttons["advanced"] = ctk.CTkButton(
            adv_header,
            text="▶",
            width=24,
            height=24,
            command=lambda: self._toggle_section("advanced"),
        )
        self.section_buttons["advanced"].pack(side="left", padx=(0, 6))
        self.lbl_adv_header = ctk.CTkLabel(adv_header, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_adv_header.pack(side="left")

        self.adv_content = ctk.CTkFrame(self.adv_frame, fg_color="transparent")
        self.section_contents["advanced"] = self.adv_content
        self.adv_content.columnconfigure(1, weight=0, minsize=105)
        self.adv_content.columnconfigure(3, weight=1, minsize=105)

        ctx_label_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        ctx_label_cell.grid(row=1, column=0, padx=(12, 4), pady=4, sticky="w")
        self.lbl_ctx = ctk.CTkLabel(ctx_label_cell, text="")
        self.lbl_ctx.pack(side="left")
        self._add_info_icon(ctx_label_cell, "tip_ctx").pack(side="left", padx=(4, 0))
        self.combo_ctx = ctk.CTkComboBox(
            self.adv_content, values=["2048", "4096", "8192", "16384", "32768"], width=95
        )
        self.combo_ctx.set("4096")
        self.combo_ctx.grid(row=1, column=1, padx=(0, 8), pady=4, sticky="w")

        chunk_label_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        chunk_label_cell.grid(row=1, column=2, padx=(4, 4), pady=4, sticky="w")
        self.lbl_chunk = ctk.CTkLabel(chunk_label_cell, text="")
        self.lbl_chunk.pack(side="left")
        self._add_info_icon(chunk_label_cell, "tip_chunk").pack(side="left", padx=(4, 0))
        self.combo_chunk = ctk.CTkComboBox(
            self.adv_content, values=["2000", "3500", "5000", "8000"], width=95
        )
        self.combo_chunk.set("3500")
        self.combo_chunk.grid(row=1, column=3, padx=(0, 12), pady=4, sticky="w")

        temp_label_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        temp_label_cell.grid(row=2, column=0, padx=(12, 4), pady=(4, 10), sticky="w")
        self.lbl_temp = ctk.CTkLabel(temp_label_cell, text="")
        self.lbl_temp.pack(side="left")
        self._add_info_icon(temp_label_cell, "tip_temp").pack(side="left", padx=(4, 0))
        self.combo_temp = ctk.CTkComboBox(
            self.adv_content, values=["0.0", "0.1", "0.2", "0.4"], width=95
        )
        self.combo_temp.set("0.0")
        self.combo_temp.grid(row=2, column=1, padx=(0, 8), pady=(4, 10), sticky="w")

        chunk_overlap_label_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        chunk_overlap_label_cell.grid(row=2, column=2, padx=(4, 4), pady=(4, 10), sticky="w")
        self.lbl_chunk_overlap = ctk.CTkLabel(chunk_overlap_label_cell, text="")
        self.lbl_chunk_overlap.pack(side="left")
        self._add_info_icon(
            chunk_overlap_label_cell, "tip_chunk_overlap"
        ).pack(side="left", padx=(4, 0))
        self.combo_chunk_overlap = ctk.CTkComboBox(
            self.adv_content,
            values=["0", "100", "150", "250", "400"],
            width=95,
        )
        self.combo_chunk_overlap.set("150")
        self.combo_chunk_overlap.grid(row=2, column=3, padx=(0, 12), pady=(4, 10), sticky="w")

        grouping_label_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        grouping_label_cell.grid(row=3, column=0, padx=(12, 4), pady=(0, 8), sticky="w")
        self.lbl_grouping_mode = ctk.CTkLabel(grouping_label_cell, text="")
        self.lbl_grouping_mode.pack(side="left")
        self._add_info_icon(grouping_label_cell, "tip_grouping_mode").pack(
            side="left", padx=(4, 0)
        )
        self.var_grouping_mode = ctk.StringVar(value="compact")
        self._grouping_mode_labels: dict[str, str] = {}
        self.combo_grouping_mode = ctk.CTkComboBox(
            self.adv_content,
            values=[],
            state="readonly",
            width=120,
            command=self._on_grouping_mode_change,
        )
        self.combo_grouping_mode.grid(
            row=3, column=1, padx=(0, 8), pady=(0, 8), sticky="w"
        )

        thinking_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        thinking_cell.grid(row=4, column=0, columnspan=4, padx=12, pady=(0, 8), sticky="w")
        self.var_thinking = ctk.BooleanVar(value=False)
        self.chk_think = ctk.CTkCheckBox(thinking_cell, text="", variable=self.var_thinking)
        self.chk_think.pack(side="left")
        self._add_info_icon(thinking_cell, "tip_think").pack(side="left", padx=(4, 0))

        self.cpu_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        self.cpu_cell.grid(row=5, column=0, columnspan=4, padx=12, pady=(0, 8), sticky="w")
        self.var_use_cpu = ctk.BooleanVar(value=False)
        self.chk_cpu_only = ctk.CTkSwitch(self.cpu_cell, text="", variable=self.var_use_cpu)
        self.chk_cpu_only.pack(side="left")
        self._add_info_icon(self.cpu_cell, "tip_cpu").pack(side="left", padx=(4, 0))

        timeout_label_cell = ctk.CTkFrame(self.adv_content, fg_color="transparent")
        timeout_label_cell.grid(row=6, column=0, padx=(12, 4), pady=(0, 10), sticky="w")
        self.lbl_timeout = ctk.CTkLabel(timeout_label_cell, text="")
        self.lbl_timeout.pack(side="left")
        self._add_info_icon(timeout_label_cell, "tip_timeout").pack(side="left", padx=(4, 0))
        self.slider_timeout = ctk.CTkSlider(
            self.adv_content,
            from_=0,
            to=1800,
            number_of_steps=1800,
            command=self._update_timeout_display,
        )
        self.slider_timeout.set(180)
        self.slider_timeout.grid(row=6, column=1, columnspan=2, padx=(0, 8), pady=(0, 10), sticky="ew")
        self.lbl_timeout_value = ctk.CTkLabel(self.adv_content, text="")
        self.lbl_timeout_value.grid(row=6, column=3, padx=(0, 12), pady=(0, 10), sticky="e")
        self._update_timeout_display(180)

        # 3c. PDF-Schwärzungsstil
        self.redaction_frame = ctk.CTkFrame(self.left_scroll)
        self.redaction_frame.pack(fill="x", padx=4, pady=5)

        redaction_header = ctk.CTkFrame(self.redaction_frame, fg_color="transparent")
        redaction_header.pack(fill="x", padx=12, pady=(8, 4))
        self.section_buttons["redaction"] = ctk.CTkButton(
            redaction_header,
            text="▶",
            width=24,
            height=24,
            command=lambda: self._toggle_section("redaction"),
        )
        self.section_buttons["redaction"].pack(side="left", padx=(0, 6))
        self.lbl_redaction_header = ctk.CTkLabel(
            redaction_header, text="", font=ctk.CTkFont(weight="bold")
        )
        self.lbl_redaction_header.pack(side="left")

        self.redaction_content = ctk.CTkFrame(self.redaction_frame, fg_color="transparent")
        self.section_contents["redaction"] = self.redaction_content
        self.lbl_redaction_style = ctk.CTkLabel(self.redaction_content, text="")
        self.lbl_redaction_style.grid(row=0, column=0, padx=12, pady=(4, 6), sticky="w")

        self.var_redaction_style = ctk.StringVar(value="black_white")
        self.redaction_style_buttons: dict[str, ctk.CTkRadioButton] = {}
        for row, style in enumerate(("black_white", "white_black", "black_only"), 1):
            radio = ctk.CTkRadioButton(
                self.redaction_content,
                text="",
                variable=self.var_redaction_style,
                value=style,
            )
            radio.grid(row=row, column=0, padx=12, pady=4, sticky="w")
            self.redaction_style_buttons[style] = radio

        # 4. Hinweis-Box für De-Anonymisierung
        self.restore_info_frame = ctk.CTkFrame(self.left_scroll)
        self.lbl_restore_title = ctk.CTkLabel(self.restore_info_frame, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_restore_title.pack(anchor="w", padx=12, pady=(10, 2))
        self.lbl_restore_text = ctk.CTkLabel(self.restore_info_frame, text="", justify="left", text_color="gray")
        self.lbl_restore_text.pack(anchor="w", padx=12, pady=(0, 10))

        # --- RECHTE SPALTE: EDITIERBARE JSON-TABELLE ---
        self.right_panel = ctk.CTkFrame(self.main_split)
        self.main_split.add(self.right_panel, minsize=420, stretch="always")
        self.right_panel.columnconfigure(0, weight=1)
        self.right_panel.rowconfigure(3, weight=1)

        tbl_top = ctk.CTkFrame(self.right_panel, fg_color="transparent")
        tbl_top.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 4))

        self.lbl_tbl_header = ctk.CTkLabel(tbl_top, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_tbl_header.pack(side="left")

        self.btn_add_row = ctk.CTkButton(
            tbl_top, text="", width=125, height=26, command=lambda: self.add_table_row("", "")
        )
        self.btn_add_row.pack(side="right")

        self.btn_load_json_tbl = ctk.CTkButton(
            tbl_top, text="", width=100, height=26, fg_color="gray35", hover_color="gray25",
            command=self.load_json_into_table
        )
        self.btn_load_json_tbl.pack(side="right", padx=(0, 6))

        tbl_filter_bar = ctk.CTkFrame(self.right_panel, fg_color="transparent")
        tbl_filter_bar.grid(row=1, column=0, sticky="ew", padx=12, pady=(2, 4))
        tbl_filter_bar.columnconfigure(0, weight=1)

        self.entry_tbl_filter = ctk.CTkEntry(tbl_filter_bar, placeholder_text="")
        self.entry_tbl_filter.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        self.entry_tbl_filter.bind(
            "<KeyRelease>", lambda _event: self._apply_table_filter_and_sort()
        )

        self.lbl_tbl_sort = ctk.CTkLabel(tbl_filter_bar, text="")
        self.lbl_tbl_sort.grid(row=0, column=1, padx=(0, 6))
        self.combo_tbl_sort = ctk.CTkComboBox(
            tbl_filter_bar,
            values=[],
            state="readonly",
            width=180,
            command=lambda _value: self._apply_table_filter_and_sort(),
        )
        self.combo_tbl_sort.grid(row=0, column=2, sticky="e")

        # Spaltenköpfe
        col_head = ctk.CTkFrame(self.right_panel, fg_color="transparent")
        col_head.grid(row=2, column=0, sticky="ew", padx=16, pady=(2, 2))
        col_head.columnconfigure(0, weight=3)
        col_head.columnconfigure(1, weight=2)
        col_head.columnconfigure(2, weight=2)

        self.lbl_col_orig = ctk.CTkLabel(col_head, text="", font=ctk.CTkFont(size=12, weight="bold"), text_color="gray")
        self.lbl_col_orig.grid(row=0, column=0, sticky="w", padx=(2, 4))

        self.lbl_col_repl = ctk.CTkLabel(col_head, text="", font=ctk.CTkFont(size=12, weight="bold"), text_color="gray")
        self.lbl_col_repl.grid(row=0, column=1, sticky="w", padx=(4, 28))

        self.lbl_col_location = ctk.CTkLabel(
            col_head, text="", font=ctk.CTkFont(size=12, weight="bold"), text_color="gray"
        )
        self.lbl_col_location.grid(row=0, column=2, sticky="w", padx=(4, 4))

        # Scrollbarer Tabellenkörper
        self.table_scroll = ctk.CTkScrollableFrame(self.right_panel)
        self.table_scroll.grid(row=3, column=0, sticky="nsew", padx=10, pady=(0, 8))
        self.table_scroll.columnconfigure(0, weight=1)

        self._tbl_empty_message_key = "tbl_empty"
        self.lbl_tbl_empty = ctk.CTkLabel(
            self.table_scroll, text="", text_color="gray", justify="center"
        )
        self.lbl_tbl_empty.pack(pady=40)

        # Schritt 2 Button direkt unter der Tabelle
        self.btn_apply = ctk.CTkButton(
            self.right_panel,
            text="",
            command=self.start_apply_mapping,
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#15803D",
            hover_color="#166534",
            state="disabled",
        )
        self.btn_apply.grid(row=4, column=0, sticky="ew", padx=12, pady=(0, 12))

        # --- BOTTOM-LEISTE (Schritt 1 Start + Abbrechen + Fortschritt) ---
        self.bottom_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.bottom_frame.pack(side="bottom", fill="x", padx=25, pady=(4, 12))

        self.action_frame = ctk.CTkFrame(self.bottom_frame, fg_color="transparent")
        self.action_frame.pack(fill="x", pady=(2, 6))
        self.action_frame.columnconfigure(0, weight=1)

        self.btn_start = ctk.CTkButton(
            self.action_frame, text="", command=self.start_processing,
            height=40, font=ctk.CTkFont(size=14, weight="bold"), state="disabled"
        )
        self.btn_start.grid(row=0, column=0, sticky="ew", padx=(0, 4))

        self.btn_cancel = ctk.CTkButton(
            self.action_frame, text="", command=self.cancel_processing,
            height=40, width=130, fg_color="#B91C1C", hover_color="#991B1B", state="disabled"
        )
        self.btn_cancel.grid(row=0, column=1, sticky="ew", padx=(4, 0))

        self.progress = ctk.CTkProgressBar(self.bottom_frame)
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(2, 4))

        self.lbl_status = ctk.CTkLabel(self.bottom_frame, text="", text_color="gray")
        self.lbl_status.pack()

        self.apply_language()
        self._update_image_selection_button_state()
        self._load_settings()
        self.after(100, lambda: self.main_split.sash_place(0, 560, 0))
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # --- TABELLEN-HILFSMETHODEN ---
    def _refresh_grouping_mode_options(self):
        tr = self.t()
        options = (
            (tr["grouping_compact"], "compact"),
            (tr["grouping_grouped"], "grouped"),
            (tr["grouping_separate"], "separate"),
        )
        self._grouping_mode_labels = {
            label: mode for label, mode in options
        }
        self.combo_grouping_mode.configure(values=list(self._grouping_mode_labels))
        selected_label = next(
            label for label, mode in options if mode == self.var_grouping_mode.get()
        )
        self.combo_grouping_mode.set(selected_label)

    def _on_grouping_mode_change(self, selected_label: str):
        mode = self._grouping_mode_labels.get(selected_label)
        if mode is not None:
            self.var_grouping_mode.set(mode)

    def _load_settings(self):
        settings = {}
        try:
            if CONFIG_PATH.exists():
                loaded_settings = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
                if isinstance(loaded_settings, dict):
                    settings = loaded_settings
                else:
                    raise ValueError("config.json must contain a JSON object.")
        except (OSError, UnicodeError, ValueError) as exc:
            messagebox.showwarning(
                self.t()["dlg_err_title"],
                self.t()["dlg_err_msg"].format(err=f"config.json: {exc}"),
            )

        supported_languages = set(LANGUAGES.values())
        configured_language = settings.get("lang_code")
        if isinstance(configured_language, str) and configured_language in supported_languages:
            self.lang_code = configured_language
        language_name = next(
            (name for name, code in LANGUAGES.items() if code == self.lang_code),
            "Deutsch",
        )
        self.combo_lang.set(language_name)
        self.apply_language()

        grouping_mode = settings.get("grouping_mode")
        if isinstance(grouping_mode, str) and grouping_mode in {
            "compact",
            "grouped",
            "separate",
        }:
            self.var_grouping_mode.set(grouping_mode)
            self._refresh_grouping_mode_options()

        provider = settings.get("provider")
        if not isinstance(provider, str) or provider not in PROVIDERS:
            provider = self.combo_provider.get()
        self.combo_provider.set(provider)

        configured_url = settings.get("base_url")
        base_url = (
            configured_url.strip()
            if isinstance(configured_url, str) and configured_url.strip()
            else PROVIDERS[provider]["default_url"]
        )
        self.entry_url.delete(0, "end")
        self.entry_url.insert(0, base_url)

        model = settings.get("model")
        preferred_model = model.strip() if isinstance(model, str) and model.strip() else None
        if preferred_model:
            self.combo_model.set(preferred_model)
        self.on_provider_change(
            provider,
            preserve_settings=True,
            preferred_model=preferred_model,
        )

        combo_settings = (
            ("num_ctx", self.combo_ctx, {"2048", "4096", "8192", "16384", "32768"}),
            ("chunk_size", self.combo_chunk, {"2000", "3500", "5000", "8000"}),
            ("chunk_overlap", self.combo_chunk_overlap, {"0", "100", "150", "250", "400"}),
            ("temperature", self.combo_temp, {"0.0", "0.1", "0.2", "0.4"}),
        )
        for key, combo, allowed_values in combo_settings:
            value = settings.get(key)
            if isinstance(value, (str, int, float)) and not isinstance(value, bool):
                value = str(value)
                if value in allowed_values:
                    combo.set(value)

        boolean_settings = (
            ("enable_thinking", self.var_thinking),
            ("use_cpu", self.var_use_cpu),
            ("remove_images", self.var_remove_imgs),
            ("remove_watermarks", self.var_remove_watermarks),
            ("remove_metadata", self.var_remove_metadata),
        )
        for key, variable in boolean_settings:
            value = settings.get(key)
            if isinstance(value, bool):
                variable.set(value)

        configured_timeout = settings.get("timeout")
        if (
            isinstance(configured_timeout, (int, float))
            and not isinstance(configured_timeout, bool)
        ):
            timeout = min(1800, max(0, int(round(configured_timeout))))
            self.slider_timeout.set(timeout)
            self._update_timeout_display(timeout)

        redaction_style = settings.get("redaction_style")
        if isinstance(redaction_style, str) and redaction_style in {
            "black_white",
            "white_black",
            "black_only",
        }:
            self.var_redaction_style.set(redaction_style)

        categories = settings.get("categories")
        if isinstance(categories, dict):
            for key, variable in self.category_vars.items():
                value = categories.get(key)
                if isinstance(value, bool):
                    variable.set(value)

        window_geometry = settings.get("window_geometry")
        if isinstance(window_geometry, str) and window_geometry.strip():
            try:
                self.geometry(window_geometry)
            except tk.TclError:
                pass

        self._update_start_button_state()
        self._update_apply_button_state()
        self._update_image_selection_button_state()

    def _save_settings(self):
        settings = {
            "lang_code": self.lang_code,
            "provider": self.combo_provider.get(),
            "base_url": self.entry_url.get().strip(),
            "model": self.combo_model.get(),
            "num_ctx": self.combo_ctx.get(),
            "chunk_size": self.combo_chunk.get(),
            "chunk_overlap": self.combo_chunk_overlap.get(),
            "grouping_mode": self.var_grouping_mode.get(),
            "temperature": self.combo_temp.get(),
            "enable_thinking": self.var_thinking.get(),
            "use_cpu": self.var_use_cpu.get(),
            "timeout": int(round(self.slider_timeout.get())),
            "remove_images": self.var_remove_imgs.get(),
            "remove_watermarks": self.var_remove_watermarks.get(),
            "remove_metadata": self.var_remove_metadata.get(),
            "redaction_style": self.var_redaction_style.get(),
            "categories": {
                key: variable.get() for key, variable in self.category_vars.items()
            },
            "window_geometry": self.geometry(),
        }
        try:
            CONFIG_PATH.write_text(
                json.dumps(settings, indent=2, ensure_ascii=False),
                encoding="utf-8",
            )
        except (OSError, TypeError, ValueError) as exc:
            messagebox.showerror(
                self.t()["dlg_err_title"],
                self.t()["dlg_err_msg"].format(err=f"config.json: {exc}"),
            )

    def _on_close(self):
        self._save_settings()
        self.destroy()

    def load_json_into_table(self):
        tr = self.t()
        path = filedialog.askopenfilename(
            title=tr["btn_load_json"],
            filetypes=[("JSON", "*.json")]
        )
        if not path:
            return
        chosen = Path(path)
        try:
            loaded_map = json.loads(chosen.read_text(encoding="utf-8"))
            if not isinstance(loaded_map, dict):
                raise ValueError("JSON root must be an object (key -> placeholder).")
            self.selected_json = chosen
            self.lbl_json.configure(text=chosen.name)
            self.populate_table(loaded_map, analyzed=True)
            self.lbl_status.configure(
                text=tr["status_json_loaded"].format(filename=chosen.name, count=len(loaded_map)),
                text_color="gray",
            )
            self._update_start_button_state()
        except Exception as e:
            messagebox.showerror(tr["dlg_err_title"], tr["dlg_err_msg"].format(err=str(e)))

    def clear_table(self):
        for row_frame, _, _, _ in self.table_rows:
            row_frame.destroy()
        self.table_rows.clear()
        self._table_row_order.clear()
        self._next_table_row_order = 0
        self._tbl_empty_message_key = "tbl_empty"
        self.entry_tbl_filter.delete(0, "end")
        self.combo_tbl_sort.set(self.t()["tbl_sort_default"])
        self._apply_table_filter_and_sort()
        self._update_apply_button_state()

    def populate_table(
        self,
        mapping: dict[str, str],
        analyzed: bool = False,
        locations: dict[str, list[str]] | None = None,
    ):
        for row_frame, _, _, _ in self.table_rows:
            row_frame.destroy()
        self.table_rows.clear()
        self._table_row_order.clear()
        self._next_table_row_order = 0
        self._tbl_empty_message_key = (
            "tbl_no_matches" if analyzed and not mapping else "tbl_empty"
        )

        for orig, repl in mapping.items():
            self.add_table_row(
                orig,
                repl,
                self._format_locations((locations or {}).get(orig, [])),
                update_state=False,
            )

        self._apply_table_filter_and_sort()
        self.table_scroll._parent_canvas.yview_moveto(0.0)
        self._update_apply_button_state()

    @staticmethod
    def _format_locations(locations: list[str]) -> str:
        if not locations:
            return "–"

        shown = locations[:3]
        if all(location.startswith("S. ") for location in shown):
            display = "S. " + ", ".join(location[3:] for location in shown)
        elif all(location.startswith("Block ") for location in shown):
            display = "Block " + ", ".join(location[6:] for location in shown)
        else:
            display = ", ".join(shown)
        if len(locations) > 3:
            display += f" (+{len(locations) - 3})"
        return display

    def add_table_row(
        self,
        orig: str = "",
        repl: str = "",
        location: str = "–",
        update_state: bool = True,
    ):
        if self.lbl_tbl_empty.winfo_ismapped():
            self.lbl_tbl_empty.pack_forget()

        row_frame = ctk.CTkFrame(self.table_scroll, fg_color="transparent")
        row_frame.pack(fill="x", pady=2)
        row_frame.columnconfigure(0, weight=3)
        row_frame.columnconfigure(1, weight=2)
        row_frame.columnconfigure(2, weight=2)

        entry_orig = ctk.CTkEntry(row_frame)
        entry_orig.insert(0, orig)
        entry_orig.grid(row=0, column=0, sticky="ew", padx=(0, 4))

        entry_repl = ctk.CTkEntry(row_frame)
        entry_repl.insert(0, repl)
        entry_repl.grid(row=0, column=1, sticky="ew", padx=(0, 4))

        lbl_location = ctk.CTkLabel(
            row_frame,
            text=location,
            anchor="w",
            width=90,
            text_color="gray",
        )
        lbl_location.grid(row=0, column=2, sticky="ew", padx=(4, 4))

        btn_del = ctk.CTkButton(
            row_frame, text="✕", width=28, height=28,
            fg_color="gray30", hover_color="#B91C1C",
            command=lambda rf=row_frame: self.remove_table_row(rf),
        )
        btn_del.grid(row=0, column=3)

        self.table_rows.append((row_frame, entry_orig, entry_repl, lbl_location))
        self._table_row_order[row_frame] = self._next_table_row_order
        self._next_table_row_order += 1
        if update_state:
            self._apply_table_filter_and_sort()
            self._update_apply_button_state()

    def remove_table_row(self, row_frame: ctk.CTkFrame):
        for idx, (rf, eo, er, _) in enumerate(self.table_rows):
            if rf == row_frame:
                rf.destroy()
                self.table_rows.pop(idx)
                self._table_row_order.pop(rf, None)
                break
        self._apply_table_filter_and_sort()
        self._update_apply_button_state()

    def _apply_table_filter_and_sort(self):
        sort_options = {
            self.t()["tbl_sort_default"]: "default",
            self.t()["tbl_sort_orig_az"]: "orig_az",
            self.t()["tbl_sort_orig_za"]: "orig_za",
            self.t()["tbl_sort_repl_az"]: "repl_az",
        }
        sort_mode = sort_options.get(self.combo_tbl_sort.get(), "default")
        self.table_rows.sort(key=lambda row: self._table_row_order[row[0]])

        sort_keys = {
            "orig_az": (lambda row: row[1].get().casefold(), False),
            "orig_za": (lambda row: row[1].get().casefold(), True),
            "repl_az": (lambda row: row[2].get().casefold(), False),
        }
        if sort_mode in sort_keys:
            sort_key, reverse = sort_keys[sort_mode]
            self.table_rows.sort(key=sort_key, reverse=reverse)

        search_term = self.entry_tbl_filter.get().casefold()
        visible_rows = []
        for row_frame, entry_orig, entry_repl, _ in self.table_rows:
            row_frame.pack_forget()
            if (
                not search_term
                or search_term in entry_orig.get().casefold()
                or search_term in entry_repl.get().casefold()
            ):
                visible_rows.append(row_frame)
                row_frame.pack(fill="x", pady=2)

        if not self.table_rows:
            self.lbl_tbl_empty.configure(text=self.t()[self._tbl_empty_message_key])
            self.lbl_tbl_empty.pack(pady=40)
        elif not visible_rows:
            self.lbl_tbl_empty.configure(text=self.t()["tbl_filter_no_results"])
            self.lbl_tbl_empty.pack(pady=40)
        else:
            self.lbl_tbl_empty.pack_forget()

        self.table_scroll.update_idletasks()
        self.table_scroll._parent_canvas.configure(
            scrollregion=self.table_scroll._parent_canvas.bbox("all")
        )

    def collect_table_mapping(self) -> dict[str, str]:
        mapping: dict[str, str] = {}
        rows_in_insertion_order = sorted(
            self.table_rows, key=lambda row: self._table_row_order[row[0]]
        )
        for _, entry_orig, entry_repl, _ in rows_in_insertion_order:
            orig = entry_orig.get().strip()
            repl = entry_repl.get().strip()
            if orig and repl:
                mapping[orig] = repl
        return mapping

    # --- SPRACHE & MODUS ---
    def t(self) -> dict:
        return TRANSLATIONS.get(self.lang_code, TRANSLATIONS["de"])

    def on_language_change(self, selected_lang_name: str):
        self.lang_code = LANGUAGES.get(selected_lang_name, "de")
        self.apply_language()

    def apply_language(self):
        tr = self.t()
        self.title(tr["app_title"])
        self.lbl_lang.configure(text=tr["lang_label"])
        self.header.configure(text=tr["header"])
        self.sub.configure(text=tr["sub"])

        self.mode_switch.configure(values=[tr["mode_anon"], tr["mode_restore"]])
        self.mode_switch.set(tr["mode_anon"] if self.current_mode == "anon" else tr["mode_restore"])

        self.btn_browse.configure(text=tr["btn_doc"])
        if self.selected_file is None:
            self.lbl_file.configure(text=tr["no_doc"])

        self.btn_browse_json.configure(text=tr["btn_json"])
        if self.selected_json is None:
            self.lbl_json.configure(text=tr["no_json"])

        self.lbl_cat_header.configure(text=tr["cat_header"])
        self.btn_all.configure(text=tr["btn_all"])
        self.btn_none.configure(text=tr["btn_none"])
        self.chk_imgs.configure(text=tr["chk_imgs"])
        self.btn_select_images.configure(text=tr["btn_select_images"])
        self.chk_watermarks.configure(text=tr["chk_watermarks"])
        self.chk_metadata.configure(text=tr["chk_metadata"])

        for key, chk in self.category_checks.items():
            chk.configure(text=tr["categories"][key]["label"])

        self.lbl_ai_header.configure(text=tr["ai_header"])
        self.lbl_provider.configure(text=tr["lbl_provider"])
        self.lbl_model.configure(text=tr["lbl_model"])
        self.lbl_url.configure(text=tr["lbl_url"])
        self.lbl_key.configure(text=tr["lbl_key"])

        self.lbl_adv_header.configure(text=tr["adv_header"])
        self.lbl_ctx.configure(text=tr["lbl_ctx"])
        self.lbl_chunk.configure(text=tr["lbl_chunk"])
        self.lbl_chunk_overlap.configure(text=tr["lbl_chunk_overlap"])
        self.lbl_grouping_mode.configure(text=tr["lbl_grouping_mode"])
        self._refresh_grouping_mode_options()
        self.lbl_temp.configure(text=tr["lbl_temp"])
        self.chk_think.configure(text=tr["chk_think"])
        self.chk_cpu_only.configure(text=tr["chk_cpu_only"])
        self.lbl_timeout.configure(text=tr["lbl_timeout"])
        self.lbl_redaction_header.configure(text=tr["redaction_header"])
        self.lbl_redaction_style.configure(text=tr["lbl_redaction_style"])
        for style, button in self.redaction_style_buttons.items():
            button.configure(text=tr[f"redaction_style_{style}"])
        self._update_timeout_display(self.slider_timeout.get())

        self.lbl_tbl_header.configure(text=tr["tbl_header"])
        self.btn_add_row.configure(text=tr["btn_add_row"])
        self.lbl_col_orig.configure(text=tr["tbl_col_orig"])
        self.lbl_col_repl.configure(text=tr["tbl_col_repl"])
        self.lbl_col_location.configure(text=tr["tbl_col_location"])
        self.entry_tbl_filter.configure(placeholder_text=tr["tbl_filter_placeholder"])
        self.lbl_tbl_sort.configure(text=tr["tbl_sort_label"])
        selected_sort_mode = self._table_sort_modes.get(
            self.combo_tbl_sort.get(), "default"
        )
        sort_options = (
            (tr["tbl_sort_default"], "default"),
            (tr["tbl_sort_orig_az"], "orig_az"),
            (tr["tbl_sort_orig_za"], "orig_za"),
            (tr["tbl_sort_repl_az"], "repl_az"),
        )
        self._table_sort_modes = {
            label: mode for label, mode in sort_options
        }
        self.combo_tbl_sort.configure(values=list(self._table_sort_modes))
        self.combo_tbl_sort.set(
            next(
                label for label, mode in sort_options
                if mode == selected_sort_mode
            )
        )
        self.btn_apply.configure(text=tr["btn_apply"])
        self._apply_table_filter_and_sort()

        self.lbl_restore_title.configure(text=tr["restore_title"])
        self.lbl_restore_text.configure(text=tr["restore_text"])

        self.btn_cancel.configure(text=tr["btn_cancel"])
        self.lbl_status.configure(text=tr["status_ready"] if self.selected_file is None else tr["status_ready_start"])
        self.btn_load_json_tbl.configure(text=tr["btn_load_json"])
        for tooltip in self._tooltips:
            tooltip.refresh_text()
        self._update_start_button_state()

    def _add_info_icon(self, parent, tooltip_key: str):
        icon = ctk.CTkLabel(
            parent,
            text="ⓘ",
            width=14,
            height=14,
            text_color="gray",
            font=ctk.CTkFont(size=11),
            cursor="hand2",
        )
        self._tooltips.append(
            CTkToolTip(icon, lambda key=tooltip_key: self.t()[key])
        )
        return icon

    def on_mode_change(self, selected_label: str):
        tr = self.t()
        self.current_mode = "anon" if selected_label == tr["mode_anon"] else "restore"
        self.progress.set(0)
        self.lbl_status.configure(text=tr["status_ready"], text_color="gray")

        if self.current_mode == "anon":
            self.row_json.pack_forget()
            self.restore_info_frame.pack_forget()
            self.cat_frame.pack(fill="x", padx=4, pady=5)
            self.ai_frame.pack(fill="x", padx=4, pady=5)
            self.adv_frame.pack(fill="x", padx=4, pady=5)
            self.redaction_frame.pack(fill="x", padx=4, pady=5)
            if str(self.right_panel) not in self.main_split.panes():
                self.main_split.add(self.right_panel, minsize=420, stretch="always")
        else:
            self.cat_frame.pack_forget()
            self.ai_frame.pack_forget()
            self.adv_frame.pack_forget()
            self.redaction_frame.pack_forget()
            if str(self.right_panel) in self.main_split.panes():
                self.main_split.forget(self.right_panel)
            self.row_json.pack(fill="x", padx=12, pady=(0, 8))
            self.restore_info_frame.pack(fill="x", padx=4, pady=5)

        self._update_start_button_state()
        self._update_apply_button_state()
        self._update_image_selection_button_state()

    def open_image_selection(self):
        if self.selected_file is None:
            return
        tr = self.t()
        try:
            images = extract_document_images(self.selected_file)
        except Exception as e:
            messagebox.showerror(tr["dlg_err_title"], tr["dlg_err_msg"].format(err=str(e)))
            return
        if not images:
            messagebox.showinfo(tr["image_gallery_title"], tr["no_images_found"])
            return

        try:
            thumbnails = []
            for image in images:
                with Image.open(BytesIO(image["bytes"])) as source_image:
                    source_image.load()
                    thumbnail = source_image.copy()
                thumbnail.thumbnail((120, 120), Image.Resampling.LANCZOS)
                thumbnail = thumbnail.convert("RGBA")
                thumbnails.append((image, ctk.CTkImage(
                    light_image=thumbnail,
                    dark_image=thumbnail,
                    size=thumbnail.size,
                )))
        except Exception as e:
            messagebox.showerror(tr["dlg_err_title"], tr["dlg_err_msg"].format(err=str(e)))
            return

        window = ctk.CTkToplevel(self)
        window.title(tr["image_gallery_title"])
        window.geometry("760x620")
        window.minsize(540, 420)
        window.transient(self)

        content = ctk.CTkFrame(window, fg_color="transparent")
        content.pack(fill="both", expand=True, padx=12, pady=12)

        toolbar = ctk.CTkFrame(content, fg_color="transparent")
        toolbar.pack(fill="x", pady=(0, 8))

        selection_vars: dict[str, ctk.BooleanVar] = {}
        window._gallery_images = [thumbnail for _, thumbnail in thumbnails]

        def set_all_selected(value: bool):
            for selection_var in selection_vars.values():
                selection_var.set(value)

        ctk.CTkButton(
            toolbar,
            text=tr["image_select_all"],
            command=lambda: set_all_selected(True),
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            toolbar,
            text=tr["image_select_none"],
            command=lambda: set_all_selected(False),
        ).pack(side="left")

        gallery = ctk.CTkScrollableFrame(content)
        gallery.pack(fill="both", expand=True, pady=(0, 8))
        for column in range(3):
            gallery.grid_columnconfigure(column, weight=1)

        for index, (image, thumbnail) in enumerate(thumbnails):
            card = ctk.CTkFrame(gallery)
            card.grid(row=index // 3, column=index % 3, padx=6, pady=6, sticky="nsew")

            ctk.CTkLabel(card, text="", image=thumbnail).pack(padx=8, pady=(8, 4))
            ctk.CTkLabel(
                card,
                text=image["label"],
                wraplength=190,
                justify="center",
            ).pack(fill="x", padx=6, pady=4)

            selected_before = self.selected_images_to_remove
            selection_var = ctk.BooleanVar(
                value=selected_before is None or image["id"] in selected_before
            )
            selection_vars[image["id"]] = selection_var
            ctk.CTkCheckBox(
                card,
                text=tr["image_delete"],
                variable=selection_var,
            ).pack(padx=6, pady=(4, 8))

        def apply_image_selection():
            self.selected_images_to_remove = {
                image_id for image_id, selection_var in selection_vars.items()
                if selection_var.get()
            }
            window.destroy()

        ctk.CTkButton(
            content,
            text=tr["image_apply"],
            command=apply_image_selection,
        ).pack(fill="x")
        window.grab_set()

    def _update_start_button_state(self):
        if self.current_mode == "anon":
            has_ai_categories = any(var.get() for var in self.category_vars.values())
            has_document_options = (
                self.var_remove_imgs.get()
                or self.var_remove_watermarks.get()
                or self.var_remove_metadata.get()
            )
            ready = self.selected_file is not None and (has_ai_categories or has_document_options)
            text = self.t()["btn_analyze"] if has_ai_categories else self.t()["btn_clean"]
        else:
            ready = self.selected_file is not None and self.selected_json is not None
            text = self.t()["btn_start_restore"]
        self.btn_start.configure(text=text, state="normal" if ready else "disabled")

    def _update_apply_button_state(self):
        ready = (
                self.current_mode == "anon"
                and self.selected_file is not None
                and (
                    len(self.table_rows) > 0
                    or self.var_remove_imgs.get()
                    or self.var_remove_watermarks.get()
                    or self.var_remove_metadata.get()
                )
        )
        self.btn_apply.configure(state="normal" if ready else "disabled")

    def _toggle_all_categories(self, state: bool):
        for var in self.category_vars.values():
            var.set(state)
        self.var_remove_imgs.set(state)
        self.var_remove_watermarks.set(state)
        self.var_remove_metadata.set(state)
        self._update_start_button_state()
        self._update_apply_button_state()
        self._update_image_selection_button_state()

    def _on_document_options_change(self):
        self._update_start_button_state()
        self._update_apply_button_state()
        self._update_image_selection_button_state()

    def _update_image_selection_button_state(self):
        enabled = (
            self.selected_file is not None
            and self.var_remove_imgs.get()
            and not self.processing_busy
        )
        self.btn_select_images.configure(state="normal" if enabled else "disabled")

    def _toggle_section(self, section: str):
        expanded = not self.section_expanded[section]
        self.section_expanded[section] = expanded

        if expanded:
            pack_options = {
                "categories": {"fill": "x", "padx": 12, "pady": (4, 10)},
                "ai": {"fill": "x"},
                "advanced": {"fill": "x"},
                "redaction": {"fill": "x"},
            }
            self.section_contents[section].pack(**pack_options[section])
            if section == "categories":
                self.btn_none.pack(side="right", padx=(6, 0))
                self.btn_all.pack(side="right")
        else:
            self.section_contents[section].pack_forget()
            if section == "categories":
                self.btn_all.pack_forget()
                self.btn_none.pack_forget()

        self.section_buttons[section].configure(text="▼" if expanded else "▶")

    def on_provider_change(
        self,
        selected_provider: str,
        preserve_settings: bool = False,
        preferred_model: str | None = None,
    ):
        cfg = PROVIDERS[selected_provider]
        if not preserve_settings:
            self.entry_url.delete(0, "end")
            self.entry_url.insert(0, cfg["default_url"])

        if selected_provider == "Ollama (Lokal)":
            self.cpu_cell.grid()
        else:
            self.cpu_cell.grid_remove()

        if cfg["requires_key"]:
            self.lbl_key.grid(row=4, column=0, padx=12, pady=(5, 10), sticky="w")
            self.entry_key.grid(row=4, column=1, columnspan=2, padx=(0, 12), pady=(5, 10), sticky="ew")
        else:
            self.lbl_key.grid_forget()
            self.entry_key.grid_forget()

        self.refresh_models(preferred_model=preferred_model)

    def _update_timeout_display(self, value: float):
        timeout = int(round(value))
        if timeout == 0:
            text = self.t()["timeout_unlimited"]
        else:
            text = self.t()["timeout_seconds"].format(value=timeout)
        self.lbl_timeout_value.configure(text=text)

    def refresh_models(self, preferred_model: str | None = None):
        provider = self.combo_provider.get()
        base_url = self.entry_url.get().strip()
        api_key = self.entry_key.get().strip()
        self.btn_refresh.configure(state="disabled")
        self.combo_model.configure(values=[self.t()["status_loading_models"]])

        def worker():
            models = fetch_available_models(provider, base_url, api_key)
            self.after(0, lambda: self._apply_model_list(models, preferred_model))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_model_list(
        self, models: list[str], preferred_model: str | None = None
    ):
        self.combo_model.configure(values=models)
        if preferred_model:
            self.combo_model.set(preferred_model)
        elif models:
            self.combo_model.set(models[0])
        self.btn_refresh.configure(state="normal")

    def select_file(self):
        tr = self.t()
        path = filedialog.askopenfilename(
            title=tr["btn_doc"],
            filetypes=[("Documents", "*.docx *.pdf"), ("Word", "*.docx"), ("PDF", "*.pdf")]
        )
        if path:
            chosen = Path(path)
            self.selected_file = chosen
            self.selected_images_to_remove = None
            self.lbl_file.configure(text=chosen.name)
            self.lbl_status.configure(text=tr["status_ready_start"], text_color="gray")
            self.progress.set(0)

            clean_stem = chosen.stem.removesuffix("_anonymisiert")
            auto_json = chosen.with_name(f"{clean_stem}_ersetzungen.json")
            if auto_json.exists():
                self.selected_json = auto_json
                self.lbl_json.configure(text=auto_json.name)
                try:
                    existing_map = json.loads(auto_json.read_text(encoding="utf-8"))
                    self.populate_table(existing_map, analyzed=True)
                except Exception:
                    self.clear_table()
            else:
                self.selected_json = None
                self.lbl_json.configure(text=tr["no_json"])
                self.clear_table()

            self._update_start_button_state()
            self._update_apply_button_state()
            self._update_image_selection_button_state()

    def select_json(self):
        path = filedialog.askopenfilename(
            title=self.t()["btn_json"],
            filetypes=[("JSON", "*.json")]
        )
        if path:
            chosen = Path(path)
            self.selected_json = chosen
            self.lbl_json.configure(text=chosen.name)
            self._update_start_button_state()

    def update_progress(self, value: float, text: str):
        if self.cancel_event is not None and self.cancel_event.is_set():
            return
        self.after(0, lambda: self.progress.set(value))
        self.after(0, lambda: self.lbl_status.configure(text=text))

    # --- SCHRITT 1: KI-ANALYSE STARTEN ---
    def start_processing(self):
        if not self.selected_file:
            return
        tr = self.t()

        if self.current_mode == "anon":
            selected_cats = [k for k, var in self.category_vars.items() if var.get()]
            if (
                not selected_cats
                and not self.var_remove_imgs.get()
                and not self.var_remove_watermarks.get()
                and not self.var_remove_metadata.get()
            ):
                messagebox.showwarning(tr["dlg_no_sel_title"], tr["dlg_no_sel_msg"])
                return
            if not selected_cats:
                self.start_apply_mapping(use_table=False)
                return
            # Das hat gefehlt: KI-Analyse im Hintergrund-Thread starten
            cancel_event = threading.Event()
            self.cancel_event = cancel_event
            self._set_buttons_busy(True)
            threading.Thread(
                target=self._run_analysis, args=(selected_cats, cancel_event), daemon=True
            ).start()
        else:
            if not self.selected_json:
                messagebox.showwarning(tr["dlg_no_json_title"], tr["dlg_no_json_msg"])
                return
            cancel_event = threading.Event()
            self.cancel_event = cancel_event
            self._set_buttons_busy(True)
            threading.Thread(target=self._run_deanonymize, args=(cancel_event,), daemon=True).start()

    # --- SCHRITT 2: TABELLE AUF DOKUMENT ANWENDEN ---
    def start_apply_mapping(self, use_table: bool = True):
        if not self.selected_file:
            return
        mapping = self.collect_table_mapping() if use_table else {}
        cancel_event = threading.Event()
        self.cancel_event = cancel_event
        self._set_buttons_busy(True)
        threading.Thread(
            target=self._run_apply, args=(mapping, cancel_event), daemon=True
        ).start()

    def cancel_processing(self):
        if self.cancel_event is None:
            return
        self.cancel_event.set()
        self.btn_cancel.configure(state="disabled")
        self.lbl_status.configure(text=self.t()["status_cancelling"])

    def _run_analysis(self, selected_cats: list[str], cancel_event: threading.Event):
        if self.selected_file is None:
            return
        tr = self.t()
        try:
            res = analyze_document(
                file_path=self.selected_file,
                provider=self.combo_provider.get(),
                base_url=self.entry_url.get().strip(),
                model_name=self.combo_model.get().strip(),
                api_key=self.entry_key.get().strip(),
                enabled_categories=selected_cats,
                lang_code=self.lang_code,
                progress_callback=self.update_progress,
                cancel_event=cancel_event,
                num_ctx=int(self.combo_ctx.get() or 4096),
                enable_thinking=self.var_thinking.get(),
                temperature=float(self.combo_temp.get() or 0.0),
                chunk_size=int(self.combo_chunk.get() or 3500),
                chunk_overlap=int(self.combo_chunk_overlap.get() or 0),
                grouping_mode=self.var_grouping_mode.get(),
                use_cpu=self.var_use_cpu.get(),
                timeout=int(self.slider_timeout.get()) or None,
            )
            log_path: Path | None = res["log_path"]
            mapping: dict[str, str] = res.get("mapping", {})
            locations: dict[str, list[str]] = res.get("locations", {})
            self.after(
                0,
                lambda lp=log_path, mp=mapping, loc=locations: self._on_analysis_done(
                    lp, mp, loc
                ),
            )
        except OperationCancelled:
            self.after(0, self._on_cancelled)
        except NoTextLayerError:
            self.after(0, self._on_no_text_layer)
        except Exception as e:
            err_msg = str(e)
            self.after(0, lambda: messagebox.showerror(tr["dlg_err_title"], tr["dlg_err_msg"].format(err=err_msg)))
            self.after(0, lambda: self._set_buttons_busy(False))

    def _on_analysis_done(
        self,
        log_path: Path | None,
        fallback_mapping: dict[str, str],
        locations: dict[str, list[str]] | None = None,
    ):
        mapping = fallback_mapping
        if log_path is not None and log_path.exists():
            try:
                mapping = json.loads(log_path.read_text(encoding="utf-8"))
            except Exception:
                pass

        self.selected_json = log_path if log_path is not None and log_path.exists() else None
        self.lbl_json.configure(
            text=self.selected_json.name if self.selected_json is not None else self.t()["no_json"]
        )
        self.populate_table(mapping, analyzed=True, locations=locations)

        # Erzwingt sofortiges Neuzeichnen der Scroll-Fläche im CTkScrollableFrame
        self.table_scroll.update_idletasks()
        try:
            self.table_scroll._parent_canvas.configure(
                scrollregion=self.table_scroll._parent_canvas.bbox("all")
            )
            self.table_scroll._parent_canvas.yview_moveto(0.0)
        except Exception:
            pass

        self._set_buttons_busy(False)

    def _run_apply(self, mapping: dict[str, str], cancel_event: threading.Event):
        if self.selected_file is None:
            return
        tr = self.t()
        try:
            res = apply_anonymization(
                file_path=self.selected_file,
                mapping=mapping,
                remove_images=self.var_remove_imgs.get(),
                images_to_remove=self.selected_images_to_remove,
                remove_watermarks=self.var_remove_watermarks.get(),
                remove_metadata=self.var_remove_metadata.get(),
                lang_code=self.lang_code,
                cancel_event=cancel_event,
                progress_callback=self.update_progress,
                redaction_style=self.var_redaction_style.get(),
            )

            msg = tr["dlg_done_anon"].format(
                filename=res["out_path"].name,
                elapsed=res["elapsed_str"],
                ai_time=res["ai_time_str"],
            )
            leaks = res.get("remaining_leaks", [])
            verification_ran = bool(mapping)
            self.after(
                0,
                lambda: self._on_apply_success(
                    res["out_path"], msg, leaks, verification_ran
                ),
            )
        except OperationCancelled:
            self.after(0, self._on_cancelled)
        except PermissionError:
            self.after(0, self._on_permission_error)
        except Exception as e:
            err_msg = str(e)
            self.after(0, lambda: messagebox.showerror(tr["dlg_err_title"], tr["dlg_err_msg"].format(err=err_msg)))
            self.after(0, lambda: self._set_buttons_busy(False))

    def _run_deanonymize(self, cancel_event: threading.Event):
        if self.selected_file is None or self.selected_json is None:
            return
        tr = self.t()
        try:
            res = deanonymize_document(
                file_path=self.selected_file,
                json_path=self.selected_json,
                lang_code=self.lang_code,
                progress_callback=self.update_progress,
                cancel_event=cancel_event,
            )
            msg = tr["dlg_done_restore"].format(
                filename=res["out_path"].name,
                elapsed=res["elapsed_str"],
            )
            self.after(0, lambda: self._on_success(res["out_path"], msg))
        except OperationCancelled:
            self.after(0, self._on_cancelled)
        except PermissionError:
            self.after(0, self._on_permission_error)
        except Exception as e:
            err_msg = str(e)
            self.after(0, lambda: messagebox.showerror(tr["dlg_err_title"], tr["dlg_err_msg"].format(err=err_msg)))
            self.after(0, lambda: self._set_buttons_busy(False))

    def _on_cancelled(self):
        self._set_buttons_busy(False)
        self.lbl_status.configure(text=self.t()["status_cancelled"], text_color="gray")

    def _on_no_text_layer(self):
        tr = self.t()
        self._set_buttons_busy(False)
        self.progress.set(0)
        self.lbl_status.configure(text=tr["status_ready_start"], text_color="gray")
        messagebox.showwarning(
            tr["dlg_no_text_layer_title"],
            tr["dlg_no_text_layer_msg"],
        )

    def _on_permission_error(self):
        tr = self.t()
        messagebox.showerror(tr["dlg_perm_title"], tr["dlg_perm_msg"])
        self._set_buttons_busy(False)

    def _on_success(self, out_path: Path, message: str):
        tr = self.t()
        self._set_buttons_busy(False)
        if messagebox.askyesno(tr["dlg_done_title"], message):
            os.startfile(out_path.parent)

    def _on_apply_success(
        self,
        out_path: Path,
        message: str,
        remaining_leaks: list[dict],
        verification_ran: bool,
    ):
        tr = self.t()
        self._set_buttons_busy(False)
        if verification_ran and remaining_leaks:
            count = len(remaining_leaks)
            self.lbl_status.configure(
                text=tr["verify_warning_status"].format(count=count),
                text_color="orange",
            )
            details = "\n".join(
                tr["verify_item"].format(
                    location=leak["location"],
                    text=" ".join(leak["text"].split()),
                    placeholder=leak["placeholder"],
                )
                for leak in remaining_leaks[:5]
            )
            messagebox.showwarning(
                tr["verify_warning_title"],
                tr["verify_warning_msg"].format(count=count, details=details),
            )
        elif verification_ran:
            self.lbl_status.configure(
                text=tr["verify_success"],
                text_color="green",
            )
        if messagebox.askyesno(tr["dlg_done_title"], message):
            os.startfile(out_path.parent)

    def _set_buttons_busy(self, busy: bool):
        self.processing_busy = busy
        state = "disabled" if busy else "normal"
        self.btn_browse.configure(state=state)
        self.btn_browse_json.configure(state=state)
        self.btn_add_row.configure(state=state)
        self.mode_switch.configure(state=state)
        self.combo_lang.configure(state="disabled" if busy else "readonly")
        self.btn_load_json_tbl.configure(state=state)
        self._update_image_selection_button_state()
        if busy:
            self.btn_start.configure(state="disabled")
            self.btn_apply.configure(state="disabled")
            self.btn_cancel.configure(state="normal")
        else:
            self.cancel_event = None
            self.btn_cancel.configure(state="disabled")
            self._update_start_button_state()
            self._update_apply_button_state()


if __name__ == "__main__":
    app = AnonymizerApp()
    app.mainloop()