import os
import threading
from pathlib import Path
from tkinter import filedialog, messagebox
import customtkinter as ctk
from anonymizer import (
    PROVIDERS,
    OperationCancelled,
    anonymize_document,
    deanonymize_document,
    fetch_available_models,
)
from locales import LANGUAGES, TRANSLATIONS, detect_system_language


ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class AnonymizerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.lang_code = detect_system_language()
        self.geometry("760x900")
        self.minsize(640, 560)
        self.resizable(True, True)
        self.selected_file: Path | None = None
        self.selected_json: Path | None = None
        self.current_mode = "anon"  # "anon" oder "restore"
        self.cancel_event: threading.Event | None = None

        # Top-Leiste mit Sprachauswahl
        top_bar = ctk.CTkFrame(self, fg_color="transparent")
        top_bar.pack(fill="x", padx=25, pady=(12, 0))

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
        self.header.pack(pady=(4, 2))

        self.sub = ctk.CTkLabel(self, text="", text_color="gray")
        self.sub.pack(pady=(0, 10))

        # Modus-Umschalter
        self.mode_switch = ctk.CTkSegmentedButton(
            self,
            values=["Anonymisieren", "Rückgängig machen (JSON)"],
            command=self.on_mode_change,
            height=34,
        )
        self.mode_switch.pack(fill="x", padx=25, pady=(0, 8))

        self.scroll_container = ctk.CTkScrollableFrame(self, fg_color="transparent")
        self.scroll_container.pack(fill="both", expand=True, padx=15, pady=(0, 4))

        # 1. Dateiauswahl-Frame
        self.file_frame = ctk.CTkFrame(self.scroll_container)
        self.file_frame.pack(fill="x", padx=10, pady=5)

        row_doc = ctk.CTkFrame(self.file_frame, fg_color="transparent")
        row_doc.pack(fill="x", padx=12, pady=8)

        self.btn_browse = ctk.CTkButton(row_doc, text="", command=self.select_file, width=170)
        self.btn_browse.pack(side="left")

        self.lbl_file = ctk.CTkLabel(row_doc, text="", anchor="w")
        self.lbl_file.pack(side="left", fill="x", expand=True, padx=(12, 0))

        # JSON-Auswahlzeile (nur im Wiederherstellen-Modus sichtbar)
        self.row_json = ctk.CTkFrame(self.file_frame, fg_color="transparent")
        self.btn_browse_json = ctk.CTkButton(self.row_json, text="", command=self.select_json, width=170)
        self.btn_browse_json.pack(side="left")

        self.lbl_json = ctk.CTkLabel(self.row_json, text="", anchor="w")
        self.lbl_json.pack(side="left", fill="x", expand=True, padx=(12, 0))

        # 2. Kategorien & Bilder-Frame
        self.cat_frame = ctk.CTkFrame(self.scroll_container)
        self.cat_frame.pack(fill="x", padx=10, pady=5)

        cat_header = ctk.CTkFrame(self.cat_frame, fg_color="transparent")
        cat_header.pack(fill="x", padx=12, pady=(10, 4))

        self.lbl_cat_header = ctk.CTkLabel(cat_header, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_cat_header.pack(side="left")

        self.btn_none = ctk.CTkButton(
            cat_header, text="", width=65, height=24, fg_color="gray",
            command=lambda: self._toggle_all_categories(False)
        )
        self.btn_none.pack(side="right", padx=(6, 0))

        self.btn_all = ctk.CTkButton(
            cat_header, text="", width=65, height=24,
            command=lambda: self._toggle_all_categories(True)
        )
        self.btn_all.pack(side="right")

        grid_frame = ctk.CTkFrame(self.cat_frame, fg_color="transparent")
        grid_frame.pack(fill="x", padx=12, pady=(4, 10))
        grid_frame.columnconfigure(0, weight=1)
        grid_frame.columnconfigure(1, weight=1)

        self.category_vars: dict[str, ctk.BooleanVar] = {}
        self.category_checks: dict[str, ctk.CTkCheckBox] = {}
        cat_keys = list(TRANSLATIONS["de"]["categories"].keys())

        for idx, key in enumerate(cat_keys):
            var = ctk.BooleanVar(value=True)
            self.category_vars[key] = var
            chk = ctk.CTkCheckBox(grid_frame, text="", variable=var)
            chk.grid(row=idx // 2, column=idx % 2, padx=6, pady=4, sticky="w")
            self.category_checks[key] = chk

        next_idx = len(cat_keys)
        self.var_remove_imgs = ctk.BooleanVar(value=True)
        self.chk_imgs = ctk.CTkCheckBox(grid_frame, text="", variable=self.var_remove_imgs)
        self.chk_imgs.grid(row=next_idx // 2, column=next_idx % 2, padx=6, pady=4, sticky="w")

        # 3. KI-Plattform & Modell-Frame
        self.ai_frame = ctk.CTkFrame(self.scroll_container)
        self.ai_frame.pack(fill="x", padx=10, pady=5)
        self.ai_frame.columnconfigure(1, weight=1)

        self.lbl_ai_header = ctk.CTkLabel(self.ai_frame, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_ai_header.grid(row=0, column=0, columnspan=3, padx=12, pady=(10, 6), sticky="w")

        self.lbl_provider = ctk.CTkLabel(self.ai_frame, text="")
        self.lbl_provider.grid(row=1, column=0, padx=12, pady=5, sticky="w")
        self.combo_provider = ctk.CTkComboBox(
            self.ai_frame,
            values=list(PROVIDERS.keys()),
            command=self.on_provider_change,
            state="readonly",
            width=260,
        )
        self.combo_provider.set("Ollama (Lokal)")
        self.combo_provider.grid(row=1, column=1, columnspan=2, padx=(0, 12), pady=5, sticky="ew")

        self.lbl_model = ctk.CTkLabel(self.ai_frame, text="")
        self.lbl_model.grid(row=2, column=0, padx=12, pady=5, sticky="w")
        self.combo_model = ctk.CTkComboBox(self.ai_frame, values=["..."], width=260)
        self.combo_model.grid(row=2, column=1, padx=(0, 6), pady=5, sticky="ew")

        self.btn_refresh = ctk.CTkButton(self.ai_frame, text="↻", width=36, command=self.refresh_models)
        self.btn_refresh.grid(row=2, column=2, padx=(0, 12), pady=5)

        self.lbl_url = ctk.CTkLabel(self.ai_frame, text="")
        self.lbl_url.grid(row=3, column=0, padx=12, pady=5, sticky="w")
        self.entry_url = ctk.CTkEntry(self.ai_frame)
        self.entry_url.insert(0, PROVIDERS["Ollama (Lokal)"]["default_url"])
        self.entry_url.grid(row=3, column=1, columnspan=2, padx=(0, 12), pady=5, sticky="ew")

        self.lbl_key = ctk.CTkLabel(self.ai_frame, text="")
        self.entry_key = ctk.CTkEntry(self.ai_frame, show="*", placeholder_text="sk-...")

        self.var_apply_json = ctk.BooleanVar(value=False)
        self.chk_json = ctk.CTkCheckBox(self.ai_frame, text="", variable=self.var_apply_json)
        self.chk_json.grid(row=5, column=0, columnspan=3, padx=12, pady=(6, 12), sticky="w")

        # 3b. Erweiterte KI-Parameter-Frame
        self.adv_frame = ctk.CTkFrame(self.scroll_container)
        self.adv_frame.pack(fill="x", padx=10, pady=5)
        self.adv_frame.columnconfigure(1, weight=1)
        self.adv_frame.columnconfigure(3, weight=1)

        self.lbl_adv_header = ctk.CTkLabel(self.adv_frame, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_adv_header.grid(row=0, column=0, columnspan=4, padx=12, pady=(8, 4), sticky="w")

        # Kontextlänge (num_ctx)
        self.lbl_ctx = ctk.CTkLabel(self.adv_frame, text="")
        self.lbl_ctx.grid(row=1, column=0, padx=(12, 6), pady=4, sticky="w")
        self.combo_ctx = ctk.CTkComboBox(
            self.adv_frame, values=["2048", "4096", "8192", "16384", "32768"], width=110
        )
        self.combo_ctx.set("4096")
        self.combo_ctx.grid(row=1, column=1, padx=(0, 12), pady=4, sticky="w")

        # Blockgröße (Chunk Size)
        self.lbl_chunk = ctk.CTkLabel(self.adv_frame, text="")
        self.lbl_chunk.grid(row=1, column=2, padx=(6, 6), pady=4, sticky="w")
        self.combo_chunk = ctk.CTkComboBox(
            self.adv_frame, values=["2000", "3500", "5000", "8000"], width=110
        )
        self.combo_chunk.set("3500")
        self.combo_chunk.grid(row=1, column=3, padx=(0, 12), pady=4, sticky="w")

        # Temperatur
        self.lbl_temp = ctk.CTkLabel(self.adv_frame, text="")
        self.lbl_temp.grid(row=2, column=0, padx=(12, 6), pady=(4, 10), sticky="w")
        self.combo_temp = ctk.CTkComboBox(
            self.adv_frame, values=["0.0", "0.1", "0.2", "0.4"], width=110
        )
        self.combo_temp.set("0.0")
        self.combo_temp.grid(row=2, column=1, padx=(0, 12), pady=(4, 10), sticky="w")

        # Thinking / Reasoning Checkbox
        self.var_thinking = ctk.BooleanVar(value=False)
        self.chk_think = ctk.CTkCheckBox(self.adv_frame, text="", variable=self.var_thinking)
        self.chk_think.grid(row=2, column=2, columnspan=2, padx=(6, 12), pady=(4, 10), sticky="w")

        # 4. Hinweis-Box für De-Anonymisierung
        self.restore_info_frame = ctk.CTkFrame(self.scroll_container)
        self.lbl_restore_title = ctk.CTkLabel(self.restore_info_frame, text="", font=ctk.CTkFont(weight="bold"))
        self.lbl_restore_title.pack(anchor="w", padx=12, pady=(10, 2))
        self.lbl_restore_text = ctk.CTkLabel(self.restore_info_frame, text="", justify="left", text_color="gray")
        self.lbl_restore_text.pack(anchor="w", padx=12, pady=(0, 10))

        # Bottom-Leiste
        self.bottom_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.bottom_frame.pack(side="bottom", fill="x", padx=25, pady=(6, 14))

        self.action_frame = ctk.CTkFrame(self.bottom_frame, fg_color="transparent")
        self.action_frame.pack(fill="x", pady=(4, 8))
        self.action_frame.columnconfigure(0, weight=1)

        self.btn_start = ctk.CTkButton(
            self.action_frame, text="", command=self.start_processing,
            height=42, font=ctk.CTkFont(size=15, weight="bold"), state="disabled"
        )
        self.btn_start.grid(row=0, column=0, sticky="ew", padx=(0, 4))

        self.btn_cancel = ctk.CTkButton(
            self.action_frame, text="", command=self.cancel_processing,
            height=42, state="disabled"
        )
        self.btn_cancel.grid(row=0, column=1, sticky="ew", padx=(4, 0))

        self.progress = ctk.CTkProgressBar(self.bottom_frame)
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(2, 4))

        self.lbl_status = ctk.CTkLabel(self.bottom_frame, text="", text_color="gray")
        self.lbl_status.pack()

        self.apply_language()
        self.refresh_models()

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

        for key, chk in self.category_checks.items():
            chk.configure(text=tr["categories"][key]["label"])

        self.lbl_ai_header.configure(text=tr["ai_header"])
        self.lbl_provider.configure(text=tr["lbl_provider"])
        self.lbl_model.configure(text=tr["lbl_model"])
        self.lbl_url.configure(text=tr["lbl_url"])
        self.lbl_key.configure(text=tr["lbl_key"])
        self.chk_json.configure(text=tr["chk_json"])

        self.lbl_adv_header.configure(text=tr["adv_header"])
        self.lbl_ctx.configure(text=tr["lbl_ctx"])
        self.lbl_chunk.configure(text=tr["lbl_chunk"])
        self.lbl_temp.configure(text=tr["lbl_temp"])
        self.chk_think.configure(text=tr["chk_think"])

        self.lbl_restore_title.configure(text=tr["restore_title"])
        self.lbl_restore_text.configure(text=tr["restore_text"])

        self.btn_start.configure(text=tr["btn_start_anon"] if self.current_mode == "anon" else tr["btn_start_restore"])
        self.btn_cancel.configure(text=tr["btn_cancel"])
        self.lbl_status.configure(text=tr["status_ready"] if self.selected_file is None else tr["status_ready_start"])

    def on_mode_change(self, selected_label: str):
        tr = self.t()
        self.current_mode = "anon" if selected_label == tr["mode_anon"] else "restore"
        self.progress.set(0)
        self.lbl_status.configure(text=tr["status_ready"], text_color="gray")

        if self.current_mode == "anon":
            self.row_json.pack_forget()
            self.restore_info_frame.pack_forget()
            self.cat_frame.pack(fill="x", padx=10, pady=5)
            self.ai_frame.pack(fill="x", padx=10, pady=5)
            self.adv_frame.pack(fill="x", padx=10, pady=5)
            self.btn_start.configure(text=tr["btn_start_anon"])
        else:
            self.cat_frame.pack_forget()
            self.ai_frame.pack_forget()
            self.adv_frame.pack_forget()
            self.row_json.pack(fill="x", padx=12, pady=(0, 8))
            self.restore_info_frame.pack(fill="x", padx=10, pady=5)
            self.btn_start.configure(text=tr["btn_start_restore"])

        self._update_start_button_state()

    def _update_start_button_state(self):
        if self.current_mode == "anon":
            ready = self.selected_file is not None
        else:
            ready = self.selected_file is not None and self.selected_json is not None
        self.btn_start.configure(state="normal" if ready else "disabled")

    def _toggle_all_categories(self, state: bool):
        for var in self.category_vars.values():
            var.set(state)
        self.var_remove_imgs.set(state)

    def on_provider_change(self, selected_provider: str):
        cfg = PROVIDERS[selected_provider]
        self.entry_url.delete(0, "end")
        self.entry_url.insert(0, cfg["default_url"])

        if cfg["requires_key"]:
            self.lbl_key.grid(row=4, column=0, padx=12, pady=5, sticky="w")
            self.entry_key.grid(row=4, column=1, columnspan=2, padx=(0, 12), pady=5, sticky="ew")
        else:
            self.lbl_key.grid_forget()
            self.entry_key.grid_forget()

        self.refresh_models()

    def refresh_models(self):
        provider = self.combo_provider.get()
        base_url = self.entry_url.get().strip()
        api_key = self.entry_key.get().strip()
        self.btn_refresh.configure(state="disabled")
        self.combo_model.configure(values=[self.t()["status_loading_models"]])

        def worker():
            models = fetch_available_models(provider, base_url, api_key)
            self.after(0, lambda: self._apply_model_list(models))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_model_list(self, models: list[str]):
        self.combo_model.configure(values=models)
        if models:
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
            self.lbl_file.configure(text=chosen.name)
            self.lbl_status.configure(text=tr["status_ready_start"], text_color="gray")
            self.progress.set(0)

            clean_stem = chosen.stem.removesuffix("_anonymisiert")
            auto_json = chosen.with_name(f"{clean_stem}_ersetzungen.json")
            if auto_json.exists():
                self.selected_json = auto_json
                self.lbl_json.configure(text=auto_json.name)

            self._update_start_button_state()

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

    def start_processing(self):
        if not self.selected_file:
            return
        tr = self.t()

        if self.current_mode == "anon":
            selected_cats = [k for k, var in self.category_vars.items() if var.get()]
            if not selected_cats and not self.var_remove_imgs.get() and not self.var_apply_json.get():
                messagebox.showwarning(tr["dlg_no_sel_title"], tr["dlg_no_sel_msg"])
                return
            cancel_event = threading.Event()
            self.cancel_event = cancel_event
            self._set_buttons_busy(True)
            threading.Thread(
                target=self._run_anonymize, args=(selected_cats, cancel_event), daemon=True
            ).start()
        else:
            if not self.selected_json:
                messagebox.showwarning(tr["dlg_no_json_title"], tr["dlg_no_json_msg"])
                return
            cancel_event = threading.Event()
            self.cancel_event = cancel_event
            self._set_buttons_busy(True)
            threading.Thread(target=self._run_deanonymize, args=(cancel_event,), daemon=True).start()

    def cancel_processing(self):
        if self.cancel_event is None:
            return
        self.cancel_event.set()
        self.btn_cancel.configure(state="disabled")
        self.lbl_status.configure(text=self.t()["status_cancelling"])

    def _run_anonymize(self, selected_cats: list[str], cancel_event: threading.Event):
        if self.selected_file is None:
            return
        tr = self.t()
        try:
            res = anonymize_document(
                file_path=self.selected_file,
                provider=self.combo_provider.get(),
                base_url=self.entry_url.get().strip(),
                model_name=self.combo_model.get().strip(),
                api_key=self.entry_key.get().strip(),
                enabled_categories=selected_cats,
                remove_images=self.var_remove_imgs.get(),
                apply_existing_json=self.var_apply_json.get(),
                lang_code=self.lang_code,
                progress_callback=self.update_progress,
                cancel_event=cancel_event,
                num_ctx=int(self.combo_ctx.get() or 4096),
                enable_thinking=self.var_thinking.get(),
                temperature=float(self.combo_temp.get() or 0.0),
                chunk_size=int(self.combo_chunk.get() or 3500),
            )
            msg = tr["dlg_done_anon"].format(
                filename=res["out_path"].name,
                elapsed=res["elapsed_str"],
                ai_time=res["ai_time_str"],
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

    def _on_permission_error(self):
        tr = self.t()
        messagebox.showerror(tr["dlg_perm_title"], tr["dlg_perm_msg"])
        self._set_buttons_busy(False)

    def _on_success(self, out_path: Path, message: str):
        tr = self.t()
        self._set_buttons_busy(False)
        if messagebox.askyesno(tr["dlg_done_title"], message):
            os.startfile(out_path.parent)

    def _set_buttons_busy(self, busy: bool):
        state = "disabled" if busy else "normal"
        self.btn_browse.configure(state=state)
        self.btn_browse_json.configure(state=state)
        self.mode_switch.configure(state=state)
        self.combo_lang.configure(state="disabled" if busy else "readonly")
        if busy:
            self.btn_start.configure(state="disabled")
            self.btn_cancel.configure(state="normal")
        else:
            self.cancel_event = None
            self.btn_cancel.configure(state="disabled")
            self._update_start_button_state()


if __name__ == "__main__":
    app = AnonymizerApp()
    app.mainloop()