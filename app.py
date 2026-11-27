import os
import threading
from pathlib import Path
from tkinter import filedialog, messagebox
import customtkinter as ctk
from anonymizer import CATEGORY_DEFINITIONS, PROVIDERS, anonymize_document, fetch_available_models

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class AnonymizerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("AI Document Anonymizer")
        self.geometry("680x700")
        self.resizable(False, False)
        self.selected_file: Path | None = None

        # Header
        self.header = ctk.CTkLabel(
            self, text="KI-Dokumenten-Anonymisierer",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        self.header.pack(pady=(16, 2))

        self.sub = ctk.CTkLabel(
            self, text="Lokal (Ollama / LM Studio) oder Cloud • Behält Word- & PDF-Layout bei",
            text_color="gray"
        )
        self.sub.pack(pady=(0, 12))

        # 1. Dateiauswahl-Frame
        file_frame = ctk.CTkFrame(self)
        file_frame.pack(fill="x", padx=25, pady=5)

        self.btn_browse = ctk.CTkButton(
            file_frame, text="Datei auswählen...", command=self.select_file, width=150
        )
        self.btn_browse.pack(side="left", padx=12, pady=10)

        self.lbl_file = ctk.CTkLabel(file_frame, text="Keine Datei ausgewählt (.docx / .pdf)", anchor="w")
        self.lbl_file.pack(side="left", fill="x", expand=True, padx=(0, 12))

        # 2. Kategorien & Bilder-Frame
        cat_frame = ctk.CTkFrame(self)
        cat_frame.pack(fill="x", padx=25, pady=5)

        cat_header = ctk.CTkFrame(cat_frame, fg_color="transparent")
        cat_header.pack(fill="x", padx=12, pady=(10, 4))

        ctk.CTkLabel(
            cat_header, text="Zu anonymisierende Inhalte:",
            font=ctk.CTkFont(weight="bold")
        ).pack(side="left")

        ctk.CTkButton(
            cat_header, text="Keine", width=60, height=24, fg_color="gray",
            command=lambda: self._toggle_all_categories(False)
        ).pack(side="right", padx=(6, 0))

        ctk.CTkButton(
            cat_header, text="Alle", width=60, height=24,
            command=lambda: self._toggle_all_categories(True)
        ).pack(side="right")

        grid_frame = ctk.CTkFrame(cat_frame, fg_color="transparent")
        grid_frame.pack(fill="x", padx=12, pady=(4, 10))
        grid_frame.columnconfigure(0, weight=1)
        grid_frame.columnconfigure(1, weight=1)

        self.category_vars: dict[str, ctk.BooleanVar] = {}
        items_list = list(CATEGORY_DEFINITIONS.items())
        for idx, (key, info) in enumerate(items_list):
            var = ctk.BooleanVar(value=True)
            self.category_vars[key] = var
            chk = ctk.CTkCheckBox(grid_frame, text=info["label"], variable=var)
            chk.grid(row=idx // 2, column=idx % 2, padx=6, pady=4, sticky="w")

        # Bilder entfernen direkt als 9. Punkt im selben Raster
        next_idx = len(items_list)
        self.var_remove_imgs = ctk.BooleanVar(value=True)
        self.chk_imgs = ctk.CTkCheckBox(
            grid_frame, text="Bilder / Stempel & Unterschriften",
            variable=self.var_remove_imgs
        )
        self.chk_imgs.grid(row=next_idx // 2, column=next_idx % 2, padx=6, pady=4, sticky="w")

        # 3. KI-Plattform & Modell-Frame
        ai_frame = ctk.CTkFrame(self)
        ai_frame.pack(fill="x", padx=25, pady=5)
        ai_frame.columnconfigure(1, weight=1)

        ctk.CTkLabel(
            ai_frame, text="KI-Plattform & Modell:",
            font=ctk.CTkFont(weight="bold")
        ).grid(row=0, column=0, columnspan=3, padx=12, pady=(10, 6), sticky="w")

        # Zeile 1: Plattform
        ctk.CTkLabel(ai_frame, text="Plattform:").grid(row=1, column=0, padx=12, pady=5, sticky="w")
        self.combo_provider = ctk.CTkComboBox(
            ai_frame,
            values=list(PROVIDERS.keys()),
            command=self.on_provider_change,
            state="readonly",
            width=260,
        )
        self.combo_provider.set("Ollama (Lokal)")
        self.combo_provider.grid(row=1, column=1, columnspan=2, padx=(0, 12), pady=5, sticky="ew")

        # Zeile 2: Modell-Dropdown + Refresh-Button
        ctk.CTkLabel(ai_frame, text="Modell:").grid(row=2, column=0, padx=12, pady=5, sticky="w")
        self.combo_model = ctk.CTkComboBox(ai_frame, values=["Lade Modelle..."], width=260)
        self.combo_model.grid(row=2, column=1, padx=(0, 6), pady=5, sticky="ew")

        self.btn_refresh = ctk.CTkButton(
            ai_frame, text="↻", width=36, command=self.refresh_models
        )
        self.btn_refresh.grid(row=2, column=2, padx=(0, 12), pady=5)

        # Zeile 3: Server-URL
        ctk.CTkLabel(ai_frame, text="Server-URL:").grid(row=3, column=0, padx=12, pady=5, sticky="w")
        self.entry_url = ctk.CTkEntry(ai_frame)
        self.entry_url.insert(0, PROVIDERS["Ollama (Lokal)"]["default_url"])
        self.entry_url.grid(row=3, column=1, columnspan=2, padx=(0, 12), pady=5, sticky="ew")

        # Zeile 4: API-Key (optional für Cloud)
        self.lbl_key = ctk.CTkLabel(ai_frame, text="API-Key:")
        self.entry_key = ctk.CTkEntry(ai_frame, show="*", placeholder_text="sk-...")

        # Zeile 5: JSON-Checkbox
        self.var_apply_json = ctk.BooleanVar(value=False)
        self.chk_json = ctk.CTkCheckBox(
            ai_frame, text="Nur vorhandene *_ersetzungen.json anwenden (ohne KI-Lauf)",
            variable=self.var_apply_json
        )
        self.chk_json.grid(row=5, column=0, columnspan=3, padx=12, pady=(6, 12), sticky="w")

        # Start-Button
        self.btn_start = ctk.CTkButton(
            self, text="Anonymisierung starten", command=self.start_processing,
            height=42, font=ctk.CTkFont(size=15, weight="bold"), state="disabled"
        )
        self.btn_start.pack(fill="x", padx=25, pady=(12, 8))

        # Fortschritt & Status
        self.progress = ctk.CTkProgressBar(self)
        self.progress.set(0)
        self.progress.pack(fill="x", padx=25, pady=(4, 4))

        self.lbl_status = ctk.CTkLabel(self, text="Bereit.", text_color="gray")
        self.lbl_status.pack(pady=(0, 12))

        # Beim Start verfügbare Modelle im Hintergrund abrufen
        self.refresh_models()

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
        path = filedialog.askopenfilename(
            title="Dokument zum Anonymisieren wählen",
            filetypes=[("Unterstützte Dokumente", "*.docx *.pdf"), ("Word-Dokumente", "*.docx"), ("PDF-Dateien", "*.pdf")]
        )
        if path:
            chosen = Path(path)
            self.selected_file = chosen
            self.lbl_file.configure(text=chosen.name)
            self.btn_start.configure(state="normal")
            self.lbl_status.configure(text="Bereit zum Start.", text_color="gray")
            self.progress.set(0)

    def update_progress(self, value: float, text: str):
        self.after(0, lambda: self.progress.set(value))
        self.after(0, lambda: self.lbl_status.configure(text=text))

    def start_processing(self):
        if not self.selected_file:
            return

        selected_cats = [k for k, var in self.category_vars.items() if var.get()]
        if not selected_cats and not self.var_remove_imgs.get() and not self.var_apply_json.get():
            messagebox.showwarning("Keine Auswahl", "Bitte wähle mindestens einen Inhalt zum Anonymisieren aus.")
            return

        self.btn_start.configure(state="disabled")
        self.btn_browse.configure(state="disabled")
        self.progress.set(0)

        thread = threading.Thread(target=self._run_worker, args=(selected_cats,), daemon=True)
        thread.start()

    def _run_worker(self, selected_cats: list[str]):
        if self.selected_file is None:
            return
        try:
            out_path, _ = anonymize_document(
                file_path=self.selected_file,
                provider=self.combo_provider.get(),
                base_url=self.entry_url.get().strip(),
                model_name=self.combo_model.get().strip(),
                api_key=self.entry_key.get().strip(),
                enabled_categories=selected_cats,
                remove_images=self.var_remove_imgs.get(),
                apply_existing_json=self.var_apply_json.get(),
                progress_callback=self.update_progress,
            )
            self.after(0, lambda: self._on_success(out_path))
        except PermissionError:
            self.after(0, lambda: messagebox.showerror(
                "Datei geöffnet",
                "Die Zieldatei ist gerade noch in Word oder einem PDF-Viewer geöffnet.\nBitte schließe sie und versuche es erneut."
            ))
            self.after(0, self._reset_buttons)
        except Exception as e:
            err_msg = str(e)
            self.after(0, lambda: messagebox.showerror("Fehler", f"Verarbeitung fehlgeschlagen:\n{err_msg}"))
            self.after(0, self._reset_buttons)

    def _on_success(self, out_path: Path):
        self._reset_buttons()
        if messagebox.askyesno("Fertig!", f"Dokument wurde erfolgreich anonymisiert:\n{out_path.name}\n\nOrdner im Explorer öffnen?"):
            os.startfile(out_path.parent)

    def _reset_buttons(self):
        self.btn_start.configure(state="normal")
        self.btn_browse.configure(state="normal")


if __name__ == "__main__":
    app = AnonymizerApp()
    app.mainloop()