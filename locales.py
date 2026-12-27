import locale

LANGUAGES = {
    "Deutsch": "de",
    "English": "en",
    "Español": "es",
    "Français": "fr",
}

TRANSLATIONS = {
    "de": {
        "app_title": "AI Document Anonymizer",
        "header": "KI-Dokumenten-Anonymisierer",
        "sub": "Lokal (Ollama / LM Studio) oder Cloud • Behält Word- & PDF-Layout bei",
        "lang_label": "Sprache:",
        "mode_anon": "Anonymisieren",
        "mode_restore": "Rückgängig machen (JSON)",
        "btn_doc": "Dokument wählen...",
        "no_doc": "Keine Datei ausgewählt (.docx / .pdf)",
        "btn_json": "JSON-Schlüssel wählen...",
        "no_json": "Keine *_ersetzungen.json ausgewählt",
        "cat_header": "Zu anonymisierende Inhalte:",
        "btn_all": "Alle",
        "btn_none": "Keine",
        "chk_imgs": "Bilder / Stempel & Unterschriften",
        "ai_header": "KI-Plattform & Modell:",
        "lbl_provider": "Plattform:",
        "lbl_model": "Modell:",
        "lbl_url": "Server-URL:",
        "lbl_key": "API-Key:",
        "btn_analyze": "1. KI-Analyse starten",
        "btn_clean": "Bereinigung anwenden",
        "btn_apply": "2. Tabelle auf Dokument anwenden",
        "btn_add_row": "+ Zeile hinzufügen",
        "tbl_header": "Gefundene Ersetzungen (prüfen & bearbeiten):",
        "tbl_col_orig": "Originaltext im Dokument",
        "tbl_col_repl": "Platzhalter",
        "tbl_empty": "Noch keine Analyse ausgeführt.\nStarte links Schritt 1 oder lade ein Dokument\nmit vorhandener *_ersetzungen.json.",
        "status_analysis_done": "KI-Analyse fertig in {elapsed} (KI: {ai_time}) • {count} Einträge prüfen & anwenden",
        "status_applying": "Wende Ersetzungen auf Dokument an...",
        "restore_title": "Hinweis zur Wiederherstellung:",
        "restore_text": "• Wähle oben das anonymisierte Dokument und die dazugehörige *_ersetzungen.json.\n"
                        "• Alle Platzhalter (z. B. [PERSON_1]) werden unter Erhalt des Layouts zurückgesetzt.\n"
                        "• Es wird keine KI benötigt – die Verarbeitung läuft in unter einer Sekunde lokal.",
        "btn_start_anon": "Anonymisierung starten",
        "btn_start_restore": "Originaldaten wiederherstellen",
        "status_ready": "Bereit.",
        "status_ready_start": "Bereit zum Start.",
        "status_loading_models": "Lade Modelle...",
        "status_loading_json": "Lade vorhandene JSON-Ersetzungsliste...",
        "status_block": "Analysiere Block {idx}/{total} ({model})...",
        "status_page": "Analysiere Seite {idx}/{total} ({model})...",
        "status_apply_docx": "Ersetze Begriffe im Word-Dokument...",
        "status_apply_pdf": "Schwärze Begriffe & Bilder im PDF...",
        "status_restore_docx": "Stelle Originaldaten im Word-Dokument wieder her...",
        "status_restore_pdf": "Stelle PDF-Seite {idx}/{total} wieder her...",
        "dlg_no_sel_title": "Keine Auswahl",
        "dlg_no_sel_msg": "Bitte wähle mindestens einen Inhalt zum Anonymisieren aus.",
        "dlg_no_json_title": "JSON fehlt",
        "dlg_no_json_msg": "Bitte wähle die zugehörige *_ersetzungen.json Datei aus.",
        "dlg_perm_title": "Datei geöffnet",
        "dlg_perm_msg": "Die Zieldatei ist gerade noch in Word oder einem PDF-Viewer geöffnet.\nBitte schließe sie und versuche es erneut.",
        "dlg_err_title": "Fehler",
        "dlg_err_msg": "Verarbeitung fehlgeschlagen:\n{err}",
        "dlg_done_title": "Fertig!",
        "status_done": "Fertig in {elapsed} (KI: {ai_time}) • Gespeichert: {filename}",
        "dlg_done_anon": "Dokument wurde erfolgreich anonymisiert:\n{filename}\n\nGesamtdauer: {elapsed} (reine KI-Zeit: {ai_time})\n\nOrdner im Explorer öffnen?",
        "dlg_done_restore": "Originaldaten wurden wiederhergestellt:\n{filename}\n\nDauer: {elapsed}\n\nOrdner im Explorer öffnen?",
        "btn_cancel": "Abbrechen",
        "status_cancelling": "Wird abgebrochen (warte auf aktuellen Schritt)...",
        "status_cancelled": "Vorgang abgebrochen.",
        "adv_header": "Erweiterte KI-Parameter:",
        "lbl_ctx": "Kontextlänge:",
        "lbl_chunk": "Blockgröße (Zeichen):",
        "lbl_temp": "Temperatur:",
        "chk_think": "Thinking / Reasoning aktivieren (langsamer, gründlicher)",
        "chk_cpu_only": "CPU statt GPU für Ollama verwenden",
        "lbl_timeout": "Timeout (s, 0 = unbegrenzt):",
        "timeout_seconds": "{value} s",
        "timeout_unlimited": "Unbegrenzt",
        "btn_load_json": "JSON laden",
        "tbl_no_matches": "Keine Treffer gefunden.\nDu kannst über '+ Zeile hinzufügen' manuell Einträge ergänzen.",
        "status_json_loaded": "JSON geladen: {filename} ({count} Einträge)",
        "chk_watermarks": "Wasserzeichen entfernen",
        "chk_metadata": "Metadaten entfernen (PDF/DOCX)",
        "categories": {
            "PERSON": {
                "label": "Personennamen",
                "prompt": "- PERSON: Vor- und Nachnamen (auch allein stehende Nachnamen oder Initialen in Unterschriftsblöcken)",
                "example": '{"text": "Max Mustermann", "type": "PERSON"}',
            },
            "TITEL": {
                "label": "Titel & Berufsbezeichnungen",
                "prompt": "- TITEL: Akademische Grade und Berufsbezeichnungen (z. B. Dr., Prof., Dipl.-Ing., M.Sc., Rechtsanwalt, Sachverständiger)",
                "example": '{"text": "Dr.", "type": "TITEL"}',
            },
            "FIRMA": {
                "label": "Firmen, Kammern & Behörden",
                "prompt": "- FIRMA: Unternehmen, Kammern (z. B. IHK, Handwerkskammer), Behörden, Gerichte, Verbände, Institutionen",
                "example": '{"text": "Beispiel GmbH", "type": "FIRMA"}',
            },
            "STRASSE": {
                "label": "Straßen & Hausnummern",
                "prompt": "- STRASSE: Straßennamen, Wege, Plätze und zugehörige Hausnummern (z. B. Musterstraße 12a)",
                "example": '{"text": "Musterstraße 12", "type": "STRASSE"}',
            },
            "ORT": {
                "label": "Orte & Postleitzahlen",
                "prompt": "- ORT: Postleitzahlen (PLZ), Städte, Gemeinden, Ortsteile (auch wenn sie Teil eines Kammer- oder Firmennamens sind)",
                "example": '{"text": "München", "type": "ORT"}',
            },
            "DATUM": {
                "label": "Datumsangaben",
                "prompt": "- DATUM: Alle Datumsangaben (z. B. 12.05.2024, 12. Mai 2024, Mai 2024, Geburtsdaten)",
                "example": '{"text": "12.05.2024", "type": "DATUM"}',
            },
            "KONTAKT": {
                "label": "Kontaktdaten (E-Mail, Tel., Web)",
                "prompt": "- KONTAKT: E-Mail-Adressen, Telefon- und Faxnummern, Webseiten/URLs",
                "example": '{"text": "info@beispiel.de", "type": "KONTAKT"}',
            },
            "ID": {
                "label": "Aktenzeichen, IBAN & IDs",
                "prompt": "- ID: IBAN, BIC, Aktenzeichen, Gutachten-Nummern, Steuernummern, Handelsregisternummern",
                "example": '{"text": "DE89370400440532013000", "type": "ID"}',
            },
        },
        "system_prompt_template": """Du bist ein extrem gründlicher Datenschutz-Prüfer für deutsche Dokumente.
Extrahiere AUSSCHLIESSLICH die folgenden ausgewählten Kategorien aus dem Text – ignoriere alle anderen Kategorien konsequent:

{cat_lines}

WICHTIGE REGELN:
1. Gib EXAKT den Wortlaut zurück, wie er im Text steht.
2. Erlaubte Werte für "type" sind NUR: {allowed_types}.
3. Wenn mehrere ausgewählte Kategorien zusammenhängen, zerlege sie in Einzelteile (z. B. Titel und Name getrennt oder Ortsname zusätzlich aus einem Kammernamen herauslösen, sofern beide Kategorien aktiv sind).
4. Gib NUR ein gültiges JSON-Objekt ohne Markdown oder Erklärungen zurück:
{{"items": [{examples}]}}""",
        "user_prompt_template": "Extrahiere die gewünschten sensiblen Daten aus folgendem Textabschnitt:\n\n{text}",
    },

    "en": {
        "app_title": "AI Document Anonymizer",
        "header": "AI Document Anonymizer",
        "sub": "Local (Ollama / LM Studio) or Cloud • Preserves Word & PDF Layout",
        "lang_label": "Language:",
        "mode_anon": "Anonymize",
        "mode_restore": "Restore (JSON)",
        "btn_doc": "Select Document...",
        "no_doc": "No file selected (.docx / .pdf)",
        "btn_json": "Select JSON Key...",
        "no_json": "No *_ersetzungen.json selected",
        "cat_header": "Content to Anonymize:",
        "btn_all": "All",
        "btn_none": "None",
        "chk_imgs": "Images / Stamps & Signatures",
        "ai_header": "AI Platform & Model:",
        "lbl_provider": "Platform:",
        "lbl_model": "Model:",
        "lbl_url": "Server URL:",
        "lbl_key": "API Key:",
        "btn_analyze": "1. Run AI Analysis",
        "btn_clean": "Apply Cleanup",
        "btn_apply": "2. Apply Table to Document",
        "btn_add_row": "+ Add Row",
        "tbl_header": "Detected Replacements (Review & Edit):",
        "tbl_col_orig": "Original Text in Document",
        "tbl_col_repl": "Placeholder",
        "tbl_empty": "No analysis run yet.\nStart Step 1 on the left or select a file\nwith an existing *_ersetzungen.json.",
        "status_analysis_done": "AI analysis done in {elapsed} (AI: {ai_time}) • Review & apply {count} items",
        "status_applying": "Applying replacements to document...",
        "restore_title": "Restoration Info:",
        "restore_text": "• Select the anonymized document and its corresponding *_ersetzungen.json above.\n"
                        "• All placeholders (e.g. [PERSON_1]) will be reverted while preserving the layout.\n"
                        "• No AI required – processing runs locally in less than a second.",
        "btn_start_anon": "Start Anonymization",
        "btn_start_restore": "Restore Original Data",
        "status_ready": "Ready.",
        "status_ready_start": "Ready to start.",
        "status_loading_models": "Loading models...",
        "status_loading_json": "Loading existing JSON replacement map...",
        "status_block": "Analyzing block {idx}/{total} ({model})...",
        "status_page": "Analyzing page {idx}/{total} ({model})...",
        "status_apply_docx": "Replacing terms in Word document...",
        "status_apply_pdf": "Redacting terms & images in PDF...",
        "status_restore_docx": "Restoring original data in Word document...",
        "status_restore_pdf": "Restoring PDF page {idx}/{total}...",
        "dlg_no_sel_title": "No Selection",
        "dlg_no_sel_msg": "Please select at least one content category to anonymize.",
        "dlg_no_json_title": "Missing JSON",
        "dlg_no_json_msg": "Please select the corresponding *_ersetzungen.json file.",
        "dlg_perm_title": "File Open",
        "dlg_perm_msg": "The target file is currently open in Word or a PDF viewer.\nPlease close it and try again.",
        "dlg_err_title": "Error",
        "dlg_err_msg": "Processing failed:\n{err}",
        "dlg_done_title": "Done!",
        "status_done": "Done in {elapsed} (AI: {ai_time}) • Saved: {filename}",
        "dlg_done_anon": "Document successfully anonymized:\n{filename}\n\nTotal time: {elapsed} (pure AI time: {ai_time})\n\nOpen folder in Explorer?",
        "dlg_done_restore": "Original data restored:\n{filename}\n\nDuration: {elapsed}\n\nOpen folder in Explorer?",
        "btn_cancel": "Cancel",
        "status_cancelling": "Cancelling (waiting for current step)...",
        "status_cancelled": "Operation cancelled.",
        "adv_header": "Advanced AI Parameters:",
        "lbl_ctx": "Context Length:",
        "lbl_chunk": "Chunk Size (Chars):",
        "lbl_temp": "Temperature:",
        "chk_think": "Enable Thinking / Reasoning (slower, deeper)",
        "chk_cpu_only": "Use CPU instead of GPU for Ollama",
        "lbl_timeout": "Timeout (s, 0 = unlimited):",
        "timeout_seconds": "{value} s",
        "timeout_unlimited": "Unlimited",
        "btn_load_json": "Load JSON",
        "tbl_no_matches": "No matches found.\nYou can add entries manually via '+ Add Row'.",
        "status_json_loaded": "JSON loaded: {filename} ({count} entries)",
        "chk_watermarks": "Remove Watermarks",
        "chk_metadata": "Remove Metadata (PDF/DOCX)",
        "categories": {
            "PERSON": {
                "label": "Person Names",
                "prompt": "- PERSON: First and last names (including standalone surnames or initials in signature blocks)",
                "example": '{"text": "John Doe", "type": "PERSON"}',
            },
            "TITEL": {
                "label": "Titles & Professions",
                "prompt": "- TITEL: Academic degrees and professional titles (e.g., Dr., Prof., PhD, M.Sc., Attorney, Expert Witness)",
                "example": '{"text": "Dr.", "type": "TITEL"}',
            },
            "FIRMA": {
                "label": "Companies, Chambers & Agencies",
                "prompt": "- FIRMA: Companies, chambers of commerce, authorities, courts, associations, institutions",
                "example": '{"text": "Acme Corp.", "type": "FIRMA"}',
            },
            "STRASSE": {
                "label": "Streets & House Numbers",
                "prompt": "- STRASSE: Street names, avenues, squares, and associated house/building numbers (e.g., 123 Main Street)",
                "example": '{"text": "123 Main Street", "type": "STRASSE"}',
            },
            "ORT": {
                "label": "Cities & Postal Codes",
                "prompt": "- ORT: Postal/ZIP codes, cities, towns, districts (even when part of an organization or chamber name)",
                "example": '{"text": "New York", "type": "ORT"}',
            },
            "DATUM": {
                "label": "Dates",
                "prompt": "- DATUM: All dates (e.g., 05/12/2024, May 12, 2024, May 2024, dates of birth)",
                "example": '{"text": "May 12, 2024", "type": "DATUM"}',
            },
            "KONTAKT": {
                "label": "Contact Info (Email, Phone, Web)",
                "prompt": "- KONTAKT: Email addresses, phone and fax numbers, websites/URLs",
                "example": '{"text": "info@example.com", "type": "KONTAKT"}',
            },
            "ID": {
                "label": "Case Numbers, IBAN & IDs",
                "prompt": "- ID: IBAN, BIC, case/file numbers, report IDs, tax IDs, company registration numbers",
                "example": '{"text": "US123456789", "type": "ID"}',
            },
        },
        "system_prompt_template": """You are an extremely thorough data privacy auditor for legal and business documents.
Extract EXCLUSIVELY the following selected categories from the text – strictly ignore all other categories:

{cat_lines}

IMPORTANT RULES:
1. Return the EXACT wording as it appears in the text.
2. Allowed values for "type" are ONLY: {allowed_types}.
3. If multiple selected categories appear together, split them into separate items (e.g., title and name separately, or city name extracted separately from an institution name, if both categories are active).
4. Return ONLY a valid JSON object without Markdown or explanations:
{{"items": [{examples}]}}""",
        "user_prompt_template": "Extract the requested sensitive data from the following text excerpt:\n\n{text}",
    },

    "es": {
        "app_title": "AI Document Anonymizer",
        "header": "Anonimizador de Documentos con IA",
        "sub": "Local (Ollama / LM Studio) o Nube • Conserva el formato Word y PDF",
        "lang_label": "Idioma:",
        "mode_anon": "Anonimizar",
        "mode_restore": "Restaurar (JSON)",
        "btn_doc": "Elegir documento...",
        "no_doc": "Ningún archivo seleccionado (.docx / .pdf)",
        "btn_json": "Elegir clave JSON...",
        "no_json": "Ningún *_ersetzungen.json seleccionado",
        "cat_header": "Contenido a anonimizar:",
        "btn_all": "Todos",
        "btn_none": "Ninguno",
        "chk_imgs": "Imágenes / Sellos y Firmas",
        "ai_header": "Plataforma y Modelo de IA:",
        "lbl_provider": "Plataforma:",
        "lbl_model": "Modelo:",
        "lbl_url": "URL Servidor:",
        "lbl_key": "Clave API:",
        "btn_analyze": "1. Iniciar análisis de IA",
        "btn_clean": "Aplicar limpieza",
        "btn_apply": "2. Aplicar tabla al documento",
        "btn_add_row": "+ Añadir fila",
        "tbl_header": "Reemplazos detectados (revisar y editar):",
        "tbl_col_orig": "Texto original",
        "tbl_col_repl": "Marcador",
        "tbl_empty": "Aún no hay análisis.\nInicia el Paso 1 a la izquierda.",
        "status_analysis_done": "Análisis de IA listo en {elapsed} (IA: {ai_time}) • Revisa {count} elementos",
        "status_applying": "Aplicando reemplazos al documento...",
        "restore_title": "Información de restauración:",
        "restore_text": "• Selecciona arriba el documento anonimizado y su archivo *_ersetzungen.json.\n"
                        "• Todos los marcadores (ej. [PERSON_1]) se revertirán conservando el diseño.\n"
                        "• No requiere IA: el proceso se ejecuta localmente en menos de un segundo.",
        "btn_start_anon": "Iniciar anonimización",
        "btn_start_restore": "Restaurar datos originales",
        "status_ready": "Listo.",
        "status_ready_start": "Listo para iniciar.",
        "status_loading_models": "Cargando modelos...",
        "status_loading_json": "Cargando lista JSON existente...",
        "status_block": "Analizando bloque {idx}/{total} ({model})...",
        "status_page": "Analizando página {idx}/{total} ({model})...",
        "status_apply_docx": "Reemplazando términos en documento Word...",
        "status_apply_pdf": "Censurando términos e imágenes en PDF...",
        "status_restore_docx": "Restaurando datos originales en Word...",
        "status_restore_pdf": "Restaurando página PDF {idx}/{total}...",
        "dlg_no_sel_title": "Sin selección",
        "dlg_no_sel_msg": "Por favor, selecciona al menos una categoría para anonimizar.",
        "dlg_no_json_title": "Falta JSON",
        "dlg_no_json_msg": "Por favor, selecciona el archivo *_ersetzungen.json correspondiente.",
        "dlg_perm_title": "Archivo abierto",
        "dlg_perm_msg": "El archivo de destino está abierto actualmente en Word o en un visor PDF.\nCiérralo e inténtalo de nuevo.",
        "dlg_err_title": "Error",
        "dlg_err_msg": "Error en el procesamiento:\n{err}",
        "dlg_done_title": "¡Listo!",
        "status_done": "¡Listo en {elapsed} (IA: {ai_time}) • Guardado: {filename}",
        "dlg_done_anon": "Documento anonimizado correctamente:\n{filename}\n\nTiempo total: {elapsed} (tiempo de IA: {ai_time})\n\n¿Abrir carpeta en el Explorador?",
        "dlg_done_restore": "Datos originales restaurados:\n{filename}\n\nDuración: {elapsed}\n\n¿Abrir carpeta en el Explorador?",
        "btn_cancel": "Cancelar",
        "status_cancelling": "Cancelando (esperando paso actual)...",
        "status_cancelled": "Operación cancelada.",
        "adv_header": "Parámetros avanzados de IA:",
        "lbl_ctx": "Longitud de contexto:",
        "lbl_chunk": "Tamaño de bloque:",
        "lbl_temp": "Temperatura:",
        "chk_think": "Activar Thinking / Reasoning (más lento)",
        "chk_cpu_only": "Usar CPU en lugar de GPU para Ollama",
        "lbl_timeout": "Tiempo de espera (s, 0 = ilimitado):",
        "timeout_seconds": "{value} s",
        "timeout_unlimited": "Ilimitado",
        "btn_load_json": "Cargar JSON",
        "tbl_no_matches": "No se encontraron coincidencias.\nPuedes añadir entradas manualmente con '+ Añadir fila'.",
        "status_json_loaded": "JSON cargado: {filename} ({count} entradas)",
        "chk_watermarks": "Eliminar marcas de agua",
        "chk_metadata": "Eliminar metadatos (PDF/DOCX)",
        "categories": {
            "PERSON": {
                "label": "Nombres de personas",
                "prompt": "- PERSON: Nombres y apellidos (incluidos apellidos sueltos o iniciales en bloques de firma)",
                "example": '{"text": "Juan Pérez", "type": "PERSON"}',
            },
            "TITEL": {
                "label": "Títulos y profesiones",
                "prompt": "- TITEL: Grados académicos y títulos profesionales (ej. Dr., Prof., Ing., Lic., Abogado, Perito)",
                "example": '{"text": "Dr.", "type": "TITEL"}',
            },
            "FIRMA": {
                "label": "Empresas, Cámaras y Organismos",
                "prompt": "- FIRMA: Empresas, cámaras de comercio, organismos públicos, juzgados, asociaciones, instituciones",
                "example": '{"text": "Ejemplo S.L.", "type": "FIRMA"}',
            },
            "STRASSE": {
                "label": "Calles y números",
                "prompt": "- STRASSE: Nombres de calles, avenidas, plazas y números de portal (ej. Calle Mayor 12)",
                "example": '{"text": "Calle Mayor 12", "type": "STRASSE"}',
            },
            "ORT": {
                "label": "Ciudades y códigos postales",
                "prompt": "- ORT: Códigos postales, ciudades, municipios, barrios (incluso si forman parte del nombre de una institución)",
                "example": '{"text": "Madrid", "type": "ORT"}',
            },
            "DATUM": {
                "label": "Fechas",
                "prompt": "- DATUM: Todas las fechas (ej. 12/05/2024, 12 de mayo de 2024, mayo de 2024, fechas de nacimiento)",
                "example": '{"text": "12/05/2024", "type": "DATUM"}',
            },
            "KONTAKT": {
                "label": "Contacto (Email, Tel., Web)",
                "prompt": "- KONTAKT: Correos electrónicos, números de teléfono y fax, sitios web/URLs",
                "example": '{"text": "info@ejemplo.es", "type": "KONTAKT"}',
            },
            "ID": {
                "label": "Expedientes, IBAN e IDs",
                "prompt": "- ID: IBAN, BIC, números de expediente o informe, NIF/CIF, números de registro mercantil",
                "example": '{"text": "ES9121000418450200051332", "type": "ID"}',
            },
        },
        "system_prompt_template": """Eres un auditor de privacidad de datos extremadamente riguroso para documentos legales y empresariales.
Extrae EXCLUSIVAMENTE las siguientes categorías seleccionadas del texto; ignora estrictamente todas las demás categorías:

{cat_lines}

REGLAS IMPORTANTES:
1. Devuelve EXACTAMENTE el texto literal tal como aparece en el documento.
2. Los valores permitidos para "type" son SOLO: {allowed_types}.
3. Si varias categorías seleccionadas aparecen juntas, sepáralas en elementos individuales (ej. título y nombre por separado, o ciudad extraída aparte del nombre de una institución, si ambas categorías están activas).
4. Devuelve SOLO un objeto JSON válido sin Markdown ni explicaciones:
{{"items": [{examples}]}}""",
        "user_prompt_template": "Extrae los datos sensibles solicitados del siguiente fragmento de texto:\n\n{text}",
    },

    "fr": {
        "app_title": "AI Document Anonymizer",
        "header": "Anonymiseur de Documents par IA",
        "sub": "Local (Ollama / LM Studio) ou Cloud • Préserve la mise en page Word & PDF",
        "lang_label": "Langue :",
        "mode_anon": "Anonymiser",
        "mode_restore": "Restaurer (JSON)",
        "btn_doc": "Choisir un document...",
        "no_doc": "Aucun fichier sélectionné (.docx / .pdf)",
        "btn_json": "Choisir la clé JSON...",
        "no_json": "Aucun *_ersetzungen.json sélectionné",
        "cat_header": "Contenu à anonymiser :",
        "btn_all": "Tout",
        "btn_none": "Aucun",
        "chk_imgs": "Images / Cachets & Signatures",
        "ai_header": "Plateforme IA & Modèle :",
        "lbl_provider": "Plateforme :",
        "lbl_model": "Modèle :",
        "lbl_url": "URL Serveur :",
        "lbl_key": "Clé API :",
        "btn_analyze": "1. Lancer l'analyse IA",
        "btn_clean": "Appliquer le nettoyage",
        "btn_apply": "2. Appliquer le tableau au document",
        "btn_add_row": "+ Ajouter une ligne",
        "tbl_header": "Remplacements détectés (vérifier et modifier) :",
        "tbl_col_orig": "Texte original",
        "tbl_col_repl": "Balise",
        "tbl_empty": "Aucune analyse lancée.\nLancez l'étape 1 à gauche.",
        "status_analysis_done": "Analyse IA terminée en {elapsed} (IA : {ai_time}) • Vérifiez {count} éléments",
        "status_applying": "Application des remplacements au document...",
        "restore_title": "Info de restauration :",
        "restore_text": "• Sélectionnez ci-dessus le document anonymisé et son fichier *_ersetzungen.json.\n"
                        "• Tous les espaces réservés (ex. [PERSON_1]) seront rétablis tout en conservant la mise en page.\n"
                        "• Aucune IA requise – le traitement s'effectue localement en moins d'une seconde.",
        "btn_start_anon": "Lancer l'anonymisation",
        "btn_start_restore": "Restaurer les données originales",
        "status_ready": "Prêt.",
        "status_ready_start": "Prêt à démarrer.",
        "status_loading_models": "Chargement des modèles...",
        "status_loading_json": "Chargement du fichier JSON existant...",
        "status_block": "Analyse du bloc {idx}/{total} ({model})...",
        "status_page": "Analyse de la page {idx}/{total} ({model})...",
        "status_apply_docx": "Remplacement des termes dans le document Word...",
        "status_apply_pdf": "Caviardage des termes et images dans le PDF...",
        "status_restore_docx": "Restauration des données originales dans Word...",
        "status_restore_pdf": "Restauration de la page PDF {idx}/{total}...",
        "dlg_no_sel_title": "Aucune sélection",
        "dlg_no_sel_msg": "Veuillez sélectionner au moins une catégorie à anonymiser.",
        "dlg_no_json_title": "JSON manquant",
        "dlg_no_json_msg": "Veuillez sélectionner le fichier *_ersetzungen.json correspondant.",
        "dlg_perm_title": "Fichier ouvert",
        "dlg_perm_msg": "Le fichier cible est actuellement ouvert dans Word ou un lecteur PDF.\nVeuillez le fermer et réessayer.",
        "dlg_err_title": "Erreur",
        "dlg_err_msg": "Échec du traitement :\n{err}",
        "dlg_done_title": "Terminé !",
        "status_done": "Terminé en {elapsed} (IA : {ai_time}) • Enregistré : {filename}",
        "dlg_done_anon": "Document anonymisé avec succès :\n{filename}\n\nDurée totale : {elapsed} (temps IA pur : {ai_time})\n\nOuvrir le dossier dans l'Explorateur ?",
        "dlg_done_restore": "Données originales restaurées :\n{filename}\n\nDurée : {elapsed}\n\nOuvrir le dossier dans l'Explorateur ?",
        "btn_cancel": "Annuler",
        "status_cancelling": "Annulation en cours (attente de l'étape actuelle)...",
        "status_cancelled": "Opération annulée.",
        "adv_header": "Paramètres IA avancés :",
        "lbl_ctx": "Longueur du contexte :",
        "lbl_chunk": "Taille de bloc :",
        "lbl_temp": "Température :",
        "chk_think": "Activer Thinking / Reasoning (plus lent)",
        "chk_cpu_only": "Utiliser le CPU au lieu du GPU pour Ollama",
        "lbl_timeout": "Délai (s, 0 = illimité) :",
        "timeout_seconds": "{value} s",
        "timeout_unlimited": "Illimité",
        "btn_load_json": "Charger JSON",
        "tbl_no_matches": "Aucune correspondance trouvée.\nVous pouvez ajouter des entrées manuellement via '+ Ajouter une ligne'.",
        "status_json_loaded": "JSON chargé : {filename} ({count} entrées)",
        "chk_watermarks": "Supprimer les filigranes",
        "chk_metadata": "Supprimer les métadonnées (PDF/DOCX)",
        "categories": {
            "PERSON": {
                "label": "Noms de personnes",
                "prompt": "- PERSON: Prénoms et noms de famille (y compris les noms seuls ou initiales dans les blocs de signature)",
                "example": '{"text": "Jean Dupont", "type": "PERSON"}',
            },
            "TITEL": {
                "label": "Titres & Professions",
                "prompt": "- TITEL: Grades universitaires et titres professionnels (ex. Dr, Prof., Ing., Maître, Avocat, Expert)",
                "example": '{"text": "Dr", "type": "TITEL"}',
            },
            "FIRMA": {
                "label": "Entreprises, Chambres & Organismes",
                "prompt": "- FIRMA: Entreprises, chambres de commerce, administrations, tribunaux, associations, institutions",
                "example": '{"text": "Exemple SARL", "type": "FIRMA"}',
            },
            "STRASSE": {
                "label": "Rues & Numéros",
                "prompt": "- STRASSE: Noms de rues, avenues, places et numéros associés (ex. 12 Rue de la Paix)",
                "example": '{"text": "12 Rue de la Paix", "type": "STRASSE"}',
            },
            "ORT": {
                "label": "Villes & Codes postaux",
                "prompt": "- ORT: Codes postaux, villes, communes, quartiers (même s'ils font partie du nom d'un organisme)",
                "example": '{"text": "Paris", "type": "ORT"}',
            },
            "DATUM": {
                "label": "Dates",
                "prompt": "- DATUM: Toutes les dates (ex. 12/05/2024, 12 mai 2024, mai 2024, dates de naissance)",
                "example": '{"text": "12 mai 2024", "type": "DATUM"}',
            },
            "KONTAKT": {
                "label": "Coordonnées (Email, Tél., Web)",
                "prompt": "- KONTAKT: Adresses e-mail, numéros de téléphone et de fax, sites web/URL",
                "example": '{"text": "info@exemple.fr", "type": "KONTAKT"}',
            },
            "ID": {
                "label": "Dossiers, IBAN & Identifiants",
                "prompt": "- ID: IBAN, BIC, numéros de dossier ou de rapport, numéros fiscaux, SIRET/SIREN",
                "example": '{"text": "FR7630006000011234567890189", "type": "ID"}',
            },
        },
        "system_prompt_template": """Tu es un auditeur de protection des données extrêmement rigoureux pour des documents juridiques et professionnels.
Extrais EXCLUSIVEMENT les catégories sélectionnées suivantes du texte – ignore strictement toutes les autres catégories :

{cat_lines}

RÈGLES IMPORTANTES :
1. Renvoie EXACTEMENT la formulation telle qu'elle apparaît dans le texte.
2. Les valeurs autorisées pour "type" sont UNIQUEMENT : {allowed_types}.
3. Si plusieurs catégories sélectionnées apparaissent ensemble, sépare-les en éléments distincts (ex. titre et nom séparément, ou ville extraite séparément du nom d'une institution, si les deux catégories sont actives).
4. Renvoie UNIQUEMENT un objet JSON valide sans Markdown ni explications :
{{"items": [{examples}]}}""",
        "user_prompt_template": "Extrais les données sensibles demandées de l'extrait de texte suivant :\n\n{text}",
    },
}


def detect_system_language() -> str:
    try:
        sys_loc = locale.getlocale()[0] or ""
        code = sys_loc[:2].lower()
        if code in TRANSLATIONS:
            return code
    except Exception:
        pass
    return "de"