import json
import re
from pathlib import Path
from typing import Callable, Optional
import docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
import pymupdf
import requests

PROVIDERS = {
    "Ollama (Lokal)": {
        "default_url": "http://127.0.0.1:11434",
        "requires_key": False,
        "fallback_models": ["qwen3:14b", "qwen2.5:14b", "gemma4:12b", "llama3.1:8b"],
    },
    "LM Studio (Lokal)": {
        "default_url": "http://127.0.0.1:1234/v1",
        "requires_key": False,
        "fallback_models": ["local-model"],
    },
    "OpenAI-Kompatibel (vLLM / LocalAI)": {
        "default_url": "http://127.0.0.1:8080/v1",
        "requires_key": False,
        "fallback_models": ["default"],
    },
    "OpenAI (Cloud)": {
        "default_url": "https://api.openai.com/v1",
        "requires_key": True,
        "fallback_models": ["gpt-4o-mini", "gpt-4o"],
    },
    "OpenRouter (Cloud)": {
        "default_url": "https://openrouter.ai/api/v1",
        "requires_key": True,
        "fallback_models": ["qwen/qwen-2.5-72b-instruct", "openai/gpt-4o-mini"],
    },
}

CATEGORY_DEFINITIONS = {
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
}


def fetch_available_models(provider: str, base_url: str, api_key: str = "") -> list[str]:
    """Liest installierte bzw. verfügbare Modelle live vom gewählten Provider aus."""
    clean_url = base_url.rstrip("/")
    headers = {}
    if api_key.strip():
        headers["Authorization"] = f"Bearer {api_key.strip()}"

    try:
        if provider == "Ollama (Lokal)":
            resp = requests.get(f"{clean_url}/api/tags", timeout=4)
            resp.raise_for_status()
            models = [m["name"] for m in resp.json().get("models", []) if m.get("name")]
            return models or PROVIDERS[provider]["fallback_models"]
        else:
            resp = requests.get(f"{clean_url}/models", headers=headers, timeout=5)
            resp.raise_for_status()
            models = sorted(m["id"] for m in resp.json().get("data", []) if m.get("id"))
            return models or PROVIDERS.get(provider, {}).get("fallback_models", ["default"])
    except Exception:
        return PROVIDERS.get(provider, {}).get("fallback_models", ["qwen3:14b"])


def build_system_prompt(enabled_categories: list[str]) -> str:
    active_keys = [k for k in enabled_categories if k in CATEGORY_DEFINITIONS]
    if not active_keys:
        active_keys = list(CATEGORY_DEFINITIONS.keys())

    cat_lines = "\n".join(CATEGORY_DEFINITIONS[k]["prompt"] for k in active_keys)
    examples = ", ".join(CATEGORY_DEFINITIONS[k]["example"] for k in active_keys[:3])
    allowed_types = ", ".join(active_keys)

    return f"""Du bist ein extrem gründlicher Datenschutz-Prüfer für deutsche Gutachten und Verträge.
Extrahiere AUSSCHLIESSLICH die folgenden ausgewählten Kategorien aus dem Text – ignoriere alle anderen Kategorien konsequent:

{cat_lines}

WICHTIGE REGELN:
1. Gib EXAKT den Wortlaut zurück, wie er im Text steht.
2. Erlaubte Werte für "type" sind NUR: {allowed_types}.
3. Wenn mehrere ausgewählte Kategorien zusammenhängen, zerlege sie in Einzelteile (z. B. Titel und Name getrennt oder Ortsname zusätzlich aus einem Kammernamen herauslösen, sofern beide Kategorien aktiv sind).
4. Gib NUR ein gültiges JSON-Objekt ohne Markdown oder Erklärungen zurück:
{{"items": [{examples}]}}
"""


def query_llm(
    text_chunk: str,
    provider: str,
    base_url: str,
    model_name: str,
    api_key: str,
    system_prompt: str,
    allowed_categories: set[str],
) -> list[dict]:
    if not text_chunk.strip():
        return []

    clean_url = base_url.rstrip("/")
    user_prompt = f"Extrahiere die gewünschten sensiblen Daten aus folgendem Textabschnitt:\n\n{text_chunk}"

    if provider == "Ollama (Lokal)":
        payload = {
            "model": model_name,
            "system": system_prompt,
            "prompt": user_prompt,
            "format": "json",
            "stream": False,
            "options": {"temperature": 0.0, "num_ctx": 8192},
        }
        response = requests.post(f"{clean_url}/api/generate", json=payload, timeout=180)
        response.raise_for_status()
        raw_output = response.json().get("response", "{}")
    else:
        headers = {"Content-Type": "application/json"}
        if api_key.strip():
            headers["Authorization"] = f"Bearer {api_key.strip()}"
        payload = {
            "model": model_name,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
            "temperature": 0.0,
            "response_format": {"type": "json_object"},
        }
        response = requests.post(f"{clean_url}/chat/completions", headers=headers, json=payload, timeout=180)
        response.raise_for_status()
        raw_output = response.json()["choices"][0]["message"]["content"]

    raw_output = re.sub(r"<think>.*?</think>", "", raw_output, flags=re.DOTALL).strip()
    raw_output = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_output).strip()
    try:
        items = json.loads(raw_output).get("items", [])
        return [i for i in items if i.get("type", "").upper() in allowed_categories]
    except json.JSONDecodeError:
        return []


def build_replacement_map(all_items: list[dict]) -> dict[str, str]:
    mapping, counters = {}, {}
    sorted_items = sorted(all_items, key=lambda x: len(x.get("text", "")), reverse=True)
    for item in sorted_items:
        original = item.get("text", "").strip()
        category = item.get("type", "DATEN").upper()
        if len(original) < 2 or original in mapping:
            continue
        counters[category] = counters.get(category, 0) + 1
        mapping[original] = f"[{category}_{counters[category]}]"
    return mapping


def get_all_docx_paragraphs(doc) -> list[Paragraph]:
    paragraphs = [Paragraph(p, doc) for p in doc.element.body.iter(qn("w:p"))]
    for section in doc.sections:
        for hf in [
            section.header, section.first_page_header, section.even_page_header,
            section.footer, section.first_page_footer, section.even_page_footer,
        ]:
            if hf is not None:
                hf_elem = getattr(hf, "_element", None)
                if hf_elem is not None:
                    paragraphs.extend(Paragraph(p, hf) for p in hf_elem.iter(qn("w:p")))
    return paragraphs


def remove_docx_images(doc) -> int:
    removed = 0
    for tag in ("w:drawing", "w:pict"):
        for elem in list(doc.element.body.iter(qn(tag))):
            if elem.getparent() is not None:
                elem.getparent().remove(elem)
                removed += 1
    return removed


def replace_in_paragraph(paragraph: Paragraph, mapping: dict[str, str]):
    if not paragraph.text:
        return
    for original, placeholder in mapping.items():
        if original in paragraph.text:
            replaced_in_run = False
            for run in paragraph.runs:
                if original in run.text:
                    run.text = run.text.replace(original, placeholder)
                    replaced_in_run = True
            if not replaced_in_run and original in paragraph.text:
                new_text = paragraph.text.replace(original, placeholder)
                if paragraph.runs:
                    paragraph.runs[0].text = new_text
                    for r in paragraph.runs[1:]:
                        r.text = ""


def anonymize_document(
    file_path: Path,
    provider: str = "Ollama (Lokal)",
    base_url: str = "http://127.0.0.1:11434",
    model_name: str = "qwen3:14b",
    api_key: str = "",
    enabled_categories: Optional[list[str]] = None,
    remove_images: bool = True,
    apply_existing_json: bool = False,
    progress_callback: Optional[Callable[[float, str], None]] = None,
) -> tuple[Path, Path]:
    def report(progress: float, message: str):
        if progress_callback:
            progress_callback(progress, message)

    active_cats = enabled_categories or []
    allowed_set = set(active_cats)
    system_prompt = build_system_prompt(active_cats)

    suffix = file_path.suffix.lower()
    log_path = file_path.with_name(f"{file_path.stem}_ersetzungen.json")

    if suffix == ".docx":
        doc = docx.Document(str(file_path))
        all_paragraphs = get_all_docx_paragraphs(doc)

        if apply_existing_json and log_path.exists():
            report(0.5, "Lade vorhandene JSON-Ersetzungsliste...")
            mapping = json.loads(log_path.read_text(encoding="utf-8"))
        elif not active_cats:
            mapping = {}
        else:
            chunks, current_chunk = [], ""
            for p in all_paragraphs:
                txt = p.text.strip()
                if txt:
                    if len(current_chunk) + len(txt) > 3000:
                        chunks.append(current_chunk)
                        current_chunk = txt + "\n"
                    else:
                        current_chunk += txt + "\n"
            if current_chunk:
                chunks.append(current_chunk)

            found_items = []
            for idx, chunk in enumerate(chunks, 1):
                report((idx - 1) / max(len(chunks), 1), f"Analysiere Block {idx}/{len(chunks)} ({model_name})...")
                found_items.extend(query_llm(chunk, provider, base_url, model_name, api_key, system_prompt, allowed_set))

            mapping = build_replacement_map(found_items)
            log_path.write_text(json.dumps(mapping, indent=2, ensure_ascii=False), encoding="utf-8")

        report(0.9, "Ersetze Begriffe im Word-Dokument...")
        for p in all_paragraphs:
            replace_in_paragraph(p, mapping)
        if remove_images:
            remove_docx_images(doc)

        out_path = file_path.with_name(f"{file_path.stem}_anonymisiert.docx")
        doc.save(str(out_path))
        report(1.0, f"Fertig! Gespeichert: {out_path.name}")
        return out_path, log_path

    elif suffix == ".pdf":
        doc = pymupdf.open(str(file_path))
        if apply_existing_json and log_path.exists():
            report(0.5, "Lade vorhandene JSON-Ersetzungsliste...")
            mapping = json.loads(log_path.read_text(encoding="utf-8"))
        elif not active_cats:
            mapping = {}
        else:
            found_items = []
            for page_num, page in enumerate(doc, 1):
                report((page_num - 1) / max(len(doc), 1), f"Analysiere Seite {page_num}/{len(doc)} ({model_name})...")
                found_items.extend(
                    query_llm(page.get_text("text"), provider, base_url, model_name, api_key, system_prompt, allowed_set)
                )

            mapping = build_replacement_map(found_items)
            log_path.write_text(json.dumps(mapping, indent=2, ensure_ascii=False), encoding="utf-8")

        report(0.9, "Schwärze Begriffe & Bilder im PDF...")
        for page in doc:
            for original, placeholder in mapping.items():
                for rect in page.search_for(original):
                    page.add_redact_annot(rect, text=placeholder, fill=(0, 0, 0), text_color=(1, 1, 1))
            if remove_images:
                for img_info in page.get_images(full=True):
                    for img_rect in page.get_image_rects(img_info[0]):
                        page.add_redact_annot(img_rect, text="[BILD/STEMPEL]", fill=(0, 0, 0), text_color=(1, 1, 1))
            page.apply_redactions()

        out_path = file_path.with_name(f"{file_path.stem}_anonymisiert.pdf")
        doc.save(str(out_path), garbage=4, deflate=True)
        report(1.0, f"Fertig! Gespeichert: {out_path.name}")
        return out_path, log_path

    raise ValueError("Nur .docx und .pdf Dateien werden unterstützt.")