import json
import re
import threading
import time
import zipfile
from pathlib import Path
from typing import Callable, Optional
import docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree
import pymupdf
import requests
from locales import TRANSLATIONS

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


def extract_document_images(file_path: Path) -> list[dict]:
    suffix = file_path.suffix.lower()
    if suffix == ".pdf":
        doc = pymupdf.open(str(file_path))
        try:
            images = []
            tolerance = 2
            for page_number, page in enumerate(doc, 1):
                groups: list[dict] = []
                for image_info in page.get_images(full=True):
                    xref = int(image_info[0])
                    if xref <= 0:
                        continue
                    for image_rect in page.get_image_rects(xref):
                        rect = pymupdf.Rect(image_rect)
                        matching_groups = [
                            group for group in groups
                            if (
                                rect.x0 <= group["rect"].x1 + tolerance
                                and rect.x1 >= group["rect"].x0 - tolerance
                                and rect.y0 <= group["rect"].y1 + tolerance
                                and rect.y1 >= group["rect"].y0 - tolerance
                            )
                        ]
                        if not matching_groups:
                            groups.append({"rect": rect, "xrefs": {str(xref)}})
                            continue

                        group = matching_groups[0]
                        group["rect"].include_rect(rect)
                        group["xrefs"].add(str(xref))
                        for other_group in matching_groups[1:]:
                            group["rect"].include_rect(other_group["rect"])
                            group["xrefs"].update(other_group["xrefs"])
                            groups.remove(other_group)

                for group in groups:
                    sorted_xrefs = sorted(group["xrefs"], key=int)
                    pix = page.get_pixmap(
                        clip=group["rect"],
                        dpi=150,
                        alpha=False,
                    )
                    images.append({
                        "id": ",".join(sorted_xrefs),
                        "bytes": pix.tobytes("png"),
                        "label": f"Seite {page_number} ({len(sorted_xrefs)}x)",
                        "pages": [page_number],
                    })
            return images
        finally:
            doc.close()

    if suffix == ".docx":
        with zipfile.ZipFile(file_path, "r") as archive:
            return [
                {
                    "id": name.rsplit("/", 1)[-1],
                    "bytes": archive.read(name),
                    "label": name.rsplit("/", 1)[-1],
                    "pages": [],
                }
                for name in archive.namelist()
                if name.startswith("word/media/") and not name.endswith("/")
            ]

    raise ValueError("Only .docx and .pdf files are supported.")


class OperationCancelled(Exception):
    pass


def format_duration(seconds: float) -> str:
    if seconds < 60:
        return f"{seconds:.1f} s"
    mins = int(seconds // 60)
    rem = seconds % 60
    return f"{mins}m {rem:.1f}s"


def fetch_available_models(provider: str, base_url: str, api_key: str = "") -> list[str]:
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


def build_system_prompt(enabled_categories: list[str], lang_code: str = "de", enable_thinking: bool = False) -> str:
    t = TRANSLATIONS.get(lang_code, TRANSLATIONS["de"])
    cat_defs = t["categories"]
    active_keys = [k for k in enabled_categories if k in cat_defs]
    if not active_keys:
        active_keys = list(cat_defs.keys())

    cat_lines = "\n".join(cat_defs[k]["prompt"] for k in active_keys)
    examples = ", ".join(cat_defs[k]["example"] for k in active_keys[:3])
    allowed_types = ", ".join(active_keys)

    prompt = t["system_prompt_template"].format(
        cat_lines=cat_lines,
        allowed_types=allowed_types,
        examples=examples,
    )
    if not enable_thinking:
        prompt += "\n/no_think"
    return prompt


def query_llm(
    text_chunk: str,
    provider: str,
    base_url: str,
    model_name: str,
    api_key: str,
    system_prompt: str,
    allowed_categories: set[str],
    lang_code: str = "de",
    num_ctx: int = 4096,
    enable_thinking: bool = False,
    temperature: float = 0.0,
    use_cpu: bool = False,
    timeout: Optional[int] = 180,
) -> tuple[list[dict], float]:
    if len(text_chunk.strip()) < 20:
        return [], 0.0

    t = TRANSLATIONS.get(lang_code, TRANSLATIONS["de"])
    clean_url = base_url.rstrip("/")
    user_prompt = t["user_prompt_template"].format(text=text_chunk)
    request_timeout = None if timeout == 0 else timeout

    t0 = time.perf_counter()
    if provider == "Ollama (Lokal)":
        payload = {
            "model": model_name,
            "system": system_prompt,
            "prompt": user_prompt,
            "format": "json",
            "think": enable_thinking,
            "stream": False,
            "options": {
                "temperature": temperature,
                "num_ctx": num_ctx,
            },
        }
        if use_cpu:
            payload["options"]["num_gpu"] = 0
        response = requests.post(f"{clean_url}/api/generate", json=payload, timeout=request_timeout)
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
            "temperature": temperature,
            "response_format": {"type": "json_object"},
        }
        # Für OpenAI-/OpenRouter-Reasoning-Modelle (z. B. o3/gpt-5/qwen3)
        if not enable_thinking and any(tag in model_name.lower() for tag in ("o1", "o3", "gpt-5", "qwen3", "r1")):
            payload["reasoning_effort"] = "none"

        response = requests.post(f"{clean_url}/chat/completions", headers=headers, json=payload, timeout=request_timeout)
        response.raise_for_status()
        raw_output = response.json()["choices"][0]["message"]["content"]
    llm_duration = time.perf_counter() - t0

    raw_output = re.sub(r"<think>.*?</think>", "", raw_output, flags=re.DOTALL).strip()
    raw_output = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_output).strip()
    try:
        items = json.loads(raw_output).get("items", [])
        filtered = [i for i in items if i.get("type", "").upper() in allowed_categories]
        return filtered, llm_duration
    except json.JSONDecodeError:
        return [], llm_duration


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


def remove_docx_images(doc, images_to_remove: set[str] | None = None) -> int:
    removed = 0
    if images_to_remove is None:
        for tag in ("w:drawing", "w:pict"):
            for elem in list(doc.element.body.iter(qn(tag))):
                if elem.getparent() is not None:
                    elem.getparent().remove(elem)
                    removed += 1
        return removed

    relationship_attributes = {qn("r:embed"), qn("r:id")}
    for part in list(doc.part.package.parts):
        matching_relationships = {
            rel_id
            for rel_id, relationship in part.rels.items()
            if not relationship.is_external
            and str(relationship.target_part.partname).rsplit("/", 1)[-1] in images_to_remove
            and str(relationship.target_part.partname).startswith("/word/media/")
        }
        if not matching_relationships:
            continue

        root = getattr(part, "_element", None)
        if root is None:
            continue
        for element in list(root.iter()):
            if element.tag not in {qn("w:drawing"), qn("w:pict")}:
                continue
            referenced_relationships = {
                value
                for descendant in element.iter()
                for attribute, value in descendant.attrib.items()
                if attribute in relationship_attributes
            }
            if referenced_relationships.isdisjoint(matching_relationships):
                continue
            parent = element.getparent()
            if parent is not None:
                parent.remove(element)
                removed += 1

        for rel_id in matching_relationships:
            part.drop_rel(rel_id)
    return removed


def remove_pdf_metadata(doc: pymupdf.Document) -> int:
    metadata = doc.metadata or {}
    removed = sum(
        bool(value) for key, value in metadata.items() if key not in {"format", "encryption"}
    )
    doc.set_metadata({})

    try:
        if doc.get_xml_metadata():
            removed += 1
        doc.del_xml_metadata()
    except Exception:
        pass

    for name in doc.embfile_names():
        doc.embfile_del(name)
        removed += 1

    removed += len(doc.get_toc())
    doc.set_toc([])
    return removed


def remove_docx_metadata(doc: docx.Document) -> int:
    def update_part_xml(part, root):
        if hasattr(part, "_element"):
            part._element = root
        else:
            part._blob = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

    properties = doc.core_properties
    fields = (
        "author",
        "last_modified_by",
        "title",
        "subject",
        "keywords",
        "comments",
        "category",
        "content_status",
        "identifier",
        "language",
    )
    removed = sum(bool(getattr(properties, field)) for field in fields)
    removed += properties.revision != 1

    for field in fields:
        setattr(properties, field, "")
    properties.revision = 1

    core_properties_element = properties._element
    for child in list(core_properties_element):
        if isinstance(child.tag, str) and etree.QName(child).localname != "revision":
            if etree.QName(child).localname not in {
                "creator", "lastModifiedBy", "title", "subject", "keywords",
                "description", "category", "contentStatus", "identifier", "language",
            }:
                removed += bool(child.text)
                core_properties_element.remove(child)

    for part in doc.part.package.parts:
        part_name = str(part.partname).lower()
        if part_name == "/docprops/app.xml":
            root = etree.fromstring(part.blob)
            for element in list(root):
                removed += any(child.text for child in element.iter() if isinstance(child.tag, str))
                root.remove(element)
            update_part_xml(part, root)
        elif part_name == "/docprops/custom.xml":
            root = etree.fromstring(part.blob)
            custom_properties = list(root)
            removed += len(custom_properties)
            for element in custom_properties:
                root.remove(element)
            update_part_xml(part, root)
        elif part_name.endswith("/comments.xml"):
            root = etree.fromstring(part.blob)
            changed = False
            for element in root.iter():
                if not isinstance(element.tag, str):
                    continue
                for attribute in list(element.attrib):
                    if etree.QName(attribute).localname in {"author", "initials"} and element.get(attribute):
                        element.set(attribute, "")
                        removed += 1
                        changed = True
            if changed:
                update_part_xml(part, root)
        elif part_name.endswith("/people.xml"):
            root = etree.fromstring(part.blob)
            changed = False
            for element in list(root.iter()):
                if not isinstance(element.tag, str):
                    continue
                if etree.QName(element).localname == "person":
                    removed += 1
                    parent = element.getparent()
                    if parent is not None:
                        parent.remove(element)
                        changed = True
            if changed:
                update_part_xml(part, root)

    return removed


def replace_in_paragraph(paragraph: Paragraph, mapping: dict[str, str]):
    if not paragraph.text:
        return
    for original in sorted(mapping.keys(), key=len, reverse=True):
        placeholder = mapping[original]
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


def analyze_document(
    file_path: Path,
    provider: str = "Ollama (Lokal)",
    base_url: str = "http://127.0.0.1:11434",
    model_name: str = "qwen3:14b",
    api_key: str = "",
    enabled_categories: Optional[list[str]] = None,
    lang_code: str = "de",
    num_ctx: int = 4096,
    enable_thinking: bool = False,
    temperature: float = 0.0,
    chunk_size: int = 3500,
    cancel_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    use_cpu: bool = False,
    timeout: Optional[int] = 180,
    chunk_overlap: int = 150,
) -> dict:
    """Analysiert das Dokument per KI und speichert eine JSON nur bei Treffern."""
    t = TRANSLATIONS.get(lang_code, TRANSLATIONS["de"])
    start_total = time.perf_counter()
    total_ai_seconds = 0.0

    def check_cancelled():
        if cancel_event is not None and cancel_event.is_set():
            raise OperationCancelled()

    def report(progress: float, message: str):
        if progress_callback:
            progress_callback(progress, message)

    active_cats = enabled_categories or []
    allowed_set = set(active_cats)
    system_prompt = build_system_prompt(active_cats, lang_code, enable_thinking=enable_thinking)
    effective_chunk_size = max(1, int(chunk_size))
    effective_overlap = max(
        0,
        min(int(chunk_overlap), effective_chunk_size // 2),
    )

    def split_text_into_chunks(text: str) -> list[str]:
        chunks = []
        start = 0
        while start < len(text):
            end = min(start + effective_chunk_size, len(text))
            chunks.append(text[start:end])
            if end == len(text):
                break
            next_start = end - effective_overlap
            if next_start <= start:
                next_start = end
            start = next_start
        return chunks

    suffix = file_path.suffix.lower()
    log_path: Optional[Path] = None
    found_items = []

    if not active_cats:
        mapping = {}
    elif suffix == ".docx":
        doc = docx.Document(str(file_path))
        all_paragraphs = get_all_docx_paragraphs(doc)
        document_text = "".join(
            f"{paragraph.text.strip()}\n"
            for paragraph in all_paragraphs
            if paragraph.text.strip()
        )
        chunks = split_text_into_chunks(document_text)

        for idx, chunk in enumerate(chunks, 1):
            check_cancelled()
            elapsed_str = format_duration(time.perf_counter() - start_total)
            base_msg = t["status_block"].format(idx=idx, total=len(chunks), model=model_name)
            report((idx - 1) / max(len(chunks), 1), f"{base_msg} • {elapsed_str}")

            items, dur = query_llm(
                chunk, provider, base_url, model_name, api_key, system_prompt, allowed_set,
                lang_code=lang_code, num_ctx=num_ctx, enable_thinking=enable_thinking, temperature=temperature,
                use_cpu=use_cpu,
                timeout=timeout,
            )
            found_items.extend(items)
            total_ai_seconds += dur

        check_cancelled()
        mapping = build_replacement_map(found_items)

    elif suffix == ".pdf":
        doc = pymupdf.open(str(file_path))
        for page_num, page in enumerate(doc, 1):
            page_chunks = split_text_into_chunks(page.get_text("text"))
            if not page_chunks:
                page_chunks = [""]
            for chunk_idx, chunk in enumerate(page_chunks):
                check_cancelled()
                elapsed_str = format_duration(time.perf_counter() - start_total)
                base_msg = t["status_page"].format(idx=page_num, total=len(doc), model=model_name)
                progress = (
                    page_num - 1 + chunk_idx / len(page_chunks)
                ) / max(len(doc), 1)
                report(progress, f"{base_msg} • {elapsed_str}")

                items, dur = query_llm(
                    chunk, provider, base_url, model_name, api_key, system_prompt, allowed_set,
                    lang_code=lang_code, num_ctx=num_ctx, enable_thinking=enable_thinking, temperature=temperature,
                    use_cpu=use_cpu,
                    timeout=timeout,
                )
                found_items.extend(items)
                total_ai_seconds += dur

        check_cancelled()
        mapping = build_replacement_map(found_items)
    else:
        raise ValueError("Only .docx and .pdf files are supported.")

    if mapping:
        log_path = file_path.with_name(f"{file_path.stem}_ersetzungen.json")
        log_path.write_text(json.dumps(mapping, indent=2, ensure_ascii=False), encoding="utf-8")

    total_elapsed = format_duration(time.perf_counter() - start_total)
    ai_elapsed = format_duration(total_ai_seconds)
    report(
        1.0,
        t["status_analysis_done"].format(elapsed=total_elapsed, ai_time=ai_elapsed, count=len(mapping)),
    )
    return {
        "mapping": mapping,
        "log_path": log_path,
        "elapsed_str": total_elapsed,
        "ai_time_str": ai_elapsed,
    }

def remove_docx_watermarks(doc: docx.Document) -> int:
    """Entfernt Word-Wasserzeichen (Text & Bild) aus allen Kopfzeilen-XMLs."""
    removed = 0
    watermark_markers = ("PowerPlusWaterMarkObject", "WordPictureWatermark", "Watermark")

    for section in doc.sections:
        for header in (section.header, section.first_page_header, section.even_page_header):
            if header is None:
                continue
            header_el = header._element
            for elem in list(header_el.iter()):
                id_attr = elem.get("id", "")
                name_attr = elem.get("name", "")
                # Prüft VML-Shapes/WordArt und Drawing-Namen auf typische Wasserzeichen-IDs
                if any(m.lower() in id_attr.lower() or m.lower() in name_attr.lower() for m in watermark_markers):
                    parent = elem.getparent()
                    if parent is not None:
                        parent.remove(elem)
                        removed += 1
                # Zusätzlich: <w:pict> mit enthaltenem Watermark-Shape komplett entfernen
                elif elem.tag.endswith("}pict"):
                    xml_str = elem.xml if hasattr(elem, "xml") else ""
                    if any(m in xml_str for m in watermark_markers):
                        parent = elem.getparent()
                        if parent is not None:
                            parent.remove(elem)
                            removed += 1
    return removed


def _strip_watermark_from_stream(stream: str) -> str:
    # 1. /OC /MCx BDC ... EMC entfernen, falls Watermark-Tag im Block steht
    stream = re.sub(
        r"/OC\s+/[^\s]*(?:[Ww]atermark|[Ww]asserzeichen)[^\s]*\s+BDC.*?EMC",
        "",
        stream,
        flags=re.DOTALL,
    )

    # 2. q ... cm ... BT ... ET ... Q Blöcke mit Rotations-Matrix (b oder c != 0) entfernen
    def _drop_rotated_q(match: re.Match) -> str:
        block = match.group(0)
        cm = re.search(
            r"([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+[-+]?\d*\.?\d+\s+[-+]?\d*\.?\d+\s+cm\b",
            block,
        )
        if cm:
            b, c = float(cm.group(2)), float(cm.group(3))
            if (abs(b) > 0.1 or abs(c) > 0.1) and "BT" in block:
                return ""
        return block

    stream = re.sub(r"q\b[^qQ]*?Q\b", _drop_rotated_q, stream, flags=re.DOTALL)

    # 3. Falls doch über Tm gedreht: BT ... Tm ... ET entfernen
    def _drop_rotated_bt(match: re.Match) -> str:
        block = match.group(0)
        tm = re.search(
            r"([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+[-+]?\d*\.?\d+\s+[-+]?\d*\.?\d+\s+Tm\b",
            block,
        )
        if tm:
            b, c = float(tm.group(2)), float(tm.group(3))
            if abs(b) > 0.1 or abs(c) > 0.1:
                return ""
        return block

    stream = re.sub(r"BT\b.*?\bET", _drop_rotated_bt, stream, flags=re.DOTALL)
    return stream


def remove_pdf_watermarks(doc: pymupdf.Document) -> int:
    removed = 0
    watermark_keywords = ("watermark", "wasserzeichen")

    # 1. OCG-Ebenen (Layer) ausschalten
    try:
        ocgs = doc.get_ocgs()
        if ocgs:
            wm_ocgs = [
                xref
                for xref, info in ocgs.items()
                if any(kw in str(info.get("name", "")).lower() for kw in watermark_keywords)
            ]
            if wm_ocgs:
                doc.set_ocg_states(on=None, off=wm_ocgs)
                removed += len(wm_ocgs)
    except Exception:
        pass

    # 2. Seiten-Content-Streams bereinigen
    for page in doc:
        page.clean_contents()
        for xref in page.get_contents():
            try:
                raw = doc.xref_stream(xref).decode("latin-1", errors="ignore")
                cleaned = _strip_watermark_from_stream(raw)
                if cleaned != raw:
                    doc.update_stream(xref, cleaned.encode("latin-1"))
                    removed += 1
            except Exception:
                pass

    # 3. Form-XObjects (hier verstecken PDF-Generatoren Wasserzeichen am liebsten!)
    for xref in range(1, doc.xref_length()):
        try:
            obj_str = doc.xref_object(xref)
            if "/Subtype /Form" in obj_str:
                raw = doc.xref_stream(xref).decode("latin-1", errors="ignore")
                cleaned = _strip_watermark_from_stream(raw)
                if cleaned != raw:
                    doc.update_stream(xref, cleaned.encode("latin-1"))
                    removed += 1
        except Exception:
            pass

    # 4. /Watermark-Annotationen löschen
    for page in doc:
        for annot in list(page.annots() or []):
            if annot.type[1] == "Watermark" or any(
                kw in str(annot.info).lower() for kw in watermark_keywords
            ):
                page.delete_annot(annot)
                removed += 1

    return removed

def apply_anonymization(
    file_path: Path,
    mapping: dict[str, str],
    remove_images: bool = True,
    remove_watermarks: bool = False,
    lang_code: str = "de",
    cancel_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    remove_metadata: bool = False,
    images_to_remove: set[str] | None = None,
    redaction_style: str = "black_white",
) -> dict:
    """Wendet Ersetzungen und Dokumentoptionen an; JSON wird nur bei Ersetzungen gespeichert."""
    t = TRANSLATIONS.get(lang_code, TRANSLATIONS["de"])
    start_total = time.perf_counter()

    def check_cancelled():
        if cancel_event is not None and cancel_event.is_set():
            raise OperationCancelled()

    def report(progress: float, message: str):
        if progress_callback:
            progress_callback(progress, message)

    log_path: Optional[Path] = None
    if mapping:
        log_path = file_path.with_name(f"{file_path.stem}_ersetzungen.json")
        log_path.write_text(json.dumps(mapping, indent=2, ensure_ascii=False), encoding="utf-8")

    suffix = file_path.suffix.lower()
    if suffix == ".docx":
        check_cancelled()
        report(0.4, t["status_apply_docx"])
        doc = docx.Document(str(file_path))
        all_paragraphs = get_all_docx_paragraphs(doc)
        for p in all_paragraphs:
            replace_in_paragraph(p, mapping)
        if remove_images:
            remove_docx_images(doc, images_to_remove)
        if remove_watermarks:
            remove_docx_watermarks(doc)
        if remove_metadata:
            remove_docx_metadata(doc)

        check_cancelled()
        out_path = file_path.with_name(f"{file_path.stem}_anonymisiert.docx")
        doc.save(str(out_path))

        total_elapsed = format_duration(time.perf_counter() - start_total)
        report(1.0, t["status_done"].format(elapsed=total_elapsed, ai_time="0.0 s", filename=out_path.name))
        return {"out_path": out_path, "log_path": log_path, "elapsed_str": total_elapsed, "ai_time_str": "0.0 s"}

    elif suffix == ".pdf":
        check_cancelled()
        report(0.4, t["status_apply_pdf"])
        redaction_styles = {
            "black_white": ((0, 0, 0), (1, 1, 1), True),
            "white_black": ((1, 1, 1), (0, 0, 0), True),
            "black_only": ((0, 0, 0), None, False),
        }
        try:
            (
                redaction_fill,
                redaction_text_color,
                show_redaction_text,
            ) = redaction_styles[redaction_style]
        except KeyError:
            raise ValueError(f"Unsupported PDF redaction style: {redaction_style}") from None

        doc = pymupdf.open(str(file_path))
        selected_xrefs = (
            {
                xref.strip()
                for image_id in images_to_remove
                for xref in image_id.split(",")
                if xref.strip()
            }
            if images_to_remove is not None
            else None
        )
        if remove_watermarks:
            remove_pdf_watermarks(doc)
        for page in doc:
            check_cancelled()
            page_area = page.rect.width * page.rect.height
            for original in sorted(mapping.keys(), key=len, reverse=True):
                placeholder = mapping[original]
                for rect in page.search_for(original):
                    # Sicherheitsnetz: normale Textzeilen sind flach (< 40 pt hoch).
                    # Hohe Boxen sind fast immer diagonaler Wasserzeichen-Text.
                    if rect.height > 40 or (rect.width * rect.height) > page_area * 0.15:
                        continue
                    page.add_redact_annot(
                        rect,
                        text=placeholder if show_redaction_text else None,
                        fill=redaction_fill,
                        text_color=redaction_text_color,
                    )
            if remove_images:
                for img_info in page.get_images(full=True):
                    if selected_xrefs is not None and str(img_info[0]) not in selected_xrefs:
                        continue
                    for img_rect in page.get_image_rects(img_info[0]):
                        page.add_redact_annot(
                            img_rect,
                            text="[BILD/STEMPEL]" if show_redaction_text else None,
                            fill=redaction_fill,
                            text_color=redaction_text_color,
                        )
            page.apply_redactions()

        if remove_metadata:
            remove_pdf_metadata(doc)

        check_cancelled()
        out_path = file_path.with_name(f"{file_path.stem}_anonymisiert.pdf")
        doc.save(str(out_path), garbage=4, deflate=True)

        total_elapsed = format_duration(time.perf_counter() - start_total)
        report(1.0, t["status_done"].format(elapsed=total_elapsed, ai_time="0.0 s", filename=out_path.name))
        return {"out_path": out_path, "log_path": log_path, "elapsed_str": total_elapsed, "ai_time_str": "0.0 s"}

    raise ValueError("Only .docx and .pdf files are supported.")

def deanonymize_document(
    file_path: Path,
    json_path: Path,
    lang_code: str = "de",
    cancel_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None,
) -> dict:
    t = TRANSLATIONS.get(lang_code, TRANSLATIONS["de"])
    start_total = time.perf_counter()

    def check_cancelled():
        if cancel_event is not None and cancel_event.is_set():
            raise OperationCancelled()

    def report(progress: float, message: str):
        if progress_callback:
            progress_callback(progress, message)

    if not json_path.exists():
        raise FileNotFoundError(f"JSON file not found: {json_path}")

    check_cancelled()
    report(0.2, t["status_loading_json"])
    raw_mapping: dict[str, str] = json.loads(json_path.read_text(encoding="utf-8"))
    reverse_mapping = {placeholder: original for original, placeholder in raw_mapping.items() if placeholder}

    suffix = file_path.suffix.lower()
    clean_stem = file_path.stem.removesuffix("_anonymisiert")

    if suffix == ".docx":
        check_cancelled()
        report(0.5, t["status_restore_docx"])
        doc = docx.Document(str(file_path))
        all_paragraphs = get_all_docx_paragraphs(doc)
        for p in all_paragraphs:
            replace_in_paragraph(p, reverse_mapping)

        check_cancelled()
        out_path = file_path.with_name(f"{clean_stem}_restored.docx")
        doc.save(str(out_path))

        total_elapsed = format_duration(time.perf_counter() - start_total)
        report(1.0, t["status_done"].format(elapsed=total_elapsed, ai_time="0.0 s", filename=out_path.name))
        return {"out_path": out_path, "elapsed_str": total_elapsed}

    elif suffix == ".pdf":
        doc = pymupdf.open(str(file_path))
        total_pages = max(len(doc), 1)
        for idx, page in enumerate(doc, 1):
            check_cancelled()
            report(0.4 + 0.5 * (idx / total_pages), t["status_restore_pdf"].format(idx=idx, total=total_pages))
            for placeholder in sorted(reverse_mapping.keys(), key=len, reverse=True):
                original = reverse_mapping[placeholder]
                for rect in page.search_for(placeholder):
                    page.add_redact_annot(
                        rect,
                        text=original,
                        fontsize=max(rect.height * 0.78, 7),
                        fill=(1, 1, 1),
                        text_color=(0, 0, 0),
                    )
            page.apply_redactions()

        check_cancelled()
        out_path = file_path.with_name(f"{clean_stem}_restored.pdf")
        doc.save(str(out_path), garbage=4, deflate=True)

        total_elapsed = format_duration(time.perf_counter() - start_total)
        report(1.0, t["status_done"].format(elapsed=total_elapsed, ai_time="0.0 s", filename=out_path.name))
        return {"out_path": out_path, "elapsed_str": total_elapsed}

    raise ValueError("Only .docx and .pdf files are supported.")