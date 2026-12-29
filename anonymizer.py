import json
import ipaddress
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

REGEX_PATTERNS = {
    "EMAIL": re.compile(
        r"\b[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}\b",
        re.IGNORECASE,
    ),
    "IBAN": re.compile(
        r"\b[A-Z]{2}\d{2}(?:\s?\d{4}){3,7}\s?\d{0,4}\b",
        re.IGNORECASE,
    ),
    "URL": re.compile(
        r"""\b(?:https?://|www\.)[^\s<>"')]+(?<![.,;:!?])""",
        re.IGNORECASE,
    ),
    "PHONE": re.compile(
        r"(?<!\w)(?:(?:\+\d{1,3}|00\d{1,3})[\s()./-]*\(?\d{1,5}\)?"
        r"(?:[\s./-]*\d{2,}){1,4}|0(?:[\s()./-]*\d){1,5}"
        r"[\s./-]*\d{3,}(?:[\s./-]*\d{2,}){0,3})(?!\w)"
    ),
    "IP": re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b"),
    "DATUM": re.compile(
        r"(?<![^\W_])(?:"
        r"(?:0?[1-9]|[12]\d|3[01])\.(?:0?[1-9]|1[0-2])\.\d{4}"
        r"|\d{4}-(?:0?[1-9]|1[0-2])-(?:0?[1-9]|[12]\d|3[01])"
        r")(?![^\W_])(?!\.\d)"
    ),
}

REGEX_CATEGORY_ALIASES = {
    "EMAIL": "KONTAKT",
    "URL": "KONTAKT",
    "PHONE": "KONTAKT",
    "IBAN": "ID",
    "IP": "ID",
    "DATUM": "DATUM",
}


def extract_regex_entities(text: str, allowed_categories: set[str]) -> list[dict]:
    allowed = {category.upper() for category in allowed_categories}
    iban_spans = (
        [match.span() for match in REGEX_PATTERNS["IBAN"].finditer(text)]
        if {"PHONE", "KONTAKT"}.intersection(allowed)
        else []
    )
    entities = []
    for pattern_category, pattern in REGEX_PATTERNS.items():
        if pattern_category in allowed:
            output_category = pattern_category
        else:
            output_category = REGEX_CATEGORY_ALIASES[pattern_category]
            if output_category not in allowed:
                continue

        for match in pattern.finditer(text):
            matched_text = match.group(0).strip()
            if pattern_category == "PHONE":
                digits = re.sub(r"\D", "", matched_text)
                if (
                    len(digits) < 7
                    or re.fullmatch(r"\d{4}", matched_text)
                    or re.match(r"^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b", matched_text)
                    or re.match(r"^\d{4}-\d{2}-\d{2}\b", matched_text)
                    or (
                        "." in matched_text
                        and re.search(r"\b\d{1,2}\.\d{1,2}\.\d{2,4}\b", matched_text)
                    )
                    or any(
                        match.start() < iban_end and match.end() > iban_start
                        for iban_start, iban_end in iban_spans
                    )
                ):
                    continue
            elif pattern_category == "IP":
                try:
                    ipaddress.IPv4Address(matched_text)
                except ipaddress.AddressValueError:
                    continue
            entities.append({"text": matched_text, "type": output_category})
    return entities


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


class NoTextLayerError(Exception):
    pass


def has_pdf_text_layer(file_path: Path, min_chars: int = 20) -> bool:
    if min_chars <= 0:
        return True

    text_char_count = 0
    with pymupdf.open(str(file_path)) as doc:
        for page in doc:
            text_char_count += len(page.get_text("text").strip())
            if text_char_count >= min_chars:
                return True
    return False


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


_ENTITY_EDGE_PUNCTUATION = " \t\r\n.,;:!?\"'`´‘’“”„()[]{}<>"
_PERSON_TITLES = {"herr", "herrn", "frau", "dr", "prof"}
_PERSON_S_ENDING_EXCEPTIONS = {
    "andreas", "boris", "dennis", "doris", "elias", "franz", "hannes",
    "hans", "iris", "james", "johannes", "jonas", "klaus", "louis",
    "lukas", "markus", "matthias", "niklas", "thomas", "tobias",
}


def _clean_entity_display(text: str) -> str:
    return " ".join(text.split()).strip(_ENTITY_EDGE_PUNCTUATION)


def _person_base_form(text: str) -> tuple[str, bool, bool]:
    tokens = _clean_entity_display(text).split()
    had_title = False
    while tokens and tokens[0].casefold().rstrip(".") in _PERSON_TITLES:
        tokens.pop(0)
        had_title = True

    had_genitive = False
    if tokens:
        last_token = tokens[-1]
        folded_last = last_token.casefold()
        if folded_last.endswith(("'s", "’s")) and len(last_token) > 2:
            tokens[-1] = last_token[:-2]
            had_genitive = True
        elif (
            len(last_token) > 3
            and folded_last.endswith("s")
            and folded_last not in _PERSON_S_ENDING_EXCEPTIONS
        ):
            tokens[-1] = last_token[:-1]
            had_genitive = True
    return " ".join(tokens), had_title, had_genitive


def _normalize_entity(text: str, category: str) -> str:
    cleaned = _clean_entity_display(text)
    normalized_category = category.upper()
    if normalized_category == "PERSON":
        cleaned, _, _ = _person_base_form(cleaned)
    normalized = cleaned.casefold()
    if normalized_category in {"ID", "KONTAKT"}:
        normalized = re.sub(r"[\s\-/]+", "", normalized)
    return normalized


def _preferred_canonical_candidate(item: dict) -> tuple:
    original = _clean_entity_display(str(item["text"]))
    if item["category"] == "PERSON":
        base_form, had_title, had_genitive = _person_base_form(original)
        return (
            had_title or had_genitive,
            -len(base_form.split()),
            -len(base_form),
            base_form.casefold(),
            base_form,
        )
    return (False, 0, -len(original), original.casefold(), original)


def _person_alias_info(text: str) -> tuple[str, str, bool] | None:
    cleaned = _clean_entity_display(text)
    if "," in cleaned:
        surname, given = (part.strip() for part in cleaned.split(",", 1))
        surname_parts = surname.split()
        given_parts = given.split()
        if len(surname_parts) == 1 and len(given_parts) == 1:
            given_name = given_parts[0].rstrip(".")
            return (
                _normalize_entity(surname, "PERSON"),
                given_name.casefold(),
                len(given_name) == 1,
            )

    parts = cleaned.split()
    if len(parts) == 2 and len(parts[0].rstrip(".")) == 1:
        initial = parts[0].rstrip(".").casefold()
        return _normalize_entity(parts[1], "PERSON"), initial, True
    return None


def build_replacement_map(
    all_items: list[dict],
    grouping_mode: str = "compact",
) -> dict[str, str]:
    if grouping_mode not in {"compact", "grouped", "separate"}:
        raise ValueError(f"Unsupported grouping mode: {grouping_mode}")

    sorted_items = sorted(
        all_items,
        key=lambda item: len(str(item.get("text", ""))),
        reverse=True,
    )
    if grouping_mode == "separate":
        mapping = {}
        counters = {}
        seen_spellings = set()
        for item in sorted_items:
            original = _clean_entity_display(str(item.get("text", "")))
            category = str(item.get("type", "DATEN")).upper()
            if len(original) < 2 or original in seen_spellings:
                continue
            seen_spellings.add(original)
            counters[category] = counters.get(category, 0) + 1
            mapping[original] = f"[{category}_{counters[category]}]"
        return mapping

    groups = []
    normalized_groups = {}
    single_person_groups = {}
    person_surname_groups = {}

    for item in sorted_items:
        original = _clean_entity_display(str(item.get("text", "")))
        category = str(item.get("type", "DATEN")).upper()
        normalized = _normalize_entity(original, category)
        if len(original) < 2 or not normalized:
            continue

        group_key = (category, normalized)
        group = normalized_groups.get(group_key)
        person_tokens = normalized.split() if category == "PERSON" else []
        is_person_alias = category == "PERSON" and _person_alias_info(original) is not None

        if group is None and category == "PERSON":
            if len(person_tokens) == 1:
                surname = person_tokens[0]
                group = person_surname_groups.get(surname)
                if group is None:
                    group = next(
                        (
                            candidate
                            for candidate in groups
                            if candidate["category"] == "PERSON"
                            and candidate["person_full_norm"] is not None
                            and candidate["person_full_norm"].split()[-1] == surname
                            and surname not in person_surname_groups
                        ),
                        None,
                    )
                if group is not None:
                    person_surname_groups[surname] = group
                    normalized_groups[group_key] = group
            elif len(person_tokens) > 1:
                surname = person_tokens[-1]
                possible_group = single_person_groups.get(surname)
                if possible_group is not None and possible_group["person_full_norm"] is None:
                    group = possible_group
                    group["person_full_norm"] = normalized
                    person_surname_groups[surname] = group
                    normalized_groups[group_key] = group

        if group is None:
            group = {
                "category": category,
                "items": [],
                "person_full_norm": (
                    normalized
                    if len(person_tokens) > 1
                    and not (grouping_mode == "grouped" and is_person_alias)
                    else None
                ),
            }
            groups.append(group)
            normalized_groups[group_key] = group
            if category == "PERSON" and len(person_tokens) == 1:
                single_person_groups.setdefault(person_tokens[0], group)

        if not any(existing["text"] == original for existing in group["items"]):
            group["items"].append({"text": original, "category": category})

    if grouping_mode == "grouped":
        merged_groups = set()
        full_person_groups = [
            group
            for group in groups
            if group["category"] == "PERSON" and group["person_full_norm"] is not None
        ]
        for alias_group in groups:
            if alias_group["category"] != "PERSON":
                continue
            for item in alias_group["items"]:
                alias_info = _person_alias_info(item["text"])
                if alias_info is None:
                    continue
                surname, given_name, is_initial = alias_info
                candidates = []
                for candidate in full_person_groups:
                    full_name = candidate["person_full_norm"].split()
                    if len(full_name) < 2 or full_name[-1] != surname:
                        continue
                    first_name = full_name[0]
                    if (
                        first_name.startswith(given_name)
                        if is_initial
                        else first_name == given_name
                    ):
                        candidates.append(candidate)
                if len(candidates) == 1 and candidates[0] is not alias_group:
                    target = candidates[0]
                    for alias_item in alias_group["items"]:
                        if not any(
                            existing["text"] == alias_item["text"]
                            for existing in target["items"]
                        ):
                            target["items"].append(alias_item)
                    merged_groups.add(id(alias_group))
                    break
        groups = [group for group in groups if id(group) not in merged_groups]

    mapping = {}
    counters = {}
    for group in groups:
        canonical_item = min(group["items"], key=_preferred_canonical_candidate)
        canonical = _preferred_canonical_candidate(canonical_item)[-1]
        category = group["category"]
        if len(canonical) < 2 or canonical in mapping:
            continue
        counters[category] = counters.get(category, 0) + 1
        placeholder = f"[{category}_{counters[category]}]"
        if grouping_mode == "compact":
            mapping[canonical] = placeholder
            continue

        group_spellings = sorted(
            {item["text"] for item in group["items"]},
            key=lambda spelling: (
                spelling != canonical,
                -len(spelling),
                spelling.casefold(),
                spelling,
            ),
        )
        for spelling in group_spellings:
            mapping.setdefault(spelling, placeholder)
    return mapping


def build_location_map(
    all_items: list[dict],
    mapping: dict[str, str],
) -> dict[str, list[str]]:
    entries = []
    for canonical, placeholder in mapping.items():
        category_match = re.search(r"\[([A-Z]+)_\d+\]", placeholder, re.IGNORECASE)
        if category_match:
            category = category_match.group(1).upper()
            entries.append(
                (
                    canonical,
                    placeholder,
                    category,
                    _clean_entity_display(canonical),
                    _normalize_entity(canonical, category),
                )
            )

    locations: dict[str, list[str]] = {canonical: [] for canonical, *_ in entries}
    seen_locations: dict[str, set[str]] = {canonical: set() for canonical, *_ in entries}
    for item in all_items:
        location = item.get("location")
        if not location:
            continue
        text = _clean_entity_display(str(item.get("text", "")))
        category = str(item.get("type", "DATEN")).upper()
        normalized = _normalize_entity(text, category)
        category_entries = [
            entry for entry in entries if entry[2] == category
        ]
        matching_entries = [
            entry for entry in category_entries if entry[3] == text
        ]
        if not matching_entries:
            matching_entries = [
                entry for entry in category_entries if entry[3].casefold() == text.casefold()
            ]
        if not matching_entries:
            matching_entries = [
                entry for entry in category_entries if entry[4] == normalized
            ]
        if not matching_entries:
            matching_entries = [
                entry
                for entry in category_entries
                if any(
                    pattern.fullmatch(text)
                    for pattern in _replacement_patterns_for_pass(
                        entry[0], entry[1], 2
                    )
                )
            ]
        if not matching_entries and category == "PERSON":
            person_tokens = normalized.split()
            if person_tokens:
                surname = person_tokens[-1]
                matching_entries = [
                    entry
                    for entry in category_entries
                    if entry[4].split()[-1:] == [surname]
                    and (
                        len(person_tokens) == 1
                        or len(entry[4].split()) == 1
                    )
                ][:1]

        if matching_entries:
            placeholder = matching_entries[0][1]
            grouped_entries = [
                entry for entry in entries if entry[1] == placeholder
            ]
            for canonical, *_ in grouped_entries:
                if location not in seen_locations[canonical]:
                    locations[canonical].append(location)
                    seen_locations[canonical].add(location)
    return locations


_COMPANY_CATEGORIES = {"FIRMA", "ORGANISATION", "ORGANIZATION", "ORG", "COMPANY"}
_LEGAL_FORM_PATTERNS = (
    r"GmbH[\s._\-/]*&[\s._\-/]*Co\.?[\s._\-/]*KG",
    r"GmbH",
    r"KG",
    r"UG",
    r"AG",
    r"OHG",
    r"GbR",
    r"e\.?[\s._\-/]*V\.?",
    r"mbH",
    r"SE",
    r"Ltd\.?",
    r"Inc\.?",
)


def _company_variant_body(original: str, include_optional_legal_form: bool = True) -> str:
    legal_form_pattern = None
    core = original
    for candidate in _LEGAL_FORM_PATTERNS:
        match = re.search(
            rf"(?i)[\s._\-/]*(?P<form>{candidate})$",
            original,
        )
        if match:
            core = original[:match.start()].rstrip(" \t._-/")
            legal_form_pattern = candidate
            break

    def token_pattern(token: str) -> str:
        letters = [character for character in token if character.isalnum()]
        if not letters:
            return ""
        separator = r"[\s._\-/]*"
        body = separator.join(re.escape(character) for character in letters)
        if token.endswith("."):
            body += r"\.?"
        return body

    def words_pattern(text: str) -> str:
        words = re.findall(r"[^\W_]+(?:\.[^\W_]+)*\.?", text.strip(), re.UNICODE)
        patterns = [token_pattern(word) for word in words]
        patterns = [pattern for pattern in patterns if pattern]
        return r"[\s._\-/]*".join(patterns)

    core_pattern = words_pattern(core)
    if legal_form_pattern and core:
        legal_form = rf"[\s._\-/]*{legal_form_pattern}"
        if include_optional_legal_form:
            return rf"{core_pattern}(?:{legal_form})?"
        return rf"{core_pattern}{legal_form}"
    return words_pattern(original)


_COMPANY_IGNORED_TOKENS = {
    "gmbh", "kg", "ag", "ohg", "ug", "gbr", "e.v", "ev", "se", "mbh",
    "co", "ltd", "inc", "und", "der", "die", "das", "für", "von",
    "technik", "haustechnik", "bau", "system", "systeme", "service",
    "services", "gruppe", "group", "partner", "holding", "consulting",
    "management", "projekt", "projekte", "handel", "vertrieb", "industrie",
    "energie", "software", "solutions", "media", "digital", "immobilien",
    "logistik", "engineering", "werk", "werke",
}


def _extract_company_tokens(original: str) -> list[str]:
    core = original
    for candidate in _LEGAL_FORM_PATTERNS:
        match = re.search(rf"(?i)[\s._\-/]+(?:{candidate})$", core)
        if match:
            core = core[:match.start()].rstrip(" \t._-/")
            break

    tokens = re.findall(r"[^\W_]+(?:\.[^\W_]+)*\.?", core, re.UNICODE)
    significant_tokens = []
    seen = set()
    for token in tokens:
        normalized = token.casefold().rstrip(".")
        is_dotted_abbreviation = bool(re.fullmatch(r"(?:[^\W\d_]\.){2,}", token, re.UNICODE))
        if normalized in _COMPANY_IGNORED_TOKENS:
            continue
        if len(normalized) < 4 and not is_dotted_abbreviation:
            continue
        if normalized not in seen:
            significant_tokens.append(token)
            seen.add(normalized)
    return significant_tokens


def _company_token_pattern(token: str) -> re.Pattern:
    return re.compile(
        rf"(?<![^\W_]){_company_variant_body(token)}(?![^\W_])",
        re.IGNORECASE,
    )


def _expand_variant_pattern(
    original: str,
    placeholder: str,
    pass_number: int | None = None,
) -> re.Pattern:
    raw_original = str(original).strip()
    reverse_placeholder = re.fullmatch(r"\[[A-Z]+_\d+\]", raw_original, re.IGNORECASE)
    original = raw_original if reverse_placeholder else _clean_entity_display(raw_original)
    if not original:
        return re.compile(r"(?!)")

    placeholder_category = re.search(r"\[([A-Z]+)_\d+\]", placeholder, re.IGNORECASE)
    category_match = placeholder_category or (
        re.search(r"\[([A-Z]+)_\d+\]", original, re.IGNORECASE)
        if reverse_placeholder
        else None
    )
    category = category_match.group(1).upper() if category_match else ""

    if reverse_placeholder:
        body = re.escape(original)
        suffix = ""
    elif category == "PERSON":
        person_base, _, _ = _person_base_form(original)
        words = person_base.split()
        if not words:
            return re.compile(r"(?!)")
        name_separator = r"[\s._]+"
        full_name = name_separator.join(re.escape(word) for word in words)
        if pass_number == 1:
            body = full_name
            suffix = ""
            return re.compile(rf"(?<![^\W_]){body}(?![^\W_])", re.IGNORECASE)
        title = r"(?:herrn?|frau|dr\.?|prof\.?)"
        title_prefix = rf"(?:(?:{title}){name_separator})*"
        genitive_suffix = r"(?:['’]s|s)?"
        person_patterns = [rf"{title_prefix}{full_name}{genitive_suffix}"]
        if len(words) > 1:
            first_name = re.escape(words[0])
            first_initial = re.escape(words[0][0])
            surname = re.escape(words[-1])
            surname_with_genitive = rf"{surname}{genitive_suffix}"
            surname_variant = rf"(?:{title}){name_separator}{surname_with_genitive}"
            person_patterns.extend(
                [
                    surname_variant,
                    rf"{surname_with_genitive},\s*{first_name}",
                    rf"{surname_with_genitive},\s*{first_initial}\.?",
                    rf"{first_initial}\.?{name_separator}{surname_with_genitive}",
                ]
            )
        body = rf"(?:{'|'.join(person_patterns)})"
        suffix = ""
    elif category in _COMPANY_CATEGORIES:
        body = _company_variant_body(
            original,
            include_optional_legal_form=pass_number != 1,
        )
        suffix = ""
    elif (
        category in {"ID", "KONTAKT"}
        and re.search(r"\d", original)
        and "@" not in original
        and not re.match(r"(?:https?://|www\.)", original, re.IGNORECASE)
    ):
        parts = re.split(r"[\s\-/]+", original.strip())
        if pass_number == 1:
            body = r"\s+".join(re.escape(part) for part in parts if part)
        else:
            body = r"[\s\-/]*".join(re.escape(part) for part in parts if part)
        suffix = ""
    else:
        words = re.split(r"\s+", original)
        body = r"\s+".join(re.escape(word) for word in words)
        suffix = ""

    return re.compile(rf"(?<![^\W_]){body}{suffix}(?![^\W_])", re.IGNORECASE)


def _replacement_patterns_for_pass(
    original: str,
    placeholder: str,
    pass_number: int,
) -> list[re.Pattern]:
    if pass_number == 3:
        category_match = re.search(r"\[([A-Z]+)_\d+\]", placeholder, re.IGNORECASE)
        category = category_match.group(1).upper() if category_match else ""
        if category in _COMPANY_CATEGORIES:
            return [
                _company_token_pattern(token)
                for token in _extract_company_tokens(original)
            ]
        return []
    return [_expand_variant_pattern(original, placeholder, pass_number)]


def _is_exact_pdf_word(rect: pymupdf.Rect, variant: str, words: list[tuple]) -> bool:
    edge_separators = r"^[\W_]+|[\W_]+$"
    normalized_variant = re.sub(edge_separators, "", variant, flags=re.UNICODE).casefold()
    overlapping_words = [
        word[4]
        for word in words
        if rect.intersects(pymupdf.Rect(word[:4]))
    ]
    return (
        len(overlapping_words) == 1
        and re.sub(
            edge_separators, "", overlapping_words[0], flags=re.UNICODE
        ).casefold()
        == normalized_variant
    )


def _rect_overlap_ratio(rect_a: pymupdf.Rect, rect_b: pymupdf.Rect) -> float:
    intersection_width = max(0.0, min(rect_a.x1, rect_b.x1) - max(rect_a.x0, rect_b.x0))
    intersection_height = max(0.0, min(rect_a.y1, rect_b.y1) - max(rect_a.y0, rect_b.y0))
    intersection_area = intersection_width * intersection_height
    smaller_area = min(rect_a.width * rect_a.height, rect_b.width * rect_b.height)
    return intersection_area / smaller_area if smaller_area > 0 else 0.0


def _is_specific_company_sub_variant(sub_variant: str) -> bool:
    tokens = re.findall(r"[^\W_]+(?:\.[^\W_]+)*\.?", sub_variant, re.UNICODE)
    return any(
        token.casefold().rstrip(".") not in _COMPANY_IGNORED_TOKENS
        and len(token.casefold().rstrip(".")) >= 4
        for token in tokens
    )


def _rects_are_near(rect: pymupdf.Rect, anchor: pymupdf.Rect) -> bool:
    line_height = max(rect.height, anchor.height)
    max_gap = line_height * 2
    vertical_gap = max(0, anchor.y0 - rect.y1, rect.y0 - anchor.y1)
    horizontal_gap = max(0, anchor.x0 - rect.x1, rect.x0 - anchor.x1)
    return vertical_gap <= max_gap and horizontal_gap <= max_gap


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
    ordered_entries = sorted(mapping.items(), key=lambda item: len(item[0]), reverse=True)
    for pass_number in (1, 2, 3):
        for original, placeholder in ordered_entries:
            for pattern in _replacement_patterns_for_pass(
                original, placeholder, pass_number
            ):
                for run in paragraph.runs:
                    replaced_text, replacements = pattern.subn(placeholder, run.text)
                    if replacements:
                        run.text = replaced_text

                paragraph_text = paragraph.text
                if pattern.search(paragraph_text):
                    new_text = pattern.sub(placeholder, paragraph_text)
                    if paragraph.runs:
                        paragraph.runs[0].text = new_text
                        for run in paragraph.runs[1:]:
                            run.text = ""


def verify_anonymized_document(out_path: Path, mapping: dict[str, str]) -> list[dict]:
    if not mapping:
        return []

    suffix = out_path.suffix.lower()
    if suffix == ".pdf":
        with pymupdf.open(str(out_path)) as doc:
            text_units = [
                (f"Seite {page_number}", page.get_text("text"))
                for page_number, page in enumerate(doc, 1)
            ]
    elif suffix == ".docx":
        doc = docx.Document(str(out_path))
        text_units = [
            (f"Absatz {paragraph_number}", paragraph.text)
            for paragraph_number, paragraph in enumerate(get_all_docx_paragraphs(doc), 1)
        ]
    else:
        raise ValueError("Only .docx and .pdf files are supported.")

    placeholders = re.compile(r"\[[A-Z]+_\d+\]", re.IGNORECASE)
    ordered_entries = sorted(mapping.items(), key=lambda item: len(item[0]), reverse=True)
    remaining_leaks = []
    seen = set()
    for location, text in text_units:
        placeholder_spans = [match.span() for match in placeholders.finditer(text)]
        for original, placeholder in ordered_entries:
            for pass_number in (1, 2, 3):
                for pattern in _replacement_patterns_for_pass(
                    original, placeholder, pass_number
                ):
                    for match in pattern.finditer(text):
                        if any(
                            match.start() < placeholder_end
                            and match.end() > placeholder_start
                            for placeholder_start, placeholder_end in placeholder_spans
                        ):
                            continue
                        key = (location, match.group(0).casefold(), placeholder.casefold())
                        if key in seen:
                            continue
                        seen.add(key)
                        remaining_leaks.append(
                            {
                                "location": location,
                                "text": match.group(0),
                                "placeholder": placeholder,
                            }
                        )
    return remaining_leaks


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
    grouping_mode: str = "compact",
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
    ai_allowed_categories = allowed_set.intersection(t["categories"])
    system_prompt = build_system_prompt(
        [category for category in active_cats if category in ai_allowed_categories],
        lang_code,
        enable_thinking=enable_thinking,
    )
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

            found_items.extend(
                {**item, "location": f"Block {idx}"}
                for item in extract_regex_entities(chunk, allowed_set)
            )
            if ai_allowed_categories:
                items, dur = query_llm(
                    chunk, provider, base_url, model_name, api_key, system_prompt, ai_allowed_categories,
                    lang_code=lang_code, num_ctx=num_ctx, enable_thinking=enable_thinking, temperature=temperature,
                    use_cpu=use_cpu,
                    timeout=timeout,
                )
                found_items.extend(
                    {**item, "location": f"Block {idx}"}
                    for item in items
                )
                total_ai_seconds += dur

        check_cancelled()
        mapping = build_replacement_map(found_items, grouping_mode=grouping_mode)

    elif suffix == ".pdf":
        if not has_pdf_text_layer(file_path):
            raise NoTextLayerError(str(file_path))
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

                found_items.extend(
                    {**item, "location": f"S. {page_num}"}
                    for item in extract_regex_entities(chunk, allowed_set)
                )
                if ai_allowed_categories:
                    items, dur = query_llm(
                        chunk, provider, base_url, model_name, api_key, system_prompt, ai_allowed_categories,
                        lang_code=lang_code, num_ctx=num_ctx, enable_thinking=enable_thinking, temperature=temperature,
                        use_cpu=use_cpu,
                        timeout=timeout,
                    )
                    found_items.extend(
                        {**item, "location": f"S. {page_num}"}
                        for item in items
                    )
                    total_ai_seconds += dur

        check_cancelled()
        mapping = build_replacement_map(found_items, grouping_mode=grouping_mode)
    else:
        raise ValueError("Only .docx and .pdf files are supported.")

    locations = build_location_map(found_items, mapping) if mapping else {}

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
        "locations": locations,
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
        remaining_leaks = verify_anonymized_document(out_path, mapping) if mapping else []

        total_elapsed = format_duration(time.perf_counter() - start_total)
        report(1.0, t["status_done"].format(elapsed=total_elapsed, ai_time="0.0 s", filename=out_path.name))
        return {
            "out_path": out_path,
            "log_path": log_path,
            "elapsed_str": total_elapsed,
            "ai_time_str": "0.0 s",
            "remaining_leaks": remaining_leaks,
        }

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
            page_text = page.get_text("text")
            page_words = page.get_text("words")
            redacted_rects = []
            ordered_entries = sorted(
                mapping.items(), key=lambda item: len(item[0]), reverse=True
            )
            for pass_number in (1, 2, 3):
                for original, placeholder in ordered_entries:
                    search_patterns = _replacement_patterns_for_pass(
                        original, placeholder, pass_number
                    )
                    matched_variants = {
                        match.group(0)
                        for search_pattern in search_patterns
                        for match in search_pattern.finditer(page_text)
                    }
                    for variant in sorted(matched_variants, key=len, reverse=True):
                        sub_variants = (
                            [part.strip() for part in variant.splitlines() if part.strip()]
                            if "\n" in variant or "\r" in variant
                            else [variant]
                        )
                        category_match = re.search(
                            r"\[([A-Z]+)_\d+\]", placeholder, re.IGNORECASE
                        )
                        category = category_match.group(1).upper() if category_match else ""
                        is_multiline_company = (
                            category in _COMPANY_CATEGORIES
                            and ("\n" in variant or "\r" in variant)
                        )
                        search_candidates = []
                        if is_multiline_company:
                            specific_sub_variants = [
                                sub_variant
                                for sub_variant in sub_variants
                                if _is_specific_company_sub_variant(sub_variant)
                            ]
                            general_sub_variants = [
                                sub_variant
                                for sub_variant in sub_variants
                                if not _is_specific_company_sub_variant(sub_variant)
                            ]
                            specific_candidates = [
                                (sub_variant, rect)
                                for sub_variant in specific_sub_variants
                                for rect in page.search_for(sub_variant)
                            ]
                            specific_rects = [rect for _, rect in specific_candidates]
                            search_candidates.extend(specific_candidates)
                            for sub_variant in general_sub_variants:
                                search_candidates.extend(
                                    (sub_variant, rect)
                                    for rect in page.search_for(sub_variant)
                                    if any(
                                        _rects_are_near(rect, anchor)
                                        for anchor in specific_rects
                                    )
                                )
                        else:
                            search_candidates.extend(
                                (sub_variant, rect)
                                for sub_variant in sub_variants
                                for rect in page.search_for(sub_variant)
                            )

                        for sub_variant, rect in search_candidates:
                            # Hohe Boxen sind fast immer diagonaler Wasserzeichen-Text.
                            if rect.height > 40 or (rect.width * rect.height) > page_area * 0.15:
                                continue
                            if (
                                len(sub_variant.strip()) <= 4
                                and not _is_exact_pdf_word(rect, sub_variant, page_words)
                            ):
                                continue
                            if any(
                                _rect_overlap_ratio(rect, existing_rect) > 0.5
                                for existing_rect in redacted_rects
                            ):
                                continue
                            redacted_rects.append(rect)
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
        remaining_leaks = verify_anonymized_document(out_path, mapping) if mapping else []

        total_elapsed = format_duration(time.perf_counter() - start_total)
        report(1.0, t["status_done"].format(elapsed=total_elapsed, ai_time="0.0 s", filename=out_path.name))
        return {
            "out_path": out_path,
            "log_path": log_path,
            "elapsed_str": total_elapsed,
            "ai_time_str": "0.0 s",
            "remaining_leaks": remaining_leaks,
        }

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
    reverse_mapping = {}
    for original, placeholder in sorted(
        raw_mapping.items(),
        key=lambda item: len(item[0]),
        reverse=True,
    ):
        if placeholder and placeholder not in reverse_mapping:
            reverse_mapping[placeholder] = original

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