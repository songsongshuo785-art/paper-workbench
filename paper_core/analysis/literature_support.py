# -*- coding: utf-8 -*-
from __future__ import annotations

import hashlib
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Sequence, Tuple


DOI_RE = re.compile(r"\b10\.\d{4,9}/[-._;()/:A-Z0-9]+\b", flags=re.IGNORECASE)
YEAR_RE = re.compile(r"\b(19|20)\d{2}\b")
BIB_ENTRY_RE = re.compile(r"@(?P<kind>[A-Za-z]+)\s*\{\s*(?P<key>[^,]+)\s*,", flags=re.MULTILINE)
BIB_FIELD_RE = re.compile(r"(?P<name>[A-Za-z_][A-Za-z0-9_]*)\s*=\s*(?P<value>\{(?:[^{}]|\{[^{}]*\})*\}|\"(?:[^\"\\]|\\.)*\"|[^,\n]+)", flags=re.MULTILINE)
RIS_LINE_RE = re.compile(r"^(?P<tag>[A-Z0-9]{2})\s*-\s?(?P<value>.*)$")


@dataclass
class LiteratureEntry:
    literature_id: str
    source_path: str
    source_type: str
    title: str = ""
    authors: List[str] = field(default_factory=list)
    year: str = ""
    venue: str = ""
    doi: str = ""
    citation_key: str = ""
    abstract: str = ""
    excerpt: str = ""
    notes: str = ""

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


def _sha1_text(text: str) -> str:
    return hashlib.sha1(text.encode("utf-8")).hexdigest()


def _normalize_whitespace(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def _strip_bib_value(value: str) -> str:
    cleaned = str(value or "").strip().rstrip(",").strip()
    if (cleaned.startswith("{") and cleaned.endswith("}")) or (cleaned.startswith('"') and cleaned.endswith('"')):
        cleaned = cleaned[1:-1]
    cleaned = cleaned.replace("\n", " ")
    cleaned = cleaned.replace("{", "").replace("}", "")
    return _normalize_whitespace(cleaned)


def _split_authors(raw: str) -> List[str]:
    cleaned = _normalize_whitespace(raw.replace(";", " and "))
    if not cleaned:
        return []
    if " and " in cleaned:
        parts = [item.strip() for item in cleaned.split(" and ") if item.strip()]
        if parts:
            return parts
    if "," in cleaned and len(cleaned.split(",")) <= 4:
        parts = [item.strip() for item in cleaned.split(",") if item.strip()]
        if len(parts) > 1:
            return parts
    return [cleaned]


def _make_literature_id(source_path: Path, title: str, doi: str, citation_key: str) -> str:
    seed = "|".join([str(source_path.resolve()), title.strip().lower(), doi.strip().lower(), citation_key.strip().lower()])
    return f"lit_{_sha1_text(seed)[:12]}"


def _shorten(text: str, limit: int = 360) -> str:
    cleaned = _normalize_whitespace(text)
    if len(cleaned) <= limit:
        return cleaned
    return cleaned[: limit - 3].rstrip() + "..."


def _find_doi(text: str) -> str:
    match = DOI_RE.search(text or "")
    return match.group(0) if match else ""


def _first_year(text: str) -> str:
    match = YEAR_RE.search(text or "")
    return match.group(0) if match else ""


def _read_text_file(path: Path) -> str:
    for encoding in ("utf-8", "utf-8-sig", "gb18030", "latin-1"):
        try:
            return path.read_text(encoding=encoding)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="ignore")


def _scan_literature_paths(project_root: str) -> List[Path]:
    root = Path(project_root)
    candidates: List[Path] = []
    for folder_name in ("references", "literature"):
        folder = root / folder_name
        if not folder.exists():
            continue
        for pattern in ("*.bib", "*.ris", "*.txt", "*.md", "*.pdf"):
            candidates.extend(folder.rglob(pattern))
    return sorted({path.resolve() for path in candidates})


def _split_bib_entries(text: str) -> List[Tuple[str, str]]:
    entries: List[Tuple[str, str]] = []
    indexes = [match.start() for match in BIB_ENTRY_RE.finditer(text)]
    if not indexes:
        return entries
    indexes.append(len(text))
    for start, end in zip(indexes, indexes[1:]):
        chunk = text[start:end].strip()
        if not chunk:
            continue
        match = BIB_ENTRY_RE.match(chunk)
        if not match:
            continue
        entries.append((match.group("key").strip(), chunk))
    return entries


def _parse_bib_file(path: Path) -> List[LiteratureEntry]:
    text = _read_text_file(path)
    entries: List[LiteratureEntry] = []
    for fallback_key, chunk in _split_bib_entries(text):
        field_map: Dict[str, str] = {}
        for field_match in BIB_FIELD_RE.finditer(chunk):
            field_map[field_match.group("name").strip().lower()] = _strip_bib_value(field_match.group("value"))
        title = field_map.get("title", "")
        authors = _split_authors(field_map.get("author", ""))
        year = field_map.get("year", "") or _first_year(chunk)
        venue = field_map.get("journal", "") or field_map.get("booktitle", "")
        doi = field_map.get("doi", "") or _find_doi(chunk)
        abstract = field_map.get("abstract", "")
        citation_key = field_map.get("id", "") or fallback_key
        entry = LiteratureEntry(
            literature_id=_make_literature_id(path, title, doi, citation_key),
            source_path=str(path.resolve()),
            source_type="bibtex",
            title=title,
            authors=authors,
            year=year,
            venue=venue,
            doi=doi,
            citation_key=citation_key,
            abstract=abstract,
            excerpt=_shorten(abstract or title or chunk),
        )
        entries.append(entry)
    return entries


def _parse_ris_file(path: Path) -> List[LiteratureEntry]:
    text = _read_text_file(path)
    current: Dict[str, List[str]] = {}
    entries: List[LiteratureEntry] = []
    last_tag = ""

    def flush_current() -> None:
        if not current:
            return
        title = next(iter(current.get("TI", []) or current.get("T1", []) or current.get("T2", [])), "")
        authors = current.get("AU", []) or current.get("A1", [])
        year = next(iter(current.get("PY", []) or current.get("Y1", [])), "")
        venue = next(iter(current.get("JO", []) or current.get("JF", []) or current.get("T2", [])), "")
        doi = next(iter(current.get("DO", [])), "")
        abstract = next(iter(current.get("AB", [])), "")
        citation_key = next(iter(current.get("ID", [])), "") or title
        entries.append(
            LiteratureEntry(
                literature_id=_make_literature_id(path, title, doi, citation_key),
                source_path=str(path.resolve()),
                source_type="ris",
                title=title,
                authors=[item for item in authors if item],
                year=_first_year(year),
                venue=venue,
                doi=doi,
                citation_key=citation_key,
                abstract=abstract,
                excerpt=_shorten(abstract or title),
            )
        )

    for raw_line in text.splitlines():
        line = raw_line.rstrip()
        match = RIS_LINE_RE.match(line)
        if not match:
            continuation = _normalize_whitespace(line)
            if continuation and current and last_tag:
                current[last_tag][-1] = _normalize_whitespace(f"{current[last_tag][-1]} {continuation}")
            continue
        tag = match.group("tag")
        value = _normalize_whitespace(match.group("value"))
        last_tag = tag
        if tag == "TY":
            current = {}
            continue
        if tag == "ER":
            flush_current()
            current = {}
            last_tag = ""
            continue
        current.setdefault(tag, []).append(value)
    flush_current()
    return entries


def _parse_text_like_file(path: Path, source_type: str) -> List[LiteratureEntry]:
    text = _read_text_file(path)
    non_empty_lines = [line.strip().lstrip("#").strip() for line in text.splitlines() if line.strip()]
    title = non_empty_lines[0] if non_empty_lines else path.stem
    abstract = " ".join(non_empty_lines[1:4]) if len(non_empty_lines) > 1 else ""
    doi = _find_doi(text)
    year = _first_year(text)
    citation_key = path.stem
    return [
        LiteratureEntry(
            literature_id=_make_literature_id(path, title, doi, citation_key),
            source_path=str(path.resolve()),
            source_type=source_type,
            title=_shorten(title, limit=180),
            authors=[],
            year=year,
            venue="",
            doi=doi,
            citation_key=citation_key,
            abstract=_shorten(abstract, limit=600),
            excerpt=_shorten(text, limit=900),
            notes=_shorten(text, limit=1200),
        )
    ]


def _parse_pdf_file(path: Path) -> List[LiteratureEntry]:
    try:
        import fitz  # type: ignore[import-not-found]
    except ImportError:
        return []

    text_parts: List[str] = []
    try:
        with fitz.open(path) as document:
            page_count = min(len(document), 2)
            for page_index in range(page_count):
                page_text = document.load_page(page_index).get_text("text")
                if page_text:
                    text_parts.append(page_text)
    except Exception:
        return []

    text = "\n".join(text_parts)
    non_empty_lines = [line.strip() for line in text.splitlines() if line.strip()]
    title = non_empty_lines[0] if non_empty_lines else path.stem
    abstract = " ".join(non_empty_lines[1:6]) if len(non_empty_lines) > 1 else ""
    doi = _find_doi(text)
    year = _first_year(text)
    citation_key = path.stem
    return [
        LiteratureEntry(
            literature_id=_make_literature_id(path, title, doi, citation_key),
            source_path=str(path.resolve()),
            source_type="pdf",
            title=_shorten(title, limit=220),
            authors=[],
            year=year,
            venue="",
            doi=doi,
            citation_key=citation_key,
            abstract=_shorten(abstract, limit=800),
            excerpt=_shorten(text, limit=1400),
        )
    ]


def collect_literature_entries(project_root: str) -> List[LiteratureEntry]:
    entries: List[LiteratureEntry] = []
    for path in _scan_literature_paths(project_root):
        suffix = path.suffix.lower()
        if suffix == ".bib":
            entries.extend(_parse_bib_file(path))
        elif suffix == ".ris":
            entries.extend(_parse_ris_file(path))
        elif suffix == ".md":
            entries.extend(_parse_text_like_file(path, "markdown"))
        elif suffix == ".txt":
            entries.extend(_parse_text_like_file(path, "text"))
        elif suffix == ".pdf":
            entries.extend(_parse_pdf_file(path))
    deduped: Dict[Tuple[str, str], LiteratureEntry] = {}
    for entry in entries:
        title_key = _normalize_whitespace(entry.title).lower()
        doi_key = entry.doi.lower().strip()
        key = (doi_key, title_key)
        if key not in deduped:
            deduped[key] = entry
            continue
        existing = deduped[key]
        if len(entry.excerpt or "") > len(existing.excerpt or ""):
            deduped[key] = entry
    return sorted(deduped.values(), key=lambda item: (item.year, item.title.lower()), reverse=True)


def _tokenize(text: str) -> List[str]:
    normalized = re.sub(r"[_/\\\-]+", " ", (text or "").lower())
    return [token for token in re.findall(r"[a-z0-9]{2,}|[\u4e00-\u9fff]{1,4}", normalized) if token]


def _score_entry(entry: LiteratureEntry, query_tokens: Sequence[str]) -> float:
    if not query_tokens:
        return 0.0
    title_tokens = set(_tokenize(entry.title))
    abstract_tokens = set(_tokenize(entry.abstract))
    excerpt_tokens = set(_tokenize(entry.excerpt))
    score = 0.0
    for token in query_tokens:
        if token in title_tokens:
            score += 3.0
        if token in abstract_tokens:
            score += 1.5
        if token in excerpt_tokens:
            score += 0.8
    if entry.doi:
        score += 0.1
    if entry.year:
        score += 0.05
    return score


def select_relevant_literature(entries: Sequence[LiteratureEntry], query_text: str, max_items: int = 4) -> List[LiteratureEntry]:
    query_tokens = _tokenize(query_text)
    scored = [
        (entry, _score_entry(entry, query_tokens))
        for entry in entries
    ]
    selected = [item for item in scored if item[1] > 0]
    if not selected:
        return list(entries[:max_items])
    selected.sort(key=lambda item: (item[1], item[0].year, item[0].title.lower()), reverse=True)
    return [entry for entry, _ in selected[:max_items]]


def render_literature_context(entries: Sequence[LiteratureEntry], query_text: str, max_items: int = 4) -> str:
    selected = select_relevant_literature(entries, query_text, max_items=max_items)
    if not selected:
        return ""
    lines = [
        "Literature evidence you may use:",
        "Use these sources conservatively. If you cite one, append markers like [[CITE:lit_xxx]].",
        "Never cite a source ID that is not listed below.",
    ]
    for index, entry in enumerate(selected, start=1):
        author_text = ", ".join(entry.authors[:3]) if entry.authors else "unknown authors"
        venue_text = entry.venue or "unknown venue"
        summary = entry.abstract or entry.excerpt or entry.title
        lines.append(
            f"{index}. {entry.literature_id} | {entry.title or entry.citation_key} | "
            f"{author_text} | {entry.year or 'n.d.'} | {venue_text} | DOI={entry.doi or 'n/a'}"
        )
        if summary:
            lines.append(f"   Summary: {_shorten(summary, limit=280)}")
    return "\n".join(lines)


def format_reference_entry(entry: LiteratureEntry) -> str:
    parts: List[str] = []
    if entry.authors:
        parts.append(", ".join(entry.authors))
    if entry.title:
        parts.append(entry.title)
    if entry.venue:
        parts.append(entry.venue)
    if entry.year:
        parts.append(entry.year)
    if entry.doi:
        parts.append(f"DOI: {entry.doi}")
    return ". ".join(part.strip().rstrip(".") for part in parts if part).strip() + "."


def extract_citation_markers(text: str) -> List[str]:
    return re.findall(r"\[\[CITE:([A-Za-z0-9_-]+)\]\]", text or "")


def find_literature_by_id(entries: Iterable[LiteratureEntry], literature_id: str) -> LiteratureEntry | None:
    target = str(literature_id or "").strip()
    for entry in entries:
        if entry.literature_id == target:
            return entry
    return None
