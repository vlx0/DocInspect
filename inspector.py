"""Read-only inspection of selected privacy-related parts in a Word DOCX package."""
from __future__ import annotations

import posixpath
import zipfile
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote
from xml.etree import ElementTree as ET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_STRICT = "http://purl.oclc.org/ooxml/wordprocessingml/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
CONFLICT_REVISIONS = {"conflictIns", "conflictDel", "customXmlConflictInsRangeStart", "customXmlConflictDelRangeStart"}
DC = "http://purl.org/dc/elements/1.1/"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
DOC_RELS = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
}
MAIN_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
MAX_XML = 16 * 1024**2
MAX_TOTAL_XML = 64 * 1024**2
MAX_PACKAGE = 256 * 1024**2
MAX_PARTS = 4096
REVISIONS = {
    "ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange",
    "tblPrChange", "tblGridChange", "tblPrExChange", "trPrChange",
    "tcPrChange", "sectPrChange", "numberingChange", "cellIns", "cellDel", "cellMerge",
    "moveFromRangeStart", "moveToRangeStart", "customXmlInsRangeStart",
    "customXmlDelRangeStart", "customXmlMoveFromRangeStart", "customXmlMoveToRangeStart",
}


@dataclass(frozen=True)
class Finding:
    category: str
    part: str
    detail: str


class LimitedTree(ET.TreeBuilder):
    def __init__(self):
        super().__init__()
        self.nodes = 0

    def doctype(self, name, public_id, system_id):
        raise ValueError("XML содержит запрещённое объявление DTD.")

    def start(self, tag, attrs):
        self.nodes += 1
        if self.nodes > 350_000:
            raise ValueError("Слишком много XML-элементов для проверки.")
        return super().start(tag, attrs)


def short(text: str, limit: int = 100) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[:limit - 1] + "…"


def collect(part: str, root: ET.Element) -> list[Finding]:
    found = []
    groups: dict[str, int] = {}
    examples: dict[str, list[str]] = {}
    for elem in root.iter():
        namespace, _, local = elem.tag.rpartition("}")
        namespace = namespace.lstrip("{")
        category = sample = ""
        if root.tag == f"{{{CP}}}coreProperties":
            if elem.tag == f"{{{DC}}}creator":
                category = "Автор документа"
            elif elem.tag == f"{{{CP}}}lastModifiedBy":
                category = "Последний редактор"
            if category:
                value = short(elem.text or "")
                if value:
                    found.append(Finding(category, part, value))
            continue
        if namespace in (W, W_STRICT):
            if local == "comment":
                category = "Комментарии"
            elif local in REVISIONS:
                category = "Следы исправлений"
            else:
                continue
            sample = short(elem.get(f"{{{namespace}}}author", ""))
        elif namespace == W14 and local in CONFLICT_REVISIONS:
            category = "Следы исправлений"
            sample = short(elem.get(f"{{{W}}}author") or elem.get(f"{{{W_STRICT}}}author", ""))
        elif namespace == RELS and local == "Relationship":
            base, _, kind = elem.get("Type", "").rpartition("/")
            if base not in DOC_RELS or kind not in ("oleObject", "package"):
                continue
            category = "Ссылки на вложенные объекты"
            sample = short(elem.get("Target", ""))
        else:
            continue
        groups[category] = groups.get(category, 0) + 1
        samples = examples.setdefault(category, [])
        if sample and sample not in samples and len(samples) < 3:
            samples.append(sample)

    for category, count in groups.items():
        detail = f"Маркеров в этой части: {count}."
        if examples[category]:
            prefix = "Объекты" if category == "Ссылки на вложенные объекты" else "Авторы"
            detail += f" {prefix}: " + ", ".join(examples[category])
        found.append(Finding(category, part, detail))
    return found


def inspect_docx(path: Path) -> list[Finding]:
    """Return selected findings only after the complete supported scan succeeds."""
    path = Path(path)
    if path.suffix.lower() != ".docx":
        raise ValueError("Выберите файл с расширением .docx.")
    if path.stat().st_size > MAX_PACKAGE:
        raise ValueError("Размер файла превышает 256 МиБ.")
    try:
        with zipfile.ZipFile(path) as archive:
            return inspect_package(archive)
    except (zipfile.BadZipFile, EOFError, RuntimeError, NotImplementedError) as exc:
        raise ValueError("Не удалось прочитать DOCX. Возможно, он повреждён или защищён паролем.") from exc


def part_key(name: str) -> str:
    """Compare package part URIs using ASCII case equivalence; keep escaped separators."""
    return quote(name.lstrip("/"), safe="/!$&'()*+,;=:@%[]").lower()


def inspect_package(archive: zipfile.ZipFile) -> list[Finding]:
    entries = archive.infolist()
    if len(entries) > MAX_PARTS:
        raise ValueError("Слишком много частей в DOCX.")
    names = {part_key(entry.filename): entry.filename for entry in entries}
    if len(names) != len(entries):
        raise ValueError("В пакете есть повторяющиеся имена частей.")
    types_name = names.get(part_key("[Content_Types].xml"))
    rels_name = names.get(part_key("_rels/.rels"))
    if types_name is None or rels_name is None:
        raise ValueError("В файле отсутствует структура документа Word.")
    total = 0

    def read_xml(name: str) -> ET.Element:
        nonlocal total
        size = archive.getinfo(name).file_size
        total += size
        if size > MAX_XML or total > MAX_TOTAL_XML:
            raise ValueError("XML превышает лимит размера. Проверка не завершена.")
        parser = ET.XMLParser(target=LimitedTree())
        try:
            with archive.open(name) as stream:
                return ET.parse(stream, parser=parser).getroot()
        except (ET.ParseError, ValueError, LookupError) as exc:
            raise ValueError(f"Не удалось проверить часть {name}: {exc}") from exc

    types = read_xml(types_name)
    rels = read_xml(rels_name)
    if types.tag != f"{{{CT}}}Types" or rels.tag != f"{{{RELS}}}Relationships":
        raise ValueError("Некорректная структура пакета Word.")
    overrides = {}
    for element in types.findall(f"{{{CT}}}Override"):
        key = part_key(element.get("PartName", ""))
        if key in overrides:
            raise ValueError("Неоднозначные объявления типа одной части DOCX.")
        overrides[key] = element.get("ContentType", "")
    defaults = {e.get("Extension", "").lower(): e.get("ContentType", "")
                for e in types.findall(f"{{{CT}}}Default")}
    main_targets = [e.get("Target", "") for e in rels.findall(f"{{{RELS}}}Relationship")
                    if e.get("Type", "") in {ns + "/officeDocument" for ns in DOC_RELS}
                    and e.get("TargetMode", "Internal") == "Internal"]
    if len(main_targets) != 1:
        raise ValueError("Не найдена однозначная ссылка на основную часть DOCX.")
    key = part_key(posixpath.normpath(main_targets[0]))
    main = names.get(key)
    if main is None or overrides.get(key, defaults.get(key.rpartition(".")[2])) != MAIN_TYPE:
        raise ValueError("Основная часть не соответствует формату DOCX.")

    results = collect(rels_name, rels)
    for entry in entries:
        name = entry.filename
        if name in (types_name, rels_name) or entry.is_dir():
            continue
        ext = name.rpartition(".")[2].lower()
        content_type = overrides.get(part_key(name), defaults.get(ext, ""))
        if ext not in ("xml", "rels") and not content_type.endswith(("+xml", "/xml")):
            continue
        root = read_xml(name)
        if name == main and root.tag not in (f"{{{W}}}document", f"{{{W_STRICT}}}document"):
            raise ValueError("Основная часть не содержит документа Word.")
        results.extend(collect(name, root))
    return results
