import json
import mimetypes
import re
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path, PurePosixPath
from threading import Lock
from typing import Any
from urllib.parse import urlparse
import xml.etree.ElementTree as ET

BASE_DIR = Path(__file__).resolve().parent
FRONT_DIR = BASE_DIR / "front"

mimetypes.add_type("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx")
mimetypes.add_type("application/vnd.ms-excel.sheet.macroEnabled.12", ".xlsm")
mimetypes.add_type("application/vnd.ms-excel", ".xls")

WORKBOOK_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
WORKBOOK_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

MAIN = "{" + WORKBOOK_MAIN_NS + "}"
CELL_REF_RE = re.compile(r"([A-Z]+)")

def pick_latest_main_ncm_file() -> Path | None:
    patterns = ["Base de dados NCM*.xlsm", "Base de dados NCM*.xlsx", "Base de dados NCM*.xls"]
    search_dirs = [BASE_DIR, BASE_DIR / "Banco.sql"]
    candidates: list[Path] = []
    for search_dir in search_dirs:
        if not search_dir.exists() or not search_dir.is_dir():
            continue
        for pattern in patterns:
            candidates.extend(
                path
                for path in search_dir.glob(pattern)
                if path.is_file() and not path.name.startswith("~$")
            )
    if not candidates:
        return None

    # Prefer files from Banco.sql when timestamps tie or are very close.
    def rank(path: Path) -> tuple[int, float]:
        in_banco_sql = 1 if path.parent.name.lower() == "banco.sql" else 0
        return (in_banco_sql, path.stat().st_mtime)

    candidates.sort(key=rank, reverse=True)
    return candidates[0]


MAIN_NCM_FILE = pick_latest_main_ncm_file() or (BASE_DIR / "Base de dados NCMs.xlsm")

DATA_FILES = [
    BASE_DIR / "NCM_CCLASSTRIB.xlsx",
    BASE_DIR / "NBS_LC116.xlsx",
    MAIN_NCM_FILE,
]

EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xls"}

REQUIRED_FIELDS = [
    "NCM/NBS",
    "Tipo",
    "Anexo",
    "CST",
    "CCLASSTRIB",
    "Descricao",
    "Reducao",
    "Vigencia inicio",
    "Vigencia fim",
    "Permissao",
    "Tipo de aliquota",
    "Fonte",
    "Texto adicional",
]

FIELD_ALIASES = {
    "codigo_geral": ["ncmnbs", "ncm nbs", "ncm/nbs", "codigo", "codigoncmnbs", "codigonbs"],
    "ncm": ["ncm", "codigoncm", "codigo ncm"],
    "nbs": ["nbs", "codigonbs", "codigo nbs"],
    "lc116": ["lc116", "lc 116", "itemlc116", "codigo lc116", "codigo lc 116"],
    "tipo": ["tipo", "tipocodigo", "tipo codigo", "categoria"],
    "anexo": ["anexo"],
    "cst": ["cst"],
    "cclasstrib": ["cclasstrib", "cclass", "classe tributaria", "classe trib", "classetrib"],
    "descricao": ["descricao", "desc", "descricao completa", "ncmdesccompleta", "descricaocompleta"],
    "reducao": ["reducao", "reducao ibs", "percentual reducao"],
    "vigencia_inicio": ["vigencia inicio", "vig inicio", "vig_inicio", "inicio vigencia"],
    "vigencia_fim": ["vigencia fim", "vig fim", "vig_fim", "fim vigencia"],
    "permissao": ["permissao", "permitido"],
    "tipo_aliquota": ["tipo aliquota", "tipo_aliquota", "tipo aliquota cod", "aliquota"],
    "fonte": ["fonte", "ato", "fonte ato ncm"],
    "texto_adicional": [
        "texto adicional",
        "texto explicativo",
        "observacao",
        "observacoes",
        "obs",
        "detalhe",
        "detalhes",
        "comentario",
        "complemento",
    ],
}

DATE_FORMAT_IDS = {
    14,
    15,
    16,
    17,
    18,
    19,
    20,
    21,
    22,
    27,
    28,
    29,
    30,
    31,
    32,
    33,
    34,
    35,
    36,
    37,
    38,
    39,
    40,
    45,
    46,
    47,
    50,
    51,
    52,
    53,
    54,
    55,
    56,
    57,
    58,
}


@dataclass
class RawSheetRow:
    file_name: str
    sheet_name: str
    row_number: int
    values: dict[str, str]


class WorkbookReadError(Exception):
    pass


def normalize_whitespace(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ")
    return re.sub(r"\s+", " ", text).strip()


def normalize_header_key(value: Any) -> str:
    text = normalize_whitespace(value).lower()
    replacements = {
        "a": "[aAÀÁÂÃÄàáâãä]",
        "e": "[eEÈÉÊËèéêë]",
        "i": "[iIÌÍÎÏìíîï]",
        "o": "[oOÒÓÔÕÖòóôõö]",
        "u": "[uUÙÚÛÜùúûü]",
        "c": "[cCÇç]",
    }
    for plain, pattern in replacements.items():
        text = re.sub(pattern, plain, text)
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return text.strip()


FIELD_ALIAS_KEYS = {
    field: [normalize_header_key(alias) for alias in aliases]
    for field, aliases in FIELD_ALIASES.items()
}


def normalize_number_text(raw: str) -> str:
    text = normalize_whitespace(raw)
    if not text:
        return ""
    if re.fullmatch(r"[-+]?\d+", text):
        return text
    if re.fullmatch(r"[-+]?\d+\.0+", text):
        try:
            return str(int(float(text)))
        except (ValueError, OverflowError):
            return text
    if re.search(r"[eE]", text):
        try:
            decimal = Decimal(text)
            normalized = format(decimal, "f").rstrip("0").rstrip(".")
            return normalized or "0"
        except (InvalidOperation, ValueError):
            return text
    return text


def excel_serial_to_iso(serial_text: str) -> str | None:
    text = normalize_whitespace(serial_text)
    if not text:
        return None
    try:
        serial = float(text)
    except ValueError:
        return None
    if serial < 0:
        return None
    base = datetime(1899, 12, 30)
    dt = base + timedelta(days=serial)
    has_time = abs(serial - int(serial)) > 1e-9
    if has_time:
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    return dt.strftime("%Y-%m-%d")


def is_date_format(fmt_code: str) -> bool:
    code = normalize_whitespace(fmt_code).lower()
    if not code:
        return False
    code = re.sub(r'"[^"]*"', "", code)
    code = re.sub(r"\[[^\]]*\]", "", code)
    code = code.replace("\\", "")
    return bool(re.search(r"(yy|mm|dd|hh|ss|m/|d/|h:)", code))


def col_to_index(column_letters: str) -> int:
    index = 0
    for letter in column_letters:
        if not letter.isalpha():
            continue
        index = index * 26 + (ord(letter.upper()) - 64)
    return index


def infer_type_from_context(name: str) -> str | None:
    key = normalize_header_key(name).replace(" ", "")
    has_ncm = "ncm" in key
    has_nbs = "nbs" in key
    has_lc116 = "lc116" in key
    if has_nbs and has_lc116 and not has_ncm:
        return None
    if has_lc116 and not has_ncm and not has_nbs:
        return "LC116"
    if has_nbs and not has_ncm:
        return "NBS"
    if has_ncm and not has_nbs:
        return "NCM"
    return None


def discover_data_files() -> list[Path]:
    latest_main = pick_latest_main_ncm_file() or MAIN_NCM_FILE
    preferred: list[Path] = []
    preferred_candidates = [
        BASE_DIR / "NCM_CCLASSTRIB.xlsx",
        BASE_DIR / "NBS_LC116.xlsx",
        latest_main,
    ]
    for path in preferred_candidates:
        if path.exists() and path.suffix.lower() in EXCEL_EXTENSIONS:
            preferred.append(path)

    extras: list[Path] = []
    for path in sorted(BASE_DIR.glob("*")):
        if not path.is_file():
            continue
        if path.suffix.lower() not in EXCEL_EXTENSIONS:
            continue
        if path.name.startswith("~$"):
            continue
        if path.name.lower().startswith("base de dados ncm") and path != latest_main:
            continue
        if path in preferred:
            continue
        extras.append(path)

    return preferred + extras


def normalize_ncm_code(value: Any) -> str:
    raw = normalize_whitespace(value)
    if not raw:
        return ""
    numeric = raw.replace(",", ".")
    if re.fullmatch(r"[-+]?\d+(\.0+)?", numeric):
        raw = numeric.split(".", 1)[0]
    digits = re.sub(r"\D", "", raw)
    if not digits:
        return ""
    if len(digits) > 8:
        digits = digits[:8]
    return digits.zfill(8)


def normalize_text_code(value: Any) -> str:
    raw = normalize_whitespace(value).upper()
    if not raw:
        return ""
    numeric = raw.replace(",", ".")
    if re.fullmatch(r"[-+]?\d+(\.0+)?", numeric):
        raw = numeric.split(".", 1)[0]
    return re.sub(r"[^A-Z0-9]", "", raw)


def normalize_search_code(tipo: str, value: Any) -> str:
    tipo_upper = normalize_whitespace(tipo).upper()
    if tipo_upper == "NCM":
        return normalize_ncm_code(value)
    return normalize_text_code(value)


def choose_value(row: dict[str, str], columns: list[str]) -> str:
    for col in columns:
        value = normalize_whitespace(row.get(col, ""))
        if value:
            return value
    return ""


def first_non_empty(values: list[str]) -> str:
    for value in values:
        if normalize_whitespace(value):
            return normalize_whitespace(value)
    return ""


class ExcelWorkbookReader:
    def __init__(self, file_path: Path):
        self.file_path = file_path

    def read_rows(self) -> list[RawSheetRow]:
        if not self.file_path.exists():
            raise WorkbookReadError(f"Arquivo nao encontrado: {self.file_path.name}")

        try:
            with zipfile.ZipFile(self.file_path, "r") as archive:
                shared_strings = self._read_shared_strings(archive)
                date_styles = self._read_date_style_indexes(archive)
                sheet_targets = self._read_sheet_targets(archive)
                all_rows: list[RawSheetRow] = []
                for sheet_name, target in sheet_targets:
                    rows = self._read_sheet_rows(
                        archive=archive,
                        sheet_name=sheet_name,
                        target=target,
                        shared_strings=shared_strings,
                        date_styles=date_styles,
                    )
                    all_rows.extend(rows)
                return all_rows
        except zipfile.BadZipFile as exc:
            raise WorkbookReadError(f"Arquivo corrompido ou formato invalido: {self.file_path.name}") from exc
        except ET.ParseError as exc:
            raise WorkbookReadError(f"Erro de leitura XML no arquivo: {self.file_path.name}") from exc

    def _read_shared_strings(self, archive: zipfile.ZipFile) -> list[str]:
        path = "xl/sharedStrings.xml"
        if path not in archive.namelist():
            return []
        root = ET.fromstring(archive.read(path))
        out: list[str] = []
        for item in root.findall(f"{MAIN}si"):
            text_parts = [node.text or "" for node in item.findall(f".//{MAIN}t")]
            out.append("".join(text_parts))
        return out

    def _read_date_style_indexes(self, archive: zipfile.ZipFile) -> set[int]:
        path = "xl/styles.xml"
        if path not in archive.namelist():
            return set()

        root = ET.fromstring(archive.read(path))
        custom_formats: dict[int, str] = {}
        for num_fmt in root.findall(f".//{MAIN}numFmt"):
            num_fmt_id_text = num_fmt.attrib.get("numFmtId", "")
            format_code = num_fmt.attrib.get("formatCode", "")
            if not num_fmt_id_text:
                continue
            try:
                num_fmt_id = int(num_fmt_id_text)
            except ValueError:
                continue
            custom_formats[num_fmt_id] = format_code

        date_styles: set[int] = set()
        cell_xfs = root.find(f".//{MAIN}cellXfs")
        if cell_xfs is None:
            return date_styles

        for index, xf in enumerate(cell_xfs.findall(f"{MAIN}xf")):
            num_fmt_id_text = xf.attrib.get("numFmtId", "")
            try:
                num_fmt_id = int(num_fmt_id_text)
            except ValueError:
                continue
            if num_fmt_id in DATE_FORMAT_IDS:
                date_styles.add(index)
                continue
            custom_format = custom_formats.get(num_fmt_id, "")
            if is_date_format(custom_format):
                date_styles.add(index)
        return date_styles

    def _read_sheet_targets(self, archive: zipfile.ZipFile) -> list[tuple[str, str]]:
        workbook_xml = "xl/workbook.xml"
        workbook_rels_xml = "xl/_rels/workbook.xml.rels"
        if workbook_xml not in archive.namelist() or workbook_rels_xml not in archive.namelist():
            raise WorkbookReadError(f"Estrutura XLSX invalida: {self.file_path.name}")

        workbook_root = ET.fromstring(archive.read(workbook_xml))
        rels_root = ET.fromstring(archive.read(workbook_rels_xml))

        rel_map: dict[str, str] = {}
        for rel in rels_root.findall(f"{{{PACKAGE_REL_NS}}}Relationship"):
            rel_id = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rel_id and target:
                rel_map[rel_id] = target

        targets: list[tuple[str, str]] = []
        for sheet in workbook_root.findall(f".//{MAIN}sheet"):
            sheet_name = sheet.attrib.get("name", "Sheet")
            rel_id = sheet.attrib.get(f"{{{WORKBOOK_REL_NS}}}id", "")
            target = rel_map.get(rel_id, "")
            if not target:
                continue
            clean_target = PurePosixPath(target)
            if not clean_target.is_absolute():
                clean_target = PurePosixPath("xl") / clean_target
            clean_target = PurePosixPath(str(clean_target).lstrip("/"))
            targets.append((sheet_name, str(clean_target)))
        return targets

    def _parse_cell_value(
        self,
        cell: ET.Element,
        shared_strings: list[str],
        date_styles: set[int],
    ) -> str:
        cell_type = cell.attrib.get("t", "")
        style_idx_text = cell.attrib.get("s", "")
        style_idx = int(style_idx_text) if style_idx_text.isdigit() else -1

        if cell_type == "inlineStr":
            parts = [node.text or "" for node in cell.findall(f".//{MAIN}t")]
            return normalize_whitespace("".join(parts))

        value_node = cell.find(f"{MAIN}v")
        raw_value = "" if value_node is None or value_node.text is None else value_node.text

        if cell_type == "s":
            if raw_value.isdigit():
                idx = int(raw_value)
                if 0 <= idx < len(shared_strings):
                    return normalize_whitespace(shared_strings[idx])
            return ""

        if cell_type == "b":
            return "TRUE" if raw_value == "1" else "FALSE"

        if not raw_value:
            return ""

        if style_idx in date_styles:
            converted = excel_serial_to_iso(raw_value)
            if converted:
                return converted

        return normalize_number_text(raw_value)

    def _read_sheet_rows(
        self,
        archive: zipfile.ZipFile,
        sheet_name: str,
        target: str,
        shared_strings: list[str],
        date_styles: set[int],
    ) -> list[RawSheetRow]:
        if target not in archive.namelist():
            return []

        root = ET.fromstring(archive.read(target))
        sheet_data = root.find(f".//{MAIN}sheetData")
        if sheet_data is None:
            return []

        header_by_col: dict[int, str] = {}
        seen_headers: dict[str, int] = defaultdict(int)
        rows: list[RawSheetRow] = []

        for row_el in sheet_data.findall(f"{MAIN}row"):
            row_number_text = row_el.attrib.get("r", "0")
            row_number = int(row_number_text) if row_number_text.isdigit() else 0
            values_by_col: dict[int, str] = {}

            for cell in row_el.findall(f"{MAIN}c"):
                ref = cell.attrib.get("r", "")
                match = CELL_REF_RE.match(ref)
                if not match:
                    continue
                col_idx = col_to_index(match.group(1))
                values_by_col[col_idx] = self._parse_cell_value(cell, shared_strings, date_styles)

            if not values_by_col:
                continue

            if not header_by_col:
                max_col = max(values_by_col)
                for col in range(1, max_col + 1):
                    raw_header = normalize_whitespace(values_by_col.get(col, ""))
                    candidate = raw_header or f"COL_{col}"
                    seen_headers[candidate] += 1
                    if seen_headers[candidate] > 1:
                        candidate = f"{candidate}_{seen_headers[candidate]}"
                    header_by_col[col] = candidate
                continue

            row_values: dict[str, str] = {}
            has_data = False
            for col, header in header_by_col.items():
                value = normalize_whitespace(values_by_col.get(col, ""))
                if value:
                    has_data = True
                row_values[header] = value

            if not has_data:
                continue

            rows.append(
                RawSheetRow(
                    file_name=self.file_path.name,
                    sheet_name=sheet_name,
                    row_number=row_number,
                    values=row_values,
                )
            )

        return rows


class ConsultaDataStore:
    def __init__(self, data_files: list[Path], auto_discover: bool = False):
        self.data_files = data_files
        self.auto_discover = auto_discover
        self.lock = Lock()
        self.loaded_at: str | None = None
        self.ready = False
        self.errors: list[str] = []
        self.file_statuses: list[dict[str, Any]] = []
        self.index: dict[str, dict[str, list[dict[str, Any]]]] = {
            "NCM": defaultdict(list),
            "NBS": defaultdict(list),
            "LC116": defaultdict(list),
        }
        self.signatures: dict[str, dict[str, set[tuple[str, ...]]]] = {
            "NCM": defaultdict(set),
            "NBS": defaultdict(set),
            "LC116": defaultdict(set),
        }
        self.chapter_titles: dict[str, str] = {}
        self.ncm_hierarchy_descriptions: dict[int, dict[str, str]] = {
            2: {},
            4: {},
            6: {},
            8: {},
        }
        self.total_rows = 0
        self.total_records = 0

    def load(self) -> None:
        with self.lock:
            if self.auto_discover:
                self.data_files = discover_data_files()

            self.ready = False
            self.errors = []
            self.file_statuses = []
            self.index = {
                "NCM": defaultdict(list),
                "NBS": defaultdict(list),
                "LC116": defaultdict(list),
            }
            self.signatures = {
                "NCM": defaultdict(set),
                "NBS": defaultdict(set),
                "LC116": defaultdict(set),
            }
            self.chapter_titles = {}
            self.ncm_hierarchy_descriptions = {
                2: {},
                4: {},
                6: {},
                8: {},
            }
            self.total_rows = 0
            self.total_records = 0

            if not self.data_files:
                self.errors.append("Nenhum arquivo Excel encontrado na pasta do sistema")
                self.file_statuses.append(
                    {
                        "file": "(nenhum)",
                        "status": "error",
                        "rows": 0,
                        "indexed": 0,
                        "error": self.errors[0],
                    }
                )
                self.loaded_at = datetime.now().isoformat(timespec="seconds")
                return

            for path in self.data_files:
                file_info = {
                    "file": path.name,
                    "status": "ok",
                    "rows": 0,
                    "indexed": 0,
                    "error": None,
                }

                try:
                    rows = ExcelWorkbookReader(path).read_rows()
                    file_info["rows"] = len(rows)
                    indexed_count = self._index_rows(rows, context_name=path.stem)
                    file_info["indexed"] = indexed_count
                    self.total_rows += len(rows)
                    self.total_records += indexed_count
                except WorkbookReadError as exc:
                    file_info["status"] = "error"
                    file_info["error"] = str(exc)
                    self.errors.append(str(exc))

                self.file_statuses.append(file_info)

            self.ready = self.total_records > 0 and not self.errors
            self.loaded_at = datetime.now().isoformat(timespec="seconds")

    def _build_lookup(self, headers: list[str]) -> dict[str, list[str]]:
        lookup: dict[str, list[str]] = {key: [] for key in FIELD_ALIASES}
        normalized_headers = {header: normalize_header_key(header) for header in headers}
        for field, alias_keys in FIELD_ALIAS_KEYS.items():
            for header, normalized in normalized_headers.items():
                for alias_key in alias_keys:
                    if alias_key and alias_key in normalized:
                        lookup[field].append(header)
                        break
        return lookup

    def _detect_tipo_from_row(self, row: dict[str, str], lookup: dict[str, list[str]], context_name: str) -> str | None:
        tipo_value = choose_value(row, lookup.get("tipo", []))
        tipo_key = normalize_header_key(tipo_value).replace(" ", "")
        if "ncm" in tipo_key:
            return "NCM"
        if "nbs" in tipo_key:
            return "NBS"
        if "lc116" in tipo_key:
            return "LC116"
        return infer_type_from_context(context_name)

    def _extract_codes(
        self,
        row: dict[str, str],
        lookup: dict[str, list[str]],
        inferred_tipo: str | None,
        default_tipo: str | None,
    ) -> list[tuple[str, str, str]]:
        candidates: list[tuple[str, str, str]] = []

        ncm_value = choose_value(row, lookup.get("ncm", []))
        if ncm_value:
            normalized = normalize_ncm_code(ncm_value)
            if normalized:
                candidates.append(("NCM", normalized, ncm_value))

        nbs_value = choose_value(row, lookup.get("nbs", []))
        if nbs_value:
            normalized = normalize_text_code(nbs_value)
            if normalized:
                candidates.append(("NBS", normalized, nbs_value))

        lc_value = choose_value(row, lookup.get("lc116", []))
        if lc_value:
            normalized = normalize_text_code(lc_value)
            if normalized:
                candidates.append(("LC116", normalized, lc_value))

        general_value = choose_value(row, lookup.get("codigo_geral", []))
        if general_value:
            target_types: list[str] = []
            if inferred_tipo:
                target_types = [inferred_tipo]
            elif default_tipo:
                target_types = [default_tipo]
            else:
                is_numeric_like = bool(re.fullmatch(r"[-+]?\d+([\.,]\d+)?", normalize_whitespace(general_value)))
                digits = re.sub(r"\D", "", general_value)
                if is_numeric_like and digits and len(digits) <= 8:
                    target_types = ["NCM"]
                else:
                    target_types = ["NBS", "LC116"]

            for tipo in target_types:
                if tipo == "NCM":
                    normalized = normalize_ncm_code(general_value)
                else:
                    normalized = normalize_text_code(general_value)
                if normalized:
                    candidates.append((tipo, normalized, general_value))

        dedup: dict[tuple[str, str], tuple[str, str, str]] = {}
        for item in candidates:
            dedup[(item[0], item[1])] = item
        return list(dedup.values())

    def _value_for_field(self, row: dict[str, str], lookup: dict[str, list[str]], key: str) -> str:
        return choose_value(row, lookup.get(key, []))

    def _make_record(
        self,
        row_data: RawSheetRow,
        row: dict[str, str],
        lookup: dict[str, list[str]],
        tipo: str,
        normalized_code: str,
        original_code: str,
    ) -> dict[str, Any]:
        descricao_values = [
            self._value_for_field(row, lookup, "descricao"),
            choose_value(row, [h for h in row.keys() if "desc" in normalize_header_key(h)]),
        ]

        texto_adicional = self._value_for_field(row, lookup, "texto_adicional")
        if not texto_adicional:
            extra_notes = []
            for key, value in row.items():
                key_norm = normalize_header_key(key)
                if "texto" in key_norm or "obs" in key_norm or "coment" in key_norm:
                    if value:
                        extra_notes.append(value)
            texto_adicional = " | ".join(extra_notes)

        canonical = {
            "NCM/NBS": original_code or normalized_code,
            "Tipo": tipo,
            "Anexo": self._value_for_field(row, lookup, "anexo"),
            "CST": self._value_for_field(row, lookup, "cst"),
            "CCLASSTRIB": self._value_for_field(row, lookup, "cclasstrib"),
            "Descricao": first_non_empty(descricao_values),
            "Reducao": self._value_for_field(row, lookup, "reducao"),
            "Vigencia inicio": self._value_for_field(row, lookup, "vigencia_inicio"),
            "Vigencia fim": self._value_for_field(row, lookup, "vigencia_fim"),
            "Permissao": self._value_for_field(row, lookup, "permissao"),
            "Tipo de aliquota": self._value_for_field(row, lookup, "tipo_aliquota"),
            "Fonte": self._value_for_field(row, lookup, "fonte"),
            "Texto adicional": texto_adicional,
        }

        for field in REQUIRED_FIELDS:
            if not normalize_whitespace(canonical.get(field, "")):
                canonical[field] = "Nao informado"

        # Keep Anexo user-friendly for empty/not-informed values.
        anexo_value = normalize_whitespace(canonical.get("Anexo", ""))
        if not anexo_value or normalize_header_key(anexo_value) == "nao informado":
            canonical["Anexo"] = "-"

        all_fields = {}
        for key, value in row.items():
            clean = normalize_whitespace(value)
            all_fields[key] = clean if clean else "Nao informado"

        return {
            "codigo_normalizado": normalized_code,
            "registro": canonical,
            "campos_completos": all_fields,
            "origem": {
                "arquivo": row_data.file_name,
                "planilha": row_data.sheet_name,
                "linha": row_data.row_number,
            },
        }

    def _index_rows(self, rows: list[RawSheetRow], context_name: str) -> int:
        indexed = 0
        lookup_cache: dict[tuple[str, ...], dict[str, list[str]]] = {}
        inferred_sheet_type: dict[str, str | None] = {}
        for row_data in rows:
            row = row_data.values
            header_signature = tuple(row.keys())
            lookup = lookup_cache.get(header_signature)
            if lookup is None:
                lookup = self._build_lookup(list(header_signature))
                lookup_cache[header_signature] = lookup

            sheet_key = row_data.sheet_name
            if sheet_key not in inferred_sheet_type:
                inferred_sheet_type[sheet_key] = infer_type_from_context(f"{context_name} {row_data.sheet_name}")

            default_tipo = inferred_sheet_type[sheet_key]
            inferred_tipo = self._detect_tipo_from_row(
                row=row,
                lookup=lookup,
                context_name=default_tipo or "",
            )
            code_candidates = self._extract_codes(
                row=row,
                lookup=lookup,
                inferred_tipo=inferred_tipo,
                default_tipo=default_tipo,
            )
            self._capture_ncm_hierarchy_description(
                row_data=row_data,
                row=row,
                lookup=lookup,
                code_candidates=code_candidates,
            )
            for tipo, normalized_code, original_code in code_candidates:
                if tipo not in self.index:
                    continue
                if not normalized_code:
                    continue
                record = self._make_record(
                    row_data=row_data,
                    row=row,
                    lookup=lookup,
                    tipo=tipo,
                    normalized_code=normalized_code,
                    original_code=normalize_whitespace(original_code),
                )

                if not self._is_queryable_record(record):
                    continue

                signature = self._record_signature(record)
                seen = self.signatures[tipo][normalized_code]
                if signature in seen:
                    continue

                seen.add(signature)
                self.index[tipo][normalized_code].append(record)

                if tipo == "NCM":
                    self._capture_chapter_title(normalized_code, record)
                indexed += 1
        return indexed

    def _pick_ncm_level_from_sheet(self, sheet_name: str) -> int | None:
        key = normalize_header_key(sheet_name).replace(" ", "")
        if "capncm" in key:
            return 2
        if "posncm" in key:
            return 4
        if "subncm" in key:
            return 6
        if "itemncm" in key or key == "ncms":
            return 8
        return None

    def _infer_level_by_code_length(self, code: str) -> int:
        size = len(code)
        if size >= 8:
            return 8
        if size >= 6:
            return 6
        if size >= 4:
            return 4
        return 2

    def _capture_ncm_hierarchy_description(
        self,
        row_data: RawSheetRow,
        row: dict[str, str],
        lookup: dict[str, list[str]],
        code_candidates: list[tuple[str, str, str]],
    ) -> None:
        descricao = first_non_empty(
            [
                self._value_for_field(row, lookup, "descricao"),
                choose_value(row, [h for h in row.keys() if "desc" in normalize_header_key(h)]),
            ]
        )
        if not descricao or normalize_whitespace(descricao).lower() == "nao informado":
            return

        sheet_level = self._pick_ncm_level_from_sheet(row_data.sheet_name)
        ncm_codes = [normalized for tipo, normalized, _ in code_candidates if tipo == "NCM" and normalized]
        for ncm_code in ncm_codes:
            level = sheet_level or self._infer_level_by_code_length(ncm_code)
            if level not in self.ncm_hierarchy_descriptions:
                continue
            key = ncm_code[:level]
            if key and key not in self.ncm_hierarchy_descriptions[level]:
                self.ncm_hierarchy_descriptions[level][key] = descricao

    def _build_ncm_hierarchical_description(self, query_code: str, achados: list[dict[str, Any]]) -> str:
        digits = re.sub(r"\D", "", query_code)
        if not digits:
            return "Não informado"

        levels: list[int] = []
        if len(digits) >= 2:
            levels.append(2)
        if len(digits) >= 4:
            levels.append(4)
        if len(digits) >= 6:
            levels.append(6)
        if len(digits) >= 8:
            levels.append(8)

        parts: list[str] = []
        for level in levels:
            value = normalize_whitespace(self.ncm_hierarchy_descriptions[level].get(digits[:level], ""))
            if value and value.lower() != "nao informado":
                if not parts or parts[-1] != value:
                    parts.append(value)

        if not parts and achados:
            fallback = normalize_whitespace(achados[0].get("registro", {}).get("Descricao", ""))
            if fallback and fallback.lower() != "nao informado":
                parts.append(fallback)

        return ", ".join(parts) if parts else "Não informado"

    def _capture_chapter_title(self, ncm_code: str, record: dict[str, Any]) -> None:
        if len(ncm_code) < 2:
            return
        chapter_code = ncm_code[:2]
        if chapter_code in self.chapter_titles:
            return

        all_fields = record.get("campos_completos", {})
        candidates = [
            all_fields.get("ncm_desc_capitulo", ""),
            all_fields.get("desc_capitulo", ""),
            all_fields.get("descricao_capitulo", ""),
        ]
        for value in candidates:
            text = normalize_whitespace(value)
            if text and text.lower() != "nao informado":
                self.chapter_titles[chapter_code] = text
                return

    def _record_signature(self, record: dict[str, Any]) -> tuple[str, ...]:
        normalized: list[str] = []
        base = record.get("registro", {})
        for field in REQUIRED_FIELDS:
            normalized.append(normalize_whitespace(base.get(field, "")).lower())
        return tuple(normalized)

    def _is_queryable_record(self, record: dict[str, Any]) -> bool:
        base = record.get("registro", {})

        def informed(field: str) -> bool:
            value = normalize_whitespace(base.get(field, ""))
            return bool(value) and value.lower() != "nao informado"

        # Keeps only real rule records and avoids descriptive-only rows.
        has_core_rule_data = any(
            informed(field)
            for field in ["CCLASSTRIB", "Reducao", "Permissao", "Tipo de aliquota", "Anexo"]
        )
        if not has_core_rule_data:
            return False

        descricao = normalize_whitespace(base.get("Descricao", ""))
        if descricao.startswith("--") and not informed("CCLASSTRIB") and not informed("Permissao"):
            return False

        return True

    def _build_chapter_payload(self, ncm_query: str) -> dict[str, str] | None:
        digits = re.sub(r"\D", "", ncm_query)
        if len(digits) < 2:
            return None
        chapter_code = digits[:2]
        descricao = self.chapter_titles.get(chapter_code, "")
        if not descricao:
            return {"codigo": chapter_code, "descricao": "Não informado"}
        return {"codigo": chapter_code, "descricao": descricao}

    def _ncm_query_mode(self, raw_code: str) -> tuple[str, str]:
        digits = re.sub(r"\D", "", raw_code)
        if not digits:
            return ("exact", "")
        if len(digits) in (2, 4, 6):
            return ("prefix", digits)
        if len(digits) >= 8:
            return ("exact", digits[:8])
        return ("exact", digits.zfill(8))

    def status_payload(self) -> dict[str, Any]:
        counts = {tipo: len(codes) for tipo, codes in self.index.items()}
        return {
            "ready": self.ready,
            "loaded_at": self.loaded_at,
            "arquivo_ncm_principal": str(MAIN_NCM_FILE),
            "total_rows_lidas": self.total_rows,
            "total_registros_indexados": self.total_records,
            "codigos_indexados": counts,
            "arquivos": self.file_statuses,
            "errors": self.errors,
            "mensagem": "Base carregada com sucesso" if self.ready else "Base com erro de carregamento",
        }

    def consultar(self, tipo: str, codigos: list[str]) -> dict[str, Any]:
        tipo_normalizado = normalize_whitespace(tipo).upper()
        if tipo_normalizado not in self.index:
            raise ValueError("Tipo invalido. Use NCM, NBS ou LC116.")

        resultados = []
        total_registros = 0

        for codigo in codigos:
            codigo_limpo = normalize_whitespace(codigo)
            chapter = None

            if tipo_normalizado == "NCM":
                mode, query_code = self._ncm_query_mode(codigo_limpo)
                chapter = self._build_chapter_payload(query_code)
                codigo_normalizado = query_code

                if mode == "prefix":
                    achados = []
                    for indexed_code, records in self.index["NCM"].items():
                        if indexed_code.startswith(query_code):
                            achados.extend(records)
                else:
                    achados = self.index["NCM"].get(query_code, []) if query_code else []
                descricao_hierarquica = self._build_ncm_hierarchical_description(query_code, achados)
                titulo_principal = descricao_hierarquica
            else:
                codigo_normalizado = normalize_search_code(tipo_normalizado, codigo_limpo)
                achados = self.index[tipo_normalizado].get(codigo_normalizado, []) if codigo_normalizado else []
                descricao_hierarquica = "Não informado"
                titulo_principal = "Não informado"

            if achados:
                total_registros += len(achados)
                resultados.append(
                    {
                        "codigo_informado": codigo_limpo,
                        "codigo_normalizado": codigo_normalizado,
                        "encontrado": True,
                        "mensagem": f"{len(achados)} registro(s) encontrado(s)",
                        "registros": achados,
                        "capitulo": chapter,
                        "descricao_hierarquica": descricao_hierarquica,
                        "titulo_principal": titulo_principal,
                    }
                )
            else:
                resultados.append(
                    {
                        "codigo_informado": codigo_limpo,
                        "codigo_normalizado": codigo_normalizado,
                        "encontrado": False,
                        "mensagem": "Codigo nao encontrado na base de dados",
                        "registros": [],
                        "capitulo": chapter,
                        "descricao_hierarquica": descricao_hierarquica,
                        "titulo_principal": titulo_principal,
                    }
                )

        return {
            "tipo": tipo_normalizado,
            "total_codigos": len(codigos),
            "total_registros": total_registros,
            "resultados": resultados,
        }


DATA_STORE = ConsultaDataStore(discover_data_files(), auto_discover=True)
DATA_STORE.load()


class FrontHandler(SimpleHTTPRequestHandler):
    def _send_json(self, payload: dict[str, Any], status_code: int = 200) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET,POST,OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_GET(self) -> None:
        path = urlparse(self.path).path

        if path == "/api/status":
            self._send_json(DATA_STORE.status_payload())
            return

        if path == "/api/reload":
            DATA_STORE.load()
            status_code = 200 if DATA_STORE.ready else 500
            self._send_json(DATA_STORE.status_payload(), status_code=status_code)
            return

        if path == "/api/health":
            self._send_json({"ok": DATA_STORE.ready, "loaded_at": DATA_STORE.loaded_at})
            return

        super().do_GET()

    def do_POST(self) -> None:
        path = urlparse(self.path).path
        if path != "/api/consultar":
            self._send_json({"error": "Rota nao encontrada"}, status_code=404)
            return

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            content_length = 0

        if content_length <= 0:
            self._send_json({"error": "Body JSON obrigatorio"}, status_code=400)
            return

        try:
            raw_body = self.rfile.read(content_length)
            payload = json.loads(raw_body.decode("utf-8"))
        except (json.JSONDecodeError, UnicodeDecodeError):
            self._send_json({"error": "JSON invalido"}, status_code=400)
            return

        tipo = payload.get("tipo", "")
        codigos = payload.get("codigos", [])

        if not isinstance(codigos, list):
            self._send_json({"error": "Campo codigos deve ser uma lista"}, status_code=400)
            return

        codigos_limpos: list[str] = []
        seen: set[str] = set()
        for codigo in codigos:
            value = normalize_whitespace(codigo)
            if not value:
                continue
            if value in seen:
                continue
            seen.add(value)
            codigos_limpos.append(value)

        if not codigos_limpos:
            self._send_json({"error": "Informe ao menos um codigo"}, status_code=400)
            return

        if not DATA_STORE.ready:
            self._send_json(
                {
                    "error": "Base de dados indisponivel",
                    "detalhes": DATA_STORE.errors or ["Falha no carregamento da base"],
                },
                status_code=503,
            )
            return

        try:
            resposta = DATA_STORE.consultar(tipo=tipo, codigos=codigos_limpos)
        except ValueError as exc:
            self._send_json({"error": str(exc)}, status_code=400)
            return

        self._send_json(resposta)

    def translate_path(self, path: str) -> str:
        clean_path = urlparse(path).path
        if clean_path in ("/", "/index.html"):
            return str(FRONT_DIR / "index.html")
        if clean_path == "/app.js":
            return str(FRONT_DIR / "app.js")
        if clean_path == "/styles.css":
            return str(FRONT_DIR / "styles.css")
        if clean_path.startswith("/front/"):
            return str(FRONT_DIR / clean_path.replace("/front/", "", 1))
        return str(BASE_DIR / clean_path.lstrip("/"))


def run() -> None:
    server = ThreadingHTTPServer(("0.0.0.0", 8000), FrontHandler)
    print("Servidor iniciado em http://localhost:8000")
    server.serve_forever()


if __name__ == "__main__":
    run()
