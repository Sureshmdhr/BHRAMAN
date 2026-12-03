import copy
import math
import os
import posixpath
import re
import tempfile
import tkinter as tk
import unicodedata
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openpyxl import load_workbook
from openpyxl.utils import (
    column_index_from_string,
    get_column_letter,
    range_boundaries,
)

import bhraman_db
import bs_calendar


WORKSPACE = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = WORKSPACE / "Copy of bhraman aadesh mailmerged.xlsx"
DEFAULT_TEMPLATE = WORKSPACE / "bhraman aadesh mailmerged.docx"
SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _n(value: object) -> object:
    if isinstance(value, str):
        return unicodedata.normalize("NFC", value)
    return value


NEPI_MONTHS = (
    "बैशाख",
    "जेठ",
    "असार",
    "श्रावण",
    "भदौ",
    "असोज",
    "कात्तिक",
    "मंसिर",
    "पुस",
    "माघ",
    "फागुन",
    "चैत",
)

DATE_HEADERS = (
    "मिति",
    "भ्रमण गर्ने अवधिः देखि",
    "भ्रमण गर्ने अवधिः सम्म",
    "पहुँच मिति",
    "बस्ने देखी",
    "बस्ने सम्म",
    "फर्कने पहुँच मिति",
    "चिठ्ठी चलानी मिति",
    "प्रतिवेदन मिति",
)


def configure_fonts(widget: tk.Misc) -> None:
    try:
        import tkinter.font as tkfont

        families = set(tkfont.families(widget))
        name = "Segoe UI"
        for candidate in ("Nirmala UI", "Mangal", "Segoe UI"):
            if candidate in families:
                name = candidate
                break
        base = (name, 10)
        widget.option_add("*Font", base)
        style = ttk.Style(widget)
        style.configure(".", font=base)
        style.configure("Treeview", font=base)
        style.configure("TLabel", font=base)
        style.configure("TButton", font=base)
    except Exception:
        pass


def enable_autocomplete(combobox: ttk.Combobox, values: List[str]) -> None:
    all_values = list(values)
    combobox._all_values = all_values

    def reset(_event=None) -> None:
        combobox.configure(values=combobox._all_values)

    def filter_values(event) -> None:
        text = combobox.get().strip()
        if not text:
            combobox.configure(values=combobox._all_values)
            return
        needle = text.casefold()
        combobox.configure(
            values=[value for value in combobox._all_values if needle in value.casefold()]
        )

    combobox.bind("<KeyRelease>", filter_values)
    combobox.bind("<Button-1>", reset, add="+")


def pick_nepali_date(parent: tk.Misc, initial: str = "") -> Optional[str]:
    year, month, day = bs_calendar.today_bs()
    if initial:
        parts = initial.strip().split("/")
        if len(parts) == 3 and all(part.strip().isdigit() for part in parts):
            year = min(max(int(parts[0]), bs_calendar.MIN_YEAR), bs_calendar.MAX_YEAR)
            month = min(max(int(parts[1]), 1), 12)
            day = int(parts[2])

    window = tk.Toplevel(parent)
    window.title("नेपाली मिति छान्नुहोस्")
    window.transient(parent)
    window.resizable(False, False)
    result: Dict[str, str] = {}

    state = {"year": year, "month": month, "day": day}

    header = ttk.Frame(window)
    header.grid(row=0, column=0, columnspan=7, pady=(8, 4))
    ttk.Button(header, text="‹", width=3, command=lambda: _shift(-1)).pack(side="left")
    year_var = tk.StringVar(window, value=str(year))
    month_var = tk.StringVar(window, value=bs_calendar.MONTHS_NE[month - 1])
    year_combo = ttk.Combobox(
        header, textvariable=year_var, width=8,
        values=[str(y) for y in range(bs_calendar.MIN_YEAR, bs_calendar.MAX_YEAR + 1)],
    )
    year_combo.pack(side="left", padx=4)
    month_combo = ttk.Combobox(
        header, textvariable=month_var, width=10, values=list(bs_calendar.MONTHS_NE)
    )
    month_combo.pack(side="left", padx=4)
    ttk.Button(header, text="›", width=3, command=lambda: _shift(1)).pack(side="left")

    def _shift(step: int) -> None:
        new_month = state["month"] + step
        new_year = state["year"]
        if new_month < 1:
            new_month = 12
            new_year -= 1
        elif new_month > 12:
            new_month = 1
            new_year += 1
        new_year = min(max(new_year, bs_calendar.MIN_YEAR), bs_calendar.MAX_YEAR)
        state["year"], state["month"] = new_year, new_month
        year_var.set(str(new_year))
        month_var.set(bs_calendar.MONTHS_NE[new_month - 1])
        _build_grid()

    def _on_year_change(_event=None) -> None:
        try:
            state["year"] = min(
                max(int(year_var.get()), bs_calendar.MIN_YEAR), bs_calendar.MAX_YEAR
            )
        except ValueError:
            state["year"] = year
            year_var.set(str(year))
        _build_grid()

    def _on_month_change(_event=None) -> None:
        try:
            state["month"] = bs_calendar.MONTHS_NE.index(month_var.get()) + 1
        except ValueError:
            state["month"] = month
            month_var.set(bs_calendar.MONTHS_NE[month - 1])
        _build_grid()

    year_combo.bind("<<ComboboxSelected>>", _on_year_change)
    month_combo.bind("<<ComboboxSelected>>", _on_month_change)

    for index, name in enumerate(bs_calendar.WEEKDAYS_NE):
        ttk.Label(window, text=name, width=4, anchor="center").grid(
            row=1, column=index, sticky="nsew"
        )

    grid = ttk.Frame(window)
    grid.grid(row=2, column=0, columnspan=7, padx=6, pady=4)

    def _choose(value: int) -> None:
        result["value"] = f"{state['year']}/{state['month']:02d}/{value:02d}"
        window.destroy()

    def _build_grid() -> None:
        for child in grid.winfo_children():
            child.destroy()
        offset = bs_calendar.first_weekday(state["year"], state["month"])
        total = bs_calendar.month_length(state["year"], state["month"])
        for day in range(1, total + 1):
            position = offset + day - 1
            r, c = divmod(position, 7)
            is_selected = day == state["day"]
            button = ttk.Button(
                grid, text=str(day), width=4,
                command=lambda d=day: _choose(d),
            )
            if is_selected:
                button.configure(style="Accent.TButton")
            button.grid(row=r, column=c, sticky="nsew", padx=1, pady=1)

    try:
        style = ttk.Style(window)
        style.configure("Accent.TButton", background="#0a6cbd", foreground="white")
    except Exception:
        pass

    _build_grid()

    footer = ttk.Frame(window)
    footer.grid(row=3, column=0, columnspan=7, pady=(4, 8))
    ttk.Button(footer, text="रद्द", command=window.destroy).pack()

    window.update_idletasks()
    window.grab_set()
    window.wait_visibility()
    parent.wait_window(window)
    return result.get("value")


def _safe_number(text: str) -> float:
    try:
        return float(str(text).strip().replace(",", ""))
    except (TypeError, ValueError):
        return 0.0


@dataclass
class TravelRecord:
    excel_row: int
    values: Tuple[object, ...]
    header_indexes: Dict[object, List[int]]

    def get(self, header: object, occurrence: int = 0) -> object:
        indexes = self.header_indexes.get(_n(header))
        if indexes is None:
            indexes = self.header_indexes.get(_n(str(header)))
        if not indexes or occurrence >= len(indexes):
            return None
        return self.values[indexes[occurrence]]


def _display(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y/%m/%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _money(value: object) -> str:
    text = _display(value)
    if not text:
        return ""
    return f"{text}/-"


def load_records(path: Path) -> List[TravelRecord]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook["Sheet1"] if "Sheet1" in workbook.sheetnames else workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = next(rows, None)
        if not headers:
            raise ValueError("The selected workbook has no header row.")

        header_indexes: Dict[object, List[int]] = {}
        for index, header in enumerate(headers):
            if header is not None:
                header_indexes.setdefault(_n(header), []).append(index)
                if not isinstance(header, str):
                    header_indexes.setdefault(_n(str(header)), []).append(index)

        if _n("Name") not in header_indexes:
            raise ValueError("The selected sheet must contain a 'Name' column.")

        records = []
        for excel_row, values in enumerate(rows, start=2):
            values = tuple(values)
            name_index = header_indexes[_n("Name")][0]
            if name_index < len(values) and values[name_index] not in (None, ""):
                records.append(TravelRecord(excel_row, values, header_indexes))
        return records
    finally:
        workbook.close()


def load_allowance_rates(path: Path) -> Dict[str, float]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        if "Sheet2" not in workbook.sheetnames:
            return {}
        sheet = workbook["Sheet2"]
        rates = {}
        for row in sheet.iter_rows(min_row=1, min_col=2, max_col=3, values_only=True):
            rank, rate = row
            if not rank or str(rank).strip() == "दर्जा" or rate is None:
                continue
            rates[str(rank).strip()] = float(rate)
        return rates
    finally:
        workbook.close()


def _number(value: str, label: str, default: Optional[float] = 0) -> float:
    text = value.strip().replace(",", "")
    if not text:
        if default is None:
            raise ValueError(f"Enter a value for {label}.")
        return default
    try:
        result = float(text)
    except ValueError as exc:
        raise ValueError(f"{label} must be a number.") from exc
    if not math.isfinite(result):
        raise ValueError(f"{label} must be a finite number.")
    return int(result) if result.is_integer() else result


def build_new_record(
    headers: Tuple[object, ...], fields: Dict[str, str], excel_row: int
) -> Tuple[List[object], Dict[int, str], Dict[int, float]]:
    header_indexes: Dict[object, List[int]] = {}
    for index, header in enumerate(headers):
        if header is not None:
            header_indexes.setdefault(_n(header), []).append(index)
            if not isinstance(header, str):
                header_indexes.setdefault(_n(str(header)), []).append(index)

    fields = {_n(key): value for key, value in fields.items()}

    values: List[object] = [None] * len(headers)

    def set_value(header: object, value: object, occurrence: int = 0) -> None:
        indexes = header_indexes.get(_n(header)) or header_indexes.get(_n(str(header)))
        if not indexes or occurrence >= len(indexes):
            raise ValueError(f"The workbook is missing the column {header!r}.")
        values[indexes[occurrence]] = value

    def column(header: object, occurrence: int = 0) -> int:
        indexes = header_indexes.get(_n(header)) or header_indexes.get(_n(str(header)))
        if not indexes or occurrence >= len(indexes):
            raise ValueError(f"The workbook is missing the column {header!r}.")
        return indexes[occurrence] + 1

    def reference(header: object, occurrence: int = 0) -> str:
        return f"{get_column_letter(column(header, occurrence))}{excel_row}"

    def field(header: object) -> str:
        return str(fields.get(_n(header), "")).strip()

    text_fields = (
        "Name",
        "कार्यालय",
        "ठेगाना",
        "मिति",
        "दर्जा",
        "भ्रमण गर्ने स्थान",
        "भ्रमण गर्ने उदेश्य",
        "भ्रमण गर्ने अवधिः देखि",
        "भ्रमण गर्ने अवधिः सम्म",
        "भ्रमण गर्ने साधन",
        "प्रस्थान स्थान",
        "पहुँच स्थान",
        "पहुँच मिति",
        "भ्रमण साधन",
        "बस्ने देखी",
        "बस्ने सम्म",
        "फर्कने पहुँच स्थान",
        "फर्कने पहुँच मिति",
        "फर्कने भ्रमण साधन",
        "चिठ्ठी चलानी मिति",
        "प्रतिवेदन ख.१.",
        "प्रतिवेदन ख.२.",
        "प्रतिवेदन ख.३.",
        "प्रतिवेदन ग.१.",
        "प्रतिवेदन ग.२.",
        "प्रतिवेदन ग.३.",
        "प्रतिवेदन ध.१.",
        "प्रतिवेदन ध.२.",
        "प्रतिवेदन ङ.१.",
        "प्रतिवेदन ङ.२.",
        "प्रतिवेदन मिति",
    )
    for header in text_fields:
        set_value(header, field(header))

    start_date = field("भ्रमण गर्ने अवधिः देखि")
    end_date = field("भ्रमण गर्ने अवधिः सम्म")
    set_value("देखि र सम्म", f"{start_date} देखि {end_date} सम्म")

    arrival_place = field("पहुँच स्थान") or field("भ्रमण गर्ने स्थान")
    arrival_date = field("पहुँच मिति") or start_date
    travel_mode = field("भ्रमण साधन") or field("भ्रमण गर्ने साधन")
    return_place = field("फर्कने पहुँच स्थान") or arrival_place
    return_date = field("फर्कने पहुँच मिति") or end_date
    return_mode = field("फर्कने भ्रमण साधन") or travel_mode
    set_value("पहुँच स्थान", arrival_place)
    set_value("पहुँच मिति", arrival_date)
    set_value("भ्रमण साधन", travel_mode)
    set_value("फर्कने पहुँच स्थान", return_place)
    set_value("फर्कने पहुँच मिति", return_date)
    set_value("फर्कने भ्रमण साधन", return_mode)

    number_fields = (
        ("संकेत नं", None),
        ("जाने भाडा", 0),
        ("दर", None),
        ("दैनिक भत्‍ता दिन", 1),
        ("फुटकर खर्च", 0),
        ("बस्ने दिन", 0),
        ("फर्कने भाडा", 0),
        ("फर्किने जम्मा दिन", 0.25),
        ("चिठ्ठी चलानी नं", None),
    )
    for header, default in number_fields:
        raw = field(header)
        if header in ("संकेत नं", "चिठ्ठी चलानी नं") and not raw:
            parsed = None
        else:
            parsed = _number(raw, header, default)
        set_value(header, parsed)

    rate = float(_number(field("दर"), "दर", None))
    outbound_fare = float(_number(field("जाने भाडा"), "जाने भाडा"))
    outbound_days = float(_number(field("दैनिक भत्‍ता दिन"), "दैनिक भत्ता दिन"))
    incidental = float(_number(field("फुटकर खर्च"), "फुटकर खर्च"))
    stay_days = float(_number(field("बस्ने दिन"), "बस्ने दिन"))
    return_fare = float(_number(field("फर्कने भाडा"), "फर्कने भाडा"))
    return_days = float(_number(field("फर्किने जम्मा दिन"), "फर्किने जम्मा दिन"))

    computed = {
        column("दैनिक जम्मा", 0): outbound_days * rate,
        column("कुल जम्मा"): outbound_days * rate + incidental + outbound_fare,
        column("बस्ने दैनिक जम्मा"): stay_days * rate,
        column("दैनिक जम्मा", 1): return_days * rate,
        column("फर्कने जम्मा"): return_days * rate + return_fare + incidental,
        column(6): return_fare + outbound_fare,
        column(7): return_days + stay_days + outbound_days,
        column(9): return_days * rate + stay_days * rate + outbound_days * rate,
        column(14): incidental * 2,
    }
    computed[column(15)] = computed[column(6)] + computed[column(9)] + computed[column(14)]
    formulas = {
        column("दैनिक जम्मा", 0): f"{reference('दैनिक भत्‍ता दिन')}*{reference('दर')}",
        column("कुल जम्मा"): (
            f"{reference('दैनिक जम्मा', 0)}+{reference('फुटकर खर्च')}+{reference('जाने भाडा')}"
        ),
        column("बस्ने दैनिक जम्मा"): f"{reference('बस्ने दिन')}*{reference('दर')}",
        column("दैनिक जम्मा", 1): f"{reference('दर')}*{reference('फर्किने जम्मा दिन')}",
        column("फर्कने जम्मा"): (
            f"{reference('दैनिक जम्मा', 1)}+{reference('फर्कने भाडा')}+{reference('फुटकर खर्च')}"
        ),
        column(6): f"{reference('फर्कने भाडा')}+{reference('जाने भाडा')}",
        column(7): (
            f"{reference('फर्किने जम्मा दिन')}+{reference('बस्ने दिन')}+"
            f"{reference('दैनिक भत्‍ता दिन')}"
        ),
        column(9): (
            f"{reference('दैनिक जम्मा', 1)}+{reference('बस्ने दैनिक जम्मा')}+"
            f"{reference('दैनिक जम्मा', 0)}"
        ),
        column(14): f"{reference('फुटकर खर्च')}*2",
        column(15): (
            f"{reference(14)}+{reference(9)}+{reference(6)}"
        ),
    }
    return values, formulas, computed


def _worksheet_part(archive: zipfile.ZipFile, sheet_name: str) -> str:
    workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
    relationship_id = None
    for sheet in workbook_root.findall(f"{{{SHEET_NS}}}sheets/{{{SHEET_NS}}}sheet"):
        if sheet.attrib.get("name") == sheet_name:
            relationship_id = sheet.attrib.get(f"{{{OFFICE_REL_NS}}}id")
            break
    if not relationship_id:
        raise ValueError(f"The workbook does not contain a {sheet_name!r} sheet.")

    relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    for relationship in relationships.findall(f"{{{PACKAGE_REL_NS}}}Relationship"):
        if relationship.attrib.get("Id") == relationship_id:
            target = relationship.attrib["Target"]
            return target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                posixpath.join("xl", target)
            )
    raise ValueError(f"Could not locate the worksheet data for {sheet_name!r}.")


def _register_xml_namespaces(xml_data: bytes) -> None:
    for _, (prefix, namespace) in ET.iterparse(BytesIO(xml_data), events=("start-ns",)):
        prefix = prefix or ""
        if not re.fullmatch(r"ns\d+", prefix):
            ET.register_namespace(prefix, namespace)


def _format_xml_number(value: float) -> str:
    return format(value, ".15g")


def _write_cell_value(cell: ET.Element, value: object, formula: Optional[str] = None) -> None:
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    main_ns = f"{{{SHEET_NS}}}"
    if formula is not None:
        ET.SubElement(cell, f"{main_ns}f").text = formula
        ET.SubElement(cell, f"{main_ns}v").text = _format_xml_number(float(value or 0))
    elif value is None:
        return
    elif isinstance(value, (int, float)):
        ET.SubElement(cell, f"{main_ns}v").text = _format_xml_number(float(value))
    else:
        cell.set("t", "inlineStr")
        inline = ET.SubElement(cell, f"{main_ns}is")
        text = ET.SubElement(inline, f"{main_ns}t")
        text.text = str(value)
        if text.text != text.text.strip():
            text.set(XML_SPACE, "preserve")


def _populate_row(
    row: ET.Element,
    row_number: int,
    values: List[object],
    formulas: Dict[int, str],
    formula_results: Dict[int, float],
) -> None:
    row.set("r", str(row_number))
    cells = row.findall(f"{{{SHEET_NS}}}c")
    cells_by_column = {}
    for cell in cells:
        old_reference = cell.attrib["r"]
        match = re.match(r"([A-Z]+)", old_reference)
        if not match:
            raise ValueError(f"Invalid Excel cell reference {old_reference!r}.")
        column_name = match.group(1)
        cells_by_column[column_name] = cell
        cell.set("r", f"{column_name}{row_number}")

    for column_index, value in enumerate(values, start=1):
        column_name = get_column_letter(column_index)
        cell = cells_by_column.get(column_name)
        if cell is None:
            cell = ET.Element(f"{{{SHEET_NS}}}c", {"r": f"{column_name}{row_number}"})
            cells_by_column[column_name] = cell
        _write_cell_value(
            cell,
            formula_results.get(column_index, value),
            formulas.get(column_index),
        )

    row[:] = [
        cells_by_column[column]
        for column in sorted(cells_by_column, key=column_index_from_string)
    ]


def _write_workbook_xml(path: Path, sheet_part: str, updated_xml: bytes) -> None:
    temp_path: Optional[Path] = None
    try:
        with zipfile.ZipFile(path, "r") as source:
            with tempfile.NamedTemporaryFile(
                dir=str(path.parent), suffix=path.suffix, delete=False
            ) as temp_file:
                temp_path = Path(temp_file.name)
            with zipfile.ZipFile(temp_path, "w") as updated:
                for item in source.infolist():
                    content = updated_xml if item.filename == sheet_part else source.read(item.filename)
                    updated.writestr(item, content)
        os.replace(temp_path, path)
    finally:
        if temp_path is not None and temp_path.exists():
            temp_path.unlink()


def append_record_to_workbook(
    path: Path,
    expected_row: int,
    values: List[object],
    formulas: Dict[int, str],
    formula_results: Dict[int, float],
) -> int:
    with zipfile.ZipFile(path, "r") as source:
        sheet_part = _worksheet_part(source, "Sheet1")
        xml_data = source.read(sheet_part)
        _register_xml_namespaces(xml_data)
        root = ET.fromstring(xml_data)
        sheet_data = root.find(f"{{{SHEET_NS}}}sheetData")
        if sheet_data is None or not list(sheet_data):
            raise ValueError("The Excel data sheet has no rows to append to.")

        existing_rows = sheet_data.findall(f"{{{SHEET_NS}}}row")
        previous_row = max(existing_rows, key=lambda row: int(row.attrib["r"]))
        new_row_number = int(previous_row.attrib["r"]) + 1
        if new_row_number != expected_row:
            raise ValueError("The workbook changed while the new record was being entered. Reload and retry.")
        new_row = copy.deepcopy(previous_row)
        _populate_row(new_row, new_row_number, values, formulas, formula_results)
        sheet_data.append(new_row)

        dimension = root.find(f"{{{SHEET_NS}}}dimension")
        if dimension is not None and dimension.get("ref"):
            min_col, min_row, max_col, max_row = range_boundaries(dimension.get("ref"))
            dimension.set(
                "ref",
                f"{get_column_letter(min_col)}{min_row}:"
                f"{get_column_letter(max_col)}{max(max_row, new_row_number)}",
            )
        updated_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    _write_workbook_xml(path, sheet_part, updated_xml)
    return new_row_number


def update_record_in_workbook(
    path: Path,
    row_number: int,
    values: List[object],
    formulas: Dict[int, str],
    formula_results: Dict[int, float],
) -> int:
    with zipfile.ZipFile(path, "r") as source:
        sheet_part = _worksheet_part(source, "Sheet1")
        xml_data = source.read(sheet_part)
        _register_xml_namespaces(xml_data)
        root = ET.fromstring(xml_data)
        sheet_data = root.find(f"{{{SHEET_NS}}}sheetData")
        if sheet_data is None:
            raise ValueError("The Excel data sheet has no rows.")

        target_row = None
        for row in sheet_data.findall(f"{{{SHEET_NS}}}row"):
            if int(row.attrib["r"]) == row_number:
                target_row = row
                break
        if target_row is None:
            raise ValueError(
                f"Row {row_number} was not found in the workbook. Reload and select the record again."
            )
        _populate_row(target_row, row_number, values, formulas, formula_results)
        updated_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    _write_workbook_xml(path, sheet_part, updated_xml)
    return row_number


def append_new_record(path: Path, fields: Dict[str, str]) -> int:
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook["Sheet1"] if "Sheet1" in workbook.sheetnames else workbook.active
        headers = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if not headers:
            raise ValueError("The selected workbook has no header row.")
        expected_row = sheet.max_row + 1
    finally:
        workbook.close()
    values, formulas, formula_results = build_new_record(tuple(headers), fields, expected_row)
    return append_record_to_workbook(
        path,
        expected_row,
        values,
        formulas,
        formula_results,
    )


def update_existing_record(path: Path, excel_row: int, fields: Dict[str, str]) -> int:
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook["Sheet1"] if "Sheet1" in workbook.sheetnames else workbook.active
        headers = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if not headers:
            raise ValueError("The selected workbook has no header row.")
    finally:
        workbook.close()
    values, formulas, formula_results = build_new_record(tuple(headers), fields, excel_row)
    return update_record_in_workbook(
        path,
        excel_row,
        values,
        formulas,
        formula_results,
    )


def append_new_record(path: Path, fields: Dict[str, str]) -> int:
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook["Sheet1"] if "Sheet1" in workbook.sheetnames else workbook.active
        headers = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if not headers:
            raise ValueError("The selected workbook has no header row.")
        expected_row = sheet.max_row + 1
    finally:
        workbook.close()
    values, formulas, formula_results = build_new_record(tuple(headers), fields, expected_row)
    return append_record_to_workbook(
        path,
        expected_row,
        values,
        formulas,
        formula_results,
    )


def _replace_text(paragraph, old_text: str, new_text: str) -> bool:
    full_text = paragraph.text
    runs = paragraph.runs
    if not old_text:
        if runs:
            runs[0].text += new_text
        elif new_text:
            paragraph.add_run(new_text)
        return True
    start = full_text.find(old_text)
    if start < 0:
        return False
    end = start + len(old_text)

    if not runs:
        paragraph.add_run(full_text[:start] + new_text + full_text[end:])
        return True

    run_start = 0
    first = True
    original_texts = [run.text for run in runs]
    for run, original_text in zip(runs, original_texts):
        run_end = run_start + len(original_text)
        if run_end > start and run_start < end:
            prefix = original_text[:max(0, start - run_start)] if first else ""
            suffix = original_text[max(0, end - run_start):] if run_end >= end else ""
            run.text = prefix + new_text + suffix
            new_text = ""
            first = False
        elif run_start >= end:
            break
        run_start = run_end
    return True


def _set_paragraph_suffix(paragraph, prefix: str, value: str) -> None:
    text = paragraph.text
    if not text.startswith(prefix):
        raise ValueError(f"Expected Word template text to start with {prefix!r}.")
    if not _replace_text(paragraph, text[len(prefix):], value):
        raise ValueError(f"Could not update Word template field {prefix!r}.")


def _set_cell_text(cell, value: object) -> None:
    text = _display(value)
    if not cell.paragraphs:
        cell.add_paragraph(text)
        return
    paragraph = cell.paragraphs[0]
    _replace_text(paragraph, paragraph.text, text)
    for extra in cell.paragraphs[1:]:
        _replace_text(extra, extra.text, "")


def _find_paragraph(document, prefix: str):
    for paragraph in document.paragraphs:
        if paragraph.text.startswith(prefix):
            return paragraph
    raise ValueError(f"The Word template is missing the field {prefix!r}.")


def _set_money_cell(cell, value: object) -> None:
    _set_cell_text(cell, _money(value))


def _unmerge_row_cells(row, start_idx: int, end_idx: int) -> None:
    """Split a horizontally merged cell range into individual cells.

    The first cell carries a w:gridSpan covering start_idx..end_idx.  Remove it
    and insert one new <w:tc> for each spanned position so the row has one cell
    per grid column.
    """
    first_tc = row.cells[start_idx]._tc
    tc_pr = first_tc.find(qn("w:tcPr"))
    if tc_pr is not None:
        grid_span = tc_pr.find(qn("w:gridSpan"))
        if grid_span is not None:
            tc_pr.remove(grid_span)
    parent = first_tc.getparent()
    first_index = list(parent).index(first_tc)
    for offset in range(1, end_idx - start_idx + 1):
        new_tc = OxmlElement("w:tc")
        new_tc_pr = OxmlElement("w:tcPr")
        new_tc.append(new_tc_pr)
        new_tc.append(OxmlElement("w:p"))
        parent.insert(first_index + offset, new_tc)


def generate_document(record: TravelRecord, template_path: Path, output_path: Path) -> None:
    if output_path.suffix.casefold() != ".docx":
        raise ValueError("Choose a .docx output filename.")
    if output_path.resolve() == template_path.resolve():
        raise ValueError("Choose a new output file so the Word form is not overwritten.")
    doc = Document(template_path)
    value = record.get

    order_date = _display(value("मिति"))
    name = _display(value("Name"))
    office = _display(value("कार्यालय"))
    rank = _display(value("दर्जा"))
    place = _display(value("भ्रमण गर्ने स्थान"))
    purpose = _display(value("भ्रमण गर्ने उदेश्य"))
    start_date = _display(value("भ्रमण गर्ने अवधिः देखि"))
    end_date = _display(value("भ्रमण गर्ने अवधिः सम्म"))
    period = _display(value("देखि र सम्म"))
    transport = _display(value("भ्रमण गर्ने साधन"))
    employee_code = _display(value("संकेत नं"))
    address = _display(value("ठेगाना"))
    serial = _display(value("चिठ्ठी चलानी नं"))

    paragraph_fields = (
        ("\tसंख्या:", serial),
        ("\tमिति:", order_date),
        ("कर्मचारी संकेत नं:-", employee_code),
        ("भ्रमण गर्ने पदारिकारी वा कर्मचारीको नामः–", name),
        ("पद:-", rank),
        ("कार्यालयः-", office),
        ("भ्रमण गर्ने स्थान (विदेश भए मुलुक र सहर खुलाउने):-", place),
        ("भ्रमण गर्ने उदेश्य:-", purpose),
        ("भ्रमण गर्ने अवधि:-", period),
        ("भ्रमण गर्ने साधन:-", transport),
    )
    for prefix, field_value in paragraph_fields:
        paragraph = _find_paragraph(doc, prefix)
        current = paragraph.text
        label = current[:current.index(prefix) + len(prefix)]
        _set_paragraph_suffix(paragraph, label, field_value)

    report_date = _display(value("प्रतिवेदन मिति"))
    report = doc.tables[0]
    _set_cell_text(report.rows[6].cells[4], value("चिठ्ठी चलानी नं"))
    _set_cell_text(report.rows[8].cells[0], f"भ्रमण अवधि ...{period}")
    _set_cell_text(report.rows[11].cells[0], purpose)
    for row_index, header in zip((14, 15, 16), ("प्रतिवेदन ख.१.", "प्रतिवेदन ख.२.", "प्रतिवेदन ख.३.")):
        _set_cell_text(report.rows[row_index].cells[2], value(header))
    for row_index, header in zip((19, 20, 21), ("प्रतिवेदन ग.१.", "प्रतिवेदन ग.२.", "प्रतिवेदन ग.३.")):
        _set_cell_text(report.rows[row_index].cells[2], value(header))
    for row_index, header in zip((24, 25), ("प्रतिवेदन ध.१.", "प्रतिवेदन ध.२.")):
        _set_cell_text(report.rows[row_index].cells[2], value(header))
    for row_index, header in zip((28, 29), ("प्रतिवेदन ङ.१.", "प्रतिवेदन ङ.२.")):
        _set_cell_text(report.rows[row_index].cells[2], value(header))
    _set_cell_text(report.rows[32].cells[4], name)
    _set_cell_text(report.rows[33].cells[4], rank)
    _set_cell_text(report.rows[34].cells[4], report_date)
    _set_cell_text(report.rows[35].cells[4], purpose)

    bill = doc.tables[1]
    _set_cell_text(bill.rows[2].cells[1], name)
    _set_cell_text(bill.rows[3].cells[1], rank)
    _set_cell_text(bill.rows[4].cells[1], office)
    _set_cell_text(bill.rows[5].cells[2], address)
    _set_cell_text(bill.rows[5].cells[10], purpose)

    _set_cell_text(bill.rows[9].cells[0], value("प्रस्थान स्थान"))
    # The workbook does not store a departure date; fall back to the journey start date.
    _set_cell_text(bill.rows[9].cells[1], value("प्रस्थान मिति") or start_date)
    _set_cell_text(bill.rows[9].cells[2], value("पहुँच स्थान"))
    _set_cell_text(bill.rows[9].cells[3], value("पहुँच मिति"))
    _set_cell_text(bill.rows[9].cells[4], value("भ्रमण साधन"))
    _set_money_cell(bill.rows[9].cells[5], value("जाने भाडा"))
    _set_cell_text(bill.rows[9].cells[6], value("दैनिक भत्‍ता दिन"))
    _set_money_cell(bill.rows[9].cells[7], value("दर"))
    _set_money_cell(bill.rows[9].cells[8], value("दैनिक जम्मा", 0))
    _set_cell_text(bill.rows[9].cells[12], value("फुटकर विवरण"))
    _set_money_cell(bill.rows[9].cells[13], value("फुटकर खर्च"))
    _set_money_cell(bill.rows[9].cells[14], value("कुल जम्मा"))
    _set_cell_text(bill.rows[9].cells[15], value("कैफियत"))

    # The Word template merges stay-row cells ०-३ (gridSpan).  Unmerge so the
    # journey dates can sit in their own columns (२ = प्रस्थान मिति, ४ = पहुंच मिति).
    _unmerge_row_cells(bill.rows[10], 0, 3)
    _set_cell_text(bill.rows[10].cells[0], value("प्रस्थान स्थान"))
    # Column २ (cell १) = प्रस्थान मिति = journey start date.
    _set_cell_text(bill.rows[10].cells[1], value("प्रस्थान मिति") or start_date)
    _set_cell_text(bill.rows[10].cells[2], value("पहुँच स्थान"))
    # Column ४ (cell ३) = पहुंच मिति = journey end date.
    _set_cell_text(bill.rows[10].cells[3], value("पहुँच मिति") or end_date)
    stay_days = value("बस्ने दिन")
    stay_total = value("बस्ने दैनिक जम्मा")
    hotel_rate = value("होटल बास दर")
    if hotel_rate in (None, "") and stay_total not in (None, "") and stay_days not in (None, "", 0):
        try:
            hotel_rate = float(stay_total) / float(stay_days)
        except (TypeError, ValueError, ZeroDivisionError):
            hotel_rate = None
    # Column ७ (cell ६) = दिन, ८ (cell ७) = दर, ९ (cell ८) = जम्मा — same as the जाने/फर्कने rows.
    _set_cell_text(bill.rows[10].cells[6], stay_days)
    _set_money_cell(bill.rows[10].cells[7], hotel_rate)
    _set_money_cell(bill.rows[10].cells[8], stay_total)

    _set_cell_text(bill.rows[11].cells[0], value("फर्कने पहुँच स्थान"))
    _set_cell_text(bill.rows[11].cells[1], value("फर्कने पहुँच मिति"))
    _set_cell_text(bill.rows[11].cells[2], value("प्रस्थान स्थान"))
    _set_cell_text(bill.rows[11].cells[3], value("फर्कने पहुँच मिति"))
    _set_cell_text(bill.rows[11].cells[4], value("फर्कने भ्रमण साधन"))
    _set_money_cell(bill.rows[11].cells[5], value("फर्कने भाडा"))
    _set_cell_text(bill.rows[11].cells[6], value("फर्किने जम्मा दिन"))
    _set_money_cell(bill.rows[11].cells[7], value("दर"))
    _set_money_cell(bill.rows[11].cells[8], value("दैनिक जम्मा", 1))
    _set_money_cell(bill.rows[11].cells[13], value("फुटकर खर्च"))
    _set_money_cell(bill.rows[11].cells[14], value("फर्कने जम्मा"))

    _set_money_cell(bill.rows[12].cells[5], value(6))
    _set_cell_text(bill.rows[12].cells[6], value(7))
    _set_money_cell(bill.rows[12].cells[8], value(9))
    _set_money_cell(bill.rows[12].cells[13], value(14))
    _set_money_cell(bill.rows[12].cells[14], value(15))

    summary_rows = ((13, 6), (14, 9), (15, None), (16, 14), (17, 15), (19, 15))
    for row_index, header in summary_rows:
        _set_money_cell(bill.rows[row_index].cells[4], value(header) if header is not None else 0)
    serial_date = _display(value("चिठ्ठी चलानी मिति"))
    _set_cell_text(
        bill.rows[14].cells[6],
        f"चिठ्ठी चलानी नं. {serial}    मिति  {serial_date}".strip(),
    )

    applicant = _find_paragraph(doc, "प्रस्तुत विषयमा")
    letter_text = (
        f"प्रस्तुत विषयमा यस विभागको मिति {order_date} को स्वीकृत भ्रमण आदेशानुसार "
        f"मिति  {start_date} देखि {end_date} सम्म {place} मा रहि {purpose} अवधिको "
        "दैनिक भ्रमण भत्ताको भुक्तानीका लागि यो निवेदन पेश गरेको छु।साथै भ्रमण अवधिको "
        "इन्धन खपत विल यस साथ संलग्न रहेको व्यहोरा अनुरोध गरिन्छ। "
    )
    _replace_text(applicant, applicant.text, letter_text)
    paragraphs = doc.paragraphs
    applicant_index = next(
        (index for index, paragraph in enumerate(paragraphs) if paragraph.text.startswith("निवेदक")),
        None,
    )
    if applicant_index is None or applicant_index + 2 >= len(paragraphs):
        raise ValueError("The Word template is missing the applicant name and office fields.")
    _replace_text(paragraphs[applicant_index + 1], paragraphs[applicant_index + 1].text, name)
    _replace_text(paragraphs[applicant_index + 2], paragraphs[applicant_index + 2].text, office)

    doc.save(output_path)


class NewRecordDialog(tk.Toplevel):
    def __init__(
        self,
        parent: tk.Tk,
        workbook_path: Path,
        allowance_rates: Dict[str, float],
        known_ranks: List[str],
        on_saved,
        offices: Optional[List[Tuple[str, int, str, str]]] = None,
        users: Optional[List[Dict[str, str]]] = None,
        used_values: Optional[Dict[str, List[str]]] = None,
        record: Optional["TravelRecord"] = None,
    ) -> None:
        super().__init__(parent)
        configure_fonts(self)
        self.workbook_path = workbook_path
        self.allowance_rates = {**bhraman_db.DEFAULT_RATES, **allowance_rates}
        self.rank_options = known_ranks
        self.on_saved = on_saved
        self.offices = offices or []
        self.users = users or []
        self.used_values = used_values or {}
        self.record = record
        self.edit_mode = record is not None
        self.derived_last: Dict[str, str] = {}
        self.variables: Dict[str, tk.StringVar] = {}
        self.widgets: Dict[str, tk.Widget] = {}
        self.title("Edit trip record" if self.edit_mode else "Add new trip record")
        self.geometry("1040x780")
        self.minsize(860, 620)
        self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        self._build_user_bar()

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=10, pady=(10, 4))

        self._build_order_page(self._create_tab(notebook, "Page 1 · भ्रमण आदेश"))
        self._build_report_page(self._create_tab(notebook, "Page 2 · भ्रमण प्रतिवेदन"))
        self._build_bill_page(self._create_tab(notebook, "Page 3 · भ्रमण खर्च बिल"))

        self._bind_page3_sync()
        if self.record is not None:
            self._prefill(self.record)

        buttons = ttk.Frame(self)
        buttons.pack(fill="x", padx=10, pady=(4, 10))
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right")
        save_label = "Update record in workbook" if self.edit_mode else "Add record to workbook"
        ttk.Button(buttons, text=save_label, command=self._save).pack(
            side="right", padx=(0, 8)
        )
        self.grab_set()

    def _build_user_bar(self) -> None:
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=10, pady=(10, 0))
        ttk.Label(bar, text="User profile:").pack(side="left")
        self.user_var = tk.StringVar(self)
        self.user_combo = ttk.Combobox(
            bar,
            textvariable=self.user_var,
            values=[user["name"] for user in self.users],
            width=34,
        )
        self.user_combo.pack(side="left", padx=(6, 6))
        self.user_combo.bind("<<ComboboxSelected>>", self._load_user)
        ttk.Button(bar, text="Load", command=self._load_user).pack(side="left")
        ttk.Button(bar, text="Save profile", command=self._save_user).pack(
            side="left", padx=(6, 0)
        )
        ttk.Button(bar, text="Delete profile", command=self._delete_user).pack(
            side="left", padx=(6, 0)
        )

    def _values_for(self, header: object, extra: Optional[List[str]] = None) -> List[str]:
        values: List[str] = []
        if extra:
            values.extend(extra)
        values.extend(self.used_values.get(_n(header), []))
        seen = set()
        ordered = []
        for value in values:
            if value and value not in seen:
                seen.add(value)
                ordered.append(value)
        return ordered

    def _load_user(self, _event=None) -> None:
        name = self.user_var.get().strip()
        user = next((item for item in self.users if item["name"] == name), None)
        if user is None:
            return
        self.variables[_n("Name")].set(user["name"])
        self.variables[_n("संकेत नं")].set(user["employee_code"])
        self.variables[_n("दर्जा")].set(user["designation"])
        self.variables[_n("कार्यालय")].set(user["office"])
        self.variables[_n("ठेगाना")].set(user["address"])
        self._update_rate()
        self._sync_page3()

    PAGE3_DERIVED = (
        ("पहुँच स्थान", "भ्रमण गर्ने स्थान"),
        ("पहुँच मिति", "भ्रमण गर्ने अवधिः देखि"),
        ("भ्रमण साधन", "भ्रमण गर्ने साधन"),
        ("फर्कने पहुँच स्थान", "भ्रमण गर्ने स्थान"),
        ("फर्कने पहुँच मिति", "भ्रमण गर्ने अवधिः सम्म"),
        ("फर्कने भ्रमण साधन", "भ्रमण गर्ने साधन"),
    )

    def _bind_page3_sync(self) -> None:
        sources = {source for _, source in self.PAGE3_DERIVED}
        for source in sources:
            variable = self.variables.get(_n(source))
            if variable is not None:
                variable.trace_add("write", lambda *_: self._sync_page3())

    def _sync_page3(self) -> None:
        for target, source in self.PAGE3_DERIVED:
            source_value = self.variables[_n(source)].get().strip()
            target_var = self.variables[_n(target)]
            current = target_var.get().strip()
            last = self.derived_last.get(target)
            if source_value and (not current or current == last):
                target_var.set(source_value)
                self.derived_last[target] = source_value

    def _prefill(self, record: "TravelRecord") -> None:
        for header, widget in self.widgets.items():
            value = _display(record.get(header))
            if isinstance(widget, tk.Text):
                widget.insert("1.0", value)
            else:
                self.variables[header].set(value)
        self._update_rate()
        self._recompute_page3()

    def _save_user(self) -> None:
        name = self.variables[_n("Name")].get().strip()
        if not name:
            messagebox.showerror("Cannot save profile", "Enter the employee name first.", parent=self)
            return
        try:
            bhraman_db.save_user(
                name,
                self.variables[_n("संकेत नं")].get().strip(),
                self.variables[_n("दर्जा")].get().strip(),
                self.variables[_n("कार्यालय")].get().strip(),
                self.variables[_n("ठेगाना")].get().strip(),
            )
        except Exception as exc:
            messagebox.showerror("Could not save profile", str(exc), parent=self)
            return
        self.users = bhraman_db.get_users()
        self.user_combo.configure(values=[user["name"] for user in self.users])
        self.user_var.set(name)
        messagebox.showinfo("Profile saved", f"Saved profile for {name}.", parent=self)

    def _delete_user(self) -> None:
        name = self.user_var.get().strip()
        if not name:
            return
        if not messagebox.askyesno("Delete profile", f"Delete the profile for {name}?", parent=self):
            return
        try:
            bhraman_db.delete_user(name)
        except Exception as exc:
            messagebox.showerror("Could not delete profile", str(exc), parent=self)
            return
        self.users = bhraman_db.get_users()
        self.user_combo.configure(values=[user["name"] for user in self.users])
        self.user_var.set("")

    def _create_tab(self, notebook: ttk.Notebook, title: str) -> ttk.Frame:
        tab = ttk.Frame(notebook)
        notebook.add(tab, text=title)
        canvas = tk.Canvas(tab, highlightthickness=0)
        scrollbar = ttk.Scrollbar(tab, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        form = ttk.Frame(canvas, padding=14)
        window = canvas.create_window((0, 0), window=form, anchor="nw")
        form.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(window, width=event.width),
        )
        form.columnconfigure(1, weight=1)
        return form

    def _title(self, form: ttk.Frame, row: int, text: str, size: int = 10) -> int:
        ttk.Label(form, text=text, anchor="w", font=("", size, "bold")).grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(2, 6)
        )
        return row + 1

    def _section(self, form: ttk.Frame, row: int, text: str) -> int:
        ttk.Label(form, text=text, anchor="w", font=("", 10, "bold")).grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(12, 2)
        )
        return row + 1

    def _note(self, form: ttk.Frame, row: int, text: str) -> int:
        ttk.Label(form, text=text, anchor="w", foreground="#555555").grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(0, 4)
        )
        return row + 1

    def _field(
        self,
        form: ttk.Frame,
        row: int,
        label: str,
        header: object,
        default: str = "",
        kind: str = "entry",
        width: int = 46,
        values: Optional[List[str]] = None,
        bind_rate: bool = False,
    ) -> int:
        ttk.Label(form, text=label, anchor="w").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=3
        )
        variable = tk.StringVar(self, value=default)
        self.variables[_n(header)] = variable
        if kind == "combo":
            widget = ttk.Combobox(
                form,
                textvariable=variable,
                values=values if values is not None else self.rank_options,
                width=width,
            )
            enable_autocomplete(widget, values if values is not None else self.rank_options)
            if bind_rate:
                widget.bind("<<ComboboxSelected>>", self._update_rate)
                widget.bind("<FocusOut>", self._update_rate)
            widget.grid(row=row, column=1, sticky="ew", pady=3)
            self.widgets[_n(header)] = widget
            return row + 1
        elif kind == "date":
            holder = ttk.Frame(form)
            widget = ttk.Entry(holder, textvariable=variable, width=width - 8)
            widget.pack(side="left")
            ttk.Button(
                holder, text="📅", width=3, command=lambda: self._pick_date(variable)
            ).pack(side="left", padx=(4, 0))
            holder.grid(row=row, column=1, sticky="ew", pady=3)
            self.widgets[_n(header)] = widget
            return row + 1
        elif kind == "text":
            widget = tk.Text(form, height=3, width=width, wrap="word")
            widget.insert("1.0", default)
        else:
            widget = ttk.Entry(form, textvariable=variable, width=width)
        widget.grid(row=row, column=1, sticky="ew", pady=3)
        self.widgets[_n(header)] = widget
        return row + 1

    def _pick_date(self, variable: tk.StringVar) -> None:
        value = pick_nepali_date(self, variable.get())
        if value:
            variable.set(value)

    def _pair(
        self,
        form: ttk.Frame,
        row: int,
        label: str,
        first: Tuple[str, object, str],
        second: Tuple[str, object, str],
        kind: str = "entry",
    ) -> int:
        ttk.Label(form, text=label, anchor="w").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=3
        )
        holder = ttk.Frame(form)
        holder.grid(row=row, column=1, sticky="ew", pady=3)
        for index, (text, header, default) in enumerate((first, second)):
            ttk.Label(holder, text=text).grid(row=0, column=index * 3, padx=(0, 4))
            variable = tk.StringVar(self, value=default)
            self.variables[_n(header)] = variable
            if kind == "date":
                cell = ttk.Frame(holder)
                entry = ttk.Entry(cell, textvariable=variable, width=14)
                entry.pack(side="left")
                ttk.Button(
                    cell, text="📅", width=3,
                    command=lambda v=variable: self._pick_date(v),
                ).pack(side="left", padx=(4, 0))
                cell.grid(row=0, column=index * 3 + 1, padx=(0, 12))
                widget = entry
            else:
                widget = ttk.Entry(holder, textvariable=variable, width=18)
                widget.grid(row=0, column=index * 3 + 1, padx=(0, 12))
            self.widgets[_n(header)] = widget
        return row + 1

    def _build_order_page(self, form: ttk.Frame) -> None:
        office_names = [office[2] for office in self.offices]
        row = 0
        row = self._title(form, row, "नेपाल सरकार", size=11)
        row = self._title(form, row, "भूमि व्यवस्था, सहकारी तथा गरिबी निवारण मन्त्रालय")
        row = self._title(form, row, "नापी विभाग")
        row = self._title(form, row, "अन्तरदेशीय / अन्तराष्ट्रिय भ्रमण आदेश", size=13)
        row = self._field(form, row, "संख्या:", "चिठ्ठी चलानी नं")
        row = self._field(form, row, "मिति:", "मिति", kind="date")
        row = self._field(
            form, row, "कर्मचारी संकेत नं:-", "संकेत नं", kind="combo",
            values=self._values_for("संकेत नं"),
        )
        row = self._field(
            form, row, "भ्रमण गर्ने पदारिकारी वा कर्मचारीको नामः–", "Name", kind="combo",
            values=self._values_for("Name"),
        )
        row = self._field(
            form, row, "पद:-", "दर्जा", kind="combo", bind_rate=True,
        )
        row = self._field(
            form, row, "कार्यालयः-", "कार्यालय", kind="combo",
            values=self._values_for("कार्यालय"),
        )
        row = self._field(
            form,
            row,
            "भ्रमण गर्ने स्थान (विदेश भए मुलुक र सहर खुलाउने):-",
            "भ्रमण गर्ने स्थान",
            kind="combo",
            values=self._values_for("भ्रमण गर्ने स्थान", office_names),
        )
        row = self._field(form, row, "भ्रमण गर्ने उदेश्य:-", "भ्रमण गर्ने उदेश्य", kind="text")
        row = self._pair(
            form,
            row,
            "भ्रमण गर्ने अवधि:-",
            ("देखि", "भ्रमण गर्ने अवधिः देखि", ""),
            ("सम्म", "भ्रमण गर्ने अवधिः सम्म", ""),
            kind="date",
        )
        self._field(
            form, row, "भ्रमण गर्ने साधन:-", "भ्रमण गर्ने साधन", kind="combo",
            values=self._values_for("भ्रमण गर्ने साधन"),
        )

    def _build_report_page(self, form: ttk.Frame) -> None:
        row = 0
        row = self._title(form, row, "भ्रमण प्रतिवेदन ढाँचा", size=13)
        row = self._note(form, row, "क. भ्रमणको उदेश्य: माथि भरिएको उदेश्य स्वतः प्रयोग हुन्छ।")
        row = self._section(form, row, "ख. सम्पादित मुख्य काम:")
        row = self._field(form, row, "१", "प्रतिवेदन ख.१.", kind="text")
        row = self._field(form, row, "२", "प्रतिवेदन ख.२.", kind="text")
        row = self._field(form, row, "३", "प्रतिवेदन ख.३.", kind="text")
        row = self._section(form, row, "ग. सिकाइ तथा उपलब्धि:")
        row = self._field(form, row, "१", "प्रतिवेदन ग.१.", kind="text")
        row = self._field(form, row, "२", "प्रतिवेदन ग.२.", kind="text")
        row = self._field(form, row, "३", "प्रतिवेदन ग.३.", kind="text")
        row = self._section(form, row, "घ. सारांश तथा सुझावहरू:")
        row = self._field(form, row, "१", "प्रतिवेदन ध.१.", kind="text")
        row = self._field(form, row, "२", "प्रतिवेदन ध.२.", kind="text")
        row = self._section(form, row, "ङ. भ्रमण पुष्टि गर्ने संलग्न कागजातको विवरण:")
        row = self._field(form, row, "१", "प्रतिवेदन ङ.१.", kind="text")
        row = self._field(form, row, "२", "प्रतिवेदन ङ.२.", kind="text")
        row = self._section(form, row, "प्रतिवेदन मिति:")
        self._field(form, row, "मिति:", "प्रतिवेदन मिति", kind="date")

    def _build_bill_page(self, form: ttk.Frame) -> None:
        row = 0
        row = self._title(form, row, "दैनिक तथा भ्रमण खर्चको बिल", size=13)
        row = self._field(
            form, row, "कर्मचारीको स्थायी ठेगाना:", "ठेगाना", kind="combo",
            values=self._values_for("ठेगाना"),
        )
        row = self._field(form, row, "चिठ्ठी चलानी नं:", "चिठ्ठी चलानी नं")
        row = self._field(form, row, "चिठ्ठी चलानी मिति:", "चिठ्ठी चलानी मिति", kind="date")
        row = self._note(form, row, "तालिका माथि भरिएको विवरणबाट स्वतः भरिन्छ। जम्मा स्वतः गणना हुन्छ।")

        table = ttk.Frame(form)
        table.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(6, 8))
        self.page3_labels: Dict[str, ttk.Label] = {}

        headers = (
            "प्रस्थान स्थान", "मिति", "पहुँच स्थान", "मिति", "साधन", "भाडा",
            "दिन", "दर", "जम्मा", "होटल दिन", "होटल दर", "होटल जम्मा",
            "फुटकर", "फुटकर जम्मा", "कुल जम्मा", "कैफियत",
        )
        for column, text in enumerate(headers):
            ttk.Label(
                table, text=text, relief="ridge", borderwidth=1, width=8,
                anchor="center", font=("", 8, "bold"),
            ).grid(row=0, column=column, sticky="nsew", padx=1, pady=1)

        def var_for(header: object, default: str = "") -> tk.StringVar:
            key = _n(header)
            variable = self.variables.get(key)
            if variable is None:
                variable = tk.StringVar(self, value=default)
                self.variables[key] = variable
            return variable

        def cell_entry(r: int, c: int, header: object, default: str = "", width: int = 7):
            variable = var_for(header, default)
            entry = ttk.Entry(table, textvariable=variable, width=width)
            entry.grid(row=r, column=c, sticky="nsew", padx=1, pady=1)
            self.widgets.setdefault(_n(header), entry)
            return entry

        def cell_combo(r: int, c: int, header: object):
            variable = var_for(header)
            values = self._values_for(header)
            combo = ttk.Combobox(table, textvariable=variable, values=values, width=7)
            enable_autocomplete(combo, values)
            combo.grid(row=r, column=c, sticky="nsew", padx=1, pady=1)
            self.widgets.setdefault(_n(header), combo)
            return combo

        def cell_date(r: int, c: int, header: object):
            variable = var_for(header)
            holder = ttk.Frame(table)
            entry = ttk.Entry(holder, textvariable=variable, width=7)
            entry.pack(side="left")
            ttk.Button(
                holder, text="📅", width=3, command=lambda: self._pick_date(variable)
            ).pack(side="left")
            holder.grid(row=r, column=c, sticky="nsew", padx=1, pady=1)
            self.widgets.setdefault(_n(header), entry)
            return entry

        def cell_label(r: int, c: int, key: str):
            label = ttk.Label(
                table, text="", anchor="center", relief="ridge", borderwidth=1,
                width=9, font=("", 8),
            )
            label.grid(row=r, column=c, sticky="nsew", padx=1, pady=1)
            self.page3_labels[key] = label
            return label

        def cell_text(r: int, c: int, text: str, bold: bool = False):
            ttk.Label(
                table, text=text, anchor="center", relief="ridge", borderwidth=1,
                width=8, font=("", 8, "bold" if bold else "normal"),
            ).grid(row=r, column=c, sticky="nsew", padx=1, pady=1)

        # Outbound (जाने) row
        cell_combo(1, 0, "प्रस्थान स्थान")
        cell_date(1, 1, "पहुँच मिति")
        cell_combo(1, 2, "पहुँच स्थान")
        cell_date(1, 3, "पहुँच मिति")
        cell_combo(1, 4, "भ्रमण साधन")
        cell_entry(1, 5, "जाने भाडा", "0")
        cell_entry(1, 6, "दैनिक भत्‍ता दिन", "1")
        cell_entry(1, 7, "दर")
        cell_label(1, 8, "out_allow")
        cell_entry(1, 13, "फुटकर खर्च", "0")
        cell_label(1, 14, "out_total")

        # Stay (बस्ने) row
        cell_text(2, 0, "बस्ने")
        cell_date(2, 1, "बस्ने देखी")
        cell_text(2, 2, "सम्म")
        cell_date(2, 3, "बस्ने सम्म")
        cell_entry(2, 6, "बस्ने दिन", "0")
        cell_entry(2, 7, "दर")
        cell_label(2, 8, "stay_allow")
        cell_label(2, 14, "stay_total")

        # Return (फर्कने) row
        cell_combo(3, 0, "फर्कने पहुँच स्थान")
        cell_date(3, 1, "फर्कने पहुँच मिति")
        cell_combo(3, 2, "प्रस्थान स्थान")
        cell_date(3, 3, "फर्कने पहुँच मिति")
        cell_combo(3, 4, "फर्कने भ्रमण साधन")
        cell_entry(3, 5, "फर्कने भाडा", "0")
        cell_entry(3, 6, "फर्किने जम्मा दिन", "0.25")
        cell_entry(3, 7, "दर")
        cell_label(3, 8, "ret_allow")
        cell_entry(3, 13, "फुटकर खर्च", "0")
        cell_label(3, 14, "ret_total")

        # Totals row
        cell_text(4, 0, "जम्मा", bold=True)
        cell_label(4, 5, "total_fare")
        cell_label(4, 8, "total_allow")
        cell_label(4, 14, "grand_total")

        for header in (
            "दर", "जाने भाडा", "दैनिक भत्‍ता दिन", "फुटकर खर्च", "बस्ने दिन",
            "फर्कने भाडा", "फर्किने जम्मा दिन",
        ):
            variable = self.variables.get(_n(header))
            if variable is not None:
                variable.trace_add("write", lambda *_: self._recompute_page3())
        self._recompute_page3()

    def _recompute_page3(self) -> None:
        if not getattr(self, "page3_labels", None):
            return

        def value(header: object) -> float:
            variable = self.variables.get(_n(header))
            return _safe_number(variable.get()) if variable is not None else 0.0

        rate = value("दर")
        out_allow = value("दैनिक भत्‍ता दिन") * rate
        out_fare = value("जाने भाडा")
        incidental = value("फुटकर खर्च")
        stay_allow = value("बस्ने दिन") * rate
        ret_allow = value("फर्किने जम्मा दिन") * rate
        ret_fare = value("फर्कने भाडा")
        out_total = out_allow + incidental + out_fare
        ret_total = ret_allow + ret_fare + incidental
        grand_total = out_total + stay_allow + ret_total

        def money(amount: float) -> str:
            text = f"{amount:.2f}".rstrip("0").rstrip(".")
            return f"{text}/-"

        self.page3_labels["out_allow"].configure(text=money(out_allow))
        self.page3_labels["out_total"].configure(text=money(out_total))
        self.page3_labels["stay_allow"].configure(text=money(stay_allow))
        self.page3_labels["stay_total"].configure(text=money(stay_allow))
        self.page3_labels["ret_allow"].configure(text=money(ret_allow))
        self.page3_labels["ret_total"].configure(text=money(ret_total))
        self.page3_labels["total_fare"].configure(text=money(out_fare + ret_fare))
        self.page3_labels["total_allow"].configure(text=money(out_allow + stay_allow + ret_allow))
        self.page3_labels["grand_total"].configure(text=money(grand_total))

    def _update_rate(self, _event=None) -> None:
        rank = self.variables[_n("दर्जा")].get().strip()
        rate = self.allowance_rates.get(rank)
        if rate is not None:
            self.variables[_n("दर")].set(_display(rate))

    def _read_fields(self) -> Dict[str, str]:
        fields = {}
        for header, widget in self.widgets.items():
            if isinstance(widget, tk.Text):
                fields[header] = widget.get("1.0", "end-1c").strip()
            else:
                fields[header] = self.variables[header].get().strip()

        required = (
            "Name",
            "कार्यालय",
            "मिति",
            "दर्जा",
            "भ्रमण गर्ने स्थान",
            "भ्रमण गर्ने उदेश्य",
            "भ्रमण गर्ने अवधिः देखि",
            "भ्रमण गर्ने अवधिः सम्म",
        )
        missing = [field for field in required if not fields.get(_n(field))]
        if missing:
            raise ValueError(f"Complete the required fields: {', '.join(missing)}")
        return fields

    def _save(self) -> None:
        try:
            fields = self._read_fields()
            if self.edit_mode and self.record is not None:
                row_number = update_existing_record(
                    self.workbook_path, self.record.excel_row, fields
                )
            else:
                row_number = append_new_record(self.workbook_path, fields)
        except Exception as exc:
            title = "Could not update record" if self.edit_mode else "Could not add record"
            messagebox.showerror(title, str(exc), parent=self)
            return
        self.destroy()
        self.on_saved(row_number)


class BhramanApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("भ्रमण आदेश तथा खर्च विवरण")
        configure_fonts(root)
        self.root.geometry("1120x650")
        self.workbook_path = tk.StringVar(value=str(DEFAULT_WORKBOOK))
        self.template_path = tk.StringVar(value=str(DEFAULT_TEMPLATE))
        self.search_text = tk.StringVar()
        self.status = tk.StringVar(value="Select a record to create its Word document.")
        self.records: List[TravelRecord] = []
        self.filtered_records: List[TravelRecord] = []

        self._build_ui()
        self.search_text.trace_add("write", lambda *_: self._populate_records())
        try:
            bhraman_db.init()
        except Exception as exc:
            messagebox.showerror("Could not open database", str(exc), parent=self.root)
        if DEFAULT_WORKBOOK.exists():
            self._load_workbook(DEFAULT_WORKBOOK)

    def _build_ui(self) -> None:
        frame = ttk.Frame(self.root, padding=12)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(4, weight=1)

        ttk.Label(frame, text="Excel data:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(frame, textvariable=self.workbook_path).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(frame, text="Browse...", command=self._browse_workbook).grid(row=0, column=2, padx=(8, 0), pady=4)

        ttk.Label(frame, text="Word form:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(frame, textvariable=self.template_path).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(frame, text="Browse...", command=self._browse_template).grid(row=1, column=2, padx=(8, 0), pady=4)

        ttk.Label(frame, text="Search records:").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=(10, 4))
        ttk.Entry(frame, textvariable=self.search_text).grid(row=2, column=1, sticky="ew", pady=(10, 4))
        ttk.Button(frame, text="New record...", command=self._add_record).grid(
            row=2, column=2, sticky="e", padx=(8, 0), pady=(10, 4)
        )

        columns = ("name", "office", "place", "start", "end", "purpose")
        self.tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        titles = ("Name", "Office", "Destination", "Start date", "End date", "Purpose")
        widths = (180, 130, 180, 105, 105, 350)
        for column, title, width in zip(columns, titles, widths):
            self.tree.heading(column, text=title)
            self.tree.column(column, width=width, minwidth=80, anchor="w")
        self.tree.grid(row=4, column=0, columnspan=3, sticky="nsew", pady=(8, 4))

        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        scrollbar.grid(row=4, column=3, sticky="ns", pady=(8, 4))
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.bind("<<TreeviewSelect>>", self._selection_changed)

        bottom = ttk.Frame(frame)
        bottom.grid(row=5, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        bottom.columnconfigure(0, weight=1)
        ttk.Label(bottom, textvariable=self.status).grid(row=0, column=0, sticky="w")
        ttk.Button(bottom, text="Edit record...", command=self._edit_record).grid(
            row=0, column=1, sticky="e", padx=(0, 8)
        )
        ttk.Button(bottom, text="Import profiles...", command=self._import_profiles).grid(
            row=0, column=2, sticky="e", padx=(0, 8)
        )
        ttk.Button(bottom, text="Create Word document...", command=self._generate).grid(row=0, column=3, sticky="e")

    def _browse_workbook(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="Select trip records workbook",
            filetypes=[("Excel workbooks", "*.xlsx"), ("All files", "*.*")],
        )
        if selected:
            self._load_workbook(Path(selected))

    def _browse_template(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="Select Word form",
            filetypes=[("Word documents", "*.docx"), ("All files", "*.*")],
        )
        if selected:
            self.template_path.set(selected)

    def _load_workbook(self, path: Path) -> None:
        try:
            records = load_records(path)
            self.records = records
            self.workbook_path.set(str(path))
            self._populate_records()
            self.status.set(f"Loaded {len(self.records)} records.")
        except Exception as exc:
            messagebox.showerror("Could not load workbook", str(exc), parent=self.root)
            self.status.set("Workbook could not be loaded.")

    def _dialog_context(self) -> Optional[Tuple[Path, Dict[str, float], List[str], list, list]]:
        path = Path(self.workbook_path.get())
        if not path.is_file():
            messagebox.showerror(
                "Workbook not found", "Select a valid .xlsx workbook first.", parent=self.root
            )
            return None
        try:
            allowance_rates = load_allowance_rates(path)
        except Exception as exc:
            messagebox.showerror("Could not read allowance rates", str(exc), parent=self.root)
            return None
        known_ranks = {
            _display(record.get("दर्जा"))
            for record in self.records
            if _display(record.get("दर्जा"))
        }
        rank_options = sorted(known_ranks.union(allowance_rates))
        try:
            offices = bhraman_db.get_offices()
            users = bhraman_db.get_users()
        except Exception as exc:
            messagebox.showerror("Could not read database", str(exc), parent=self.root)
            return None
        return path, allowance_rates, rank_options, offices, users

    def _add_record(self) -> None:
        context = self._dialog_context()
        if context is None:
            return
        path, allowance_rates, rank_options, offices, users = context
        NewRecordDialog(
            self.root,
            path,
            allowance_rates,
            rank_options,
            self._record_added,
            offices,
            users,
            self._collect_used_values(),
        )

    def _edit_record(self) -> None:
        selection = self.tree.selection()
        if not selection:
            messagebox.showerror(
                "No record selected", "Select a record to edit first.", parent=self.root
            )
            return
        row_number = int(selection[0])
        record = next((item for item in self.records if item.excel_row == row_number), None)
        if record is None:
            messagebox.showerror(
                "Record not found",
                "Reload the workbook and select the record again.",
                parent=self.root,
            )
            return
        context = self._dialog_context()
        if context is None:
            return
        path, allowance_rates, rank_options, offices, users = context
        NewRecordDialog(
            self.root,
            path,
            allowance_rates,
            rank_options,
            self._record_added,
            offices,
            users,
            self._collect_used_values(),
            record,
        )

    def _collect_used_values(self) -> Dict[str, List[str]]:
        used: Dict[str, set] = {}
        for record in self.records:
            for header, indexes in record.header_indexes.items():
                key = _n(str(header))
                for index in indexes:
                    if index < len(record.values):
                        text = _display(record.values[index])
                        if text:
                            used.setdefault(key, set()).add(text)
        return {key: sorted(values) for key, values in used.items()}

    def _import_profiles(self) -> None:
        if not self.records:
            messagebox.showinfo(
                "No records", "Load a workbook with records first.", parent=self.root
            )
            return
        groups: Dict[str, List[TravelRecord]] = {}
        for record in self.records:
            name = _display(record.get("Name"))
            if name:
                groups.setdefault(name, []).append(record)
        if not groups:
            messagebox.showinfo(
                "No profiles", "No named records were found in the workbook.", parent=self.root
            )
            return

        def common(records: List[TravelRecord], header: object) -> str:
            counts: Dict[str, int] = {}
            for record in records:
                value = _display(record.get(header))
                if value:
                    counts[value] = counts.get(value, 0) + 1
            if not counts:
                return ""
            return max(counts.items(), key=lambda item: item[1])[0]

        try:
            for name, records in groups.items():
                bhraman_db.save_user(
                    name,
                    common(records, "संकेत नं"),
                    common(records, "दर्जा"),
                    common(records, "कार्यालय"),
                    common(records, "ठेगाना"),
                )
        except Exception as exc:
            messagebox.showerror("Could not import profiles", str(exc), parent=self.root)
            return
        self.status.set(f"Imported {len(groups)} profiles from {len(self.records)} records.")
        messagebox.showinfo(
            "Profiles imported",
            f"Created or updated {len(groups)} user profiles from the current records.",
            parent=self.root,
        )

    def _record_added(self, row_number: int) -> None:
        self.search_text.set("")
        path = Path(self.workbook_path.get())
        try:
            self.records = load_records(path)
            self._populate_records()
        except Exception as exc:
            messagebox.showerror(
                "Record added, but list refresh failed",
                f"The record was saved to the workbook, but the list could not be reloaded:\n{exc}",
                parent=self.root,
            )
            return
        item = str(row_number)
        if self.tree.exists(item):
            self.tree.selection_set(item)
            self.tree.focus(item)
            self.tree.see(item)
        self.status.set(f"Saved record in Excel row {row_number}.")

    def _populate_records(self) -> None:
        if not hasattr(self, "tree"):
            return
        self.tree.delete(*self.tree.get_children())
        query = _n(self.search_text.get().strip()).casefold()
        self.filtered_records = [
            record
            for record in self.records
            if not query
            or query in _n(" ".join(_display(item) for item in record.values)).casefold()
        ]
        for record in self.filtered_records:
            self.tree.insert(
                "",
                "end",
                iid=str(record.excel_row),
                values=(
                    _display(record.get("Name")),
                    _display(record.get("कार्यालय")),
                    _display(record.get("भ्रमण गर्ने स्थान")),
                    _display(record.get("भ्रमण गर्ने अवधिः देखि")),
                    _display(record.get("भ्रमण गर्ने अवधिः सम्म")),
                    _display(record.get("भ्रमण गर्ने उदेश्य")),
                ),
            )
        if self.records:
            self.status.set(f"Showing {len(self.filtered_records)} of {len(self.records)} records.")

    def _selection_changed(self, _event=None) -> None:
        selection = self.tree.selection()
        if selection:
            row = self.tree.item(selection[0], "values")
            self.status.set(f"Selected: {row[0]} — {row[2]} ({row[3]} to {row[4]})")

    def _generate(self) -> None:
        selection = self.tree.selection()
        if not selection:
            messagebox.showerror("No record selected", "Select a trip record first.", parent=self.root)
            return
        template = Path(self.template_path.get())
        if not template.is_file():
            messagebox.showerror("Word form not found", "Select a valid .docx form.", parent=self.root)
            return

        row_number = int(selection[0])
        record = next((item for item in self.records if item.excel_row == row_number), None)
        if record is None:
            messagebox.showerror("Record not found", "Reload the workbook and select the record again.", parent=self.root)
            return

        default_name = f"{_display(record.get('Name'))}_{_display(record.get('भ्रमण गर्ने स्थान'))}_bhraman.docx"
        safe_name = re.sub(r'[<>:"/\\|?*]', "_", default_name)
        output = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save completed Word document",
            defaultextension=".docx",
            initialfile=safe_name,
            filetypes=[("Word documents", "*.docx")],
        )
        if not output:
            return
        try:
            generate_document(record, template, Path(output))
        except Exception as exc:
            messagebox.showerror("Document creation failed", str(exc), parent=self.root)
            self.status.set("Document creation failed.")
            return
        self.status.set(f"Created: {output}")
        messagebox.showinfo("Document created", f"Saved completed Word form to:\n{output}", parent=self.root)


def main() -> None:
    root = tk.Tk()
    BhramanApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
