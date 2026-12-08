#!/usr/bin/env python3
"""Compare OOXML Excel workbooks or folders without third-party dependencies."""

import argparse
import hashlib
import json
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from contextlib import nullcontext
from decimal import Decimal
from pathlib import Path
from textwrap import fill
from zipfile import BadZipFile, ZipFile


def local_name(tag):
    return tag.rsplit("}", 1)[-1]


def xml_data(element, exclude=()):
    """Represent XML without depending on namespace prefixes or attribute order."""
    return {
        "tag": element.tag,
        "attributes": {k: v for k, v in element.attrib.items() if k not in exclude},
        "text": element.text if len(element) == 0 else None,
        "children": [xml_data(child) for child in element],
    }


def children(root, name):
    section = root.find("{*}" + name) if root is not None else None
    return list(section) if section is not None else []


def string_value(element):
    return "".join(
        text.text or ""
        for text in element.findall("{*}t") + element.findall("{*}r/{*}t")
    )


def rich_text(element):
    runs = element.findall("{*}r")
    return [xml_data(run) for run in runs] if runs else None


class Workbook:
    def __init__(self, path, formatting, internals):
        self.formatting = formatting
        with ZipFile(path) as archive:
            root = self.read_xml(archive, "_rels/.rels")
            office = next(
                item for item in root if item.attrib["Type"].endswith("/officeDocument")
            )
            workbook_path = self.target("", office.attrib["Target"])
            workbook = self.read_xml(archive, workbook_path)
            folder, filename = posixpath.split(workbook_path)
            relationships = self.read_xml(
                archive, posixpath.join(folder, "_rels", filename + ".rels"),
                optional=True,
            )
            targets = {}
            parts = {}
            for rel in relationships if relationships is not None else ():
                if rel.get("TargetMode") != "External":
                    target = self.target(folder, rel.attrib["Target"])
                    targets[rel.attrib["Id"]] = target
                    parts[rel.attrib["Type"].rsplit("/", 1)[-1]] = target

            shared = self.read_xml(archive, parts.get("sharedStrings"))
            self.strings = list(shared) if shared is not None else []
            styles = self.read_xml(archive, parts.get("styles")) if formatting else None
            self.styles = self.read_styles(styles)
            self.sheets = {}
            for sheet in children(workbook, "sheets"):
                rel_id = next(v for k, v in sheet.attrib.items() if local_name(k) == "id")
                sheet_path = targets[rel_id]
                sheet_xml = self.read_xml(archive, sheet_path)
                self.sheets[sheet.attrib["name"]] = (
                    sheet.get("state", "visible"), self.read_sheet(sheet_xml),
                )

            self.settings = {
                local_name(el.tag): xml_data(el)
                for el in workbook
                if local_name(el.tag) in {"workbookPr", "definedNames", "calcPr"}
            }
            if formatting:
                if self.styles:
                    self.settings["default_cell_style"] = self.styles[0]
                theme = self.read_xml(archive, parts.get("theme"))
                if theme is not None:
                    self.settings["theme"] = xml_data(theme)
                differential_styles = children(styles, "dxfs")
                if differential_styles:
                    self.settings["differential_styles"] = [
                        xml_data(style) for style in differential_styles
                    ]
            self.parts = {}
            if internals:
                for item in archive.infolist():
                    if not item.is_dir():
                        with archive.open(item) as part:
                            digest = hashlib.sha256()
                            for block in iter(lambda: part.read(1024 * 1024), b""):
                                digest.update(block)
                        self.parts[item.filename] = digest.hexdigest()

    @staticmethod
    def target(folder, target):
        return posixpath.normpath(posixpath.join(folder, target)).lstrip("/")

    @staticmethod
    def read_xml(archive, path, optional=False):
        if path is None or (optional and path not in archive.namelist()):
            return None
        with archive.open(path) as part:
            return ET.parse(part).getroot()

    @staticmethod
    def read_styles(root):
        groups = {"fontId": "fonts", "fillId": "fills", "borderId": "borders"}
        tables = {key: children(root, name) for key, name in groups.items()}
        formats = {
            el.attrib["numFmtId"]: el.attrib["formatCode"]
            for el in children(root, "numFmts")
        }
        base_styles = children(root, "cellStyleXfs")

        def describe(element):
            resolved = xml_data(element, (*groups, "numFmtId", "xfId"))
            for key, table in tables.items():
                index = int(element.get(key, "0"))
                if table:
                    resolved[groups[key]] = xml_data(table[index])
            num_id = element.get("numFmtId", "0")
            resolved["number_format"] = (
                {"code": formats[num_id]} if num_id in formats else {"id": num_id}
            )
            return resolved

        styles = []
        for element in children(root, "cellXfs"):
            style = describe(element)
            if "xfId" in element.attrib and base_styles:
                style["base_style"] = describe(base_styles[int(element.attrib["xfId"])])
            styles.append(style)
        return styles

    def read_sheet(self, root):
        cells = {}
        layout = {}
        for element in root:
            name = local_name(element.tag)
            if name in {"dimension", "sheetData"}:
                continue
            if name == "cols" and self.formatting:
                layout[name] = []
                for column in element:
                    data = xml_data(column, ("style",))
                    if "style" in column.attrib:
                        data["style"] = self.styles[int(column.attrib["style"])]
                    layout[name].append(data)
                continue
            if self.formatting or name not in {"cols", "conditionalFormatting", "sheetFormatPr"}:
                layout.setdefault(name, []).append(xml_data(element))
        rows = {}
        for row in root.findall("{*}sheetData/{*}row"):
            if self.formatting:
                attributes = {k: v for k, v in row.attrib.items() if k not in {"r", "spans", "s"}}
                if "s" in row.attrib:
                    attributes["style"] = self.styles[int(row.attrib["s"])]
                if attributes:
                    rows[row.attrib["r"]] = attributes
            for cell in row.findall("{*}c"):
                fields = self.read_cell(cell)
                if fields:
                    cells[cell.attrib["r"]] = fields
        if rows:
            layout["rows"] = rows
        return cells, layout

    def read_cell(self, cell):
        kind = cell.get("t", "n")
        value = cell.findtext("{*}v")
        formula = cell.find("{*}f")
        fields = {}
        string = None
        if kind == "s" and value is not None:
            string = self.strings[int(value)]
        elif kind == "inlineStr":
            string = cell.find("{*}is")
        if string is not None:
            value = string_value(string)
            kind = "str"
            if self.formatting and (runs := rich_text(string)):
                fields["rich_text"] = runs
        if value is not None and (value != "" or kind == "str"):
            if kind == "n":
                value = Decimal(value)
            elif kind == "b":
                value = value in {"1", "true"}
            fields["value" if formula is None else "cached_value"] = {
                "type": kind, "data": value,
            }
        if formula is not None:
            fields["formula"] = {"text": formula.text or "", "attributes": formula.attrib}
        if self.formatting and self.styles:
            index = int(cell.get("s", "0"))
            if self.styles[index] != self.styles[0]:
                fields["style"] = self.styles[index]
        metadata = {k: v for k, v in cell.attrib.items() if k not in {"r", "t", "s"}}
        if metadata:
            fields["cell_metadata"] = metadata
        return fields


def coordinate_key(address):
    match = re.fullmatch(r"([A-Z]+)([0-9]+)", address)
    if not match:
        return (0, 0, address)
    col, row = match.groups()
    return int(row), len(col), col


def compare(before, after):
    def changes(kind, left, right, key=None, **location):
        for name in sorted(left.keys() | right.keys(), key=key):
            old, new = left.get(name), right.get(name)
            if old != new:
                yield {"kind": kind, **location, "field": name, "before": old, "after": new}

    yield from changes("workbook", before.settings, after.settings)
    old_order, new_order = list(before.sheets), list(after.sheets)
    if old_order != new_order:
        yield from changes("workbook", {"sheet_order": old_order}, {"sheet_order": new_order})
    for name in dict.fromkeys(old_order + new_order):
        if name not in before.sheets or name not in after.sheets:
            yield from changes(
                "sheet", {"exists": name in before.sheets}, {"exists": name in after.sheets},
                sheet=name,
            )
            continue
        old_state, (old_cells, old_layout) = before.sheets[name]
        new_state, (new_cells, new_layout) = after.sheets[name]
        yield from changes("sheet", {"state": old_state}, {"state": new_state}, sheet=name)
        yield from changes("layout", old_layout, new_layout, sheet=name)
        for address in sorted(old_cells.keys() | new_cells.keys(), key=coordinate_key):
            yield from changes(
                "cell", old_cells.get(address, {}), new_cells.get(address, {}),
                sheet=name, cell=address,
            )
    yield from changes("package", before.parts, after.parts)


LABELS = {
    "value": "значение", "formula": "формула", "cached_value": "сохранённый результат",
    "style": "оформление", "rich_text": "оформление текста",
    "sheet_order": "порядок и состав листов", "exists": "наличие листа",
    "state": "видимость листа", "cell_metadata": "метаданные ячейки",
    "rows": "параметры строк", "cols": "параметры столбцов",
    "sheetFormatPr": "оформление листа по умолчанию", "sheetPr": "свойства листа",
    "sheetViews": "настройки отображения листа", "mergeCells": "объединённые ячейки",
    "conditionalFormatting": "условное форматирование", "definedNames": "именованные диапазоны",
    "calcPr": "настройки вычислений", "workbookPr": "свойства книги",
    "theme": "тема книги", "default_cell_style": "стиль ячеек по умолчанию",
    "differential_styles": "стили условного форматирования",
}

VALUE_FIELDS = {"value", "formula", "cached_value"}
STYLE_LABELS = {
    "fonts": "шрифт", "fills": "заливка", "borders": "границы",
    "number_format": "числовой формат", "base_style": "базовый стиль",
    "alignment": "выравнивание", "protection": "защита",
}


def display_cell(field, value):
    if value is None:
        return "пусто"
    if field == "formula":
        expression = "=" + value["text"] if value["text"] else "(без собственного текста)"
        attributes = ", ".join(f"{key}={val}" for key, val in sorted(value["attributes"].items()))
        displayed = json.dumps(expression, ensure_ascii=False)
        return f"{displayed} [{attributes}]" if attributes else displayed
    data = value["data"]
    if value["type"] == "n":
        return str(data)
    if value["type"] == "b":
        return "ИСТИНА" if data else "ЛОЖЬ"
    return json.dumps(data, ensure_ascii=False)


def style_details(before, after):
    if before is None:
        return "назначен стиль ячейки"
    if after is None:
        return "восстановлен стиль по умолчанию"
    old, new = dict(before), dict(after)
    for parts in (old, new):
        for element in parts.pop("children", []):
            parts[local_name(element["tag"])] = element
    changed = [
        STYLE_LABELS.get(key, "параметры стиля" if key == "attributes" else key)
        for key in sorted(old.keys() | new.keys()) if old.get(key) != new.get(key)
    ]
    return ", ".join(changed)


def write_text_report(output, before, after, differences):
    sections = (
        "Значения и формулы", "Оформление ячеек и другие свойства",
        "Листы и настройки книги", "Внутренние части файла",
    )
    grouped = {section: defaultdict(list) for section in sections}
    for item in differences:
        kind, field = item["kind"], item["field"]
        if kind == "cell":
            section = sections[0] if field in VALUE_FIELDS else sections[1]
        else:
            section = sections[3] if kind == "package" else sections[2]
        grouped[section][item.get("sheet")].append(item)

    def line(text=""):
        print(text, file=output)

    line("Сравнение книг Excel")
    line(f"Было  {before}")
    line(f"Стало {after}")
    if not differences:
        line("\nРазличий нет.")
        return
    line(f"\nВсего записей о различиях — {len(differences)}")
    for section, sheets in grouped.items():
        line(f"  {section} — {sum(map(len, sheets.values()))}")
    for section, sheets in grouped.items():
        if not sheets:
            continue
        line(f"\n=== {section} ===")
        for sheet, items in sheets.items():
            if sheet is not None:
                line(f"\nЛист «{sheet}» ({len(items)})")
            cell_groups = {}
            for item in items:
                kind, field = item["kind"], item["field"]
                old, new = item["before"], item["after"]
                label = LABELS.get(field, field)
                if field in VALUE_FIELDS and kind == "cell":
                    detail = f"{display_cell(field, old)} → {display_cell(field, new)}"
                elif kind == "cell" and field == "style":
                    detail = style_details(old, new)
                elif kind == "sheet":
                    states = {True: "есть", False: "нет", "visible": "видим",
                              "hidden": "скрыт", "veryHidden": "скрыт через VBA"}
                    detail = f"{states.get(old, old)} → {states.get(new, new)}"
                elif field == "sheet_order":
                    detail = f"{', '.join(old)} → {', '.join(new)}"
                else:
                    detail = "добавлено" if old is None else "удалено" if new is None else "изменено"
                if kind == "cell":
                    key = (field, json.dumps([old, new], sort_keys=True, default=str))
                    _, cells = cell_groups.setdefault(key, (f"{label} — {detail}", []))
                    cells.append(item["cell"])
                else:
                    line(f"  {label} — {detail}")
            for description, cells in cell_groups.values():
                if len(cells) == 1:
                    line(f"  {cells[0]:>8}  {description}")
                else:
                    line(f"  {description} ({len(cells)} ячеек)")
                    line(fill(", ".join(cells), width=100, initial_indent="    ",
                              subsequent_indent="    "))


def compare_files(before, after, args):
    books = []
    for path in (before, after):
        try:
            books.append(Workbook(path, not args.no_formatting, args.internals))
        except (OSError, BadZipFile, ET.ParseError, KeyError, ValueError, ArithmeticError,
                StopIteration, IndexError, RuntimeError) as error:
            raise ValueError(f"Не удалось прочитать {path} как книгу .xlsx/.xlsm ({error}).") from error
    return list(compare(*books))


def book_report(before, after, differences):
    return {
        "before_file": str(before),
        "after_file": str(after),
        "counts": dict(Counter(item["kind"] for item in differences)),
        "differences": differences,
    }


def excel_files(folder):
    return {
        path.name: path for path in folder.iterdir()
        if path.suffix.lower() in {".xlsx", ".xlsm"}
        and not path.name.startswith(("~$", "._"))
        and path.is_file()
    }


def compare_folders(before, after, args):
    old_files, new_files = excel_files(before), excel_files(after)
    report = {
        "before_folder": str(before),
        "after_folder": str(after),
        "removed": sorted(old_files.keys() - new_files.keys()),
        "added": sorted(new_files.keys() - old_files.keys()),
        "files": {},
        "errors": {},
    }
    for name in sorted(old_files.keys() & new_files.keys()):
        old, new = old_files[name], new_files[name]
        try:
            differences = compare_files(old, new, args)
        except ValueError as error:
            report["errors"][name] = str(error)
        else:
            report["files"][name] = book_report(old, new, differences)
    return report


def write_folder_report(output, report):
    files = report["files"]
    changed = sum(bool(book["differences"]) for book in files.values())
    print("Сравнение папок с книгами Excel", file=output)
    print(f'Было  {report["before_folder"]}', file=output)
    print(f'Стало {report["after_folder"]}', file=output)
    print(f"\nСравнено пар — {len(files)} (с различиями — {changed})", file=output)
    for key, folder in (("removed", report["before_folder"]),
                        ("added", report["after_folder"])):
        name = Path(folder).name or folder
        print(f'Только в папке «{name}» — {len(report[key])}', file=output)
        for name in report[key]:
            print(f"  {name}", file=output)
    if report["errors"]:
        print(f'Ошибок чтения — {len(report["errors"])}', file=output)
        for error in report["errors"].values():
            print(f"  {error}", file=output)
    if not any(report[key] for key in ("files", "errors", "removed", "added")):
        print("В папках нет файлов .xlsx/.xlsm.", file=output)

    for name, book in files.items():
        print(f"\n===== {name} =====", file=output)
        write_text_report(output, book["before_file"], book["after_file"], book["differences"])


def main():
    parser = argparse.ArgumentParser(
        description="Сравнить две книги Excel или одноимённые книги (.xlsx/.xlsm) в двух папках."
    )
    parser.add_argument("before", type=Path, help="исходная книга или папка")
    parser.add_argument("after", type=Path, help="новая книга или папка")
    parser.add_argument("--no-formatting", action="store_true", help="пропустить оформление ячеек и строк")
    parser.add_argument("--internals", action="store_true", help="сравнить также внутренние части Excel")
    parser.add_argument("--json", action="store_true", help="вывести отчёт в JSON")
    parser.add_argument("-o", "--output", type=Path, help="записать отчёт в новый файл")
    args = parser.parse_args()
    before, after = args.before, args.after
    folder_mode = before.is_dir()
    if folder_mode != after.is_dir():
        parser.error("Укажите две книги или две папки.")
    try:
        if folder_mode:
            report = compare_folders(before, after, args)
            changed = report["added"] or report["removed"] or any(
                book["differences"] for book in report["files"].values()
            )
            status = 2 if report["errors"] else int(bool(changed))
            for error in report["errors"].values():
                print(error, file=sys.stderr)
        else:
            differences = compare_files(before, after, args)
            report = book_report(before, after, differences)
            status = int(bool(differences))
    except (OSError, ValueError) as error:
        print(error, file=sys.stderr)
        return 2

    try:
        destination = args.output.open("x", encoding="utf-8") if args.output else nullcontext(sys.stdout)
        with destination as output:
            if args.json:
                json.dump(report, output, ensure_ascii=False, indent=2, default=str)
                print(file=output)
            elif folder_mode:
                write_folder_report(output, report)
            else:
                write_text_report(output, before, after, differences)
    except OSError as error:
        print(f"Не удалось записать отчёт ({error}).", file=sys.stderr)
        return 2
    return status


if __name__ == "__main__":
    sys.exit(main())
