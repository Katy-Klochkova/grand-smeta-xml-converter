# -*- coding: utf-8 -*-
"""xlsx2xml.py — генератор XML локальной сметы по схеме «ГРАНД-Смета» из Excel.

Схема: OpenXML_LS_2026.2.3.xsd (xsd.grandsmeta.ru).

Использование:
    py src/xlsx2xml.py examples/шаблон-сметы.xlsx -o output/смета.xml
    py src/xlsx2xml.py --make-template examples/шаблон-сметы.xlsx

Excel (два листа):
    "Реквизиты" — параметры документа, один столбец на поле:
        Название | Значение
    "Позиции" — строки сметы, заголовок в первой строке:
        Глава | Обоснование | Наименование | Ед. изм. | Объём
"""

import argparse
import os
import re
import sys
from decimal import Decimal, InvalidOperation

from lxml import etree
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
XSD_PATH = os.path.join(HERE, "..", "schemas", "OpenXML_LS_2026.2.3.xsd")

XSD_NS = "http://www.w3.org/2001/XMLSchema"


def make_template(path):
    """Создать Excel-шаблон сметы."""
    wb = openpyxl.Workbook()
    req = wb.active
    req.title = "Реквизиты"
    req.append(["Название", "Значение"])
    for k, v in [
        ("Наименование сметы", "Смета на монтаж оборудования"),
        ("Объект", "Пример объекта"),
        ("Стадия", ""),
        ("Конструктив", ""),
        ("Локальный номер", "01-01"),
        ("Комментарий", ""),
    ]:
        req.append([k, v])

    pos = wb.create_sheet("Позиции")
    pos.append(["Глава", "Обоснование", "Наименование", "Ед. изм.", "Объём"])
    pos.append(["Подготовительные работы", "ФЕР2022-01-01-01-001", "Разработка грунта экскаватором", "м3", "120,5"])
    pos.append(["Подготовительные работы", "ФЕР2022-01-02-01-002", "Доработка грунта вручную", "м3", "12"])
    pos.append(["Монтаж оборудования", "ФЕРм2022-01-01-01-001", "Монтаж фундаментных блоков", "шт", "18"])
    for col, w in zip("ABCDE", (26, 26, 46, 10, 12)):
        pos.column_dimensions[col].width = w
    wb.save(path)
    return path


def read_sheet_req(ws):
    """Лист 'Реквизиты' -> dict. Заголовок вида Название|Значение."""
    props = {}
    for row in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        if row[0] is not None:
            props[str(row[0]).strip()] = str(row[1]).strip() if row[1] is not None else ""
    return props


def read_sheet_positions(ws):
    """Лист 'Позиции' -> список dict-строк."""
    header = [c.strip() if c else "" for c in next(ws.iter_rows(max_row=1, values_only=True))]
    # допустимые столбцы; допускаем «Объем» без точки и пробел «Ед. изм.», «Единица»
    norm = lambda s: s.lower().replace(" ", "").replace(".", "").replace("ё", "е")
    idx = {norm(h): i for i, h in enumerate(header)}
    need = ["глава", "обоснование", "наименование", "едизм", "объем"]
    for n in need:
        if n not in idx:
            sys.exit("Лист 'Позиции': нет столбца '%s'. Заголовки: %s" % (n, header))
    rows = []
    for r, vals in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        g = vals[idx["глава"]] if idx["глава"] < len(vals) else None
        c = vals[idx["обоснование"]] if idx["обоснование"] < len(vals) else None
        cap = vals[idx["наименование"]] if idx["наименование"] < len(vals) else None
        u = vals[idx["едизм"]] if idx["едизм"] < len(vals) else None
        qv = vals[idx["объем"]] if idx["объем"] < len(vals) else None
        if cap is None:
            sys.exit("Лист 'Позиции', строка %d: нет наименования" % r)
        rows.append({"r": r, "chapter": str(g).strip() if g else "", "code": str(c).strip() if c else "",
                     "caption": str(cap).strip(), "units": str(u).strip() if u else "", "qty": qv})
    return rows


def parse_qty(raw):
    """'120,5' -> '120.5'; пусто -> None."""
    if raw is None:
        return None
    s = str(raw).strip().replace("\xa0", "").replace(" ", "")
    if not s:
        return None
    try:
        d = Decimal(s.replace(",", "."))
        return format(d.normalize(), "f")
    except InvalidOperation:
        sys.exit("Объём '%s' не число" % s)


def build_xml(props, positions):
    doc = etree.Element("Document", Generator="xlsx2xml", ProgramVersion="2026.3",
                        DocumentType="{2B0470FD-477C-4359-9F34-EEBE36B7D340}")
    props_el = etree.SubElement(doc, "Properties")
    ADOC = [("LocNum", "Локальный номер"), ("RegNum", "Регистрационный номер"),
            ("Description", "Наименование сметы"), ("Constr", "Конструктив"),
            ("Stage", "Стадия"), ("Object", "Объект"), ("Comment", "Комментарий")]
    for attr, key in ADOC:
        if props.get(key):
            props_el.set(attr, props[key])

    vr = etree.SubElement(doc, "VidRab_Catalog")
    vidrabs = etree.SubElement(vr, "Vids_Rab", Type="Виды работ 2001г")
    etree.SubElement(vidrabs, "VidRab_Group", ID="1", Caption="Работы")

    chapters_el = etree.SubElement(doc, "Chapters")
    chapters = {}
    ch_sysid = 0
    sysid = 0
    for p in positions:
        ch = p["chapter"]
        if ch not in chapters:
            ch_sysid += 1
            el = etree.SubElement(chapters_el, "Chapter", SysID=str(ch_sysid))
            if ch:
                etree.SubElement(el, "Header", Caption=ch)
            chapters[ch] = el
        sysid += 1
        attrs = {"SysID": str(sysid), "Number": str(sysid), "PriceLevel": "2001"}
        if p["code"]:
            attrs["Code"] = p["code"]
        attrs["Caption"] = p["caption"]
        if p["units"]:
            attrs["Units"] = p["units"]
        qty = parse_qty(p["qty"])
        if qty is not None:
            attrs["Quantity"] = qty
        pe = etree.SubElement(chapters[ch], "Position", **attrs)
        if qty is not None:
            etree.SubElement(pe, "Quantity", Fx=qty, Result=qty)
    return doc


def validate(doc, xsd_path):
    schema_doc = etree.parse(xsd_path)
    schema = etree.XMLSchema(schema_doc)
    ok = schema.validate(etree.ElementTree(doc))
    return ok, schema.error_log


def main(argv=None):
    ap = argparse.ArgumentParser(description="Excel -> XML локальной сметы ГРАНД-Смета")
    ap.add_argument("input", nargs="?", help="xlsx-файл сметы")
    ap.add_argument("-o", "--output", help="куда писать xml (по умолч. рядом, .xml)")
    ap.add_argument("--make-template", metavar="PATH", help="создать шаблон Excel")
    args = ap.parse_args(argv)

    if args.make_template:
        make_template(args.make_template)
        return 0

    if not args.input:
        ap.error("нужен input.xlsx или --make-template")

    wb = openpyxl.load_workbook(args.input, data_only=True)
    if "Реквизиты" not in wb.sheetnames or "Позиции" not in wb.sheetnames:
        sys.exit("Нужны листы 'Реквизиты' и 'Позиции'. Есть: %s" % wb.sheetnames)
    props = read_sheet_req(wb["Реквизиты"])
    positions = read_sheet_positions(wb["Позиции"])

    doc = build_xml(props, positions)
    ok, errlog = validate(doc, os.path.abspath(XSD_PATH))
    out = args.output or os.path.splitext(args.input)[0] + ".xml"
    if ok:
        etree.indent(doc, space="  ")
        tree = etree.ElementTree(doc)
        tree.write(out, encoding="UTF-8", xml_declaration=True, pretty_print=True)
        print("OK: позиций %d, разделов %d -> %s" %
              (len(doc.findall(".//Position")), len(doc.findall(".//Chapter")), out))
        return 0
    print("Не прошло валидацию по XSD (%d ошибок):" % len(errlog), file=sys.stderr)
    for e in errlog[:20]:
        print("  %s" % e, file=sys.stderr)
    return 1


if __name__ == "__main__":
    sys.exit(main())
