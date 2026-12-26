# -*- coding: utf-8 -*-
"""
Excel 唯一数据入口 → 给排水专题 Word。

日常只维护《环评专题_唯一数据入口.xlsx》，不需要修改本程序。
仅依赖 Python 3.10+ 和 lxml；Excel 由程序直接读取，不要求电脑安装 Excel。
"""
from __future__ import annotations

import argparse
import ast
import copy
import hashlib
import json
import re
import sys
import zipfile
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from xml.etree import ElementTree as ET

try:
    from lxml import etree as LX
except ImportError:
    print("缺少 lxml。请先运行：python -m pip install lxml", file=sys.stderr)
    raise

VERSION = "V3.2.1-WATER-TRICOLOR"
ROOT = Path(__file__).resolve().parent
DEFAULT_EXCEL = ROOT / "给排水专题_唯一数据入口.xlsx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
XML = "{http://www.w3.org/XML/1998/namespace}"
NS = {"w": W[1:-1]}
PLACEHOLDER = re.compile(r"\{([^{}]+)\}")
# 颜色约定
# 红色表示 Excel 中由环评师维护的变量，蓝色表示程序计算结果，黑色表示模板固定内容。
MANUAL_TEXT_COLOR = "FF0000"
CALCULATED_TEXT_COLOR = "2F67D8"
FIXED_TEXT_COLOR = "000000"

# 文字模板占位符的语义颜色。未列入的占位符默认按人工维护变量处理，避免把新字段静默标成计算结果。
CALCULATED_FIELDS = {
    "新鲜水量", "回用水量", "其他水量", "总用水量", "损耗量", "排水量",
    "新鲜水总量", "回用水总量", "其他水总量", "废水总量", "入站水量",
}


def field_color(field, overrides=None):
    if overrides and field in overrides:
        return overrides[field]
    return CALCULATED_TEXT_COLOR if field in CALCULATED_FIELDS else MANUAL_TEXT_COLOR


def normalize_color(value):
    """兼容旧的 True/False 标记，并统一到明确的三色值。"""
    if value is True:
        return MANUAL_TEXT_COLOR
    if value is False or value is None:
        return FIXED_TEXT_COLOR
    if value in {"manual", "variable", "red"}:
        return MANUAL_TEXT_COLOR
    if value in {"calculated", "calc", "blue"}:
        return CALCULATED_TEXT_COLOR
    if value in {"fixed", "black"}:
        return FIXED_TEXT_COLOR
    return str(value)


def text_of(el):
    return "".join(v.text or "" for v in el.iter(W + "t"))


def clean(value):
    return "" if value is None else str(value).strip()


def number(value, default=0.0):
    if value is None or value == "":
        return float(default)
    if isinstance(value, (int, float)):
        result = float(value)
    else:
        token = str(value).strip().replace(",", "")
        if token.endswith("%"):
            result = float(token[:-1]) / 100
        else:
            result = float(token)
    if not -1e-9 <= result <= 1e12:
        raise ValueError(f"数值为负或超出范围：{value}")
    return result


def enabled(value):
    if isinstance(value, (int, float)):
        return float(value) == 1
    return clean(value).lower() in {"1", "1.0", "是", "启用", "yes", "true"}


def fmt(value, digits=3):
    quantum = Decimal("1").scaleb(-digits)
    result = Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP)
    if result == 0:
        return "0"
    return format(result, "f").rstrip("0").rstrip(".")


# 直接读取 xlsx，避免日常使用依赖 openpyxl；公式列由本程序独立重算。
def read_xlsx(path: Path):
    if not path.exists():
        raise FileNotFoundError(f"找不到 Excel：{path}")
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    office_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns = {"s": main, "r": office_rel}
    with zipfile.ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {r.attrib["Id"]: r.attrib["Target"] for r in relationships}
        shared = []
        if "xl/sharedStrings.xml" in archive.namelist():
            strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in strings.findall(f"{{{main}}}si"):
                shared.append("".join(t.text or "" for t in item.iter(f"{{{main}}}t")))
        sheets = {}
        for sheet in workbook.findall(".//s:sheet", ns):
            name = sheet.attrib["name"]
            rid = sheet.attrib[f"{{{office_rel}}}id"]
            target = targets[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            tree = ET.fromstring(archive.read(target))
            cells = {}
            for cell in tree.findall(f".//{{{main}}}sheetData/{{{main}}}row/{{{main}}}c"):
                value_node = cell.find(f"{{{main}}}v")
                kind = cell.attrib.get("t", "")
                if kind == "inlineStr":
                    value = "".join(n.text or "" for n in cell.iter(f"{{{main}}}t"))
                elif value_node is None or value_node.text is None:
                    value = None
                elif kind == "s":
                    value = shared[int(value_node.text)]
                elif kind in ("str", "e"):
                    value = value_node.text
                elif kind == "b":
                    value = value_node.text == "1"
                else:
                    try:
                        value = float(value_node.text)
                    except ValueError:
                        value = value_node.text
                cells[cell.attrib["r"]] = value
            sheets[name] = cells
        return sheets


def cell(sheet, ref, default=""):
    value = sheet.get(ref)
    return default if value is None else value


def load_templates(sheet):
    templates = {}
    for row in range(4, 300):
        key = clean(cell(sheet, f"A{row}"))
        if key:
            if key in templates:
                raise ValueError(f"文字模板键重复：{key}")
            templates[key] = clean(cell(sheet, f"B{row}"))
    if not templates:
        raise ValueError("Excel 的“文字模板”工作表没有可用模板")
    return templates


def _normalize_segments(segments):
    result = []
    for text, variable in segments:
        text = str(text)
        if not text:
            continue
        if result and result[-1][1] == variable:
            result[-1] = (result[-1][0] + text, variable)
        else:
            result.append((text, variable))
    if result:
        result[0] = (result[0][0].lstrip(), result[0][1])
        result[-1] = (result[-1][0].rstrip(), result[-1][1])
    return [(text, variable) for text, variable in result if text]


def render_segments(templates, key, values, color_overrides=None):
    """拆分模板固定话术和变量，固定话术黑色，人工变量红色，计算结果蓝色。"""
    if key not in templates:
        raise ValueError(f"文字模板缺少键：{key}")
    raw = templates[key]
    result = []
    cursor = 0
    for match in PLACEHOLDER.finditer(raw):
        fixed = raw[cursor:match.start()]
        if fixed:
            result.append((fixed, False))
        field = match.group(1)
        if field not in values:
            raise ValueError(f"模板 {key} 使用了未定义变量：{field}")
        value = values[field]
        if isinstance(value, list):
            result.extend(value)
        elif isinstance(value, tuple) and len(value) == 2:
            result.append((str(value[0]), normalize_color(value[1])))
        else:
            result.append((str(value), field_color(field, color_overrides)))
        cursor = match.end()
    if cursor < len(raw):
        result.append((raw[cursor:], False))
    return _normalize_segments(result)


def render(templates, key, values):
    return "".join(text for text, _ in render_segments(templates, key, values))


def optional_note(value):
    return f" {clean(value)}" if clean(value) else ""


def set_run_color(run, color):
    """设置单个 Word run 的显式颜色。"""
    rpr = run.find(W + "rPr")
    if rpr is None:
        rpr = LX.Element(W + "rPr")
        run.insert(0, rpr)
    color_node = rpr.find(W + "color")
    if color_node is None:
        color_node = LX.SubElement(rpr, W + "color")
    color_node.set(W + "val", color)
    for attr in (W + "themeColor", W + "themeTint", W + "themeShade"):
        if attr in color_node.attrib:
            del color_node.attrib[attr]


def mark_generated_run(run):
    set_run_color(run, CALCULATED_TEXT_COLOR)


def calc_text(templates, prefix, method, base, base_unit, factor, factor_unit, digits):
    if method == "直接填量":
        return render_segments(templates, f"CALC_{prefix}_DIRECT", {})
    if method == "系数法":
        return render_segments(templates, f"CALC_{prefix}_FACTOR", {
            "基数": fmt(base, digits), "基数单位": base_unit,
            "系数": fmt(factor, digits), "系数单位": factor_unit,
        }, {"基数": CALCULATED_TEXT_COLOR if prefix == "D" else MANUAL_TEXT_COLOR,
           "基数单位": FIXED_TEXT_COLOR,
           "系数": MANUAL_TEXT_COLOR, "系数单位": FIXED_TEXT_COLOR})
    raise ValueError(f"不支持的核算方式：{method}")


def safe_expression(value, label):
    """只允许数字和四则运算，支持 90*16.5、149044+4844.16。"""
    text = clean(value).replace("×", "*").replace("／", "/").replace("，", "").replace(" ", "")
    if not text:
        return 0.0
    if text.startswith("*"):
        text = text[1:]
    try:
        tree = ast.parse(text, mode="eval")
    except SyntaxError as exc:
        raise ValueError(f"{label}不是可计算的数字或四则运算：{value}") from exc
    def visit(node):
        if isinstance(node, ast.Expression): return visit(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)): return float(node.value)
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            value2 = visit(node.operand); return value2 if isinstance(node.op, ast.UAdd) else -value2
        if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            left, right = visit(node.left), visit(node.right)
            if isinstance(node.op, ast.Add): return left + right
            if isinstance(node.op, ast.Sub): return left - right
            if isinstance(node.op, ast.Mult): return left * right
            if right == 0: raise ValueError(f"{label}除数不能为0")
            return left / right
        raise ValueError(f"{label}只支持数字和 + - * / ()：{value}")
    result = visit(tree)
    if result < -1e-9 or result > 1e12: raise ValueError(f"{label}数值超出范围：{value}")
    return max(0.0, float(result))


def parse_supply_input(raw, row):
    text = clean(raw)
    if not text: return 0.0, "", "", "direct"
    formula = text
    if text.startswith("直接:") or text.startswith("直接="):
        formula = text.split(":", 1)[1] if ":" in text else text.split("=", 1)[1]
    if any(token in text for token in ("新鲜=", "回用=", "其他=")):
        parts = {"新鲜": 0.0, "回用": 0.0, "其他": 0.0}
        for item in text.replace("；", ";").split(";"):
            if "=" in item:
                key, value = item.split("=", 1)
                if key.strip() in parts: parts[key.strip()] = safe_expression(value, f"第{row}行{key.strip()}水量")
        total = sum(parts.values())
        note = f"新鲜水{fmt(parts['新鲜'], 3)}m³/a，回用水{fmt(parts['回用'], 3)}m³/a，其他带入或生成水{fmt(parts['其他'], 3)}m³/a。"
        return total, note, text, "components"
    total = safe_expression(formula, f"第{row}行给水输入")
    note = f"给水输入公式：{text}" if any(op in text for op in ("+", "-", "*", "/", "×")) else ""
    mode = "formula" if any(op in text for op in ("+", "-", "*", "/", "×")) else "direct"
    return total, note, text, mode


def parse_drain_input(raw, total, row):
    text = clean(raw)
    if not text: return "直接填量", 0.0, 0.0, False
    normalized = text.replace("％", "%")
    if normalized.startswith("系数:") or normalized.startswith("系数="):
        token = normalized.split(":", 1)[1] if ":" in normalized else normalized.split("=", 1)[1]
        factor = safe_expression(token, f"第{row}行排水系数")
        if factor > 1: raise ValueError(f"第{row}行排水系数不能大于1")
        return "系数法", factor, total * factor, True
    if normalized.endswith("%"):
        factor = safe_expression(normalized[:-1], f"第{row}行排水系数") / 100
        return "系数法", factor, total * factor, True
    if normalized.startswith("直接:") or normalized.startswith("直接="):
        token = normalized.split(":", 1)[1] if ":" in normalized else normalized.split("=", 1)[1]
        return "直接填量", 0.0, safe_expression(token, f"第{row}行直接排水量"), True
    if any(op in normalized for op in ("+", "-", "*", "/", "×")):
        return "直接填量", 0.0, safe_expression(normalized, f"第{row}行排水输入"), True
    numeric = safe_expression(normalized, f"第{row}行排水输入")
    if 0 <= numeric <= 1: return "系数法", numeric, total * numeric, True
    return "直接填量", 0.0, numeric, True


def infer_template_key(name):
    text = clean(name)
    mapping = [(("生活",), "DOMESTIC"), (("冲洗",), "WASH"), (("喷淋",), "SPRAY"), (("循环冷却", "循环水"), "COOLING"), (("化验",), "LAB"), (("绿化",), "GREEN"), (("雨水",), "RAIN"), (("工艺",), "PROCESS")]
    for words, key in mapping:
        if any(word in text for word in words): return key
    return "GENERIC"


def load_data(path: Path):
    """读取精简给排水数据入口。常规项目只维护9列，分期列放在最后。"""
    book = read_xlsx(path)
    required = {"项目设置", "给排水", "文字模板"}
    missing = required - set(book)
    if missing: raise ValueError("Excel 缺少工作表：" + "、".join(sorted(missing)))
    settings_sheet = book["项目设置"]
    settings = {}
    for row in range(4, 80):
        key = clean(cell(settings_sheet, f"A{row}"))
        if key: settings[key] = cell(settings_sheet, f"B{row}")
    digits = int(number(settings.get("数值保留位数", 3)))
    if not 0 <= digits <= 6: raise ValueError("数值保留位数须在 0～6 之间")
    project = clean(settings.get("项目名称", "示范项目")) or "示范项目"
    templates = load_templates(book["文字模板"])
    water_sheet = book["给排水"]
    phase_mode = enabled(settings.get("是否分期", 0))
    phase_one_output = enabled(settings.get("一期是否输出", 1))
    phase_two_output = enabled(settings.get("二期是否输出", 1))
    waters = []
    for row in range(6, 206):
        name = clean(cell(water_sheet, f"B{row}"))
        if not name or not enabled(cell(water_sheet, f"I{row}", 0)): continue
        source = clean(cell(water_sheet, f"A{row}"))
        supply_raw = clean(cell(water_sheet, f"C{row}"))
        loss_target = clean(cell(water_sheet, f"D{row}")) or "蒸发、损耗或进入产品"
        drain_raw = clean(cell(water_sheet, f"E{row}"))
        drain_route = clean(cell(water_sheet, f"F{row}"))
        pollutants = clean(cell(water_sheet, f"G{row}")) or "—"
        memo = clean(cell(water_sheet, f"H{row}"))
        total, formula_note, _, supply_input_mode = parse_supply_input(supply_raw, row)
        supply_on = bool(supply_raw)
        drain_method, drain_factor, drain, drain_on = parse_drain_input(drain_raw, total, row)
        if supply_on and not source: raise ValueError(f"给排水第 {row} 行未填写来源/设施")
        if drain_on and drain > 0 and not drain_route: raise ValueError(f"给排水第 {row} 行未填写排水去向")
        row_phase = enabled(cell(water_sheet, f"J{row}", 0))
        phase_active = phase_mode or row_phase
        phase_supply_1 = number(cell(water_sheet, f"K{row}", 0)) if phase_active else 0.0
        phase_supply_2 = number(cell(water_sheet, f"L{row}", 0)) if phase_active else 0.0
        phase_drain_1 = number(cell(water_sheet, f"M{row}", 0)) if phase_active else 0.0
        phase_drain_2 = number(cell(water_sheet, f"N{row}", 0)) if phase_active else 0.0
        if phase_mode and (phase_supply_1 or phase_supply_2) and supply_on:
            total = phase_supply_1 + phase_supply_2
            drain = total * drain_factor if drain_method == "系数法" else drain
        if phase_mode and (phase_drain_1 or phase_drain_2) and drain_on: drain = phase_drain_1 + phase_drain_2
        if supply_on and drain > total + 1e-7: raise ValueError(f"给排水第 {row} 行“{name}”排水量大于合计用水量，请核对给排水输入")
        collection, destination = "分类收集", drain_route
        if "；" in drain_route: collection, destination = drain_route.split("；", 1)
        elif ";" in drain_route: collection, destination = drain_route.split(";", 1)
        supply_note = "；".join(x for x in (formula_note, memo) if x)
        waters.append({
            "row": row, "name": name, "key": infer_template_key(name), "supply_on": supply_on,
            "source": source, "supply_method": "直接填量", "supply_input_mode": supply_input_mode,
            "supply_result_color": MANUAL_TEXT_COLOR if supply_input_mode == "direct" else CALCULATED_TEXT_COLOR,
            "base": total, "base_unit": "m³/a", "factor": 1.0, "factor_unit": "",
            "fresh": total, "reuse": 0.0, "other": 0.0, "total": total, "loss_target": loss_target,
            "drain_on": drain_on and drain > 0, "drain_name": name.replace("用水", "废水") if "用水" in name else name + "废水",
            "drain_method": drain_method, "drain_factor": drain_factor, "direct_drain": drain, "drain": drain,
            "drain_result_color": MANUAL_TEXT_COLOR if drain_method == "直接填量" else CALCULATED_TEXT_COLOR,
            "pollutants": pollutants, "collection": collection, "destination": destination, "station": "污水站" in drain_route,
            "supply_note": supply_note, "drain_note": memo, "memo": memo, "loss": total - drain if supply_on else 0.0,
            "phase_supply_1": phase_supply_1, "phase_supply_2": phase_supply_2, "phase_drain_1": phase_drain_1, "phase_drain_2": phase_drain_2,
            "phase_one_output": phase_one_output, "phase_two_output": phase_two_output,
        })
    return {"project": project, "settings": settings, "digits": digits, "templates": templates, "waters": waters,
            "water_on": enabled(settings.get("生成给排水", 1))}

def paragraph_clone(source, content):
    """继承原段落格式，固定话术黑色、人工变量红色、计算结果蓝色。"""
    result = copy.deepcopy(source)
    donor = next((r for r in result.iter(W + "r") if r.find(W + "rPr") is not None), None)
    if donor is None:
        donor = next(result.iter(W + "r"), None)
    run_properties = copy.deepcopy(donor.find(W + "rPr")) if donor is not None and donor.find(W + "rPr") is not None else None
    for child in list(result):
        if child.tag != W + "pPr":
            result.remove(child)
    segments = content if isinstance(content, list) else [(str(content), FIXED_TEXT_COLOR)]
    for text, color in segments:
        run = LX.SubElement(result, W + "r")
        if run_properties is not None:
            run.append(copy.deepcopy(run_properties))
        set_run_color(run, normalize_color(color))
        node = LX.SubElement(run, W + "t")
        node.set(XML + "space", "preserve")
        node.text = str(text)
    return result


def find_paragraph(body, phrase, exact=True):
    for item in body:
        value = text_of(item).strip()
        if item.tag == W + "p" and (value == phrase if exact else phrase in value):
            return item
    raise RuntimeError(f"Word 母版缺少必要锚点：{phrase}")


def set_cell_text(row, index, value):
    cells = row.findall(W + "tc")
    if index >= len(cells):
        raise RuntimeError("Word 母版表格列数不足")
    cell_node = cells[index]
    paragraphs = cell_node.findall(W + "p")
    if not paragraphs:
        raise RuntimeError("Word 母版表格单元格缺少段落")
    donor = next((r for r in cell_node.iter(W + "r") if r.find(W + "rPr") is not None), None)
    if donor is None:
        donor = next((r for r in row.iter(W + "r") if list(r.iter(W + "t"))), None)
    properties = copy.deepcopy(donor.find(W + "rPr")) if donor is not None and donor.find(W + "rPr") is not None else None
    first = paragraphs[0]
    for child in list(first):
        if child.tag != W + "pPr":
            first.remove(child)
    color = FIXED_TEXT_COLOR
    if isinstance(value, tuple) and len(value) == 2:
        value, color = value
    run = LX.SubElement(first, W + "r")
    if properties is not None:
        run.append(properties)
    set_run_color(run, normalize_color(color))
    text = LX.SubElement(run, W + "t")
    text.set(XML + "space", "preserve")
    text.text = str(value)
    for extra in paragraphs[1:]:
        cell_node.remove(extra)


def cell_value_text(value):
    return value[0] if isinstance(value, tuple) and len(value) == 2 else value


def build_table(source, headers, rows, donor_index):
    """表头整行原样保留；数据行沿用母版自动序号，合计行不编号。"""
    table = copy.deepcopy(source)
    original_rows = table.findall(W + "tr")
    if len(original_rows) <= donor_index:
        raise RuntimeError("Word 母版表格缺少可克隆的数据行")
    # headers 参数仅用于记录各输出表的字段顺序，绝不改写母版表头。
    header = copy.deepcopy(original_rows[0])
    donor = original_rows[donor_index]
    for row in list(table.findall(W + "tr")):
        table.remove(row)
    table.append(header)
    for values in rows:
        row = copy.deepcopy(donor)
        for merge in list(row.iter(W + "vMerge")):
            merge.getparent().remove(merge)
        unnumbered = clean(cell_value_text(values[0])) == ""
        first_cell = row.find(W + "tc")
        if unnumbered and first_cell is not None:
            for paragraph in first_cell.iter(W + "p"):
                ppr = paragraph.find(W + "pPr")
                if ppr is not None:
                    numpr = ppr.find(W + "numPr")
                    if numpr is not None:
                        numid = numpr.find(W + "numId")
                        if numid is not None:
                            numid.set(W + "val", "0")
        for index, value in enumerate(values):
            # 序号由母版 numPr 自动生成，第一列不写手工数字。
            set_cell_text(row, index, "" if index == 0 else value)
        table.append(row)
    return table


def unique_paragraph_ids(document_xml):
    """保留首个原 ID，仅给重复克隆段落分配新 ID，避免批注锚定歧义。"""
    root = LX.fromstring(document_xml)
    para_id = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
    used = set()
    candidate = 1
    for element in root.iter():
        value = element.get(para_id)
        if value is None:
            continue
        if value not in used:
            used.add(value)
            continue
        while f"{candidate:08X}" in used:
            candidate += 1
        value = f"{candidate:08X}"
        element.set(para_id, value)
        used.add(value)
        candidate += 1
    return LX.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def open_template(path: Path):
    if not path.exists():
        raise FileNotFoundError(f"缺少 Word 母版：{path}")
    archive = zipfile.ZipFile(path)
    root = LX.fromstring(archive.read("word/document.xml"))
    body = root.find(W + "body")
    return archive, root, body


def relationship_source(path):
    if path == "_rels/.rels":
        return ""
    left, right = path.rsplit("/_rels/", 1)
    return left + "/" + right[:-5] if right.endswith(".rels") else ""


def target_path(source, target):
    import posixpath
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(
        posixpath.join(posixpath.dirname(source), target)
    )


def used_relationships(xml):
    try:
        root = LX.fromstring(xml)
    except LX.XMLSyntaxError:
        return set()
    used = set()
    for element in root.iter():
        for attribute, value in element.attrib.items():
            if value.startswith("rId") and attribute.rsplit("}", 1)[-1] in {"id", "embed", "link", "relid"}:
                used.add(value)
    return used



def _bookmark_signature(xml_bytes):
    root = LX.fromstring(xml_bytes)
    return ([(x.get(W + "id"), x.get(W + "name")) for x in root.xpath(".//w:bookmarkStart", namespaces=NS)],
            [x.get(W + "id") for x in root.xpath(".//w:bookmarkEnd", namespaces=NS)])

def restore_template_bookmarks(root, source_archive):
    """把母版原有书签按语义锚点恢复到正式生成正文，数量和名称不增加。"""
    source_root = LX.fromstring(source_archive.read("word/document.xml"))
    starts = source_root.xpath('.//w:bookmarkStart', namespaces=NS)
    ends = source_root.xpath('.//w:bookmarkEnd', namespaces=NS)
    end_by_id = {x.get(W + 'id'): x for x in ends}
    def ptext(p):
        return ''.join(p.xpath('.//w:t/text()', namespaces=NS)).strip()
    paragraphs = root.xpath('.//w:body/w:p', namespaces=NS)
    source_anchor_text = {}
    for st in starts:
        parent = st.getparent()
        while parent is not None and parent.tag != W + 'p':
            parent = parent.getparent()
        source_anchor_text[st.get(W + 'id')] = ptext(parent) if parent is not None else ''
    # 类别是可变的。某个书签原来落在示例项目的“循环冷却水”行时，
    # 新项目可能没有该类别，此时把它移动到同一专题的稳定段落，保留书签
    # 名称和 id，生成过程不能因为示例行被关闭而失败。
    predicates = {
        '_Toc236258011': ([lambda t: t == '公用工程'], [lambda t: t == '给水', lambda t: t == '排水']),
        '_Ref233651968': ([lambda t: '表2.6-1' in t], [lambda t: '表2.6-2' in t, lambda t: t == '给水', lambda t: t == '排水']),
        '循环水补充新鲜水': ([lambda t: t == '循环冷却水补充水'], [lambda t: t.startswith('综上，本项目新鲜水用量'), lambda t: t == '给水', lambda t: t == '排水']),
        '新鲜水用量': ([lambda t: t.startswith('综上，本项目新鲜水用量')], [lambda t: t == '给水', lambda t: t == '公用工程']),
        '项目废水': ([lambda t: t.startswith('项目厂区排水系统')], [lambda t: t == '排水', lambda t: t == '给水', lambda t: t == '公用工程']),
    }
    inserted_names = set()
    inserted_ids = set()
    for st in starts:
        name = st.get(W + 'name')
        sid = st.get(W + 'id')
        if name in predicates:
            primary, fallback = predicates[name]
        else:
            # 用户原始母版可能有目录、交叉引用或批注书签。先按原段落文本
            # 匹配，找不到再挂到专题标题，绝不静默丢失原有书签。
            anchor = source_anchor_text.get(sid, '')
            primary = ([lambda t, anchor=anchor: bool(anchor) and t == anchor]
                       if anchor else [])
            fallback = [lambda t: t == '公用工程', lambda t: t == '给水', lambda t: t == '排水']
        target = next((p for p in paragraphs if any(test(ptext(p)) for test in primary)), None)
        if target is None:
            target = next((p for p in paragraphs if any(test(ptext(p)) for test in fallback)), None)
        if target is None:
            raise RuntimeError(f'生成正文找不到书签锚点及稳定回退段落：{name}')
        start_copy = copy.deepcopy(st)
        run_index = next((i for i, child in enumerate(target) if child.tag == W + 'r'), len(target))
        target.insert(run_index, start_copy)
        inserted_ids.add(sid)
        inserted_names.add(name)
        if sid in end_by_id:
            target.append(copy.deepcopy(end_by_id[sid]))
            inserted_ids.add(sid)
        # V2 母版的 TOC 书签前还有一个无 start 的结束节点 179，保留其原有语义位置。
        if name == '_Toc236258011' and '179' in end_by_id and '179' not in inserted_ids:
            target.insert(run_index + 1, copy.deepcopy(end_by_id['179']))
            inserted_ids.add('179')
    # 保留所有没有对应 start 的结束节点。这样含有历史交叉引用的母版也不会
    # 因正文重建而减少 bookmarkEnd。
    if paragraphs:
        fallback_target = next((p for p in paragraphs if ptext(p) == '公用工程'), paragraphs[0])
        for end in ends:
            eid = end.get(W + 'id')
            if eid not in inserted_ids:
                fallback_target.append(copy.deepcopy(end))
                inserted_ids.add(eid)


def save_package(source, destination, document_xml):
    """只替换正文 XML，母版其它 ZIP 部件和关系文件逐字节保留。"""
    overrides = {"word/document.xml": unique_paragraph_ids(document_xml)}
    temporary = destination.with_suffix(destination.suffix + ".tmp")
    if temporary.exists():
        temporary.unlink()
    with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as output:
        for info in source.infolist():
            output.writestr(copy.copy(info), overrides.get(info.filename, source.read(info.filename)))
    with zipfile.ZipFile(temporary) as check:
        bad = check.testzip()
        if bad:
            raise RuntimeError(f"生成的 Word 压缩包异常：{bad}")
    temporary.replace(destination)


def validate_output_integrity(template_path: Path, output_path: Path):
    """端到端验收：ZIP 可读、非正文部件逐字节一致、原书签集合不增不减。"""
    with zipfile.ZipFile(template_path) as src, zipfile.ZipFile(output_path) as out:
        if out.testzip() is not None:
            raise RuntimeError("输出 Word ZIP 校验失败")
        if set(src.namelist()) != set(out.namelist()):
            raise RuntimeError("输出 Word 部件集合与模板不一致")
        changed = [name for name in src.namelist() if name != "word/document.xml"
                   and hashlib.sha256(src.read(name)).digest() != hashlib.sha256(out.read(name)).digest()]
        if changed:
            raise RuntimeError("输出 Word 非正文部件被改写：" + ", ".join(changed[:5]))
        source_sig = _bookmark_signature(src.read("word/document.xml"))
        output_sig = _bookmark_signature(out.read("word/document.xml"))
        if set(source_sig[0]) != set(output_sig[0]) or set(source_sig[1]) != set(output_sig[1]):
            raise RuntimeError("输出 Word 书签集合与模板不一致")
        return {
            "zip_ok": True,
            "template_parts": len(src.namelist()),
            "output_parts": len(out.namelist()),
            "non_document_parts_byte_identical": True,
            "bookmark_start_count": len(output_sig[0]),
            "bookmark_end_count": len(output_sig[1]),
            "bookmark_set_preserved": True,
        }


def _document_text_and_colors(path: Path):
    with zipfile.ZipFile(path) as archive:
        root = LX.fromstring(archive.read("word/document.xml"))
    runs = []
    for run in root.xpath(".//w:body//w:r[w:t]", namespaces=NS):
        text = "".join(run.xpath(".//w:t/text()", namespaces=NS))
        colors = run.xpath("./w:rPr/w:color/@w:val", namespaces=NS)
        if text:
            runs.append((text, colors[0] if colors else ""))
    return "".join(text for text, _ in runs), runs


def run_acceptance_test():
    """用两个模拟项目和一个分期项目完成可重复的端到端验收。"""
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("--acceptance-test 需要 openpyxl，仅正常生成不需要该依赖") from exc
    import tempfile
    with tempfile.TemporaryDirectory(prefix="eia_water_acceptance_") as tmp:
        temp = Path(tmp)
        source = DEFAULT_EXCEL
        template = ROOT / "给排水Word模板.docx"
        results = {}

        def make_case(filename, project, phase=False):
            target = temp / filename
            book = load_workbook(source)
            setting = book["项目设置"]
            setting["B4"] = project
            water = book["给排水"]
            if project.endswith("B"):
                for row in range(6, 206):
                    water.cell(row, 9).value = 1 if row in (6, 7, 8) else 0
                water["B7"] = "职工生活用水B"
                water["C7"] = "120*16.5"
            if phase:
                setting["B13"] = 1
                water["J7"] = 1
                water["K7"] = 700
                water["L7"] = 785
                water["M7"] = 560
                water["N7"] = 628
            book.save(target)
            return target

        def generate_case(excel, name):
            output = temp / f"{name}.docx"
            data = load_data(excel)
            totals, _ = generate_document(data, excel, output, template)
            integrity = validate_output_integrity(template, output)
            text, runs = _document_text_and_colors(output)
            if any(token in text for token in ("来源于", "按输入参数计算", "固体废物")):
                raise RuntimeError(f"{name} 出现错误演示文本")
            if not any(color == MANUAL_TEXT_COLOR for _, color in runs):
                raise RuntimeError(f"{name} 没有检测到红色变量")
            if not any(color == CALCULATED_TEXT_COLOR for _, color in runs):
                raise RuntimeError(f"{name} 没有检测到蓝色计算结果")
            if not any(text == "本项目" and color == FIXED_TEXT_COLOR for text, color in runs):
                raise RuntimeError(f"{name} 固定话术没有保持黑色")
            header_runs = [(text, color) for text, color in runs if text == "序号"]
            if any(color in {MANUAL_TEXT_COLOR, CALCULATED_TEXT_COLOR} for _, color in header_runs):
                raise RuntimeError(f"{name} 原模板表头被误标为变量颜色")
            if not any("职工生活用水" in text and color == MANUAL_TEXT_COLOR for text, color in runs):
                raise RuntimeError(f"{name} 类别名称没有保持红色人工变量")
            if name == "项目A":
                if not any(text == "1485" and color == CALCULATED_TEXT_COLOR for text, color in runs):
                    raise RuntimeError("项目A 公式给水量 1485 没有保持蓝色自动计算结果")
                if not any(text == "2400" and color == MANUAL_TEXT_COLOR for text, color in runs):
                    raise RuntimeError("项目A 直接填写给水量 2400 没有保持红色人工变量")
                if not any(text == "276" and color == MANUAL_TEXT_COLOR for text, color in runs):
                    raise RuntimeError("项目A 直接填写排水量 276 没有保持红色人工变量")
            return {
                "output": str(output), "totals": totals,
                "red_manual_runs": sum(color == MANUAL_TEXT_COLOR for _, color in runs),
                "blue_calculated_runs": sum(color == CALCULATED_TEXT_COLOR for _, color in runs),
                "black_fixed_runs": sum(color == FIXED_TEXT_COLOR for _, color in runs),
                "integrity": integrity,
            }

        results["项目A"] = generate_case(source, "项目A")
        project_b = make_case("项目B.xlsx", "项目B", phase=False)
        results["项目B"] = generate_case(project_b, "项目B")
        project_c = make_case("项目C分期.xlsx", "项目C分期", phase=True)
        c = generate_case(project_c, "项目C分期")
        text, _ = _document_text_and_colors(Path(c["output"]))
        if "700" not in text or "785" not in text or "560" not in text or "628" not in text:
            raise RuntimeError("项目C分期的一期/二期数据没有写入 Word")
        results["项目C分期"] = c
        return {"passed": True, "cases": results}

def water_values(data, row):
    digits = data["digits"]
    templates = data["templates"]
    supply_calc = calc_text(
        templates, "G", row["supply_method"], row["base"], row["base_unit"],
        row["factor"], row["factor_unit"], digits,
    )
    drain_calc = calc_text(
        templates, "D", row["drain_method"], row["total"], "m³/a",
        row["drain_factor"], "", digits,
    ) if row["drain_method"] == "系数法" else render_segments(templates, "CALC_D_DIRECT", {})
    no_drain = ""
    if row["supply_on"] and not row["drain_on"]:
        no_drain = render_segments(templates, "G_NO_DRAIN", {
            "损耗去向": row["loss_target"], "损耗量": fmt(row["loss"], digits),
        })
    return {
        "项目名称": data["project"], "名称": row["name"], "废水名称": row["drain_name"],
        "供水来源": row["source"], "新鲜水量": (fmt(row["fresh"], digits), row["supply_result_color"]),
        "回用水量": (fmt(row["reuse"], digits), row["supply_result_color"]),
        "其他水量": (fmt(row["other"], digits), row["supply_result_color"]),
        "总用水量": (fmt(row["total"], digits), row["supply_result_color"]),
        "损耗量": (fmt(row["loss"], digits), CALCULATED_TEXT_COLOR),
        "排水量": (fmt(row["drain"], digits), row["drain_result_color"]),
        "排水系数": (fmt(row["drain_factor"], digits), MANUAL_TEXT_COLOR),
        "主要污染因子": row["pollutants"], "收集方式": row["collection"],
        "排水去向": row["destination"], "给水核算说明": supply_calc,
        "排水核算说明": drain_calc, "无排水说明": no_drain,
        "给水补充说明": optional_note(row["supply_note"]),
        "排水补充说明": optional_note(row["drain_note"]),
    }


def generate_document(data, excel_path, output_path, water_master):
    if not data["water_on"]:
        raise ValueError("项目设置中“生成给排水”必须为 1")
    if not data["waters"]:
        raise ValueError("已启用给排水专题，但给排水表没有启用行")
    archive, root, body = open_template(water_master)
    try:
        digits = data["digits"]
        templates = data["templates"]
        settings = data["settings"]
        items = []
        totals = {}
        if data["water_on"]:
            title = find_paragraph(body, "公用工程")
            supply_title = find_paragraph(body, "给水")
            drain_title = find_paragraph(body, "排水")
            category_donor = find_paragraph(body, "职工生活用水")
            supply_donor = find_paragraph(body, "本项目定员", False)
            intro_donor = find_paragraph(body, "本项目的给水系统主要为", False)
            drain_donor = find_paragraph(body, "据用水分析", False)
            supply_summary_donor = find_paragraph(body, "综上，拟建项目新鲜水用量", False)
            caption_donor = find_paragraph(body, "表2.6", False)
            table_donor = next(x for x in body if x.tag == W + "tbl")
            supply_rows = [r for r in data["waters"] if r["supply_on"]]
            drain_rows = [r for r in data["waters"] if r["drain_on"]]
            fresh_total = sum(r["fresh"] for r in supply_rows)
            reuse_total = sum(r["reuse"] for r in supply_rows)
            other_total = sum(r["other"] for r in supply_rows)
            water_total = sum(r["total"] for r in supply_rows)
            drain_total = sum(r["drain"] for r in drain_rows)
            station_total = sum(r["drain"] for r in drain_rows if r["station"])
            totals = {
                "新鲜水总量_m3_a": fresh_total, "回用水总量_m3_a": reuse_total,
                "其他水量_m3_a": other_total, "合计用水量_m3_a": water_total,
                "废水产生量_m3_a": drain_total, "进入污水站水量_m3_a": station_total,
            }
            common = {
                "项目名称": data["project"],
                "用水类别": "、".join(r["name"] for r in supply_rows),
                "用水类别数": len(supply_rows),
                "新鲜水总量": fmt(fresh_total, digits),
                "回用水总量": fmt(reuse_total, digits),
                "其他水总量": fmt(other_total, digits),
                "总用水量": fmt(water_total, digits),
                "废水总量": fmt(drain_total, digits),
                "入站水量": fmt(station_total, digits),
            }
            items.append(paragraph_clone(title, clean(settings.get("专题总标题", "公用工程"))))
            if supply_rows:
                items.append(paragraph_clone(supply_title, clean(settings.get("给水标题", "给水"))))
                items.append(paragraph_clone(intro_donor, render_segments(templates, "G_INTRO", common)))
                for row in supply_rows:
                    values = water_values(data, row)
                    items.append(paragraph_clone(category_donor, render_segments(templates, "G_CATEGORY_HEADING", values)))
                    items.append(paragraph_clone(supply_donor, render_segments(templates, "G_" + row["key"], values)))
                items.append(paragraph_clone(supply_summary_donor, render_segments(templates, "G_SUMMARY", common)))
                items.append(paragraph_clone(caption_donor, clean(settings.get("给水表题", "表2.6-1 项目给水量汇总表"))))
                table_rows = []
                for index, row in enumerate(supply_rows, 1):
                    phase1 = fmt(row["phase_supply_1"], digits) if row["phase_one_output"] and row["phase_supply_1"] else "—"
                    phase2 = fmt(row["phase_supply_2"], digits) if row["phase_two_output"] and row["phase_supply_2"] else "—"
                    table_rows.append([
                        (index, FIXED_TEXT_COLOR), (row["name"], MANUAL_TEXT_COLOR),
                        (row["source"], MANUAL_TEXT_COLOR), ("m³/a", FIXED_TEXT_COLOR),
                        (phase1, MANUAL_TEXT_COLOR if phase1 != "—" else FIXED_TEXT_COLOR),
                        (phase2, MANUAL_TEXT_COLOR if phase2 != "—" else FIXED_TEXT_COLOR),
                        (fmt(row["total"], digits), row["supply_result_color"]),
                    ])
                table_rows.append([("", FIXED_TEXT_COLOR), ("合计", FIXED_TEXT_COLOR), ("—", FIXED_TEXT_COLOR),
                                   ("m³/a", FIXED_TEXT_COLOR), ("—", FIXED_TEXT_COLOR),
                                   ("—", FIXED_TEXT_COLOR), (fmt(water_total, digits), CALCULATED_TEXT_COLOR)])
                items.append(build_table(
                    table_donor,
                    ["序号", "项目名称", "规格", "单位", "一期消耗量", "二期消耗量", "本项目消耗量"],
                    table_rows, 1,
                ))
            items.append(paragraph_clone(drain_title, clean(settings.get("排水标题", "排水"))))
            items.append(paragraph_clone(drain_donor, render_segments(templates, "D_INTRO", common)))
            if drain_rows:
                for row in drain_rows:
                    values = water_values(data, row)
                    items.append(paragraph_clone(category_donor, render_segments(templates, "D_CATEGORY_HEADING", values)))
                    items.append(paragraph_clone(drain_donor, render_segments(templates, "D_" + row["key"], values)))
                items.append(paragraph_clone(caption_donor, clean(settings.get("排水表题", "表2.6-2 项目废水产生情况汇总表"))))
                drain_table_rows = []
                for index, row in enumerate(drain_rows, 1):
                    phase1 = fmt(row["phase_drain_1"], digits) if row["phase_one_output"] and row["phase_drain_1"] else "—"
                    phase2 = fmt(row["phase_drain_2"], digits) if row["phase_two_output"] and row["phase_drain_2"] else "—"
                    drain_table_rows.append([
                        (index, FIXED_TEXT_COLOR), (row["drain_name"], MANUAL_TEXT_COLOR),
                        (f"{row['collection']}；{row['destination']}", MANUAL_TEXT_COLOR),
                        ("m³/a", FIXED_TEXT_COLOR),
                        (phase1, MANUAL_TEXT_COLOR if phase1 != "—" else FIXED_TEXT_COLOR),
                        (phase2, MANUAL_TEXT_COLOR if phase2 != "—" else FIXED_TEXT_COLOR),
                        (fmt(row["drain"], digits), row["drain_result_color"]),
                    ])
                drain_table_rows.append([("", FIXED_TEXT_COLOR), ("合计", FIXED_TEXT_COLOR), ("—", FIXED_TEXT_COLOR),
                                         ("m³/a", FIXED_TEXT_COLOR), ("—", FIXED_TEXT_COLOR),
                                         ("—", FIXED_TEXT_COLOR), (fmt(drain_total, digits), CALCULATED_TEXT_COLOR)])
                items.append(build_table(
                    table_donor,
                    ["序号", "项目名称", "规格", "单位", "一期消耗量", "二期消耗量", "本项目消耗量"],
                    drain_table_rows, 1,
                ))
            else:
                items.append(paragraph_clone(drain_donor, render_segments(templates, "D_EMPTY", common)))
            items.append(paragraph_clone(supply_summary_donor, render_segments(templates, "D_SUMMARY", common)))
        final_section = next((copy.deepcopy(x) for x in body if x.tag == W + "sectPr"), None)
        for element in list(body):
            body.remove(element)
        for element in items:
            body.append(element)
        if final_section is not None:
            body.append(final_section)
        restore_template_bookmarks(root, archive)
        document_xml = LX.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if PLACEHOLDER.search("".join(text_of(x) for x in items)):
            raise RuntimeError("生成文字中仍有未替换的花括号变量")
        output_path.parent.mkdir(parents=True, exist_ok=True)
        save_package(archive, output_path, document_xml)
        preserved = {}
        for name in ("word/styles.xml", "word/comments.xml", "word/commentsExtended.xml",
                     "word/commentsIds.xml", "word/commentsExtensible.xml"):
            if name in archive.namelist():
                with zipfile.ZipFile(output_path) as result:
                    preserved[name] = hashlib.sha256(result.read(name)).hexdigest() == hashlib.sha256(archive.read(name)).hexdigest()
        return totals, preserved
    finally:
        archive.close()


def main():
    parser = argparse.ArgumentParser(description="只维护一个 Excel，按正式 Word 母版生成给排水专题 Word")
    parser.add_argument("--excel", default=str(DEFAULT_EXCEL), help="唯一数据入口 Excel")
    parser.add_argument("--outdir", default=None, help="输出目录，默认为 Excel 同目录下的生成成果")
    parser.add_argument("--output", default=None, help="指定完整输出文件名（测试或批处理可用）")
    parser.add_argument(
        "--template", default=str(ROOT / "给排水Word模板.docx"),
        help="给排水 Word 母版。可复制后手动改标题、段落或样式，再通过此参数使用修改后的母版",
    )
    parser.add_argument("--acceptance-test", action="store_true", help="运行项目A、项目B和分期项目的端到端验收")
    args = parser.parse_args()
    if args.acceptance_test:
        try:
            print(json.dumps(run_acceptance_test(), ensure_ascii=False, indent=2))
        except Exception as exc:
            print(f"验收失败：{exc}", file=sys.stderr)
            sys.exit(3)
        return
    excel = Path(args.excel).resolve()
    try:
        data = load_data(excel)
        configured = clean(data["settings"].get("输出文件名", "给排水专题.docx"))
        if not configured.lower().endswith(".docx"):
            configured += ".docx"
        if Path(configured).name != configured:
            raise ValueError("输出文件名只能填写文件名，不能包含路径")
        if args.output:
            output = Path(args.output).resolve()
        else:
            outdir = Path(args.outdir).resolve() if args.outdir else excel.parent / "生成成果"
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output = outdir / f"{Path(configured).stem}_{stamp}.docx"
        if output.exists():
            raise FileExistsError(f"禁止覆盖已有成果：{output}")
        template = Path(args.template).resolve()
        if not template.exists():
            raise FileNotFoundError(f"找不到给排水 Word 母版：{template}")
        totals, preserved = generate_document(data, excel, output, template)
        integrity = validate_output_integrity(template, output)
        report = {
            "version": VERSION, "created": datetime.now().isoformat(timespec="seconds"),
            "project": data["project"], "excel": str(excel), "output": str(output),
            "water_rows": len(data["waters"]) if data["water_on"] else 0,
            "totals": totals, "preserved_parts_byte_identical": preserved,
            "integrity": integrity,
            "checks": {
                "water_rows_balance": all(abs(r["total"] - r["drain"] - r["loss"]) < 1e-6
                                           for r in data["waters"] if r["supply_on"]),
                "no_unresolved_placeholders": True,
            },
            "note": "本成果按给排水 Word 母版生成，正式报批前复核项目参数、排水去向、污染因子和水量口径。",
        }
        log = output.with_name(output.stem + "_运行校验.json")
        log.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print("生成成功：")
        print(output)
        print("运行校验：")
        print(log)
    except Exception as exc:
        print(f"生成失败：{exc}", file=sys.stderr)
        print("Excel、Word 母版和已有成果均未被修改。", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
