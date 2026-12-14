import copy
import glob
import os
import re
import sys
import subprocess
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Emu, Pt
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# Основные настраиваемые параметры
FIRST_LINE_DXA = str(int(round(1.25 * 566.929)))  # 709 dxa = 1,25 см
FIGURE_SPACE_PT = 6
TEXT_LINE_SPACING = 1.5
TABLE_DASH = "–"

# Ширины столбцов в % (сумма = 100) для таблиц, которые Pandoc сжимает слишком узко
CUSTOM_TABLE_WIDTHS = {
    "1.1": [20, 18, 32, 30],
    "В.1": [15, 15, 40, 30],
    "Г.1": [22, 20, 36, 22]
}

# Номера таблиц и индексы строк (1 = первая строка данных после шапки),
# перед которыми нужно разорвать таблицу при сборке Quarto и вставить «Продолжение таблицы X.Y».
# Пример: {"1.1": [4], "Г.1": [11]}
TABLE_SPLIT_ROWS = {
    "Б.3": [2], "Б.6": [3], "Б.7": [2], "Б.9": [2],
    "Б.10": [2], "Б.11": [10], "Б.13": [3],
    "В.1": [4], "Г.1": [9, 15],
}

MATH_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
FORMULA_NUMBER_RE = re.compile(r"\s{2,}(\((?:[A-Za-zА-Яа-яЁё]\.)?\d+(?:\.\d+)*\))\s*$")

CAPTION_STYLE_KEYS = {
    "imagecaption", "image caption",
    "caption", "название",
    "captionedfigure", "captioned figure",
    "figuretitle", "figure title",
}
TABLE_CAPTION_STYLES = {"tablecaption", "table caption"}
CODE_P_STYLES = {"sourcecode", "source code", "code", "verbatim"}
CODE_R_STYLES = {"verbatimchar", "verbatim char", "code", "source code"}

CAPTION_TEXT_RE = re.compile(
    r"^\s*(Рисунок|Рис\.?|Figure|Fig\.?)\s*\d+",
    re.IGNORECASE,
)
FIG_CAP_NORM_RE = re.compile(
    r"^(\s*(?:Рисунок|Рис\.?))[\s\u00a0]+([A-Za-zА-Яа-я]\.\d+|\d+(?:\.\d+)?)\s*[—–\-:]\s*(.+)$",
    re.IGNORECASE,
)
TABLE_CAPTION_PREFIX_RE = re.compile(
    r"^\s*Таблица[\s\u00a0]+([A-Za-zА-Яа-я]\.\d+|\d+(?:\.\d+)?)\s*[—–\-:.]?\s*(.+)$",
    re.IGNORECASE,
)
TABLE_CONTINUATION_RE = re.compile(
    r"^\s*Продолжение\s+таблицы(?:[\s\u00a0]+([A-Za-zА-Яа-я]\.\d+|\d+(?:\.\d+)?))?\b",
    re.IGNORECASE,
)
HEADING_STYLE_RE = re.compile(r"(?:FrontMatter )?(?:Heading|Заголовок)\s*[1-9]", re.IGNORECASE)
CHAPTER_NUM_RE = re.compile(r"^\s*(?:ГЛАВА\s+)?(\d+)\.?\s+", re.IGNORECASE)
APP_H1_RE = re.compile(r"^\s*(?:Appendix|Приложение)\s+[AА]\s*[—–\-.:]?\s*(.+)$", re.IGNORECASE)
APP_H2_RE = re.compile(r"^\s*[AА]\.(\d+)\.?\s+(.+)$")
APP_REF_RE = re.compile(r"(?:подраздел|раздел|section|приложение|appendix)([\s\u00a0]+)[AА]\.(\d+)", re.IGNORECASE)
CONCLUSION_HEADING_RE = re.compile(
    r"^\s*Вывод(?:ы)?\s+по\s+(?:подразделу|разделу|главе|\S+\s+главе)\b",
    re.IGNORECASE,
)


def get_style_name_map(doc):
    mapping = {}
    for s in doc.styles.element.findall(qn("w:style")):
        sid = s.get(qn("w:styleId"))
        name_el = s.find(qn("w:name"))
        if sid:
            sname = name_el.get(qn("w:val")) if name_el is not None else sid
            mapping[sid] = sname
    return mapping


def get_style_ids_by_name(doc, target_name):
    ids = set()
    for s in doc.styles.element.findall(qn("w:style")):
        sid = s.get(qn("w:styleId"))
        name_el = s.find(qn("w:name"))
        if sid and name_el is not None and name_el.get(qn("w:val"), "").lower() == target_name.lower():
            ids.add(sid)
    return ids


def get_p_text(p_el):
    return "".join(t.text for t in p_el.iter(qn("w:t")) if t.text)


def get_p_style(p_el, style_map):
    sid = ""
    for pPr in p_el.findall(qn("w:pPr")):
        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is not None and pStyle.get(qn("w:val")):
            sid = pStyle.get(qn("w:val"))
    return sid, style_map.get(sid, "")


def has_image(el):
    return (
        el.find(".//" + qn("w:drawing")) is not None
        or el.find(".//" + qn("w:pict")) is not None
        or el.find(".//" + qn("w:object")) is not None
    )


def is_caption_p(p_el, style_map):
    sid, sname = get_p_style(p_el, style_map)
    if sid.lower() in CAPTION_STYLE_KEYS or sname.lower() in CAPTION_STYLE_KEYS:
        return True
    return bool(CAPTION_TEXT_RE.match(get_p_text(p_el)))


def is_table_caption_p(p_el, style_map):
    sid, sname = get_p_style(p_el, style_map)
    return sid.lower() in TABLE_CAPTION_STYLES or sname.lower() in TABLE_CAPTION_STYLES


def is_code_run(r_el, style_map):
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        return False
    rStyle = rPr.find(qn("w:rStyle"))
    if rStyle is not None:
        rsid = rStyle.get(qn("w:val"), "")
        rsname = style_map.get(rsid, rsid)
        if rsid.lower() in CODE_R_STYLES or rsname.lower() in CODE_R_STYLES:
            return True
    return False


def is_display_formula_p(p_el):
    if p_el.find(f".//{MATH_NS}oMathPara") is not None:
        return True
    if p_el.find(f".//{MATH_NS}oMath") is not None:
        if not get_p_text(p_el).strip():
            return True
    return False


def reset_pPr_keeping_style(p_el):
    style_id = None
    for pPr in p_el.findall(qn("w:pPr")):
        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is not None and pStyle.get(qn("w:val")):
            style_id = pStyle.get(qn("w:val"))

    for pPr in list(p_el.findall(qn("w:pPr"))):
        p_el.remove(pPr)

    new_pPr = OxmlElement("w:pPr")
    if style_id:
        pStyle = OxmlElement("w:pStyle")
        pStyle.set(qn("w:val"), style_id)
        new_pPr.append(pStyle)
    p_el.insert(0, new_pPr)


def normalize_figure_caption_text(p_el):
    t_els = list(p_el.iter(qn("w:t")))
    if not t_els:
        return
    full_text = "".join(t.text or "" for t in t_els)
    m = FIG_CAP_NORM_RE.match(full_text)
    if not m:
        return
    prefix, num, title = m.group(1).strip(), m.group(2), m.group(3).strip()
    t_els[0].text = f"{prefix} {num} \u2013 {title}"
    t_els[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for extra in t_els[1:]:
        extra.text = ""


def center_paragraph_el(p_el, keep_with_next=False, space_before_pt=0, space_after_pt=0):
    reset_pPr_keeping_style(p_el)
    pw = Paragraph(p_el, None)
    pw.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pw.paragraph_format.first_line_indent = Cm(0)
    pw.paragraph_format.left_indent = Cm(0)
    pw.paragraph_format.right_indent = Cm(0)
    pw.paragraph_format.line_spacing = 1.0
    pw.paragraph_format.space_before = Pt(space_before_pt)
    pw.paragraph_format.space_after = Pt(space_after_pt)
    if keep_with_next:
        pw.paragraph_format.keep_with_next = True


def set_tnr_rPr(parent_el):
    rPr = parent_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        parent_el.append(rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme", "hint"):
        rFonts.attrib.pop(qn(f"w:{attr}"), None)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{attr}"), "Times New Roman")
    color = rPr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        rPr.append(color)
    for attr in ("themeColor", "themeTint", "themeShade"):
        color.attrib.pop(qn(f"w:{attr}"), None)
    color.set(qn("w:val"), "000000")


def set_lvl_suff_space(lvl_el):
    for old in list(lvl_el.findall(qn("w:suff"))):
        lvl_el.remove(old)
    suff = OxmlElement("w:suff")
    suff.set(qn("w:val"), "space")
    before_tags = {
        qn("w:start"), qn("w:numFmt"), qn("w:lvlRestart"),
        qn("w:pStyle"), qn("w:isLgl"),
    }
    insert_pos = 0
    for i, ch in enumerate(lvl_el):
        if ch.tag in before_tags:
            insert_pos = i + 1
    lvl_el.insert(insert_pos, suff)


def fix_lists(doc):
    # 1. Стили списков в styles.xml: отступ слева 0 см, первая строка 1,25 см
    for st in doc.styles:
        if not st.name or not hasattr(st, "paragraph_format"):
            continue
        lname = st.name.lower()
        if lname == "compact" or lname.startswith("list"):
            pf = st.paragraph_format
            pf.left_indent = Cm(0)
            pf.right_indent = Cm(0)
            pf.first_line_indent = Cm(1.25)

    # 2. Все уровни списков в word/numbering.xml (убираем выступ Pandoc и меняем • на –)
    try:
        numbering_el = doc.part.numbering_part.numbering_definitions._numbering
    except NotImplementedError:
        numbering_el = None

    if numbering_el is not None:
        for lvl in numbering_el.findall(".//" + qn("w:lvl")):
            set_lvl_suff_space(lvl)
            numFmt = lvl.find(qn("w:numFmt"))
            fmt_val = numFmt.get(qn("w:val")) if numFmt is not None else ""
            lvlText = lvl.find(qn("w:lvlText"))

            if fmt_val == "bullet" and lvlText is not None and lvlText.get(qn("w:val"), "").strip():
                lvlText.set(qn("w:val"), "–")
                set_tnr_rPr(lvl)
            elif fmt_val == "decimal":
                set_tnr_rPr(lvl)

            pPr = lvl.find(qn("w:pPr"))
            if pPr is None:
                pPr = OxmlElement("w:pPr")
                rPr = lvl.find(qn("w:rPr"))
                if rPr is not None:
                    lvl.insert(list(lvl).index(rPr), pPr)
                else:
                    lvl.append(pPr)
            for tag in ("w:tabs", "w:ind"):
                for old in list(pPr.findall(qn(tag))):
                    pPr.remove(old)
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), "0")
            ind.set(qn("w:firstLine"), FIRST_LINE_DXA)
            pPr.append(ind)

    # 3. Сами абзацы списков в document.xml
    for p_el in doc.element.body.iter(qn("w:p")):
        pPr = p_el.find(qn("w:pPr"))
        if pPr is not None and pPr.find(qn("w:numPr")) is not None:
            pw = Paragraph(p_el, None)
            pw.paragraph_format.left_indent = Cm(0)
            pw.paragraph_format.right_indent = Cm(0)
            pw.paragraph_format.first_line_indent = Cm(1.25)


def insert_tblPr_child(tblPr, new_el, before_tags):
    for old in list(tblPr.findall(new_el.tag)):
        tblPr.remove(old)
    before_qns = {qn(t) for t in before_tags}
    pos = len(tblPr)
    for i, ch in enumerate(tblPr):
        if ch.tag in before_qns:
            pos = i
            break
    tblPr.insert(pos, new_el)


def set_table_col_widths(tbl_el, col_pcts, text_width_dxa):
    total = sum(col_pcts)
    dxa_widths = [int(round(text_width_dxa * p / total)) for p in col_pcts]
    pct_widths = [int(round(5000 * p / total)) for p in col_pcts]

    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is not None:
        tblW = tblPr.find(qn("w:tblW"))
        if tblW is not None:
            tblW.set(qn("w:w"), "5000")
            tblW.set(qn("w:type"), "pct")

    tblGrid = tbl_el.find(qn("w:tblGrid"))
    if tblGrid is not None:
        grid_cols = tblGrid.findall(qn("w:gridCol"))
        if len(grid_cols) == len(dxa_widths):
            for gc, w in zip(grid_cols, dxa_widths):
                gc.set(qn("w:w"), str(w))

    for tr in tbl_el.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) != len(pct_widths):
            continue
        for tc, w_pct in zip(tcs, pct_widths):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.insert(0, tcW)
            tcW.set(qn("w:w"), str(w_pct))
            tcW.set(qn("w:type"), "pct")


def apply_black_borders(tbl_el):
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tblPr)

    # Выравниваем таблицу по центру страницы (актуально для узких таблиц вроде 3.3)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    insert_tblPr_child(
        tblPr,
        jc,
        before_tags=(
            "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd",
            "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription",
        ),
    )

    borders_xml = f"""
    <w:tblBorders {nsdecls('w')}>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
    </w:tblBorders>
    """
    insert_tblPr_child(
        tblPr,
        parse_xml(borders_xml),
        before_tags=("w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription"),
    )

    for row_idx, tr in enumerate(tbl_el.findall(qn("w:tr"))):
        # Запрещаем разрыв строки пополам и закрепляем повторение шапки при переносе
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if row_idx == 0 and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))

        for cell in tr.findall(qn("w:tc")):
            cell.get_or_add_tcPr().vAlign_val = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            value = "".join(t.text or "" for t in cell.iter(qn("w:t"))).strip()
            # Числа с разрядами, дробями и арифметические расчёты без текста.
            numeric = re.fullmatch(r"[+−-]?\d[\d\s.,%+−*/×·=()\-]*", value)
            if (row_idx == 0 or numeric or re.fullmatch(r"1\s*:\s*[МM]", value)
                    or next(cell.iter(qn("m:oMath")), None) is not None):
                alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                alignment = WD_ALIGN_PARAGRAPH.LEFT

            for p_el in cell.findall(qn("w:p")):
                # Quarto может записать несколько w:jc, а python-docx меняет только первый.
                properties = p_el.get_or_add_pPr()
                for old_alignment in properties.findall(qn("w:jc")):
                    properties.remove(old_alignment)
                pw = Paragraph(p_el, None)
                pw.alignment = alignment
                pw.paragraph_format.first_line_indent = Cm(0)
                pw.paragraph_format.left_indent = Cm(0)
                pw.paragraph_format.right_indent = Cm(0)
                for r_el in p_el.iter(qn("w:r")):
                    run = Run(r_el, pw)
                    run.font.size = Pt(12)
                    if row_idx == 0:
                        run.bold = False


def style_continuation_paragraph(p_el, num_str):
    t_els = list(p_el.iter(qn("w:t")))
    if t_els:
        t_els[0].text = f"Продолжение таблицы {num_str}"
        t_els[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for extra in t_els[1:]:
            extra.text = ""
    pw = Paragraph(p_el, None)
    pw.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pw.paragraph_format.first_line_indent = Cm(0)
    pw.paragraph_format.left_indent = Cm(0)
    pw.paragraph_format.right_indent = Cm(0)
    pw.paragraph_format.line_spacing = 1
    pw.paragraph_format.space_before = Pt(6)
    pw.paragraph_format.keep_with_next = True
    pw.paragraph_format.page_break_before = True


def create_continuation_paragraph(doc, num_str):
    p_el = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    style_ids = {s.get(qn("w:styleId")) for s in doc.styles.element.findall(qn("w:style"))}
    if "TableCaption" in style_ids:
        pStyle = OxmlElement("w:pStyle")
        pStyle.set(qn("w:val"), "TableCaption")
        pPr.append(pStyle)
    p_el.append(pPr)

    r_el = OxmlElement("w:r")
    t_el = OxmlElement("w:t")
    r_el.append(t_el)
    p_el.append(r_el)

    style_continuation_paragraph(p_el, num_str)
    return p_el


def split_single_table(doc, tbl_el, split_idx, num_str):
    rows = tbl_el.findall(qn("w:tr"))
    if split_idx <= 0 or split_idx >= len(rows):
        return None

    new_tbl = OxmlElement("w:tbl")
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is not None:
        new_tbl.append(copy.deepcopy(tblPr))
    tblGrid = tbl_el.find(qn("w:tblGrid"))
    if tblGrid is not None:
        new_tbl.append(copy.deepcopy(tblGrid))

    # Клонируем строку шапки в начало продолжения таблицы
    header_clone = copy.deepcopy(rows[0])
    for br in list(header_clone.iter(qn("w:lastRenderedPageBreak"))):
        br.getparent().remove(br)
    new_tbl.append(header_clone)

    # Переносим строки начиная со split_idx во вторую часть таблицы
    for r in rows[split_idx:]:
        for br in list(r.iter(qn("w:lastRenderedPageBreak"))):
            br.getparent().remove(br)
        tbl_el.remove(r)
        new_tbl.append(r)

    cont_p = create_continuation_paragraph(doc, num_str)
    parent = tbl_el.getparent()
    pos = list(parent).index(tbl_el)
    parent.insert(pos + 1, cont_p)
    parent.insert(pos + 2, new_tbl)
    return new_tbl


def split_table_if_needed(doc, tbl_el, num_str, is_continuation):
    last_tbl = tbl_el
    split_count = 0

    # 1. Явные разрывы из TABLE_SPLIT_ROWS (если таблица еще не была разделена)
    explicit_rows = sorted(set(TABLE_SPLIT_ROWS.get(num_str, [])), reverse=True)
    if explicit_rows and not is_continuation:
        for r_idx in explicit_rows:
            created = split_single_table(doc, tbl_el, r_idx, num_str)
            if created is not None:
                if split_count == 0:
                    last_tbl = created
                split_count += 1
        return last_tbl, split_count

    # 2. Автоматический разрыв по <w:lastRenderedPageBreak/> после сохранения документа в Word
    curr_tbl = tbl_el
    while True:
        rows = curr_tbl.findall(qn("w:tr"))
        found_idx = None
        for r_idx in range(1, len(rows)):
            if rows[r_idx].find(".//" + qn("w:lastRenderedPageBreak")) is not None:
                found_idx = r_idx
                break
        if found_idx is None:
            break
        created = split_single_table(doc, curr_tbl, found_idx, num_str)
        if created is None:
            break
        last_tbl = created
        curr_tbl = created
        split_count += 1

    return last_tbl, split_count


def fix_tables(doc, style_map):
    # 1. Настраиваем стиль Table Caption в styles.xml
    for st in doc.styles:
        if st.name and st.name.lower() in TABLE_CAPTION_STYLES and hasattr(st, "paragraph_format"):
            pf = st.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.right_indent = Cm(0)
            pf.line_spacing = 1
            pf.space_before = pf.space_after = Pt(6)
            pf.keep_with_next = True

    sec = doc.sections[0]
    text_width_dxa = int((sec.page_width - sec.left_margin - sec.right_margin) / 635)

    h1_ids = get_style_ids_by_name(doc, "heading 1") | {"Heading1", "1"}
    body = doc.element.body
    children = list(body)

    current_chapter = 0
    table_num_in_chapter = 0
    global_table_num = 0
    last_num_str = "1"
    tables_fixed = 0
    tables_split = 0

    for idx, ch in enumerate(children):
        if ch.tag == qn("w:p"):
            sid, _ = get_p_style(ch, style_map)
            if sid in h1_ids:
                m = CHAPTER_NUM_RE.match(get_p_text(ch))
                if m:
                    current_chapter = int(m.group(1))
                    table_num_in_chapter = 0
        elif ch.tag == qn("w:tbl"):
            apply_black_borders(ch)
            tables_fixed += 1

            # Проверяем абзац непосредственно перед таблицей (пропуская закладки)
            prev_el = ch.getprevious()
            while prev_el is not None and prev_el.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
                prev_el = prev_el.getprevious()

            is_continuation = False
            if prev_el is not None and prev_el.tag == qn("w:p"):
                prev_txt = get_p_text(prev_el).strip()
                cont_m = TABLE_CONTINUATION_RE.match(prev_txt)
                if cont_m:
                    is_continuation = True
                    num_str = cont_m.group(1) or last_num_str
                    style_continuation_paragraph(prev_el, num_str)

            if not is_continuation:
                global_table_num += 1
                table_num_in_chapter += 1
                num_str = f"{current_chapter}.{table_num_in_chapter}" if current_chapter > 0 else str(global_table_num)

                if prev_el is not None and prev_el.tag == qn("w:p") and (
                    is_table_caption_p(prev_el, style_map) or TABLE_CAPTION_PREFIX_RE.match(prev_txt)
                ):
                    t_els = list(prev_el.iter(qn("w:t")))
                    full_text = "".join(t.text or "" for t in t_els).strip()
                    if t_els and full_text:
                        m = TABLE_CAPTION_PREFIX_RE.match(full_text)
                        if m:
                            num_str, title = m.group(1), m.group(2).strip()
                        else:
                            title = full_text
                        t_els[0].text = f"Таблица {num_str} {TABLE_DASH} {title}"
                        t_els[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        for extra in t_els[1:]:
                            extra.text = ""

                    reset_pPr_keeping_style(prev_el)
                    pw = Paragraph(prev_el, doc)
                    pw.style = doc.styles["Table Caption"]
                    pw.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    pw.paragraph_format.first_line_indent = Cm(0)
                    pw.paragraph_format.left_indent = Cm(0)
                    pw.paragraph_format.right_indent = Cm(0)
                    pw.paragraph_format.line_spacing = 1
                    pw.paragraph_format.keep_with_next = True

            if num_str.startswith("Б."):
                for cell_p in ch.iter(qn("w:p")):
                    fmt = Paragraph(cell_p, None).paragraph_format
                    fmt.line_spacing = 1
                    fmt.space_before = Pt(0.5)
                    fmt.space_after = Pt(0.5)

            last_num_str = num_str

            # Применяем заданные ширины столбцов (если указаны в CUSTOM_TABLE_WIDTHS)
            if num_str in CUSTOM_TABLE_WIDTHS:
                set_table_col_widths(ch, CUSTOM_TABLE_WIDTHS[num_str], text_width_dxa)

            # Разрываем таблицу при наличии явных строк в TABLE_SPLIT_ROWS
            # или маркеров переноса страницы Word (<w:lastRenderedPageBreak/>)
            last_tbl, split_cnt = split_table_if_needed(doc, ch, num_str, is_continuation)
            tables_split += split_cnt

            # Интервал после таблицы (вешаем space_before на абзац после последней части таблицы)
            next_el = last_tbl.getnext()
            while next_el is not None and next_el.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
                next_el = next_el.getnext()
            if next_el is not None and next_el.tag == qn("w:p"):
                next_sid, _ = get_p_style(next_el, style_map)
                if next_sid not in h1_ids and not TABLE_CONTINUATION_RE.match(get_p_text(next_el)):
                    next_pw = Paragraph(next_el, None)
                    next_pw.paragraph_format.space_before = Pt(FIGURE_SPACE_PT)

    return tables_fixed, tables_split


def extract_formula_number(math):
    # Pandoc помещает номер после пробелов в конце редактируемой формулы.
    tail = []
    for child in reversed(math):
        text = child.find(qn("m:t"))
        if child.tag != qn("m:r") or text is None:
            break
        tail.append((child, text))

    tail.reverse()
    match = FORMULA_NUMBER_RE.search("".join(text.text or "" for _, text in tail))
    if not match:
        return None

    remaining = match.start()
    for run, text in tail:
        value = text.text or ""
        if remaining <= 0:
            math.remove(run)
        elif remaining < len(value):
            text.text = value[:remaining]
        remaining -= len(value)
    return match.group(1)


def fix_formulas(doc):
    for p_el in doc.element.body.iter(qn("w:p")):
        if not is_display_formula_p(p_el):
            continue
        paragraph = Paragraph(p_el, None)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt = paragraph.paragraph_format
        fmt.first_line_indent = Cm(0)
        fmt.left_indent = Cm(0)
        fmt.right_indent = Cm(0)

        fmt.space_before = Pt(FIGURE_SPACE_PT)
        fmt.space_after = Pt(FIGURE_SPACE_PT)

        display = p_el.find(qn("m:oMathPara"))
        if display is None:
            continue
        math_elements = display.findall(qn("m:oMath"))
        if len(math_elements) != 1:
            continue
        math = math_elements[0]
        number = extract_formula_number(math)
        if number is None:
            continue

        fmt.keep_with_next = True
        section = doc.sections[0]
        text_width = section.page_width - section.left_margin - section.right_margin
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(Emu(text_width // 2), WD_TAB_ALIGNMENT.CENTER)
        fmt.tab_stops.add_tab_stop(Emu(text_width), WD_TAB_ALIGNMENT.RIGHT)

        # Два табулятора независимо выравнивают формулу и её номер.
        first_tab = paragraph.add_run("\t")
        number_run = paragraph.add_run("\t" + number)
        display.addprevious(first_tab._r)
        display.addprevious(math)
        display.addprevious(number_run._r)
        p_el.remove(display)


def format_body_spacing(doc):
    # Только текстовые абзацы вне таблиц и автоматического оглавления.
    for p in doc.paragraphs:
        if p.style.name not in {"Normal", "Body Text", "First Paragraph", "Compact"}:
            continue
        if has_image(p._p) or is_display_formula_p(p._p):
            continue
        if get_p_text(p._p).strip():
            p.paragraph_format.line_spacing = TEXT_LINE_SPACING


def format_headings(doc):
    # Содержание находится в w:sdt и не попадает в doc.paragraphs.
    for el in doc.element.body.xpath("./w:p | ./w:sdt//w:p"):
        p = Paragraph(el, doc)
        text = get_p_text(el).strip()
        style = p.style.name or ""
        heading = HEADING_STYLE_RE.fullmatch(style)
        toc = text.casefold() == "содержание"
        if not heading and not toc:
            continue
        fmt = p.paragraph_format
        fmt.space_before = fmt.space_after = Pt(6)
        fmt.line_spacing = TEXT_LINE_SPACING
        fmt.left_indent = Pt(0)
        fmt.first_line_indent = Cm(1.25)
        if style.endswith("1") and CHAPTER_NUM_RE.match(text):
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # Вставляем точку в конец номера, сохраняя закладки и форматирование.
        number = re.match(r"^(\d+(?:\.\d+)*)\s", get_p_text(el))
        if number:
            offset = len(number[1])
            for node in el.iter(qn("w:t")):
                value = node.text or ""
                if offset <= len(value):
                    node.text = value[:offset] + "." + value[offset:]
                    break
                offset -= len(value)


def caption_widths(captions):
    # Тот же R, что строит графики. Размеры в пунктах при кегле 12.
    if not captions:
        return []
    script = """
    if (capabilities("aqua")) quartz(type="pdf", file=tempfile(), pointsize=12) else
      cairo_pdf(tempfile(), pointsize=12)
    labels <- readLines(file("stdin", encoding="UTF-8"), warn=FALSE)
    widths <- strwidth(labels, family="Times New Roman", units="inches") * 72
    writeLines(sprintf("%.4f", widths))
    """
    labels = [" ".join(get_p_text(p).split()) for p in captions]
    result = subprocess.run(["Rscript", "--vanilla", "-e", script],
                            input="\n".join(labels) + "\n", encoding="utf-8",
                            stdout=subprocess.PIPE, check=True)
    widths = [float(w) for w in result.stdout.splitlines()]
    if len(widths) != len(labels):
        raise ValueError("Не удалось измерить все подписи рисунков")
    return widths


def format_caption_sizes(doc, style_map):
    sec = doc.sections[0]
    available = Emu(sec.page_width - sec.left_margin - sec.right_margin).pt
    figures = []
    for el in doc.element.body.findall(qn("w:p")):
        text = get_p_text(el).strip()
        if FIG_CAP_NORM_RE.match(text):
            figures.append(el)
        elif (is_table_caption_p(el, style_map) or TABLE_CONTINUATION_RE.match(text)
              or TABLE_CAPTION_PREFIX_RE.match(text)):
            fmt = Paragraph(el, doc).paragraph_format
            fmt.space_before = fmt.space_after = Pt(6)
        else:
            continue
        for run in el.iter(qn("w:r")):
            font = Run(run, None).font
            font.name = "Times New Roman"
            font.size = Pt(12)
    for el, width in zip(figures, caption_widths(figures)):
        fmt = Paragraph(el, doc).paragraph_format
        fmt.keep_together = True
        fmt.space_after = Pt(6)
        fmt.line_spacing = 1.0 if width > available or el.xpath(".//w:br") else 1.5


def format_listings(doc):
    for style in doc.styles:
        if style.style_id.lower() in CODE_P_STYLES | CODE_R_STYLES:
            style.font.size = Pt(12)
            complex_size = style.element.find("w:rPr/w:szCs", style.element.nsmap)
            if complex_size is not None:
                complex_size.set(qn("w:val"), "24")
            if style.style_id.lower() in CODE_P_STYLES:
                style.paragraph_format.line_spacing = 1.5

    # Прямой размер перекрывает VerbatimChar только внутри листингов приложения А.
    in_listing_appendix = False
    for paragraph in doc.paragraphs:
        if paragraph.style.name == "Heading 1":
            in_listing_appendix = bool(re.match(r"^ПРИЛОЖЕНИЕ [АA]\b", paragraph.text))
        elif in_listing_appendix and paragraph.style.style_id.lower() in CODE_P_STYLES:
            for run in paragraph.runs:
                run.font.size = Pt(10)


def abbreviate_repeated_types(doc):
    # ГОСТ 7.32–2017, п. 6.6.7. Идентификаторы и обозначения не сокращаем.
    for table in doc.tables:
        if len(table.columns) != 3 or table.cell(0, 1).text != "Тип данных и ограничение":
            continue
        previous = None
        repeated = False
        for cell in table.columns[1].cells[1:]:
            value = cell.text
            if value and value == previous:
                paragraph = cell.paragraphs[0]
                paragraph.text = "То же" if " " in value and not repeated else '"'
                paragraph.runs[0].font.size = Pt(12)
            repeated = value == previous
            previous = value


def format_appendices(doc):
    h1_ids = get_style_ids_by_name(doc, "heading 1") | {"Heading1", "1"}
    h2_ids = get_style_ids_by_name(doc, "heading 2") | {"Heading2", "21"}

    for p_el in doc.element.body.iter(qn("w:p")):
        pPr = p_el.find(qn("w:pPr"))
        sid = None
        if pPr is not None:
            pStyle = pPr.find(qn("w:pStyle"))
            if pStyle is not None:
                sid = pStyle.get(qn("w:val"))

        t_els = list(p_el.iter(qn("w:t")))
        if not t_els:
            continue
        full_text = "".join(t.text or "" for t in t_els)

        # Quarto нумерует приложение с листингами, остальные имеют явные обозначения.
        if sid in h1_ids:
            listing = APP_H1_RE.match(full_text)
            if listing:
                full_text = "ПРИЛОЖЕНИЕ А – " + listing[1].strip().capitalize()
            heading = re.fullmatch(r"(ПРИЛОЖЕНИЕ [АБВГ]) [—–] (.+)", full_text)
            if heading:
                paragraph = Paragraph(p_el, doc)
                paragraph.text = heading[1] + "\n" + heading[2]
                paragraph.runs[0].bold = True
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                paragraph.paragraph_format.first_line_indent = Cm(0)
                paragraph.paragraph_format.page_break_before = True
                paragraph.paragraph_format.keep_with_next = True
                continue
        # 2. Заголовки 2-го уровня: "A.1 Название" -> "Приложение А.1 — Название"
        if sid in h2_ids:
            m = APP_H2_RE.match(full_text)
            if m:
                num, title = m.group(1), m.group(2).strip()
                t_els[0].text = f"Приложение А.{num} – {title}"
                for extra in t_els[1:]:
                    extra.text = ""
                continue

        # Ссылки на подразделы приложения А, включая ячейки таблиц.
        for t in t_els:
            if t.text and ("A." in t.text or "А." in t.text):
                t.text = APP_REF_RE.sub(lambda m: f"подраздел{m.group(1)}А.{m.group(2)}", t.text)


def fix_abstract_keywords(doc):
    in_abstract = False

    for paragraph in doc.paragraphs:
        text = " ".join(paragraph.text.split())
        if text.casefold() == "реферат":
            in_abstract = True
            continue

        if not in_abstract:
            continue
        if HEADING_STYLE_RE.fullmatch(paragraph.style.name or ""):
            break

        # В реферате ключевые слова записаны прописными буквами через запятые.
        if text.casefold().startswith("ключевые слова:") or ("," in text and text.isupper()):
            paragraph.paragraph_format.first_line_indent = Cm(0)
            break


def fix_abbreviation_list(doc):
    section_titles = {
        "перечень сокращений и обозначений",
        "список сокращений и обозначений",
        "список используемых сокращений и обозначений",
        "перечень используемых сокращений и обозначений",
        "определения, обозначения и сокращения",
    }
    in_abbreviation_list = False

    for paragraph in doc.paragraphs:
        text = " ".join(paragraph.text.split())
        if text.casefold() in section_titles:
            in_abbreviation_list = True
            continue

        style_name = paragraph.style.name or ""
        if HEADING_STYLE_RE.fullmatch(style_name):
            in_abbreviation_list = False
            continue

        if in_abbreviation_list and re.match(r"^.+?\s+[—–-]\s+\S", text):
            indent = paragraph.paragraph_format
            indent.first_line_indent = Cm(0)
            indent.left_indent = Cm(0)


def fix_conclusions(doc):
    target = Pt(FIGURE_SPACE_PT)
    for p_el in doc.element.body.findall(qn("w:p")):
        txt = get_p_text(p_el).strip()
        if CONCLUSION_HEADING_RE.match(txt) and len(txt) < 80:
            pw = Paragraph(p_el, None)
            pw.paragraph_format.space_before = pw.paragraph_format.space_after = target
            pw.paragraph_format.line_spacing = TEXT_LINE_SPACING
            pw.paragraph_format.first_line_indent = Cm(1.25)
            pw.paragraph_format.keep_with_next = True


def fix_quotes(doc, style_map):
    for p_el in doc.element.body.iter(qn("w:p")):
        sid, sname = get_p_style(p_el, style_map)
        if sid.lower() in CODE_P_STYLES or sname.lower() in CODE_P_STYLES:
            continue

        in_straight_quote = False
        for r_el in p_el.iter(qn("w:r")):
            if is_code_run(r_el, style_map):
                continue
            for t_el in r_el.findall(qn("w:t")):
                txt = t_el.text
                if not txt or not any(q in txt for q in ('"', "“", "”", "„")):
                    continue

                out = []
                for idx, ch in enumerate(txt):
                    if ch in ("“", "„"):
                        out.append("«")
                    elif ch == "”":
                        out.append("»")
                    elif ch == '"':
                        prev_ch = txt[idx - 1] if idx > 0 else ""
                        next_ch = txt[idx + 1] if idx + 1 < len(txt) else ""
                        if not in_straight_quote and (not prev_ch or prev_ch in " \u00a0([{—–-\t\n"):
                            out.append("«")
                            in_straight_quote = True
                        elif in_straight_quote:
                            out.append("»")
                            in_straight_quote = False
                        elif next_ch and next_ch not in " \u00a0.,;:!?)]}—–-\t\n":
                            out.append("«")
                            in_straight_quote = True
                        else:
                            out.append("»")
                    else:
                        out.append(ch)

                new_txt = "".join(out)
                if new_txt != txt:
                    t_el.text = new_txt
                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def fix_hyphenation_and_lang(doc, locale="ru-RU", hyphenate_caps=False, consecutive_limit=3):
    styles_el = doc.styles.element
    for lang_el in styles_el.findall(".//" + qn("w:lang")):
        if lang_el.get(qn("w:val")) in ("ru", "en-US", None, ""):
            lang_el.set(qn("w:val"), locale)
        if lang_el.get(qn("w:eastAsia")) in ("ru", "en-US", None, ""):
            lang_el.set(qn("w:eastAsia"), locale)
        if lang_el.get(qn("w:bidi")) in ("ru", "en-US", None, ""):
            lang_el.set(qn("w:bidi"), locale)

    docDefaults = styles_el.find(qn("w:docDefaults"))
    if docDefaults is not None:
        rPrDefault = docDefaults.find(qn("w:rPrDefault"))
        if rPrDefault is not None:
            rPr = rPrDefault.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                rPrDefault.append(rPr)
            lang_el = rPr.find(qn("w:lang"))
            if lang_el is None:
                lang_el = OxmlElement("w:lang")
                rPr.append(lang_el)
            lang_el.set(qn("w:val"), locale)
            lang_el.set(qn("w:eastAsia"), locale)
            lang_el.set(qn("w:bidi"), locale)

    settings = doc.settings.element
    theme_lang = settings.find(qn("w:themeFontLang"))
    if theme_lang is not None:
        theme_lang.set(qn("w:val"), locale)

    for tag in ("w:autoHyphenation", "w:doNotHyphenateCaps", "w:consecutiveHyphenLimit"):
        for old in list(settings.findall(qn(tag))):
            settings.remove(old)

    anchor = settings.find(qn("w:defaultTabStop"))
    idx = list(settings).index(anchor) + 1 if anchor is not None else 0

    settings.insert(idx, OxmlElement("w:autoHyphenation"))
    idx += 1
    if not hyphenate_caps:
        settings.insert(idx, OxmlElement("w:doNotHyphenateCaps"))
        idx += 1
    if consecutive_limit is not None:
        lim = OxmlElement("w:consecutiveHyphenLimit")
        lim.set(qn("w:val"), str(consecutive_limit))
        settings.insert(idx, lim)


def collect_target_docx_files():
    candidates = []
    out_dir = os.environ.get("QUARTO_PROJECT_OUTPUT_DIR", "_book")

    for arg in sys.argv[1:]:
        candidates.append(arg)

    for line in os.environ.get("QUARTO_PROJECT_OUTPUT_FILES", "").splitlines():
        p = line.strip().strip('"').strip("'")
        if not p:
            continue
        candidates.append(p)
        candidates.append(os.path.join(out_dir, p))

    for folder in ([] if candidates else [out_dir]):
        if folder and os.path.isdir(folder):
            candidates.extend(glob.glob(os.path.join(folder, "**", "*.docx"), recursive=True))

    seen = set()
    result = []
    for path in candidates:
        if not path.lower().endswith(".docx"):
            continue
        name = os.path.basename(path)
        if name.startswith("~$") or "reference" in name.lower():
            continue
        abs_path = os.path.abspath(path)
        if abs_path not in seen and os.path.isfile(abs_path):
            seen.add(abs_path)
            result.append(abs_path)
    return result


def fix_toc_position(doc):
    body = doc.element.body
    marker = next((p for p in body.findall(qn("w:p"))
                   if get_p_text(p).strip() == "TOC_PLACEHOLDER"), None)
    toc = next((el for el in body.findall(qn("w:sdt"))
                if any(re.match(r"^\s*TOC(?:\s|$)", t.text or "", re.I)
                       for t in el.iter(qn("w:instrText")))
                or any(g.get(qn("w:val"), "").lower() == "table of contents"
                       for g in el.iter(qn("w:docPartGallery")))), None)
    if marker is None or toc is None:
        print("[fix_docx] Маркер или автоматическое содержание не найдено")
        return

    # Исключаем заголовки титульной части из автоматического оглавления.
    for el in list(body)[:list(body).index(marker)]:
        if el is toc:
            continue
        for p in el.iter(qn("w:p")):
            pw = Paragraph(p, doc)
            if re.match(r"^heading\s*[1-9]$", pw.style.name or "", re.I):
                # Сохраняем вид заголовка, но убираем его стиль из оглавления.
                name = "FrontMatter " + pw.style.name
                if name not in doc.styles:
                    st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
                    st.base_style = pw.style
                    outline = OxmlElement("w:outlineLvl")
                    outline.set(qn("w:val"), "9")
                    st.element.get_or_add_pPr().append(outline)
                pw.style = doc.styles[name]
            pPr = p.get_or_add_pPr()
            for old in list(pPr.findall(qn("w:outlineLvl"))):
                pPr.remove(old)
            outline = OxmlElement("w:outlineLvl")
            outline.set(qn("w:val"), "9")
            pPr.append(outline)

    marker.addnext(toc)
    body.remove(marker)
    first = next(toc.iter(qn("w:p")), None)
    if first is not None:
        Paragraph(first, doc).paragraph_format.page_break_before = True
    following = toc.getnext()
    while following is not None and following.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
        following = following.getnext()
    if following is not None and following.tag == qn("w:p"):
        Paragraph(following, doc).paragraph_format.page_break_before = True
    for field in toc.iter(qn("w:fldChar")):
        if field.get(qn("w:fldCharType")) == "begin":
            field.set(qn("w:dirty"), "true")
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")
    print("[fix_docx] Содержание перенесено после index.qmd")


def fix_docx(path):
    doc = Document(path)
    style_map = get_style_name_map(doc)
    body = doc.element.body

    unwrapped = 0
    images_fixed = 0
    captions_fixed = 0

    for st in doc.styles:
        if st.name and st.name.lower() in CAPTION_STYLE_KEYS and hasattr(st, "paragraph_format"):
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            st.paragraph_format.first_line_indent = Cm(0)
            st.paragraph_format.left_indent = Cm(0)
            st.paragraph_format.right_indent = Cm(0)

    # 1. Разворачиваем 1-колоночные обёртки Quarto, сохраняя вложенные таблицы с перекрёстными ссылками
    for tbl_el in list(body.findall(qn("w:tbl"))):
        rows = tbl_el.findall(qn("w:tr"))
        if not rows:
            continue
        if max(len(r.findall(qn("w:tc"))) for r in rows) != 1:
            continue
        p_els = list(tbl_el.iter(qn("w:p")))
        if any(has_image(p) or is_caption_p(p, style_map) for p in p_els):
            parent = tbl_el.getparent()
            idx = list(parent).index(tbl_el)
            offset = 0
            for r in rows:
                for tc in r.findall(qn("w:tc")):
                    for child in list(tc):
                        # Word требует пустой абзац после вложенной таблицы только внутри ячейки.
                        if child.tag == qn("w:p") and len(child) == 0:
                            continue
                        if child.tag in (qn("w:tbl"), qn("w:p"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
                            parent.insert(idx + offset, child)
                            offset += 1
            parent.remove(tbl_el)
            unwrapped += 1

    # 2. Центрируем картинки и подписи, форматируем «Рисунок X.Y – Название» и отступы
    for p_el in body.iter(qn("w:p")):
        txt = get_p_text(p_el)
        if has_image(p_el) and not txt.strip():
            center_paragraph_el(
                p_el,
                keep_with_next=True,
                space_before_pt=FIGURE_SPACE_PT,
                space_after_pt=6,
            )
            images_fixed += 1
        elif TABLE_CAPTION_PREFIX_RE.match(txt):
            continue
        elif is_caption_p(p_el, style_map) and not has_image(p_el):
            normalize_figure_caption_text(p_el)
            center_paragraph_el(
                p_el,
                keep_with_next=False,
                space_before_pt=0,
                space_after_pt=FIGURE_SPACE_PT,
            )
            captions_fixed += 1

    # 3. Списки, таблицы (включая разрывы), формулы, главы, приложения, выводы, кавычки и автопереносы
    fix_lists(doc)
    tables_fixed, tables_split = fix_tables(doc, style_map)
    fix_formulas(doc)
    format_appendices(doc)
    format_listings(doc)
    fix_conclusions(doc)
    fix_quotes(doc, style_map)
    abbreviate_repeated_types(doc)
    fix_hyphenation_and_lang(doc)

    fix_toc_position(doc)
    fix_abstract_keywords(doc)
    fix_abbreviation_list(doc)
    # Quarto также вставляет неразрывные пробелы в перекрёстные ссылки.
    for node in body.iter(qn("w:t")):
        if node.text and ("\u00a0" in node.text or "—" in node.text):
            node.text = node.text.replace("\u00a0", " ").replace("—", "–")
            if node.text.startswith(" ") or node.text.endswith(" "):
                node.set(qn("xml:space"), "preserve")
    format_body_spacing(doc)
    format_headings(doc)
    format_caption_sizes(doc, style_map)
    doc.save(path)
    print(
        f"[fix_docx] OK: {path} | "
        f"оберток: {unwrapped}, картинок: {images_fixed}, "
        f"подписей рис.: {captions_fixed}, таблиц: {tables_fixed} (разрывов: {tables_split})"
    )


if __name__ == "__main__":
    files = collect_target_docx_files()
    if not files:
        print("[fix_docx] ВНИМАНИЕ: .docx файлы в _book/ не найдены!")
    else:
        for f in files:
            fix_docx(f)
