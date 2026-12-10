#!/usr/bin/env python3
"""
Legal Document Template Fill Engine.
Usage: python3 fill.py <template.docx> <content.json> <output.docx>

Fills {{placeholders}} in a .docx template with content from JSON.
Only modifies <w:t> text nodes — XML structure and formatting untouched.
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from lxml import etree
from copy import deepcopy

# 本工具包自带 unpack/pack/validate 兼容脚本，不依赖外部私有 docx 技能。
# 如本机已装别的实现，可用环境变量 DOCX_SKILL_DIR 覆盖。
DOCX_SKILL = (Path(os.environ["DOCX_SKILL_DIR"])
              if os.environ.get("DOCX_SKILL_DIR")
              else Path(__file__).resolve().parent / "_docx_shim")

# OOXML namespaces
NSMAP = {
    'w':   'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r':   'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc':  'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
}

def xml_escape(text):
    """Escape text for safe insertion into XML <w:t> elements.
    Only & and < MUST be escaped in XML text nodes.
    > is safe, " and ' are safe in text content (not attributes)."""
    return (text
        .replace("&", "&amp;")
        .replace("<", "&lt;"))


def get_para_text(p_elem):
    """Extract full text content of a <w:p> element."""
    parts = []
    for t in p_elem.findall('.//w:t', NSMAP):
        if t.text:
            parts.append(t.text)
    return ''.join(parts)


def set_para_text(p_elem, text):
    """Replace all text in a <w:p> element with new text.
    Preserves only the first run's formatting; removes all other runs."""
    runs = p_elem.findall('.//w:r', NSMAP)
    if not runs:
        return
    # Keep first run, set its text
    first_t = runs[0].find('w:t', NSMAP)
    if first_t is None:
        first_t = etree.SubElement(runs[0], f'{{{NSMAP["w"]}}}t')
    first_t.text = text
    # Remove all other runs
    for r in runs[1:]:
        p_elem.remove(r)


def get_body(root):
    """Get the <w:body> element from document root."""
    return root.find('.//w:body', NSMAP)


def find_para_containing(body, marker):
    """Find first <w:p> whose text contains the given marker string."""
    for p in body.findall('.//w:p', NSMAP):
        text = get_para_text(p)
        if marker in text:
            return p
    return None


def find_all_paras_containing(body, marker):
    """Find all <w:p> elements whose text contains the given marker."""
    results = []
    for p in body.findall('.//w:p', NSMAP):
        text = get_para_text(p)
        if marker in text:
            results.append(p)
    return results


def find_table_row_containing(body, marker):
    """Find first <w:tr> whose text contains the given marker."""
    for tr in body.findall('.//w:tr', NSMAP):
        text = ''.join(t.text or '' for t in tr.findall('.//w:t', NSMAP))
        if marker in text:
            return tr
    return None


# ─── REPLACEMENT MODES ───────────────────────────────────────────

def replace_simple(body, key, value):
    """Replace {{key}} with a plain string value in all <w:t> elements."""
    if value is None:
        value = ''
    escaped = xml_escape(str(value))
    pattern = '{{' + key + '}}'
    count = 0
    for t in body.findall('.//w:t', NSMAP):
        if t.text and pattern in t.text:
            t.text = t.text.replace(pattern, escaped)
            count += 1
    return count


def replace_multipara(body, key, values):
    """Replace {{key}} prototype paragraph with N cloned paragraphs.
    The prototype <w:p> containing {{key}} is cloned once per value.
    Each clone gets {{key}} replaced with that value.
    If values is empty, the prototype is removed."""
    proto = find_para_containing(body, '{{' + key + '}}')
    if proto is None:
        print(f"  WARNING: multipara placeholder '{{{{{key}}}}}' not found")
        return 0

    if not values:
        proto.getparent().remove(proto)
        return 0

    parent = proto.getparent()
    idx = list(parent).index(proto)
    pattern = '{{' + key + '}}'
    count = 0

    for i, value in enumerate(values):
        clone = deepcopy(proto)
        # Replace the key in this clone with the value
        for t in clone.findall('.//w:t', NSMAP):
            if t.text and pattern in t.text:
                if isinstance(value, str):
                    t.text = t.text.replace(pattern, xml_escape(value))
                elif isinstance(value, dict):
                    # Dictionary value: replace sub-keys too
                    t.text = t.text.replace(pattern, '')
                    for sub_key, sub_val in value.items():
                        sub_pattern = '{{' + sub_key + '}}'
                        if sub_pattern in t.text:
                            t.text = t.text.replace(
                                sub_pattern, xml_escape(str(sub_val)))
                count += 1

        if i == 0:
            # Replace prototype in-place
            parent[idx] = clone
        else:
            # Insert after the first clone
            parent.insert(idx + i, clone)

    return count


def replace_sections(body, key, sections):
    """Replace {{#sections}} prototype paragraph with structured sections.
    Each section is {heading: str, paragraphs: [str]}.
    The prototype paragraph acts as a section template."""
    proto = find_para_containing(body, '{{#' + key + '}}')
    if proto is None:
        print(f"  WARNING: sections placeholder '{{{{#{key}}}}}' not found")
        return 0

    parent = proto.getparent()
    idx = list(parent).index(proto)

    # Find marker range: {{#sections}} to {{/sections}}
    # These may span multiple paragraphs
    start_p = None
    end_p = None
    all_paras = list(parent.findall('w:p', NSMAP))
    proto_i = None
    for i, p in enumerate(all_paras):
        text = get_para_text(p)
        if '{{#' + key + '}}' in text:
            start_p = p
            proto_i = i
        if start_p is not None and '{{/' + key + '}}' in text:
            end_p = p
            end_i = i
            break

    if start_p is None:
        return 0

    # 空列表=本件不需要这一段：把 {{#x}} 到 {{/x}} 之间（含）的整段都删掉。
    # 只删原型那一段会留下 {{section_heading}}/{{/sections}} 之类的字面占位符，
    # 直接印到成品上（2026-10-08 质证意见全表格化时踩到）。
    if not sections:
        for p in all_paras[proto_i:(end_i + 1) if end_p is not None else (proto_i + 1)]:
            p.getparent().remove(p)
        return 0

    # Collect template paragraphs between markers (exclusive of markers)
    if end_p is not None:
        template_paras = []
        for p in all_paras[proto_i:end_i + 1]:
            template_paras.append(p)
    else:
        template_paras = [start_p]

    # Build output: for each section, clone the template paragraphs
    new_elements = []
    for section in sections:
        heading_text = section.get('heading', '')
        paragraphs = section.get('paragraphs', [])

        for tp in template_paras:
            clone = deepcopy(tp)
            text = get_para_text(clone)

            # Replace section markers
            if ('{{#' + key + '}}') in text or ('{{/' + key + '}}') in text:
                # Marker paragraph — skip unless it's the only template
                if len(template_paras) > 1:
                    continue

            # Replace heading placeholder
            text = text.replace('{{section_heading}}',
                                xml_escape(heading_text))

            # If heading present, replace in the clone
            for t in clone.findall('.//w:t', NSMAP):
                if t.text:
                    t.text = t.text.replace('{{section_heading}}',
                                            xml_escape(heading_text))

            # Handle body paragraphs: if clone contains {{section_body}},
            # expand into multiple paragraphs
            if '{{section_body}}' in text:
                for pi, para_text in enumerate(paragraphs):
                    body_clone = deepcopy(clone)
                    for t in body_clone.findall('.//w:t', NSMAP):
                        if t.text and '{{section_body}}' in t.text:
                            t.text = t.text.replace('{{section_body}}',
                                                    xml_escape(para_text))
                    if pi == 0:
                        # Replace clone in new_elements
                        new_elements.append(body_clone)
                    else:
                        new_elements.append(body_clone)
                continue

            # If clone has the heading text to replace
            for t in clone.findall('.//w:t', NSMAP):
                if t.text:
                    t.text = t.text.replace('{{section_heading}}',
                                            xml_escape(heading_text))

            new_elements.append(clone)

        # Add body paragraphs after the heading if no {{section_body}} marker
        if '{{section_body}}' not in ''.join(
                get_para_text(tp) for tp in template_paras):
            for para_text in paragraphs:
                # Clone the last template paragraph for body text
                body_clone = deepcopy(template_paras[-1])
                set_para_text(body_clone, xml_escape(para_text))
                new_elements.append(body_clone)

    # 记下插入点：原型块里第一个段落在 body 中的真实位置。
    # 必须用 body 子节点下标，不能用 all_paras（它只数 w:p、不含表格）——
    # 原型块前面若有表格，用 all_paras 算出来的位置会插到表格之前。
    body_children = list(parent)
    insert_at = min((body_children.index(p) for p in template_paras if p in parent), default=0)

    # Remove original marker paragraphs
    if end_p is not None:
        for p in template_paras:
            if p in parent:
                parent.remove(p)
    else:
        parent.remove(start_p)

    for i, elem in enumerate(new_elements):
        parent.insert(insert_at + i, elem)

    return len(sections)


W_NS = '{%s}' % NSMAP['w']


def _cell_text(tc):
    return ''.join(t.text or '' for t in tc.findall('.//w:t', NSMAP)).strip()


def _insert_vmerge(tc, restart=False):
    """给单元格写 w:vMerge：restart=True 为首行，False 为被合并的后续行。"""
    tcpr = tc.find('w:tcPr', NSMAP)
    if tcpr is None:
        tcpr = etree.SubElement(tc, W_NS + 'tcPr')
        tc.remove(tcpr)
        tc.insert(0, tcpr)
    for old in tcpr.findall('w:vMerge', NSMAP):
        tcpr.remove(old)
    node = etree.Element(W_NS + 'vMerge')
    if restart:
        node.set(W_NS + 'val', 'restart')
    # OOXML 要求 vMerge 在 tcBorders/shd/vAlign 等之前
    after = {W_NS + tag for tag in ('tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark')}
    insert_at = len(tcpr)
    for index, child in enumerate(list(tcpr)):
        if child.tag in after:
            insert_at = index
            break
    tcpr.insert(insert_at, node)


def _clear_cell_content(tc):
    """清空单元格内容但保留 tcPr，再补一个空段落（Word 要求单元格至少有一个块级元素）。"""
    tcpr = tc.find('w:tcPr', NSMAP)
    for child in list(tc):
        if child is not tcpr:
            tc.remove(child)
    etree.SubElement(tc, W_NS + 'p')


def merge_same_text_rows(table, start_index, col_index):
    """相邻数据行的指定列文字完全相同（非空）时纵向合并单元格。

    证据目录用：相同证明目的的证据排在相邻行，证明内容只写一次、合并成一格。
    返回被合并掉的单元格数。
    """
    rows = table.findall('w:tr', NSMAP)
    merged = 0
    index = start_index
    while index < len(rows):
        cells = rows[index].findall('w:tc', NSMAP)
        if col_index >= len(cells):
            index += 1
            continue
        text = _cell_text(cells[col_index])
        if not text:
            index += 1
            continue
        end = index + 1
        while end < len(rows):
            next_cells = rows[end].findall('w:tc', NSMAP)
            if col_index >= len(next_cells) or _cell_text(next_cells[col_index]) != text:
                break
            end += 1
        if end - index > 1:
            _insert_vmerge(cells[col_index], restart=True)
            for row_index in range(index + 1, end):
                row_cells = rows[row_index].findall('w:tc', NSMAP)
                _clear_cell_content(row_cells[col_index])
                _insert_vmerge(row_cells[col_index])
            merged += end - index - 1
        index = end
    return merged


TCPR_ORDER = [
    'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar',
    'textDirection', 'tcFitText', 'vAlign', 'hideMark',
]


def _tcpr_put(tcpr, node):
    """按 OOXML 规定的子元素顺序把节点插进 w:tcPr。"""
    tag = etree.QName(node).localname
    rank = TCPR_ORDER.index(tag) if tag in TCPR_ORDER else len(TCPR_ORDER)
    for index, child in enumerate(list(tcpr)):
        child_tag = etree.QName(child).localname
        child_rank = TCPR_ORDER.index(child_tag) if child_tag in TCPR_ORDER else len(TCPR_ORDER)
        if child_rank > rank:
            tcpr.insert(index, node)
            return
    tcpr.append(node)


def format_evidence_table(table, start_index=1):
    """证据目录排版：分组行整行合并、加粗居中、浅灰底纹；所有行去掉固定行高。

    分组行的特征：序号是「一、二、三…」，证明内容与页码为空。
    只改版式，不改任何证据内容。
    """
    rows = table.findall('w:tr', NSMAP)
    if not rows:
        return 0
    grid = table.find('w:tblGrid', NSMAP)
    col_count = len(grid.findall('w:gridCol', NSMAP)) if grid is not None else 5
    formatted = 0
    for index, row in enumerate(rows):
        # 行高交给文字撑开（原模板样例行固定 1323 twips，导致每行都过高）
        trpr = row.find('w:trPr', NSMAP)
        if trpr is not None:
            for height in trpr.findall('w:trHeight', NSMAP):
                trpr.remove(height)
        if index == 0 or index < start_index:
            continue
        cells = row.findall('w:tc', NSMAP)
        if len(cells) < col_count:  # 已经合并过，跳过
            continue
        texts = [_cell_text(cell) for cell in cells]
        if not re.fullmatch(r'[一二三四五六七八九十]+', texts[0] or ''):
            continue
        if texts[2] or texts[3]:
            continue
        label = f"{texts[0]}、{texts[1]}".strip('、')
        # 用名称单元格的字体样式作基准，加粗
        rpr = None
        for run in cells[1].findall('.//w:r', NSMAP):
            found = run.find('w:rPr', NSMAP)
            if found is not None:
                rpr = deepcopy(found)
                break
        if rpr is None:
            rpr = etree.Element(W_NS + 'rPr')
        for old in rpr.findall('w:b', NSMAP):
            rpr.remove(old)
        etree.SubElement(rpr, W_NS + 'b')
        first = cells[0]
        tcpr = first.find('w:tcPr', NSMAP)
        if tcpr is None:
            tcpr = etree.Element(W_NS + 'tcPr')
            first.insert(0, tcpr)
        for old in tcpr.findall('w:gridSpan', NSMAP):
            tcpr.remove(old)
        span = etree.Element(W_NS + 'gridSpan')
        span.set(W_NS + 'val', str(col_count))
        _tcpr_put(tcpr, span)
        for cell in cells[1:]:
            row.remove(cell)
        for old in tcpr.findall('w:shd', NSMAP):
            tcpr.remove(old)
        shd = etree.Element(W_NS + 'shd')
        shd.set(W_NS + 'val', 'clear')
        shd.set(W_NS + 'color', 'auto')
        shd.set(W_NS + 'fill', 'D9D9D9')
        _tcpr_put(tcpr, shd)
        for child in list(first):
            if child is not tcpr:
                first.remove(child)
        paragraph = etree.SubElement(first, W_NS + 'p')
        ppr = etree.SubElement(paragraph, W_NS + 'pPr')
        spacing = etree.SubElement(ppr, W_NS + 'spacing')
        spacing.set(W_NS + 'before', '0')
        spacing.set(W_NS + 'after', '0')
        spacing.set(W_NS + 'line', '240')
        spacing.set(W_NS + 'lineRule', 'auto')
        align = etree.SubElement(ppr, W_NS + 'jc')
        align.set(W_NS + 'val', 'center')
        run = etree.SubElement(paragraph, W_NS + 'r')
        run.append(rpr)
        text = etree.SubElement(run, W_NS + 't')
        text.text = label
        formatted += 1
    return formatted


def replace_tablerow(body, key, rows_data, cell_keys=None):
    """Replace {{key}} prototype table row with N cloned rows.
    Each row_data is a dict mapping cell_key -> text value."""
    proto = find_table_row_containing(body, '{{' + key + '}}')
    if proto is None:
        print(f"  WARNING: tablerow placeholder '{{{{{key}}}}}' not found")
        return 0

    if not rows_data:
        proto.getparent().remove(proto)
        return 0

    parent = proto.getparent()
    idx = list(parent).index(proto)
    count = 0

    for i, row_data in enumerate(rows_data):
        clone = deepcopy(proto)
        for cell_key, cell_value in row_data.items():
            pattern = '{{' + cell_key + '}}'
            escaped = xml_escape(str(cell_value)) if cell_value is not None else ''
            for t in clone.findall('.//w:t', NSMAP):
                if t.text and pattern in t.text:
                    t.text = t.text.replace(pattern, escaped)

        if i == 0:
            parent[idx] = clone
        else:
            parent.insert(idx + i, clone)
        count += 1

    return count


XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def preserve_whitespace(body):
    """给首尾带空白的 <w:t> 补 xml:space="preserve"。

    OOXML 默认折叠 <w:t> 的首尾空白，不补这个属性，行首缩进（缩进式文本、
    简易结构图）在 Word 里会被压平。
    """
    count = 0
    for t in body.findall('.//w:t', NSMAP):
        if t.text and t.text != t.text.strip() and t.get(XML_SPACE) != 'preserve':
            t.set(XML_SPACE, 'preserve')
            count += 1
    return count


def remove_placeholder_paragraph(body, key):
    """整段删掉含 {{key}} 的段落（本次不使用该段落时调用，避免残留占位符或空行）。"""
    pattern = '{{' + key + '}}'
    removed = 0
    for p in list(body.findall('.//w:p', NSMAP)):
        text = ''.join(t.text or '' for t in p.findall('.//w:t', NSMAP))
        if pattern in text:
            p.getparent().remove(p)
            removed += 1
    return removed


def has_placeholder(body, key):
    """模板里是否存在 {{key}}（用于避免给不含该占位符的模板刷无谓警告）。"""
    pattern = '{{' + key + '}}'
    for t in body.findall('.//w:t', NSMAP):
        if t.text and pattern in t.text:
            return True
    return False


def remove_placeholder_rows(body, key):
    """删掉表格里剩余的占位符样例行。

    replace_tablerow 只把第一行原型替换成数据行，模板里若预备了多行样例行，
    其余几行会留下空占位符，必须整行删除，否则成品里多出几行空表格。
    """
    removed = 0
    for tr in list(body.findall('.//w:tr', NSMAP)):
        text = ''.join(t.text or '' for t in tr.findall('.//w:t', NSMAP))
        if '{{' + key + '}}' in text:
            tr.getparent().remove(tr)
            removed += 1
    return removed


def replace_conditional(body, key, has_data):
    """Remove {{#if key}}...{{/if key}} block if has_data is falsy.
    If has_data is truthy, remove the markers but keep content."""
    # Find marker paragraphs
    start_paras = []
    end_paras = []
    all_paras = list(body.findall('.//w:p', NSMAP))

    for p in all_paras:
        text = get_para_text(p)
        if '{{#if ' + key + '}}' in text:
            start_paras.append(p)
        if '{{/if ' + key + '}}' in text:
            end_paras.append(p)

    if not start_paras:
        return 0

    if has_data:
        # Remove only the marker text, keep content
        for p in start_paras + end_paras:
            for t in p.findall('.//w:t', NSMAP):
                if t.text:
                    t.text = t.text.replace('{{#if ' + key + '}}', '')
                    t.text = t.text.replace('{{/if ' + key + '}}', '')
                    t.text = t.text.strip()
            # Remove empty paragraphs that only had markers
            if get_para_text(p).strip() == '':
                p.getparent().remove(p)
    else:
        # Remove entire block between markers
        for p in start_paras:
            parent = p.getparent()
            # Remove from start marker through end marker
            si = list(parent).index(p)
            # Find matching end
            for ep in end_paras:
                if list(parent).index(ep) > si:
                    ei = list(parent).index(ep)
                    for i in range(ei, si - 1, -1):
                        parent.remove(parent[i])
                    break
            break

    return len(start_paras)


def cleanup_markers(body):
    """Remove any remaining {{marker}} patterns that weren't replaced."""
    marker_re = re.compile(r'\{\{[^}]+\}\}')
    for t in body.findall('.//w:t', NSMAP):
        if t.text and marker_re.search(t.text):
            remaining = marker_re.findall(t.text)
            print(f"  WARNING: leftover markers: {remaining}")
            t.text = marker_re.sub('', t.text).strip()


# ─── MAIN PIPELINE ────────────────────────────────────────────────

def fill(template_path, content_data, output_path):
    """Fill a .docx template with content and write output."""
    template_path = Path(template_path)
    output_path = Path(output_path)

    if not template_path.exists():
        print(f"ERROR: template not found: {template_path}")
        sys.exit(1)

    print(f"Template: {template_path.name}")
    print(f"Output:   {output_path.name}")

    # Step 1: Copy template to temp working dir
    work_dir = Path(tempfile.mkdtemp())
    tmpl_copy = work_dir / "template.docx"
    shutil.copy(template_path, tmpl_copy)

    # Step 2: Unpack
    unpacked_dir = work_dir / "unpacked"
    result = subprocess.run([
        "python3", str(DOCX_SKILL / "scripts/office/unpack.py"),
        str(tmpl_copy), str(unpacked_dir),
        "--merge-runs", "true"
    ], capture_output=True, text=True)
    if result.returncode != 0:
        print(f"ERROR unpacking: {result.stderr}")
        sys.exit(1)
    print(result.stdout.strip())

    # Step 3: Parse document.xml
    doc_xml_path = unpacked_dir / "word" / "document.xml"
    parser = etree.XMLParser(remove_blank_text=False)
    tree = etree.parse(str(doc_xml_path), parser)
    root = tree.getroot()
    body = get_body(root)
    if body is None:
        print("ERROR: no <w:body> found in document.xml")
        sys.exit(1)

    # Step 4: Run replacements based on content data
    _run_replacements(body, content_data)

    # Step 5: Cleanup any remaining markers
    cleanup_markers(body)

    # Step 5.5: 给首尾带空白的 <w:t> 补 xml:space="preserve"。
    # 缺这个属性 Word 会吃掉行首缩进（缩进式文本、简易结构图会被压平）。
    preserve_whitespace(body)

    # Step 6: Write modified XML
    tree.write(str(doc_xml_path), xml_declaration=True, encoding='UTF-8',
               standalone=True)

    # Step 6.5: Process header1.xml if it exists
    hdr_path = unpacked_dir / "word" / "header1.xml"
    if hdr_path.exists():
        hdr_tree = etree.parse(str(hdr_path), parser)
        hdr_root = hdr_tree.getroot()
        # Replace {{页眉左}}/{{页眉右}} 及 {{提交人}}/{{案号}} in header
        hdr_body = hdr_root  # <w:hdr> is the root, contains <w:p> directly
        header_left = content_data.get('header_left', '')
        header_right = content_data.get('header_right', '')
        if header_left:
            replace_simple(hdr_body, '页眉左', header_left)
        if header_right:
            replace_simple(hdr_body, '页眉右', header_right)
        # 模板页眉用「提交人：{{提交人}}\t{{案号}}」格式时，直接替换占位符
        if 'submitter' in content_data and content_data['submitter']:
            replace_simple(hdr_body, '提交人', str(content_data['submitter']))
        if 'case_no' in content_data and content_data['case_no']:
            replace_simple(hdr_body, '案号', str(content_data['case_no']))
        if 'case_type' in content_data and content_data['case_type']:
            replace_simple(hdr_body, '案由', str(content_data['case_type']))
        # 清 header 残留占位符（如诉前保全无案号）
        cleanup_markers(hdr_body)
        hdr_tree.write(str(hdr_path), xml_declaration=True, encoding='UTF-8',
                       standalone=True)

    # Step 7: Pack back to .docx
    result = subprocess.run([
        "python3", str(DOCX_SKILL / "scripts/office/pack.py"),
        str(unpacked_dir), str(output_path),
        "--original", str(template_path), "--validate", "false"
    ], capture_output=True, text=True)
    if result.returncode != 0:
        print(f"ERROR packing: {result.stderr}")
        sys.exit(1)
    print(result.stdout.strip())

    # Step 8: Validate
    result = subprocess.run([
        "python3", str(DOCX_SKILL / "scripts/office/validate.py"),
        str(output_path)
    ], capture_output=True, text=True)
    if result.returncode != 0:
        print(f"VALIDATION: {result.stdout.strip()}")
        if result.stderr:
            print(result.stderr.strip())
    else:
        print(result.stdout.strip())

    print(f"DONE: {output_path}")
    return output_path


def _chinese_digits(s):
    """Convert digit string to Chinese numerals (digit-by-digit, for years)."""
    MAP = {'0': '〇', '1': '一', '2': '二', '3': '三', '4': '四',
           '5': '五', '6': '六', '7': '七', '8': '八', '9': '九'}
    return ''.join(MAP.get(c, c) for c in s)

def _chinese_number(n):
    """Convert integer to Chinese numeral (proper form, for month/day)."""
    if not isinstance(n, int):
        n = int(n)
    if n <= 0:
        return ''
    if n <= 10:
        return ['', '一', '二', '三', '四', '五', '六', '七', '八', '九', '十'][n]
    if n < 20:
        return '十' + _chinese_number(n - 10)
    tens = n // 10
    ones = n % 10
    return _chinese_number(tens) + '十' + (_chinese_number(ones) if ones else '')

def _make_date(data):
    """Construct Chinese legal date (二〇二六年七月二十三日 format)."""
    if data.get('date'):
        return data['date']
    year = data.get('year')
    month = data.get('month')
    day = data.get('day')
    if not year:
        return ''
    result = _chinese_digits(str(year)) + '年'
    if month:
        result += _chinese_number(month) + '月'
    else:
        result += '    月'
    if day:
        result += _chinese_number(day) + '日'
    else:
        result += '    日'
    return result


def _run_replacements(body, data):
    """Execute replacement operations based on data dict.
    This is the central dispatch — extend for each document type."""
    doc_type = data.get('_doc_type', 'complaint')

    # Auto-construct date if not provided
    if 'date' not in data:
        data['date'] = _make_date(data)

    # ── Simple text replacements ──
    simple_keys = ['court', 'submitter', 'year', 'month', 'day',
                   'case_no', 'applicant', 'respondent', 'recipient',
                   'commitment', 'law_firm', 'lawyer', 'date',
                   'title', 'parties_info', 'intro', 'conclusion',
                   'property_info', 'guarantor',
                   'answer_intro', 'answer_conclusion',
                   'appeal_intro', 'appeal_conclusion',
                   'opinion_intro',
                   'cross_examiner', 'hearing_time', 'hearing_location',
                   'chief_judge', 'judge', 'clerk',
                   'filing_date', 'case_type',
                   'litigation_position', 'claims_summary',
                   'case_facts', 'case_focus', 'burden_of_proof',
                   'cross_exam_content', 'questioning_content',
                   'final_statement', 'relevant_laws',
                   'guarantee_info', 'objection_items',
                   'retrial_requests', 'preservation_requests']

    for k in simple_keys:
        if k in data:
            val = data[k]
            if val is None:
                val = ''
            elif not isinstance(val, str):
                val = str(val)
            replace_simple(body, k, val)

    # Map Chinese placeholder names to data keys
    simple_map = {
        '法院名称': data.get('court', ''),
        '案号': data.get('case_no', ''),
        '具状人': data.get('submitter', ''),
        '答辩人': data.get('submitter', ''),
        '上诉人': data.get('submitter', ''),
        '代理人': data.get('lawyer', ''),
        '日期': data.get('date', ''),
        '申请人': data.get('applicant', ''),
        '接受调查单位': data.get('recipient', ''),
        '申请人承诺': data.get('commitment', ''),
        '申请人身份': data.get('applicant_identity', ''),
        '申请人署名': data.get('applicant_sign', ''),
        '当事人信息': data.get('party_info', ''),
        '律所名称': data.get('law_firm', ''),
        '案由': data.get('case_type', ''),
        '提交人': data.get('submitter', ''),
        '提交时间': data.get('submitDate', data.get('date', '')),
        '标题': data.get('title', ''),
        '答辩引言': data.get('answer_intro', ''),
        '答辩结语': data.get('answer_conclusion', ''),
        '上诉引言': data.get('appeal_intro', ''),
        '上诉结语': data.get('appeal_conclusion', ''),
        '代理引言': data.get('opinion_intro', ''),
        '页眉左': data.get('header_left', ''),
        '页眉右': data.get('header_right', ''),
        # New template placeholders
        '质证人': data.get('cross_examiner', ''),
        '质证引言': data.get('cross_exam_intro', ''),
        '开庭时间': data.get('hearing_time', ''),
        '开庭地点': data.get('hearing_location', ''),
        '审判长': data.get('chief_judge', ''),
        '审判员': data.get('judge', ''),
        '书记员': data.get('clerk', ''),
        '立案日期': data.get('filing_date', ''),
        '诉讼地位': data.get('litigation_position', ''),
        '案由及诉讼请求': data.get('claims_summary', ''),
        '案件基本情况': data.get('case_facts', ''),
        '诉讼请求内容': data.get('claims_content', ''),
        '案件焦点': data.get('case_focus', ''),
        '举证责任': data.get('burden_of_proof', ''),
        '质证内容': data.get('cross_exam_content', ''),
        '发问内容': data.get('questioning_content', ''),
        '最后陈述': data.get('final_statement', ''),
        '相关法律规定': data.get('relevant_laws', ''),
        '担保情况': data.get('guarantee_info', ''),
        '异议事项': data.get('objection_items', ''),
        '再审引言': data.get('retrialIntro', ''),
    }
    for key, val in simple_map.items():
        if val is not None:
            replace_simple(body, key, str(val) if val else '')

    # ── Multi-paragraph replacements ──
    multipara_map = {
        '原告信息': data.get('plaintiffs'),
        '被告信息': data.get('defendants'),
        '第三人信息': data.get('thirdParties'),
        '答辩人信息': data.get('answerParties'),
        '上诉人信息': data.get('appellants'),
        '被上诉人信息': data.get('appellees'),
        '诉讼请求': data.get('claims'),
        '上诉请求': data.get('appealRequests'),
        '事实与理由': data.get('factsReasons'),
        '答辩意见': data.get('defenseArgs'),
        '代理意见': data.get('opinionArgs'),
        '申请事项': data.get('request'),
        '申请执行请求': data.get('executionRequests'),
        '附件': data.get('attachments'),
        '质证意见内容': data.get('evidenceGroups'),
        '撤诉理由': data.get('reasons'),
        '保全事项': data.get('preservationRequests'),
        '财产线索': data.get('propertyLeads'),
        '请求事项': data.get('objectionRequests'),
        '异议人信息': data.get('objectorInfo'),
        '被异议人信息': data.get('opposedInfo'),
        '再审申请人信息': data.get('retrialApplicantInfo'),
        '再审被申请人信息': data.get('retrialRespondentInfo'),
        '再审请求': data.get('retrialRequests'),
        '调查事项': data.get('investigationItems'),
        # New template multi-para placeholders
        '申请人信息': data.get('applicantInfo'),
        '被申请人信息': data.get('respondentInfo'),
    }
    for key, values in multipara_map.items():
        if values is not None:
            # Check if values are strings (simple list) or dicts (complex)
            if values and isinstance(values[0], dict) if values else False:
                replace_multipara(body, key, values)
            elif values is not None:
                replace_multipara(body, key, values)

    # ── Conditional sections ──
    conditional_map = {
        '第三人': data.get('thirdParties'),
    }
    for key, val in conditional_map.items():
        replace_conditional(body, key, bool(val))

    # ── Sections (structured blocks) ──
    # 一份文书可以有多个彼此独立的可变节区块，各用各的 key：
    # {{#焦点}}…{{/焦点}}、{{#证据组}}…{{/证据组}} 等，互不干扰、节数不限。
    # 用 `in data` 而不是真值判断：显式传空数组 = 本件不要这一段，必须把原型块删掉
    # （只判真值的话空数组会被跳过，占位符字面残留到成品上）。
    for section_key in ('sections', '诉请答辩', '背景', '焦点', '证据组', '举证策略',
                        '质证', '发问', '问答', '陈述', '依据', '清单'):
        if section_key in data and has_placeholder(body, '#' + section_key):
            replace_sections(body, section_key, data[section_key] or [])

    # ── 开庭提纲：当事人表（序号/名称/角色/答辩状态/代理情况）──
    # 行数随当事人数量增减，模板只留一行原型。
    if data.get('partyRows') and has_placeholder(body, '被告名称'):
        replace_tablerow(body, '序号', data['partyRows'])
        remove_placeholder_rows(body, '序号')

    # ── 开庭提纲：核心事实时间线（时间/事件/证据）──
    if data.get('timeline') and has_placeholder(body, '事实事件'):
        replace_tablerow(body, '时间', data['timeline'])
        remove_placeholder_rows(body, '时间')

    # ── 法律审查报告：对照表（事项/两份文件各自的约定/冲突性质）──
    # 行数随条目增减，模板只留一行原型。新增通道，不影响既有模板。
    if data.get('conflictRows') and has_placeholder(body, '冲突事项'):
        replace_tablerow(body, '冲突事项', data['conflictRows'])
        remove_placeholder_rows(body, '冲突事项')

    # ── 质证意见：逐项证据表格（序号/证据名称/真实性/合法性/关联性/质证意见）──
    # 必须先于下面的「证据目录」表格通道执行：两者都用 {{序号}} 作行原型，
    # 谁先跑谁把样例行吃掉，跑错顺序会把证据目录的数据填进质证意见的表。
    if data.get('crossExamRows') and has_placeholder(body, '真实性'):
        replace_tablerow(body, '序号', data['crossExamRows'])
        # 模板里预备用多行样例行时，多余的占位符行整行删掉
        remove_placeholder_rows(body, '序号')

    # ── Table rows（证据目录：分组 + 证据行）──
    if 'evidenceGroups' in data and data['evidenceGroups'] and has_placeholder(body, '证明目的'):
        # 先定位模板行与表格，填完后按「证明内容」相同与否做纵向合并。
        proto = find_table_row_containing(body, '{{证明目的}}')
        table = proto.getparent() if proto is not None else None
        # 注意：tbl 的第一层子元素还有 tblPr/tblGrid，不能用 list(table).index，
        # 必须按 <w:tr> 列表里的位置算行号。
        start_index = next((i for i, tr in enumerate(table.findall('w:tr', NSMAP)) if tr is proto), 0) if table is not None else 0
        # Flatten evidence groups into rows
        all_rows = []
        group_labels = '一二三四五六七八九十'
        for group_index, group in enumerate(data['evidenceGroups']):
            group_name = group.get('group_name', '')
            items = group.get('items', [])
            # 分组行：序号列放中文序号（模板没有「分组名称」列），证据名称列放组名。
            label = group_labels[group_index] if group_index < len(group_labels) else str(group_index + 1)
            all_rows.append({'序号': label, '证据名称': group_name,
                             '证明目的': '', '页码': '', '备注': ''})
            for item in items:
                all_rows.append({
                    '序号': item.get('seq', ''),
                    '证据名称': item.get('name', ''),
                    '证明目的': item.get('purpose', ''),
                    '页码': item.get('pages', ''),
                    '备注': item.get('note', ''),
                })
        replace_tablerow(body, '序号', all_rows)
        if table is not None:
            table_rows = table.findall('w:tr', NSMAP)
            header_cells = table_rows[0].findall('w:tc', NSMAP) if table_rows else []
            proof_col = next((i for i, tc in enumerate(header_cells) if '证明内容' in _cell_text(tc)), None)
            if proof_col is not None:
                merge_same_text_rows(table, start_index, proof_col)
            format_evidence_table(table, start_index)

    # ── 律师函：正文三段（案件事实 / 法律分析 / 催告事项）──
    for template_key, data_key in [('案件事实', 'caseFacts'), ('法律分析', 'legalAnalysis'), ('催告事项', 'demandItems')]:
        values = data.get(data_key)
        if values and has_placeholder(body, template_key):
            replace_multipara(body, template_key, values if isinstance(values, list) else [values])

    # ── 民事代理词：可选段落 + 可变节数的代理意见 ──
    # 某个段落本次不用时（如无「焦点归纳」），必须整段删掉，
    # 否则成品里会残留 {{焦点归纳}} 字样或空段落。
    for template_key, data_key in [('引言', 'opinion_intro'), ('焦点归纳', 'case_focus'),
                                   ('基本事实', 'case_facts'), ('结论', 'conclusion')]:
        value = data.get(data_key)
        if not has_placeholder(body, template_key):
            continue
        if not value:
            remove_placeholder_paragraph(body, template_key)
        elif '\n' in str(value):
            # 值里带换行时拆成多段；直接塞进一个 <w:t>，Word 里不会换行。
            replace_multipara(body, template_key,
                              [ln for ln in str(value).split('\n') if ln.strip()])
        else:
            replace_simple(body, template_key, value)
    sections = data.get('opinionSections') or []
    if not sections and data.get('opinionArgs'):
        sections = [{'content': item} for item in data['opinionArgs']]

    if sections and has_placeholder(body, '#sections'):
        # 新式模板：{{#sections}} 原型块，节数不限（2026-09-20 约定：
        # 所有模板必须可变节数/可变行数，不能固定几节）。旧模板的
        # 代理意见1/2/3 写法给第 4 节起会静默丢弃，已弃用。
        normalized = []
        for section in sections:
            if isinstance(section, str):
                section = {'content': section}
            content = section.get('content')
            if content is None:
                content = []
            normalized.append({
                'heading': section.get('title', '') or section.get('heading', ''),
                'paragraphs': content if isinstance(content, list) else [content],
            })
        replace_sections(body, 'sections', normalized)
    else:
        for index, section in enumerate(sections, start=1):
            if isinstance(section, str):
                section = {'content': section}
            if section.get('title') and has_placeholder(body, f'代理意见{index}标题'):
                replace_simple(body, f'代理意见{index}标题', section['title'])
            content = section.get('content')
            if content and has_placeholder(body, f'代理意见{index}内容'):
                replace_multipara(body, f'代理意见{index}内容',
                                  content if isinstance(content, list) else [content])

    # ── 兜底：模板里任何 {{名}}，只要 data 里有同名键就直接填 ──
    # 前面的 simple_map 只认白名单里的英文键；中文占位符（如 {{案件名称}}、
    # {{法院地址}}）不在白名单里就会残留。这里按名字直接对号入座，
    # 值必须是标量（列表/字典交由各自的 multipara / sections 通道处理）。
    fallback = 0
    for t in body.findall('.//w:t', NSMAP):
        if not t.text or '{{' not in t.text:
            continue

        def _sub(match):
            nonlocal fallback
            name = match.group(1)
            value = data.get(name)
            if value is None or isinstance(value, (dict, list)):
                return match.group(0)
            fallback += 1
            return xml_escape(str(value))

        t.text = re.sub(r'\{\{([^}#/][^}]*)\}\}', _sub, t.text)
    if fallback:
        print(f"  按中文占位符名直填 {fallback} 处")

    # ── Multi-paragraph structured replacements ──
    if 'parties' in data and data['parties']:
        replace_multipara(body, '当事人信息', data['parties'])

    if 'appealReasons' in data and data['appealReasons']:
        # 支持两种格式：{heading, paragraphs} dict 数组，或 flat 字符串数组
        # （2026-08-11 修复：原 multipara_map 先处理 dict 清空占位符，导致此处找不到）
        reasons = data['appealReasons']
        if isinstance(reasons[0], dict):
            flat = []
            for section in reasons:
                if 'heading' in section:
                    flat.append(section['heading'])
                for p in section.get('paragraphs', []):
                    flat.append(p)
        else:
            flat = reasons
        replace_multipara(body, '上诉理由', flat)

    if 'factsReasons' in data and data['factsReasons']:
        # Already handled above
        pass


# ─── CLI ───────────────────────────────────────────────────────────

if __name__ == '__main__':
    if len(sys.argv) < 4:
        print("Usage: python3 fill.py <template.docx> <content.json> <output.docx>")
        print("  template.docx: path to template with {{placeholders}}")
        print("  content.json:  JSON with data for placeholders")
        print("  output.docx:   path to write filled document")
        sys.exit(1)

    template = sys.argv[1]
    content = sys.argv[2]
    output = sys.argv[3]

    with open(content, 'r', encoding='utf-8') as f:
        data = json.load(f)

    fill(template, data, output)
