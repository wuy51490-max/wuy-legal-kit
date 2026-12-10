#!/usr/bin/env python3
"""格式核验：拿一份生成的 docx，看它有没有守住模板的版式。

用法：python3 check_format.py <成品.docx> [模板.docx]

给了模板就逐项比对版式（页边距／字体／字号／行距／缩进／页眉），并检查占位符是否清零；
不给模板则只做自检（占位符、正文长度、字体行距是否存在）。
末尾另附一节「格式规范对照」，把 legal-document-format-spec.md 的锁定值与模板实际值并列，
两者不一致时只提示、不判定——规范与模板谁为准由承办律师定。

只读，不改任何文件。
"""
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path

# legal-document-format-spec.md 锁定的参数（仅作对照提示）
SPEC_MARGIN = {'top': 1440, 'bottom': 1440, 'left': 1800, 'right': 1800}
SPEC_BODY_SZ = 24        # 正文 小四
SPEC_TITLE_SZ = 44       # 大标题 二号
SPEC_LINE = 360          # 1.5 倍行距
SPEC_FIRST_LINE = 480    # 首行缩进 2 字符
MARGIN_TOLERANCE = 10    # twips，模板里 left/right 写 1803、header 写 850 属换算尾数


def xml_of(path, part='word/document.xml'):
    with zipfile.ZipFile(path) as z:
        if part not in z.namelist():
            return ''
        return z.read(part).decode('utf8', errors='ignore')


def attrs_of(tag_text):
    return {k.split(':')[-1]: v for k, v in re.findall(r'([\w:]+)="([^"]*)"', tag_text)}


def margins(xml):
    m = re.search(r'<w:pgMar[^>]*>', xml)
    return attrs_of(m.group(0)) if m else {}


def fonts(xml):
    return Counter(re.findall(r'w:eastAsia="([^"]+)"', xml))


def sizes(xml):
    return Counter(re.findall(r'<w:sz w:val="(\d+)"', xml))


def lines(xml):
    return Counter(re.findall(r'w:line="(\d+)"', xml))


def text_of(xml):
    return re.sub(r'<[^>]+>', '', xml).strip()


def check(path, template=None):
    body = xml_of(path)
    rows = []

    leftover = sorted(set(re.findall(r'\{\{[^}]+\}\}', body)))
    rows.append((f'占位符残留', '0', str(len(leftover)), not leftover))
    if leftover:
        rows.append(('残留内容', '—', '、'.join(leftover[:8]), False))
    rows.append(('页眉', '有', '有' if xml_of(path, 'word/header1.xml') else '无', bool(xml_of(path, 'word/header1.xml'))))
    body_text = text_of(body)
    rows.append(('正文长度', '>200 字', f'{len(body_text)} 字', len(body_text) > 200))
    # 字体以模板自身为准：律所各份文书字体不统一（起诉状宋体、代理词仿宋、律师函楷体），不能一刀切
    want_font = fonts(xml_of(template)).most_common(1)[0][0] if template and fonts(xml_of(template)) else '宋体'
    got_font = fonts(body).most_common(1)[0][0] if fonts(body) else '—'
    rows.append((f'中文正文字体', want_font, got_font, got_font == want_font))
    # 行距同样以模板为准（表格行与正文行距可以不同，成品因新增表格行而改变最常见值属正常）
    want_line = lines(xml_of(template)).most_common(1)[0][0] if template and lines(xml_of(template)) else str(SPEC_LINE)
    got_line = lines(body).most_common(1)[0][0] if lines(body) else '—'
    rows.append(('行距（最常见）', want_line, got_line, got_line == want_line))

    if template:
        tpl = xml_of(template)
        tm, gm = margins(tpl), margins(body)
        for key in sorted(SPEC_MARGIN):
            want, got = tm.get(key), gm.get(key)
            ok = want is not None and got is not None and abs(int(got) - int(want)) <= MARGIN_TOLERANCE
            rows.append((f'页边距 {key}', want or '—', got or '—', ok))
        tf, gf = fonts(tpl), fonts(body)
        lost_fonts = sorted(set(tf) - set(gf))
        rows.append(('模板字体是否都在', '都在', '缺 ' + '、'.join(lost_fonts) if lost_fonts else '都在', not lost_fonts))
        tl, gl = set(lines(tpl)), set(lines(body))
        lost_lines = sorted(tl - gl)
        rows.append(('模板行距是否都在', '都在', '缺 ' + '、'.join(lost_lines) if lost_lines else '都在', not lost_lines))
        new_sizes = sorted(set(sizes(body)) - set(sizes(tpl)))
        rows.append(('新增字号（成品多出来的）', '无', '、'.join(new_sizes) if new_sizes else '无', not new_sizes))
        indent = f'w:firstLine="{SPEC_FIRST_LINE}"' in body
        tpl_indent = f'w:firstLine="{SPEC_FIRST_LINE}"' in tpl
        rows.append(('首行缩进 2 字符', '有' if tpl_indent else '模板无', '有' if indent else '无', indent == tpl_indent))

    print(f'\n核验对象：{Path(path).name}' + (f'（对照模板：{Path(template).name}）' if template else ''))
    width = max(len(str(r[0])) for r in rows) + 2
    print(f"{'项目'.ljust(width)}{'期望'.ljust(16)}{'实际'.ljust(22)}结论")
    print('-' * (width + 50))
    for name, want, got, ok in rows:
        print(f"{str(name).ljust(width)}{str(want).ljust(16)}{str(got).ljust(22)}{'通过' if ok else '不符'}")
    bad = [r for r in rows if not r[3]]
    print('-' * (width + 50))
    print(f'共 {len(rows)} 项，通过 {len(rows) - len(bad)}，不符 {len(bad)}')

    # 规范与模板的差异：只提示，不判定
    if template:
        tpl = xml_of(template)
        tm, ts, tl = margins(tpl), sizes(tpl), lines(tpl)
        print('\n格式规范对照（规范值 vs 模板实际值，不一致只提示）')
        for key, want in SPEC_MARGIN.items():
            got = tm.get(key)
            if got and abs(int(got) - want) > MARGIN_TOLERANCE:
                print(f'  页边距 {key}：规范 {want}，模板 {got}')
        if ts and SPEC_BODY_SZ not in {int(k) for k in ts}:
            print(f'  正文字号：规范 {SPEC_BODY_SZ}（小四），模板最常见 {ts.most_common(1)[0][0]}')
        if SPEC_LINE not in {int(k) for k in tl} and tl:
            print(f'  行距：规范 {SPEC_LINE}，模板最常见 {tl.most_common(1)[0][0]}')
    return 1 if bad else 0


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    tpl = sys.argv[2] if len(sys.argv) > 2 else None
    sys.exit(check(sys.argv[1], tpl))
