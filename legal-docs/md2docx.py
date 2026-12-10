#!/usr/bin/env python3
"""md2docx —— 法律文书 md 源 → docx 的唯一转换入口。

用法：
    python3 md2docx.py <源.md> <模板名> <输出.docx>            # 段落型文书
    python3 md2docx.py <源.md> <模板名> <输出.docx> --cross   # 质证意见（逐项证据表）
    python3 md2docx.py <源.md> <模板名> <输出.docx> --evidence # 证据目录（分组表）
    python3 md2docx.py <源.md> --check                        # 只审计，不转换

它替掉以前"每份文书手写一个一次性转换脚本"的做法，把三件容易出错的事做掉：

1. 审计：md 里若出现代码块（ASCII 图）、正文表格、行首列表符号，先拦下来，
   不让它们原样漏进 Word（代码块在仿宋下是方框乱码，表格会拼成读不通的一句，
   列表符号会变成段首裸横线）。代码块直接拒绝；列表符号自动去掉。
2. 规范化：行内 ** 记号、行首 -/* 一律清掉；落款行交给模板。
3. 自查：成品出来后扫一遍段落文本，残留占位符、裸符号、制表符一律报错。

核验块（本工具不产生法律内容，仅登记其校验的条文来源）
法条核验: 民事诉讼法(2023修正)第67条 | 北大法宝 https://pkulaw.com/chl/55ada7bc4fc9d8ccbdfb.html | 2026-09-20
"""
import argparse
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

BASE = Path(__file__).resolve().parent
FILL = BASE / 'fill.py'
TEMPLATES = BASE / 'templates'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
W = '{%s}' % NS['w']

# 正文里不允许出现的字样（转进 Word 会变形）
JUNK_CHARS = '├└│─┌┐┘┴┬'
# 落款行：由模板固定，正文里出现就丢掉
SIGN_OFF = re.compile(r'^(此致|上诉人：|被上诉人：|答辩人：|原告：|被告：|申请人：|质证人：|'
                      r'委托诉讼代理人：|代理人：|具状人：|二〇[〇一二三四五六七八九]+年|'
                      r'[一-龥]{2,}人民法院$)')


def strip_md(line: str) -> str:
    """去掉行内 markdown 记号与行首列表符号。"""
    line = re.sub(r'^#+\s*', '', line.strip())
    line = re.sub(r'^[-*+]\s+', '', line)     # 去掉无序列表符号；有序编号「1.」保留
    return line.replace('**', '').replace('`', '')


def audit(md_text: str, table_ok: bool = False):
    """返回 (errors, warnings)。errors 非空时拒绝转换。

    table_ok=True 用于 --cross / --evidence 模式：这两种文书的表格本身就是
    md 的正式载体，会走表格通道填进 Word 真表格，不算"正文表格"。
    """
    errors, warnings = [], []
    in_fence = False
    for n, raw in enumerate(md_text.split('\n'), 1):
        s = raw.strip()
        if s.startswith('```'):
            in_fence = not in_fence
            errors.append((n, '代码块', 'ASCII 图/结构图在 Word 里会变成方框乱码，请改成正文叙述'))
            continue
        if in_fence:
            continue
        if s.startswith('|') and not table_ok:
            errors.append((n, '正文表格', '表格会被拼成读不通的一句；请改成正文分句，或改用 --cross/--evidence 模式'))
        if re.match(r'^[-*+]\s+\S', s):
            warnings.append((n, '列表符号', '行首「-」会变成段首裸横线，已自动去掉'))
    return errors, warnings


def report_audit(md_path: Path, table_ok: bool = False):
    text = re.sub(r'<!--.*?-->', '', md_path.read_text(encoding='utf8'), flags=re.S)
    errors, warnings = audit(text, table_ok)
    for n, kind, why in errors:
        print(f'  ✗ L{n} [{kind}] {why}')
    for n, kind, why in warnings:
        print(f'  ! L{n} [{kind}] {why}')
    return errors, warnings


def para_blocks(md_path: Path):
    """把 md 解析成 (当事人行, 引言, [(节标题, [段落]), ...])。

    结构约定：
      **字段**：值            → 当事人/抬头信息
      正文第一段（"…如下："） → 引言
      ## 标题                 → 节
      其他非空行              → 段落
    """
    text = re.sub(r'<!--.*?-->', '', md_path.read_text(encoding='utf8'), flags=re.S)
    parties, intro, sections = [], None, []
    current = None
    in_fence = False
    for raw in text.split('\n'):
        s = raw.strip()
        if s.startswith('```'):
            in_fence = not in_fence
            continue
        if in_fence or not s or s == '---':
            continue
        if s.startswith('# '):
            continue
        if re.match(r'^\*\*[^*]+：?\*\*：', s) or re.match(r'^\*\*[^*]+\*\*：', s):
            body = strip_md(s)
            if SIGN_OFF.match(body) or body.endswith('人民法院'):
                continue
            parties.append(body)
            continue
        if s.startswith('## '):
            current = (strip_md(s), [])
            sections.append(current)
            continue
        body = strip_md(s)
        if SIGN_OFF.match(body):
            continue
        if current is None:
            if intro is None and body.endswith(('：', ':')):
                intro = body
            elif intro is None:
                intro = body
            continue
        current[1].append(body)
    return parties, intro, sections


def table_rows(md_path: Path):
    """读 md 里的表格块，返回 [[cell, ...], ...]（跳过分隔行与表头外的空行）。"""
    text = re.sub(r'<!--.*?-->', '', md_path.read_text(encoding='utf8'), flags=re.S)
    blocks, buf = [], []
    for raw in text.split('\n'):
        s = raw.strip()
        if s.startswith('|'):
            buf.append(s)
        elif buf:
            blocks.append(buf)
            buf = []
    if buf:
        blocks.append(buf)
    out = []
    for block in blocks:
        rows = []
        for line in block:
            cells = [c.strip().replace('**', '') for c in line.strip('|').split('|')]
            if all(re.fullmatch(r':?-{2,}:?', c) for c in cells if c):
                continue
            rows.append(cells)
        out.append(rows)
    return out


def build_content(md_path: Path, template_key: str, mode: str):
    if mode == 'cross':
        rows = []
        for block in table_rows(md_path):
            if len(block) < 2:
                continue
            header = block[0]
            if '序号' not in ''.join(header):
                continue
            for r in block[1:]:
                if len(r) < 6:
                    continue
                rows.append(dict(zip(['序号', '证据名称', '真实性', '合法性', '关联性', '质证意见'], r[:6])))
        # 表格之后的文字（如「综合质证意见」）走可变节数块，节数不限。
        # 只收表格之后的内容——表格之前是抬头字段（案号/案由/质证人），不是节。
        text = re.sub(r'<!--.*?-->', '', md_path.read_text(encoding='utf8'), flags=re.S)
        sections, current, seen_table = [], None, False
        for raw in text.split('\n'):
            s = raw.strip()
            if s.startswith('|'):
                seen_table = True
                continue
            if not seen_table or not s or s == '---' or s.startswith('# ') or s.startswith('```'):
                continue
            m = re.match(r'^\*\*(.+?)\*\*[：:]\s*(.*)$', s)
            if m and not SIGN_OFF.match(m.group(1)):
                current = {'heading': m.group(1), 'paragraphs': [m.group(2).replace('**', '')]}
                sections.append(current)
                continue
            body_line = strip_md(s)
            if SIGN_OFF.match(body_line) or body_line.endswith('人民法院'):
                continue
            if current is None:
                current = {'heading': '', 'paragraphs': []}
                sections.append(current)
            current['paragraphs'].append(body_line)
        return {'cross_exam_intro': '被告就原告提交的下列证据发表质证意见如下：',
                'crossExamRows': rows, 'sections': sections,
                'court': '', 'date': '', 'case_no': '', 'submitter': ''}

    if mode == 'evidence':
        # 证据目录：md 表格 → evidenceGroups（分组行 + 证据行）。
        # 分组行特征：序号是「一、二、三…」且证明内容/页码为空。
        groups, meta = [], {}
        text = re.sub(r'<!--.*?-->', '', md_path.read_text(encoding='utf8'), flags=re.S)
        for line in text.split('\n'):
            m = re.match(r'^(提交人|代理人|提交时间|案号|案由)[：:]\s*(.+)$', line.strip())
            if m:
                meta[m.group(1)] = m.group(2).strip()
        for block in table_rows(md_path):
            if not block:
                continue
            if '序号' not in ''.join(block[0]):
                continue
            current = None
            for row in block[1:]:
                if len(row) < 4:
                    continue
                seq, name, purpose, pages = [cell.strip() for cell in row[:4]]
                note = row[4].strip() if len(row) > 4 else ''
                if re.fullmatch(r'[一二三四五六七八九十]+', seq) and name and not purpose and not pages:
                    current = {'group_name': name, 'items': []}
                    groups.append(current)
                    continue
                if current is None:
                    current = {'group_name': '', 'items': []}
                    groups.append(current)
                current['items'].append({'seq': seq, 'name': name, 'purpose': purpose, 'pages': pages, 'note': note})
        return {'evidenceGroups': groups,
                '提交人': meta.get('提交人', ''), '代理人': meta.get('代理人', ''),
                'lawyer': meta.get('代理人', ''), '提交时间': meta.get('提交时间', ''),
                'case_type': meta.get('案由', ''), '案由': meta.get('案由', ''),
                'case_no': meta.get('案号', ''), '案号': meta.get('案号', ''),
                'court': '', 'date': '', 'submitter': meta.get('提交人', '')}

    parties, intro, sections = para_blocks(md_path)
    if not sections:
        raise SystemExit('✗ md 里没有 ## 小节，无法编排文书结构')
    if template_key == '民事代理词':
        body = sections[-1][1] if sections and sections[-1][0] == '结论' else []
        return {'opinion_intro': intro, 'case_focus': '', 'case_facts': '',
                'opinionSections': [{'title': t, 'content': ps} for t, ps in sections
                                    if t != '结论'],
                'conclusion': '\n'.join(body), 'court': '', 'law_firm': '', 'date': '',
                'case_no': '', 'submitter': ''}
    # 段落型默认：当事人 + 引言 + 全部小节 = 正文
    flat = []
    for title, paras in sections:
        flat.append(title)
        flat.extend(paras)
    return {'answerParties': parties, 'answer_intro': intro or '',
            'defenseArgs': flat, 'answer_conclusion': '', 'court': '', 'date': '',
            'case_no': '', 'submitter': ''}


def self_check(docx_path: Path):
    """成品自查：残留占位符、裸符号、制表符。"""
    with zipfile.ZipFile(docx_path) as z:
        xml = z.read('word/document.xml').decode('utf8')
    texts = re.findall(r'<w:t[^>]*>([^<]*)</w:t>', xml)
    problems = []
    left = [t for t in texts if '{{' in t]
    if left:
        problems.append(f'残留占位符 {len(left)} 处: {left[:3]}')
    junk = [t for t in texts if any(c in t for c in JUNK_CHARS)]
    if junk:
        problems.append(f'制表符/结构图字符 {len(junk)} 处: {junk[:2]}')
    bare = [t for t in texts if re.match(r'^\s*[-*+|]{1,2}\s*\S', t)]
    if bare:
        problems.append(f'段首裸符号 {len(bare)} 处: {bare[:3]}')
    return problems


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('md')
    ap.add_argument('template', nargs='?')
    ap.add_argument('out', nargs='?')
    ap.add_argument('--check', action='store_true', help='只审计 md，不转换')
    ap.add_argument('--cross', action='store_true', help='质证意见模式（逐项证据表）')
    ap.add_argument('--evidence', action='store_true', help='证据目录模式（分组表）')
    ap.add_argument('--court', default='', help='法院名称（落款处）')
    ap.add_argument('--case-no', default='', help='案号（页眉）')
    ap.add_argument('--submitter', default='', help='提交人/具状人（页眉）')
    ap.add_argument('--law-firm', default='', help='律所名称')
    ap.add_argument('--date', default='', help='落款日期，如 二〇二六年九月二十一日')
    ap.add_argument('--intro', default=None, help='覆盖引言（段落型）')
    args = ap.parse_args()

    md_path = Path(args.md)
    if not md_path.exists():
        raise SystemExit(f'✗ 找不到 {md_path}')

    table_ok = args.cross or args.evidence
    print(f'审计 {md_path.name}')
    errors, warnings = report_audit(md_path, table_ok)
    if errors:
        raise SystemExit('✗ md 里有会变形的写法，先在 md 里改成正文再转换（未生成任何文件）')
    if args.check:
        print('✓ 审计通过（未转换）')
        return

    if not args.template or not args.out:
        raise SystemExit('✗ 需要 <模板名> 与 <输出.docx>')

    template = TEMPLATES / (args.template if args.template.endswith('.docx') else args.template + '.docx')
    if not template.exists():
        raise SystemExit(f'✗ 模板不存在：{template}')

    mode = 'cross' if args.cross else ('evidence' if args.evidence else 'para')
    content = build_content(md_path, template.stem, mode)
    if args.intro is not None:
        content['opinion_intro' if 'opinion_intro' in content else 'answer_intro'] = args.intro
    for key, value in [('court', args.court), ('case_no', args.case_no),
                       ('submitter', args.submitter), ('law_firm', args.law_firm),
                       ('date', args.date)]:
        if value:
            content[key] = value
    missing = [k for k in ('court', 'date', 'case_no', 'submitter', 'law_firm')
               if k in content and not content[k]]
    if missing:
        print(f'  ! 以下元数据为空：{"、".join(missing)}（模板里若有对应占位符会残留）')

    with tempfile.TemporaryDirectory() as tmp:
        data_path = Path(tmp) / 'content.json'
        data_path.write_text(json.dumps(content, ensure_ascii=False, indent=1), encoding='utf8')
        out_path = Path(args.out)
        r = subprocess.run([sys.executable, str(FILL), str(template), str(data_path), str(out_path)],
                           capture_output=True, text=True)
        tail = [ln for ln in r.stdout.split('\n') if 'leftover' in ln or 'WARNING' in ln]
        for ln in tail:
            print('  !', ln.strip())
        if not out_path.exists():
            print(r.stdout[-800:])
            raise SystemExit('✗ 生成失败')

    problems = self_check(out_path)
    if problems:
        print('✗ 成品自查不通过：')
        for p in problems:
            print('   ', p)
        raise SystemExit(1)
    print(f'✓ 已生成 {out_path}（成品自查通过：无残留占位符、无裸符号、无制表符）')


if __name__ == '__main__':
    main()
