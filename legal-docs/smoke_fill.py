#!/usr/bin/env python3
"""模板体检：把 templates/ 下每份文书模板用 fill.py 实际填一遍，看能不能生成。

检查四件事：
1. 能生成 docx、且正文不是空的
2. 没有残留占位符（fill.py 会打 "WARNING: leftover markers"）
3. 中文字体守住（w:eastAsia 仍在）
4. 行距守住（模板有的 w:line 值在成品里仍在）

只读模板、只往临时目录写，不碰任何原始材料。
用法：python3 smoke_fill.py [--keep]
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

BASE = Path(__file__).resolve().parent
TEMPLATES = BASE / 'templates'
FILL = BASE / 'fill.py'

# 需要列表值的 data key（fill.py 的 multipara / table / sections 通道）
LIST_KEYS = {
    'plaintiffs', 'defendants', 'thirdParties', 'answerParties', 'appellants', 'appellees',
    'claims', 'appealRequests', 'factsReasons', 'defenseArgs', 'opinionArgs', 'request',
    'executionRequests', 'attachments', 'reasons', 'preservationRequests', 'propertyLeads',
    'objectionRequests', 'objectorInfo', 'opposedInfo', 'retrialApplicantInfo',
    'retrialRespondentInfo', 'retrialRequests', 'investigationItems', 'applicantInfo',
    'respondentInfo', 'appealReasons', 'parties', 'opinionSections', 'crossExamRows',
    'caseFacts', 'legalAnalysis', 'demandItems',
}


def placeholders(path):
    """模板里所有 {{占位符}}，含页眉页脚。"""
    keys = set()
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith('word/') and name.endswith('.xml'):
                text = z.read(name).decode('utf8', errors='ignore')
                keys.update(re.findall(r'\{\{([^}#/][^}]*)\}\}', text))
    return keys


def dummy_data(fill_source):
    """按 fill.py 实际读的 data key 造一份全字段样张，值是中文占位内容。"""
    keys = set(re.findall(r"data\.get\('([^']+)'\)", fill_source))
    keys |= set(re.findall(r"data\['([^']+)'\]", fill_source))
    keys -= {'_doc_type'}
    data = {}
    for key in sorted(keys):
        if key in LIST_KEYS:
            data[key] = [f'{key}样张一', f'{key}样张二']
        else:
            data[key] = f'{key}样张'
    # 结构化字段按 fill.py 期望的形状给
    data['plaintiffs'] = ['原告：张三，男，1980年1月1日出生，住广州市越秀区。']
    data['defendants'] = ['被告：李四，男，1982年2月2日出生，住广州市天河区。']
    data['claims'] = ['一、判令被告腾空并交还涉案场地；', '二、本案诉讼费由被告负担。']
    data['factsReasons'] = ['原被告双方于2020年签订合同，被告到期未履行。', '原告多次催告无果。']
    data['opinionArgs'] = ['一、被告的占有使用与规划用途不符。', '二、一审认定事实清楚、适用法律正确。']
    data['defenseArgs'] = ['一、原告主体不适格。', '二、被告不存在侵权行为。']
    data['appealRequests'] = ['一、撤销一审判决第一项；', '二、改判驳回被上诉人全部诉讼请求。']
    data['appealReasons'] = [{'heading': '一、原审认定事实错误', 'paragraphs': ['原审混淆了规划功能与物权归属。']}]
    data['reasons'] = ['双方已达成和解，申请人不再继续诉讼。']
    data['request'] = ['请求依法采取保全措施。']
    data['executionRequests'] = ['请求强制执行生效判决第一项。']
    data['preservationRequests'] = ['查封被申请人名下房产一处。']
    data['propertyLeads'] = ['被申请人名下位于广州市越秀区房产一处。']
    data['objectionRequests'] = ['请求撤销执行裁定。']
    data['retrialRequests'] = ['请求再审本案。']
    data['investigationItems'] = ['调查涉案房屋登记档案。']
    data['attachments'] = ['附件一：判决书复印件。']
    data['parties'] = ['申请人：某某业主委员会。']
    data['sections'] = [{'heading': '一、基本事实', 'paragraphs': ['2020年双方签订合同。']}]
    data['opinionSections'] = [
        {'title': '一、样张标题', 'content': ['样张内容第一段。', '样张内容第二段。']},
        {'title': '二、样张标题', 'content': ['样张内容。']},
        {'title': '三、样张标题', 'content': ['样张内容。']},
    ]
    data['crossExamRows'] = [
        {'序号': '1', '证据名称': '样张证据', '真实性': '认可', '合法性': '认可', '关联性': '认可', '质证意见': '样张质证意见。'},
    ]
    data['caseFacts'] = ['样张案件事实。']
    data['legalAnalysis'] = ['样张法律分析。']
    data['demandItems'] = ['样张催告事项。']
    # 代理词的固定段落：fill.py 用字面表驱动，正则抓不到这些 data key，这里显式补
    data['opinion_intro'] = '样张代理引言。'
    data['case_focus'] = '样张焦点归纳。'
    data['case_facts'] = '样张基本事实。'
    data['conclusion'] = '样张结论。'
    data['evidenceGroups'] = [{'group_name': '第一组：主体资格', 'items': [
        {'seq': '1', 'name': '营业执照', 'purpose': '证明原告主体资格', 'pages': '1-2'},
        {'seq': '2', 'name': '备案回执', 'purpose': '证明业委会备案情况', 'pages': '3'},
    ]}]
    # 开庭提纲/审查报告的可变节与表格行：必须给结构化数据，不能给字符串
    for key in ('sections', '诉请答辩', '背景', '焦点', '证据组', '举证策略',
                '质证', '发问', '问答', '陈述', '依据', '清单'):
        data[key] = [{'heading': f'{key}样张标题',
                      'paragraphs': [f'{key}样张内容一。', f'{key}样张内容二。']}]
    data['partyRows'] = [{'序号': '1', '被告名称': '张三',
                          '被告身份/角色': '被告', '答辩状态': '未答辩',
                          '代理情况': '有代理人'}]
    data['timeline'] = [{'时间': '2024-01-01', '事实事件': '签订合同',
                         '证据': '合同原件'}]
    data['conflictRows'] = [{'冲突事项': '付款期限', '协议约定': '30日',
                             '方案表述': '15日', '冲突性质': '内部矛盾'}]
    return data


def xml_of(path):
    with zipfile.ZipFile(path) as z:
        return z.read('word/document.xml').decode('utf8')


def check(template):
    result = {'template': template.name, 'ok': False, 'notes': []}
    tmp = Path(tempfile.mkdtemp())
    try:
        data = dummy_data(FILL.read_text(encoding='utf8'))
        # 模板里出现、但上面没有显式给值的占位符，统一给一个字符串样张，
        # 这样体检能覆盖所有模板，同时暴露真正填不进去的占位符。
        for key in placeholders(template):
            if key not in data and key not in ('section_heading', 'section_body'):
                data[key] = f'{key}样张'
        data['header_left'] = '样张页眉左'
        data['header_right'] = '样张页眉右'
        payload = tmp / 'data.json'
        payload.write_text(json.dumps(data, ensure_ascii=False), encoding='utf8')
        out = tmp / f'out-{template.name}'
        proc = subprocess.run(
            [sys.executable, str(FILL), str(template), str(payload), str(out)],
            capture_output=True, text=True)
        if proc.returncode != 0 or not out.exists():
            result['notes'].append(f'生成失败：{(proc.stderr or proc.stdout).strip().splitlines()[-1:] or ""}')
            return result
        stdout = proc.stdout
        leftover = re.findall(r'WARNING: leftover markers: (\[.*?\])', stdout)
        result['leftover'] = sorted({k for group in leftover for k in re.findall(r"'([^']+)'", group)})
        if result['leftover']:
            result['notes'].append(f"残留占位符 {len(result['leftover'])} 个：{'、'.join(result['leftover'][:6])}")
        body = xml_of(out)
        # 字体：模板有 eastAsia，成品也要有
        if 'w:eastAsia' in xml_of(template) and 'w:eastAsia' not in body:
            result['notes'].append('中文字体丢失（w:eastAsia 不见了）')
        # 行距：模板用到的 line 值，成品里要还在
        line = re.findall(r'w:line="(\d+)"', xml_of(template))
        missing = [v for v in set(line) if f'w:line="{v}"' not in body]
        if missing:
            result['notes'].append(f'行距丢失：{missing}')
        # 正文不能是空的
        text = re.sub(r'<[^>]+>', '', body).strip()
        if len(text) < 30:
            result['notes'].append(f'正文几乎为空（{len(text)} 字）')
        result['ok'] = not result['notes']
        result['chars'] = len(text)
    finally:
        if '--keep' in sys.argv:
            print(f'   （中间文件保留在 {tmp}）')
        else:
            shutil.rmtree(tmp, ignore_errors=True)
    return result


def main():
    templates = sorted(TEMPLATES.glob('*.docx'))
    rows = [check(t) for t in templates]
    width = max(len(r['template']) for r in rows) + 2
    print(f"{'模板'.ljust(width)}结果")
    print('-' * (width + 40))
    for r in rows:
        mark = '通过' if r['ok'] else '有问题'
        detail = '' if r['ok'] else '；'.join(r['notes'])
        print(f"{r['template'].ljust(width)}{mark}  {detail}")
    bad = [r for r in rows if not r['ok']]
    print('-' * (width + 40))
    print(f'共 {len(rows)} 份模板，通过 {len(rows) - len(bad)}，有问题 {len(bad)}')
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
