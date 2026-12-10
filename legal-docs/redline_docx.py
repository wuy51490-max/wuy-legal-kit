#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""给 .docx 注入 Word 原生修订痕迹（w:ins / w:del）与批注（comments）。

用法：
    python3 redline_docx.py <输入.docx> <edits.json> <输出.docx> [--author 你的姓名]

edits.json 是一个数组，每项：
    {
      "para": 46,                 # 必填。body 直属 w:p 的序号（0 起，只数 w:p）
      "find": "月底30号",          # 必填。该段落内的唯一子串；空串 "" 表示追加到段末
      "replace": "月末最后一日",    # 可选。省略或 null 表示只加批注、不改文字
      "comment": "批注正文"         # 可选。挂在该处页边
    }

设计约束：
  - 只动被点名的段落与文字，段落的 pPr、其余 run 原样保留（字体/行距/缩进不丢）。
  - find 必须在段内唯一，否则报错退出（不猜）。
  - 原文件不动，另存输出件。
"""

import copy
import json
import re
import shutil
import sys
import zipfile
from datetime import datetime, timezone
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
NSMAP = {"w": W, "w14": W14, "r": R}
def w(tag):
    return "{%s}%s" % (W, tag)


STYLES_EXTRA = """<w:style xmlns:w="{w}" w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:style><w:style xmlns:w="{w}" w:type="paragraph" w:styleId="CommentText"><w:name w:val="annotation text"/><w:basedOn w:val="Normal"/><w:semiHidden/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:style>"""


class Redliner:
    def __init__(self, path, author="修订律师"):
        self.path = path
        self.author = author
        self.date = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.z = zipfile.ZipFile(path)
        self.parts = {n: self.z.read(n) for n in self.z.namelist()}
        self.doc = etree.fromstring(self.parts["word/document.xml"])
        self.body = self.doc.find(w("body"))
        self.paragraphs = [el for el in self.body if el.tag == w("p")]
        self._next_id = 1
        # 已存在的 w:ins / w:del / w:comment 的最大 id，避免撞号
        for el in self.doc.iter():
            if el.tag in (w("ins"), w("del"), w("commentRangeStart"),
                          w("commentRangeEnd"), w("commentReference")):
                v = el.get(w("id"))
                if v and v.isdigit():
                    self._next_id = max(self._next_id, int(v) + 1)
        self.comments = []          # [(id, text)]
        self.log = []

    def nid(self):
        i = self._next_id
        self._next_id += 1
        return i

    # ---------- run / text helpers ----------
    @staticmethod
    def run_text(run):
        return "".join(t.text or "" for t in run.findall(w("t")))

    @staticmethod
    def set_run_text(run, text):
        ts = run.findall(w("t"))
        if not ts:
            return
        ts[0].text = text
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for extra in ts[1:]:
            run.remove(extra)

    def make_del(self, run, text):
        d = etree.Element(w("del"))
        d.set(w("id"), str(self.nid()))
        d.set(w("author"), self.author)
        d.set(w("date"), self.date)
        nr = copy.deepcopy(run)
        # 清掉 run 里除 rPr 外的内容，改成 delText
        for child in list(nr):
            if child.tag != w("rPr"):
                nr.remove(child)
        for t in run.findall(w("t")):
            dt = etree.SubElement(nr, w("delText"))
            dt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            dt.text = text
            break
        d.append(nr)
        return d

    def make_ins(self, run, text):
        ins = etree.Element(w("ins"))
        ins.set(w("id"), str(self.nid()))
        ins.set(w("author"), self.author)
        ins.set(w("date"), self.date)
        nr = copy.deepcopy(run)
        for child in list(nr):
            if child.tag != w("rPr"):
                nr.remove(child)
        t = etree.SubElement(nr, w("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text
        ins.append(nr)
        return ins

    def prepend_comment_marker(self, para, p_index, comment_id):
        """把 commentRangeStart 插到段落第一个 run 之前。"""
        runs = para.findall(w("r"))
        anchor = runs[0] if runs else None
        cs = etree.Element(w("commentRangeStart"))
        cs.set(w("id"), str(comment_id))
        if anchor is not None:
            anchor.addprevious(cs)
        else:
            para.append(cs)

    # ---------- 主流程 ----------
    def apply(self, edits):
        for e in edits:
            if "drop_comment_containing" in e:
                self.drop_comment(e["drop_comment_containing"])
            elif e.get("insert_after"):
                self.insert_after(e["para"], e["text"], e.get("comment"))
            else:
                self.apply_one(e)

    def insert_after(self, pi, text, comment=None):
        """在指定段之后插入一个全新段落（沿用该段的 pPr 与字体）。"""
        if pi >= len(self.paragraphs):
            raise SystemExit("段落序号越界：%s" % pi)
        tmpl = self.paragraphs[pi]
        newp = etree.Element(w("p"))
        ppr = tmpl.find(w("pPr"))
        if ppr is not None:
            newp.append(copy.deepcopy(ppr))
        ref = tmpl.find(w("r"))
        based = ref if ref is not None else tmpl
        for node in self.build_paragraph_runs(based, text):
            newp.append(node)
        tmpl.addnext(newp)
        if comment:
            self.add_comment(newp, comment, None)
        self.log.append((pi, "插入新段:" + text[:18], "增", bool(comment)))

    def build_paragraph_runs(self, based, text):
        """按 \n 拆成多个 run，\n 用真换行 <w:br/> 表达（不写字面 <br>）。"""
        nodes = []
        for i, seg in enumerate(text.split("\n")):
            if i:
                nodes.append(self.make_br(based))
            if seg:
                nodes.append(self.make_normal(based, seg))
        return nodes

    def make_br(self, based):
        r = etree.Element(w("r"))
        ref = based.find(w("rPr"))
        if ref is not None:
            r.append(copy.deepcopy(ref))
        etree.SubElement(r, w("br"))
        return r

    def make_normal(self, based, text):
        r = etree.Element(w("r"))
        ref = based.find(w("rPr"))
        if ref is not None:
            r.append(copy.deepcopy(ref))
        t = etree.SubElement(r, w("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text
        return r

    def drop_comment(self, needle):
        """删掉正文包含 needle 的【已有】批注（连批注部件条目与正文锚点一并移除）。"""
        part = next((n for n in self.parts
                     if n.startswith("word/comments") and n.endswith(".xml")), None)
        if part is None:
            raise SystemExit("文档里没有批注部件，无法删除")
        croot = etree.fromstring(self.parts[part])
        target = None
        for cm in croot.findall(w("comment")):
            if needle in "".join(t.text or "" for t in cm.iter(w("t"))):
                target = cm.get(w("id"))
                croot.remove(cm)
                break
        if target is None:
            raise SystemExit("找不到包含 %r 的批注" % needle[:30])
        self.parts[part] = etree.tostring(croot, xml_declaration=True,
                                          encoding="UTF-8", standalone=True)

        body = self.doc.find(w("body"))
        for par in list(body.iter(w("p"))):
            # 锚点：commentRangeStart / commentRangeEnd 是段落直属子元素
            for el in list(par):
                if el.tag in (w("commentRangeStart"), w("commentRangeEnd")) \
                        and el.get(w("id")) == target:
                    par.remove(el)
            # 引用：<w:r><w:rPr…/><w:commentReference/></w:r>
            for ref in list(par.iter(w("commentReference"))):
                if ref.get(w("id")) == target:
                    run = ref.getparent()
                    if run is not None and run.getparent() is not None:
                        run.getparent().remove(run)
        self.log.append((-1, "删旧批注:" + needle[:16], "删注", False))

    def apply_one(self, e):
        pi = e["para"]
        if pi >= len(self.paragraphs):
            raise SystemExit("段落序号越界：%s" % pi)
        para = self.paragraphs[pi]
        find = e.get("find", "")
        has_replace = "replace" in e and e["replace"] is not None
        replace = e.get("replace") or ""
        comment = e.get("comment")

        runs = [r for r in para if r.tag == w("r")]
        texts = [self.run_text(r) for r in runs]
        full = "".join(texts)

        if find == "":
            start, end = len(full), len(full)      # 追加到段末
        else:
            cnt = full.count(find)
            if cnt == 0:
                raise SystemExit("P%03d 找不到目标文字：%r" % (pi, find[:40]))
            if cnt > 1:
                raise SystemExit("P%03d 目标文字不唯一（%d 处）：%r" % (pi, cnt, find[:40]))
            start = full.index(find)
            end = start + len(find)

        # 每段 run 的字符区间
        bounds, pos = [], 0
        for t in texts:
            bounds.append((pos, pos + len(t)))
            pos += len(t)

        hit_idx = [i for i, (a, b) in enumerate(bounds) if a < end and b > start] \
            if find != "" else []
        last_overlap = hit_idx[-1] if hit_idx else None

        # 只加批注不改文字：直接跳到批注环节
        if not has_replace:
            if not comment:
                raise SystemExit("P%03d 既无 replace 也无 comment，无事可做" % pi)
            self.add_comment(para, comment, hit_idx)
            self.log.append((pi, find[:24], "注", True))
            return

        overlap_idx = hit_idx

        # 重建段落的 run 序列（保留非 run 子元素的位置：把新 run 插到原位置即可，
        # 这里简化处理——目标段落均为纯 run 段落）
        anchor = runs[0] if runs else None
        new_nodes = []
        ins_done = False
        for i, run in enumerate(runs):
            if find == "" or i not in overlap_idx:
                new_nodes.append(run)
                continue
            a, b = bounds[i]
            os_, oe_ = max(a, start), min(b, end)
            prefix, mid, suffix = texts[i][:os_ - a], texts[i][os_ - a:oe_ - a], texts[i][oe_ - a:]
            if prefix:
                nr = copy.deepcopy(run)
                self.set_run_text(nr, prefix)
                new_nodes.append(nr)
            if mid:
                new_nodes.append(self.make_del(run, mid))
            if i == last_overlap:
                if has_replace and replace:
                    new_nodes.append(self.make_ins(run, replace))
                ins_done = True
            if suffix:
                nr = copy.deepcopy(run)
                self.set_run_text(nr, suffix)
                new_nodes.append(nr)

        if find == "" and has_replace and replace:      # 段末追加
            base = runs[-1] if runs else None
            if base is None:
                raise SystemExit("P%03d 是空段落，无法追加" % pi)
            new_nodes.append(self.make_ins(base, replace))
            ins_done = True

        # 把原 run 全部替换为 new_nodes（锚在第一个 run 原来的位置）
        if runs:
            insert_at = list(para).index(runs[0])
            for old in runs:
                para.remove(old)
            for nd in new_nodes:
                para.insert(insert_at, nd)
                insert_at += 1
        else:
            for nd in new_nodes:
                para.append(nd)

        # 批注
        if comment:
            self.add_comment(para, comment, None)

        self.log.append((pi, find[:24], "改", bool(comment)))

    def add_comment(self, para, text, hit_idx, prefer=None):
        """在段落上加批注。hit_idx 为要圈住的原始 run 序号；None 表示圈全段。"""
        cid = self.nid()
        self.comments.append((cid, text))
        crs = etree.Element(w("commentRangeStart")); crs.set(w("id"), str(cid))
        cre = etree.Element(w("commentRangeEnd"));   cre.set(w("id"), str(cid))
        ref_run = etree.Element(w("r"))
        rpr = etree.SubElement(ref_run, w("rPr"))
        rs = etree.SubElement(rpr, w("rStyle")); rs.set(w("val"), "CommentReference")
        ref = etree.SubElement(ref_run, w("commentReference")); ref.set(w("id"), str(cid))

        # 注意：w:ins / w:del 是包裹元素，其内部的 w:r 不是段落直属子元素，
        # 圈批注范围时必须把它们一并算进来，否则批注框不住改动过的文字。
        def _content_runs(par):
            return [c for c in par if c.tag in (w("r"), w("ins"), w("del"))]
        cur = prefer if prefer is not None else _content_runs(para)
        if hit_idx:
            lo, hi = hit_idx[0], hit_idx[-1]
            sel = [r for i, r in enumerate(cur) if lo <= i <= hi] or cur
        else:
            sel = cur
        if sel:
            sel[0].addprevious(crs)
            sel[-1].addnext(cre)
            cre.addnext(ref_run)
        else:
            para.append(crs); para.append(cre); para.append(ref_run)

    # ---------- 输出 ----------
    def save(self, out):
        shutil.copyfile(self.path, out)     # 先复制，保留原 zip 其余部件
        doc_xml = etree.tostring(self.doc, xml_declaration=True,
                                 encoding="UTF-8", standalone=True)

        new_parts = dict(self.parts)
        new_parts["word/document.xml"] = doc_xml

        # 批注部件
        if self.comments:
            new_parts["word/comments1.xml"] = self.build_comments_xml()
            new_parts["[Content_Types].xml"] = self.patch_content_types(
                new_parts["[Content_Types].xml"])
            new_parts["word/_rels/document.xml.rels"] = self.patch_rels(
                new_parts["word/_rels/document.xml.rels"])
            new_parts["word/styles.xml"] = self.patch_styles(new_parts["word/styles.xml"])

        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
            for name, data in new_parts.items():
                zo.writestr(name, data)

    def build_comments_xml(self):
        head = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<w:comments xmlns:w="%s" xmlns:w14="%s">' % (W, W14))
        out = [head]
        for cid, text in self.comments:
            out.append('<w:comment w:id="%d" w:author="%s" w:date="%s" w:initials="%s">'
                       % (cid, esc(self.author), self.date, esc(self.author[0])))
            out.append('<w:p><w:pPr><w:pStyle w:val="CommentText"/></w:pPr>'
                       '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>'
                       '<w:annotationRef/></w:r>')
            for i, seg in enumerate(text.split("\n")):
                if i:
                    out.append('</w:p><w:p><w:pPr><w:pStyle w:val="CommentText"/></w:pPr>')
                out.append('<w:r><w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" '
                           'w:eastAsia="宋体" w:cs="宋体"/><w:sz w:val="21"/>'
                           '<w:szCs w:val="21"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>'
                           % esc(seg))
            out.append('</w:p></w:comment>')
        out.append('</w:comments>')
        return "".join(out).encode("utf-8")

    def patch_content_types(self, data):
        s = data.decode("utf-8")
        if "comments1.xml" in s:
            return data
        add = ('<Override PartName="/word/comments1.xml" ContentType='
               '"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>')
        return s.replace("</Types>", add + "</Types>").encode("utf-8")

    def patch_rels(self, data):
        s = data.decode("utf-8")
        if "comments1.xml" in s:
            return data
        used = set(re.findall(r'Id="rId(\d+)"', s))
        n = 1
        while str(n) in used:
            n += 1
        add = ('<Relationship Id="rId%d" Type="%s/comments" Target="comments1.xml"/>'
               % (n, R))
        return s.replace("</Relationships>", add + "</Relationships>").encode("utf-8")

    def patch_styles(self, data):
        s = data.decode("utf-8")
        if 'w:styleId="CommentText"' in s and 'w:styleId="CommentReference"' in s:
            return data
        extra = STYLES_EXTRA.format(w=W)
        return s.replace("</w:styles>", extra + "</w:styles>").encode("utf-8")


def esc(s):
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


MD_PATTERNS = [
    (r"\*\*", "Markdown 加粗 **"),
    (r"(?m)^#{1,6} ", "Markdown 标题 #"),
    (r"(?m)^[-*] ", "Markdown 列表符号"),
    (r"^\|.*\|$", "Markdown 表格 |"),
    (r"`", "Markdown 反引号"),
    (r"\[[^\]]+\]\([^)]+\)", "Markdown 链接"),
]


def lint_markdown(edits):
    """批注与修订正文是 Word 环境，不认 Markdown——写进去会原样显示星号。
    出稿前拦一道，避免把 ** 之类的标记交到客户手里。"""
    hits = []
    for e in edits:
        for field in ("comment", "replace"):
            txt = e.get(field) or ""
            for pat, name in MD_PATTERNS:
                n = len(re.findall(pat, txt))
                if n:
                    hits.append((e["para"], field, name, n))
    if hits:
        print("⚠️  检测到 Markdown 标记，Word 里会原样显示，请先清理：")
        for pi, field, name, n in hits:
            print("    P%03d %s：%s ×%d" % (pi, field, name, n))
        raise SystemExit("已中止，未生成文件。清理 edits.json 后重跑，或加 --force 跳过本检查。")


def main():
    if len(sys.argv) < 4:
        raise SystemExit(__doc__)
    src, plan, out = sys.argv[1], sys.argv[2], sys.argv[3]
    author = "修订律师"
    if "--author" in sys.argv:
        author = sys.argv[sys.argv.index("--author") + 1]
    edits = json.load(open(plan, encoding="utf-8"))
    if "--force" not in sys.argv:
        lint_markdown(edits)
    r = Redliner(src, author=author)
    r.apply(edits)
    r.save(out)
    print("输出：%s" % out)
    print("修订 %d 处，批注 %d 条"
          % (sum(1 for x in r.log if x[2] == "改"), len(r.comments)))
    for x in r.log:
        print("  P%03d %s %s %s" % x)


if __name__ == "__main__":
    main()
