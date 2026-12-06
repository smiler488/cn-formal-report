#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""正式中文报告交付前全量校验（结构 + 用词 + 渲染实测）。

用法：python3 verify_report.py <docx> [--md <input.md>]
失败返回非零退出码；渲染依赖 aspose-words、pymupdf，缺失直接报错不静默跳过。
"""
import html
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

try:
    import aspose.words as aw
    import pymupdf
except ImportError as exc:
    sys.exit('缺少渲染依赖：pip install aspose-words pymupdf （%s）' % exc)

BANNED_TEXT = [
    '用途：', '核验说明', '核验等级', '编制日期', '本报告', '需人工核实',
    '应避免的表述', '一页纸会谈备忘', '留档材料', '清稿提醒', '结尾免责声明',
    '一、结论', '结论摘要', '核心判断', '总体判断', '综上所述', '总的来说',
    '值得注意的是', '赋能', '抓手', '闭环', '颠覆', '需要的话我可以',
]
BANNED_HEADING_WORDS = ['已', '须', '应', '需', '将', '为', '有',
                        '判断', '结论', '摘要', '核心判断']
# 用词层按语义类归纳，不把案例中的机构名、金额、项目名、产品名、具体句子写进词表。
# 机构名等专有事实从事实档案读取，脚本不硬编码；换项目只需更新档案。
def profile_banned_names():
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                        'references', '04-user-profile.md')
    if not os.path.exists(path):
        return []
    src = open(path, encoding='utf-8').read()
    return [m.group(1) for m in
            re.finditer(r'「([^」]+)」为错误表述，全篇禁用', src)]

# 策论元话语与自评拔高：通用词类＋窄语义模式。
# 抽象不能宽到误伤合法表述（如「申报窗口」「第一批对接」），
# 故保留语义类词表作主干，模式只覆盖可泛化的句式。
META_DISCOURSE_PATTERNS = [
    r'(?:申报|主)口径',
    r'第一表述|另案衔接|平台立项取得|书面意见|政策窗口',
    r'(?:最高位阶|国家级|唯一|首选|最直接)[^\n，。；]{0,6}(?:赋权|位阶|源头|依据|主体)',
    r'具备[^\n，。；]{0,12}主体属性|与建议稿逐条相关|平台的产出为|对应关系|逐条对照',
    r'不(?:增加|纳入|作为|改变)[^\n，。；]{0,14}',
]
# 包装话术：通用词类，不随案例变化。
BANNED_PACKAGING_WORDS = ['封装为产品', '产品包', '产品基底', '增量层']


def meta_discourse_issues(text):
    bad = []
    for pat in META_DISCOURSE_PATTERNS:
        bad.extend(x.group(0)[:20] for x in re.finditer(pat, text))
    bad.extend(w for w in BANNED_PACKAGING_WORDS if w in text)
    return sorted(set(bad))
# 用户 2026-11-25 追加明确：即使作客观职责陈述，这两个行业行话也全篇不用。
BANNED_JARGON = ['归口', '口径']
# 用户 2026-12-06：旧式公文／法律文书动词不属简中常用词，一律换成
# 「包含／包括／列出／写明」等常用词。用户点名「载明」。
BANNED_ARCHAIC = ['载明', '载有', '列载', '登载',
                  '叙明', '订明', '兹将', '均系', '业经']
# 用户 2026-12-06：表题须为凝练名词短语，禁拼接式长题与辅助性描述词。
# 「四类客户新增服务与交付成果」被点名为 AI 式、辅助性、不凝练。
BANNED_TABLE_TITLE_WORDS = ['新增', '与', '及', '成果', '情况', '一览',
                            '对照', '相关', '明细', '汇总', '说明',
                            '分类', '列表']
TABLE_TITLE_MAX = 10
# 标题与表题不得用抽象关系词收尾
BANNED_TITLE_WORDS = ['对应关系', '对照', '申报口径', '政策窗口', '建议稿']
LEGIT_COMPOUNDS = ['有关', '有效', '有机', '有序', '应用', '对应',
                   '具有', '为主', '所为', '认为']
# 冒号引出的并列分项之间用分号「；」（GB/T 15834—2011）。
# 引导词用通用列举词，不写具体案例中的动宾短语。
LIST_INTRO_RE = re.compile(
    r'(?:[二三四五六七八九十]+项|下列|以下|如下|分别为|分为|包含|包括)')


def parallel_item_issues(text, from_docx=False):
    """冒号引出并列分项时，分项之间须用分号；只检查含列举引导词的句子。"""
    bad = []
    chunks = re.split(r'[。！？]' if from_docx else r'[。！？\n]', text)
    for chunk in chunks:
        m = re.search(r'[:：]', chunk)
        if not m:
            continue
        head, tail = chunk[:m.start()], chunk[m.end():]
        if len(head) > 45 or not LIST_INTRO_RE.search(head):
            continue
        if tail.count('，') >= 2 and '；' not in tail and '、' not in tail:
            bad.append(chunk[:36])
    return bad


# 对外文本（声明／公报／宣言／对外文本）只写方向、分工、机制与边界：
# 金额、结算与内部审批下沉到内部计划与单项协议。章节按标题类型识别，不写死章名。
DECL_SECTION_RE = re.compile(r'声明|宣言|公报|对外文本')
DECL_FORBIDDEN_RE = re.compile(
    r'(?:\d+|[一二三四五六七八九十百千万两])+\s*(?:万元|亿元|元)'
    r'|报批|审批|请示|内部申请|开票|缴纳|付款|结算|费用承担')


def _declaration_blocks(text, from_docx):
    if from_docx:
        parts = re.split(r'(?=[一二三四五六七八九十]+、)', text)
        return [p for p in parts if DECL_SECTION_RE.search(p[:16])]
    blocks, cur, buf = [], None, []
    for line in text.split('\n'):
        if re.match(r'^#{2,3}\s+', line.strip()):
            if cur and DECL_SECTION_RE.search(cur):
                blocks.append('\n'.join(buf))
            cur, buf = line.strip(), []
        else:
            buf.append(line)
    if cur and DECL_SECTION_RE.search(cur):
        blocks.append('\n'.join(buf))
    return blocks


def declaration_content_issues(text, from_docx=False):
    """对外文本章节内不得出现金额、结算与内部审批内容。"""
    bad = []
    for block in _declaration_blocks(text, from_docx):
        bad.extend(x.group(0) for x in DECL_FORBIDDEN_RE.finditer(block))
    return sorted(set(bad))


# 导语只写主体、事项与并列结构：不写义务性祈使与补充说明性备注。
LEAD_OBLIGATION_RE = re.compile(
    r'依托[^\n，。；]{0,20}开展|(?:应|须|需)[^\n，。；]{0,10}开展'
    r'|(?:对接|联系|承办)?单位为')


def lead_obligation_issues(src):
    lead = []
    for line in src.split('\n'):
        if re.match(r'^#{2,4}\s+', line.strip()):
            break
        lead.append(line)
    return sorted(set(x.group(0)[:24]
                      for x in LEAD_OBLIGATION_RE.finditer('\n'.join(lead))))


def xml_text(fragment):
    return html.unescape(''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>',
                                           fragment, re.S)))


def norm(s):
    return re.sub(r'\s+', '', s)


def strip_quoted(s):
    """剔除引号内内容：官方文件原名、章节标题中的用词不受自撰用词规则约束。"""
    return re.sub(r'“[^”]*”|《[^》]*》|「[^」]*」|『[^』]*』', '', s)


def row_keys(tbl):
    keys = []
    for tr in re.findall(r'<w:tr\b[^>]*>.*?</w:tr>', tbl, re.S):
        cells = re.findall(r'<w:tc\b[^>]*>.*?</w:tc>', tr, re.S)
        keys.append(norm(''.join(xml_text(c) for c in cells))[:18])
    return keys


def check_structure(path):
    results = []
    z = zipfile.ZipFile(path)
    raw = z.read('word/document.xml').decode('utf-8')
    try:
        ET.fromstring(raw)
        results.append(('XML 合法', True, ''))
    except Exception as exc:
        results.append(('XML 合法', False, str(exc)))

    results.append(('A4 与页边距', 'w:w="11906"' in raw and 'pgMar' in raw,
                    '不得留空 sectPr'))

    tbls = re.findall(r'<w:tbl\b[^>]*>.*?</w:tbl>', raw, re.S)
    bad_rows = []
    for i, t in enumerate(tbls, 1):
        rows = re.findall(r'<w:tr\b[^>]*>.*?</w:tr>', t, re.S)
        for j, r in enumerate(rows, 1):
            pr = re.search(r'<w:trPr\b[^>]*>(.*?)</w:trPr>', r, re.S)
            if not pr or 'cantSplit' not in pr.group(1):
                bad_rows.append('表%d 第%d行 cantSplit 缺失或不在 trPr 内' % (i, j))
        pr0 = re.search(r'<w:trPr\b[^>]*>(.*?)</w:trPr>', rows[0], re.S)
        if not pr0 or 'tblHeader' not in pr0.group(1):
            bad_rows.append('表%d 表头未设重复' % i)
        if 'keepNext' in rows[-1]:
            bad_rows.append('表%d 末行未断链' % i)
    results.append(('表格同页结构属性', not bad_rows, '；'.join(bad_rows)))

    custom = z.read('docProps/custom.xml').decode('utf-8') if 'docProps/custom.xml' in z.namelist() else ''
    results.append(('无 AIGC 元数据', 'AIGC' not in custom, ''))

    text = xml_text(raw)
    prose = strip_quoted(text)
    hits = [w for w in BANNED_TEXT if w in prose]
    hits += [w for w in profile_banned_names() if w in prose]
    results.append(('无辅助性文字与套话', not hits, '、'.join(hits)))
    archaic = [w for w in BANNED_ARCHAIC if w in prose]
    results.append(('无旧式公文生硬词', not archaic, '、'.join(archaic)))
    discourse = meta_discourse_issues(prose)
    results.append(('无策论元话语与自评拔高', not discourse, '、'.join(discourse)))
    jargon = [w for w in BANNED_JARGON if w in prose]
    results.append(('无「归口／口径」等行话', not jargon, '、'.join(jargon)))

    # 用户定稿格式：文号与引用序号全篇半角方括号，表题半角空格，并列引号加顿号。
    fmt = []
    if '〔' in text or '〕' in text:
        fmt.append('六角括号（应统一用半角方括号）')
    if re.search(r'”\s*[“「]', text):
        fmt.append('并列引号之间缺顿号')
    if re.search(r'表\s*\d+\u3000', text):
        fmt.append('表题用了全角空格')
    results.append(('标点与格式一致性', not fmt, '、'.join(fmt)))
    pitems = parallel_item_issues(text, from_docx=True)
    results.append(('并列分项用分号', not pitems, '；'.join(pitems[:3])))
    decl = declaration_content_issues(text, from_docx=True)
    results.append(('声明内容不含费用与内部流程', not decl, '、'.join(decl[:4])))

    colors = (re.findall(r'<w:color w:val="([0-9A-Fa-f]{6})"', raw)
              + re.findall(r'<w:fill="([0-9A-Fa-f]{6})"', raw))
    bad_colors = [c for c in colors if c.upper() not in ('000000', 'FFFFFF')]
    highlights = [v for v in re.findall(r'<w:highlight w:val="(\w+)"', raw)
                  if v.lower() not in ('none', 'auto')]
    results.append(('三线表与正文无彩色', not bad_colors and not highlights,
                    '色彩值 %s / 高亮 %s' % (bad_colors[:4], highlights[:4])))

    # 正文洁净度：Word 视图辅助符号不是文档缺陷，但生成链路不得写入真实杂字符。
    paras = re.findall(r'<w:p\b[^>]*>.*?</w:p>', raw, re.S)
    ptexts = [xml_text(q) for q in paras]
    issues = []
    n_empty = sum(1 for t in ptexts if not t.strip())
    n_solo = sum(1 for t in ptexts
                 if t.strip() and re.fullmatch(r'[\s.。·•\-—]*', t.strip()))
    n_head = sum(1 for t in ptexts if t[:1] in (' ', '.', '·', '。', '\u3000'))
    n_tail = sum(1 for t in ptexts if t[-1:] in (' ', '.', '·', '\u3000'))
    n_hidden = raw.count('w:vanish')
    n_br = raw.count('<w:br')
    n_shape = (raw.count('<w:drawing') + raw.count('<w:pict')
               + raw.count('v:shape'))
    for label, n in [('空段落', n_empty), ('孤立标点段落', n_solo),
                     ('段首空格点号', n_head), ('段尾空格点号', n_tail),
                     ('隐藏文字', n_hidden), ('手动换行', n_br),
                     ('形状文本框', n_shape)]:
        if n:
            issues.append('%s %d' % (label, n))
    results.append(('正文无杂字符与隐藏对象', not issues, '；'.join(issues)))

    # 重点内容局部加粗：允许句内加粗，禁止整段加粗、目录加粗、标记残留。
    bold_issues, bold_runs, bold_chars, all_chars = [], 0, 0, 0
    for p, t in zip(paras, ptexts):
        runs = re.findall(r'<w:r\b[^>]*>.*?</w:r>', p, re.S)
        bold_len, is_ref = 0, bool(re.match(r'^[〔\[]\s*\d+[a-z]?\s*[〕\]]', t.strip()))
        all_chars += len(t.strip())
        for r in runs:
            pr = re.search(r'<w:rPr\b[^>]*>.*?</w:rPr>', r, re.S)
            if not pr or 'SimHei' in pr.group(0):
                continue  # 标题本身黑体加粗，不计入正文重点
            if not re.search(r'<w:b(?:\s+w:val="(?:1|true|on)")?\s*/>', pr.group(0)):
                continue
            bold_runs += 1
            bold_len += len(xml_text(r))
        if is_ref and bold_len:
            bold_issues.append('引用目录不得加粗')
        body = t.strip()
        if (len(body) >= 30 and bold_len and bold_len / len(body) > 0.7
                and not re.match(r'^[一二三四五六七八九十]+、|^（[一二三四五六七八九十]+）|^表\s*\d+', body)):
            bold_issues.append('疑似整段加粗：%s' % body[:16])
        bold_chars += bold_len
    ratio = bold_chars / all_chars if all_chars else 0
    if all_chars and ratio > 0.30:
        bold_issues.append('加粗总量超标（%.1f%%）' % (100 * ratio))
    if bold_runs < 30:
        bold_issues.append('正文重点加粗不足（%d 处）' % bold_runs)
    if '**' in text:
        bold_issues.append('Markdown 加粗标记残留')
    results.append(('重点内容局部加粗', not bold_issues,
                    '；'.join(sorted(set(bold_issues))[:5])
                    or '正文粗体 %d 处、占正文 %.1f%%' % (bold_runs, 100 * ratio)))
    return results, raw, tbls, text


def check_filename(path):
    """中文正式交付件用简洁名词短语，不带日期、下划线分段、版本号与中间稿标记。"""
    name = os.path.splitext(os.path.basename(path))[0]
    if not re.search(r'[\u4e00-\u9fff]', name):
        return [('交付文件名规范', True, '临时文件，不检查中文名')]
    bad = []
    if '_' in name:
        bad.append('含下划线分段')
    if re.search(r'(?:19|20)\d{2}[-_]?\d{1,2}[-_]?\d{1,2}|\d{8}', name):
        bad.append('含日期')
    if re.search(r'初稿|草稿|修改稿|定稿|终稿|草案|征求意见稿|送审稿|_稿|稿$', name):
        bad.append('含中间稿标记')
    if re.search(r'[vV]\d+(?:\.\d+)*', name):
        bad.append('含版本号')
    if re.search(r'建议_|_建议', name):
        bad.append('含被引稿名')
    return [('交付文件名规范', not bad, '、'.join(bad))]


def check_markdown(md_path):
    results = []
    if not md_path or not os.path.exists(md_path):
        return results
    src = open(md_path, encoding='utf-8').read()
    jargon = [w for w in BANNED_JARGON if w in strip_quoted(src)]
    results.append(('源稿无「归口／口径」等行话', not jargon, '、'.join(jargon)))
    archaic = [w for w in BANNED_ARCHAIC if w in strip_quoted(src)]
    results.append(('源稿无旧式公文生硬词', not archaic, '、'.join(archaic)))
    # 用户 2026-12-06：表题须为凝练名词短语，不得拼接列名或堆辅助性描述。
    tt_bad = []
    for line in src.split('\n'):
        m = re.match(r'^表\s*\d+\s+(.+?)\s*$', line.strip())
        if not m:
            continue
        core = m.group(1)
        hit = [w for w in BANNED_TABLE_TITLE_WORDS if w in core]
        if hit or len(core) > TABLE_TITLE_MAX:
            tt_bad.append('%s（%s）' % (core, '、'.join(hit) if hit else '超长'))
    results.append(('表题凝练（无拼接与辅助描述）', not tt_bad, '；'.join(tt_bad)))
    pitems = parallel_item_issues(src)
    results.append(('源稿并列分项用分号', not pitems, '；'.join(pitems[:3])))
    lead = lead_obligation_issues(src)
    results.append(('源稿导语无义务性祈使与辅助备注', not lead, '、'.join(lead[:3])))
    decl = declaration_content_issues(src)
    results.append(('源稿声明内容不含费用与内部流程', not decl, '、'.join(decl[:4])))
    heads = [l.strip() for l in src.split('\n') if re.match(r'^#{2,4}\s+', l.strip())]
    bad = []
    for h in heads:
        core = re.sub(r'^#{2,4}\s+', '', h)
        core = re.sub(r'^[一二三四五六七八九十]+、|^（[一二三四五六七八九十]+）|^\d+\.\s*', '', core)
        if re.search(r'[，。；：、！？]', core):
            bad.append('%s（含标点）' % core)
            continue
        clean = core
        for w in LEGIT_COMPOUNDS:
            clean = clean.replace(w, '')
        hit = [w for w in BANNED_HEADING_WORDS if w in clean]
        hit += [w for w in BANNED_TITLE_WORDS if w in core]
        if hit:
            bad.append('%s（含 %s）' % (core, '、'.join(sorted(set(hit)))))
    results.append(('公文标题规范', not bad, '；'.join(bad[:6])))

    lines = src.split('\n')
    heads = []
    for idx, line in enumerate(lines):
        m = re.match(r'^(#{2,4})\s+', line.strip())
        if m:
            heads.append((idx, len(m.group(1)), line.strip()))
    empty = []
    for i, (line_no, level, title) in enumerate(heads):
        end = len(lines)
        for j in range(i + 1, len(heads)):
            if heads[j][1] <= level:
                end = heads[j][0]
                break
        body = '\n'.join(lines[line_no + 1:end]).strip()
        if len(body) < 40:
            empty.append(re.sub(r'^#+\s+', '', title)[:20])
    results.append(('无空节', not empty, '、'.join(empty)))
    return results


def check_render(path, raw, tbls, md_path):
    results = []
    pdf_path = path + '.verify.pdf'
    try:
        doc = aw.Document(path)
        doc.save(pdf_path, aw.SaveFormat.PDF)
        pdf = pymupdf.open(pdf_path)
    finally:
        if os.path.exists(pdf_path):
            os.remove(pdf_path)

    # 主标题单行
    if md_path and os.path.exists(md_path):
        m = re.search(r'^#\s+(.+)$', open(md_path, encoding='utf-8').read(), re.M)
        title = m.group(1).strip() if m else ''
    else:
        first_p = re.search(r'<w:p\b[^>]*>.*?</w:p>', raw, re.S)
        title = xml_text(first_p.group(0)) if first_p else ''
    lines = []
    for block in pdf[0].get_text('dict')['blocks']:
        if 'lines' in block:
            for line in block['lines']:
                lines.append(norm(''.join(s['text'] for s in line['spans'])))
    title_norm = norm(title)
    ok = bool(title_norm) and any(title_norm in ln for ln in lines)
    results.append(('主标题单行', ok, '标题：%s' % title))

    # 表格整表同页
    pages = [norm(pg.get_text()) for pg in pdf]
    detail, all_ok = [], True
    for i, t in enumerate(tbls, 1):
        pgs = set()
        for key in row_keys(t):
            if not key:
                continue
            for pi, pt in enumerate(pages):
                if key in pt:
                    pgs.add(pi + 1)
        detail.append('表%d→%s' % (i, sorted(pgs)))
        if len(pgs) != 1:
            all_ok = False
    results.append(('全部表格整表同页（渲染实测）', all_ok, '；'.join(detail)))
    results.append(('无空白页', all(len(pg) > 40 for pg in pages), '页数 %d' % pdf.page_count))
    pdf.close()
    return results


def main():
    if len(sys.argv) < 2:
        sys.exit('用法：verify_report.py <docx> [--md <input.md>]')
    path = sys.argv[1]
    md_path = sys.argv[sys.argv.index('--md') + 1] if '--md' in sys.argv else None

    struct, raw, tbls, text = check_structure(path)
    md = check_markdown(md_path)
    fname = check_filename(path)
    render = check_render(path, raw, tbls, md_path)
    all_results = struct + md + fname + render

    print('=== 正式报告交付校验 ===')
    failed = 0
    for name, ok, detail in all_results:
        print('%s %s%s' % ('通过' if ok else '失败', name,
                           ('　' + detail) if (detail and not ok) else ''))
        if not ok:
            failed += 1
    # Word 另存后超链接可由 HYPERLINK 域转为 <w:hyperlink> 元素，两种都算有效链接。
    n_links = raw.count('<w:hyperlink') or raw.count('HYPERLINK')
    if not n_links and 'word/_rels/document.xml.rels' in zipfile.ZipFile(path).namelist():
        rels = zipfile.ZipFile(path).read('word/_rels/document.xml.rels').decode('utf-8')
        n_links = rels.count('TargetMode="External"')
    print('正文 %d 字 / 表格 %d 张 / 超链接 %d 条'
          % (len(text), len(tbls), n_links))
    print('结论：%s' % ('全部通过' if not failed else '%d 项未通过，不得交付' % failed))
    return 0 if not failed else 1


if __name__ == '__main__':
    sys.exit(main())
