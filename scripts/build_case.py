# -*- coding: utf-8 -*-
"""按 case.json 生成《监理通知回复单》与《整改情况照片对照表（附页）》。

三层结构：
  1) 模板锁版式   assets/<省>/...空白统表模板.docx
  2) JSON 装数据   case.json（工程、通知单、逐条整改内容、照片路径）
  3) 脚本做填充   本文件：校验 → 填模板 → 生成附页

表式由 case.json 的 form 决定，form 由 SKILL.md 第 1 节三级决策树（地址→来源→类别）定：
  form = "guangdong-safety"     → 广东 GDAQ30309《安全隐患整改通知回复》空表填充 + 湖南式三行制附页
                                  （广东 + 监理下发 + 安全类）
  form = "guangdong-quality"    → 广东 GD-B-216《监理通知回复单》（2024 版）空表填充 + 湖南式三行制附页
                                  （广东 + 监理下发 + 质量类；表号行填 GD-B-216 编号，附件行用“附：”）
  form = "hunan-2015-4"         → 湖南《监理通知回复单》监理 2015-4 + 湖南附页（照片＋描述三行制）
                                  （湖南 + 监理下发，内置样表没分安全/质量，一律用这张、不问类别）
  form = "hunan-2015-4-adapted" → 借 2015-4 版式、台头与签收人按内容改：删统表表号、标题改
                                  《质量问题整改回复单》、致（原发文单位）、签署块按内容改
                                  （可由 reply.labels 逐项覆盖）
                                  （外省监理下发又无样表、用户同意自制时用）
  form = "inline-original"      → 内部整改单回填：以 notice.source 指向的原通知单为底稿，
                                  填“整改结果”栏、去掉其后附的照片页，再接湖南附页
                                  （用于项目部/技术部发班组的内部整改单；看签发方，与类别/省份无关）
  form = "inline-notice"        → 内部整改单版式下发（output: notice）：以 notice.source 为底稿，
                                  清空整改结果/验收结果，填项目名称、受检单位、整改内容与期限，
                                  再接问题照片附页；用于“照这张内部单的格式再发一张通知单”
  form 缺失/未知                 → 直接报错；不再静默出通用双签表（必须显式指定表式）

定表式优先级：① 看工程所在地定样表来源（广东/湖南内置直接出，外省先问样表、再问是否自制）；
② 看签发方定方案（监理机构下发→官方统表/借版式改/用用户给的原单回填 inline-notice，项目部/技术部内部表→inline-original）；
③ 安全/质量先按内容自己识别、识别不清才问，只有手上有分了类别的两套样表时才影响选表（广东内置两套，其他省内置/用户提供分类样表同理）；湖南内置样表没分安全/质量，一律监理2015-4；以后新增省份若有分类样表照此办理。

用法：
  python build_case.py case.json [输出目录]
"""
import atexit
import copy
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.image.image import Image as DocxImage
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.table import Table

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
TPL_HN_REPLY = os.path.join(SKILL, 'assets/hunan/监理2015-4-监理通知回复单-空白模板.docx')
TPL_HN_ANNEX = os.path.join(SKILL, 'assets/hunan/整改照片对照表-附页模板.docx')
TPL_GD_REPLY = os.path.join(SKILL, 'assets/guangdong/GDAQ30309-安全隐患整改通知回复-空白模板.docx')
TPL_GD_QUALITY = os.path.join(SKILL, 'assets/guangdong/GD-B-216-监理通知回复单-空白模板.docx')
# 通知单（下发）官方空白模板
TPL_GDAQ30308_NOTICE = os.path.join(SKILL, 'assets/guangdong/GDAQ30308-安全隐患整改通知-空白模板.docx')
TPL_GDB215_NOTICE = os.path.join(SKILL, 'assets/guangdong/GD-B-215-监理通知单-空白模板.docx')
TPL_HN_NOTICE = os.path.join(SKILL, 'assets/hunan/监理2015-3-监理通知单-空白模板.docx')

BODY_FONT = '宋体'
# 标准文书排版：中文宋体、阿拉伯数字与西文用 Times New Roman（公文通例）
BODY_ASCII_FONT = 'Times New Roman'
STD_LINE_PT = 22.0      # 五号字正文的固定行距（磅），比 1.25 倍更鬆透好读
DATE_RE = re.compile(r'^\d{4}年\d{1,2}月\d{1,2}日$')


def _parse_cn_date(text):
    """'2026年11月30日' -> datetime.date；解析失败返回 None。"""
    if not text:
        return None
    m = re.search(r'(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日', text)
    if not m:
        return None
    import datetime
    try:
        return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _deadline_text(case):
    """整改期限：优先用 notice.deadline；否则发文日期 + notice.deadline_days（默认 3 天）。
    返回 '2026年12月3日' 形式的字符串；都没有则返回 None（表内留手填横线）。"""
    n = case['notice']
    if n.get('deadline'):
        return n['deadline']
    d0 = _parse_cn_date(n.get('date'))
    if d0:
        import datetime
        days = int(n.get('deadline_days') or 3)
        d = d0 + datetime.timedelta(days=days)
        return '%d年%d月%d日' % (d.year, d.month, d.day)
    return None


# 签发单位 → 表式与用语（2026-11-30 用户定）：
#   监理机构下发 → 一律用工程所在地省统表（guangdong-*-notice / hunan-notice），
#                  "监理下发的单子只可能是监理通知单格式"，不存在内部单版式；
#   建设单位（甲方）/ 政府检查部门下发 → 借官方版式改（notice-adapted），
#                  签署栏、注文、复查去向按签发单位改，不冒用监理统表身份；
#   项目部 / 技术部内部 → 原单回填（inline-notice），备注里"项目部"口径本来就对。
_ISSUER_HINTS = (
    ('supervisor', ('监理', '总监')),
    ('owner', ('建设', '甲方', '业主', '开发商', '代建', '投资')),
    ('gov', ('政府', '住建', '质监', '安监', '监督站', '检查', '执法', '管委会', '街道')),
)


def _issuer_kind(n):
    """判断签发单位类型：supervisor / owner / gov / internal。

    `notice.issuer_type` 显式指定优先（甲方名称里不带"建设/甲方"这类词时用）；
    否则按 issuer 文本猜；都没有（内部单底稿常不写签发方）按 internal 处理。
    """
    explicit = (n.get('issuer_type') or '').strip()
    if explicit in ('supervisor', 'owner', 'gov', 'internal'):
        return explicit
    s = (n.get('issuer') or '').strip()
    for kind, keys in _ISSUER_HINTS:
        if any(k in s for k in keys):
            return kind
    return 'internal'


def _report_phrase(n):
    """整改完成后"报谁复查"——随签发单位变，别一律写"报我部"。"""
    return {'supervisor': '报我部复查验收',
            'owner': '报建设单位复查',
            'gov': '报检查组复查',
            'internal': '报项目部复查验收'}[_issuer_kind(n)]


def _rectify_requirement(case):
    """末段整改要求（空一行、缩进两字）。期限缺失时不写"整改截止"，改留手填下划线。

    "技术交底"按类别措辞：安全类写"安全技术交底"，质量类写"施工技术交底"，
    避免质量类通知单里出现"安全技术交底"这种不搭的口吻（2026-12-01 评审指出）。
    """
    dl = _deadline_text(case)
    tail = _report_phrase(case['notice'])
    jarg = ('安全技术交底' if case.get('category') == 'safety'
            else '施工技术交底' if case.get('category') == 'quality'
            else '技术交底')
    if dl:
        return ('现要求贵司立即进行整改，做好%s工作，整改截止%s，'
                '自检合格后%s。' % (jarg, dl, tail))
    return ('现要求贵司立即进行整改，做好%s工作，整改完成后'
            '自检合格即%s。' % (jarg, tail))


# ---------------- 校验 ----------------
def validate(case):
    errs, warns = [], []
    if case.get('output') == 'notice':
        return validate_notice(case)
    allowed_forms = ('guangdong-safety', 'guangdong-quality', 'hunan-2015-4',
                     'hunan-2015-4-adapted', 'inline-original')
    form = case.get('form')
    if form not in allowed_forms:
        errs.append('case.json 缺少/未知 form（%s）；必须显式指定：%s'
                    % (form or '空', ' / '.join(allowed_forms)))
    for k in ('project', 'notice', 'reply'):
        if k not in case:
            errs.append('缺少顶层字段 %s' % k)
    if errs:
        return errs, warns

    n, r = case['notice'], case['reply']
    inline = case.get('form') == 'inline-original'
    adapted = case.get('form') == 'hunan-2015-4-adapted'
    if inline:
        src = n.get('source')
        if not src:
            errs.append('notice.source（原整改单文件）为空')
        elif not os.path.exists(src):
            errs.append('原整改单不存在：%s' % src)
        if not r.get('result'):
            errs.append('reply.result（整改结果栏文字）为空')
    for k, name in (('no', '通知单编号'), ('issuer', '监理机构'), ('to', '受检单位')):
        if not n.get(k) and not (inline and k in ('no', 'issuer')):
            # 借版式改的内部单常常只有日期、没有编号：允许 no 为空，但必须有 date，
            # 正文按"我方接到<日期>的整改通知单后"写，编号栏留手填横线。
            if not (adapted and k == 'no' and n.get('date')):
                errs.append('notice.%s（%s）为空' % (k, name))
    for k, name in (('no', '回复单编号'), ('to', '致送单位'), ('contractor', '施工单位')):
        # 借监理表式的内部单可以只有通知单编号，回复单编号留空由项目部编
        if not r.get(k) and not inline and not (k == 'no' and adapted):
            errs.append('reply.%s（%s）为空' % (k, name))
    if r.get('date') and not DATE_RE.match(r['date']):
        errs.append('reply.date 格式应为 2026年7月7日')

    items = r.get('items') or []
    if not items and case.get('form') not in ('hunan-2015-4', 'hunan-2015-4-adapted',
                                              'inline-original', 'guangdong-quality',
                                              'guangdong-safety'):
        errs.append('reply.items 为空')
    seen = set()
    for i, it in enumerate(items, 1):
        if not it.get('text'):
            errs.append('第 %d 条整改内容为空' % i)
        if it.get('no') in seen:
            errs.append('整改内容编号重复：%s' % it.get('no'))
        seen.add(it.get('no'))

    # 附页条目：有 annex 就按 annex 出附页（主表条目可不再挂照片），否则沿用 items
    annex = [] if r.get('no_annex') else (r.get('annex') or items)
    seen_a = set()
    for i, it in enumerate(annex, 1):
        if not it.get('text'):
            errs.append('附页第 %d 条缺整改情况描述（annex[].text）' % i)
        if it.get('no') in seen_a:
            errs.append('附页条目编号重复：%s' % it.get('no'))
        seen_a.add(it.get('no'))
        ph = it.get('photos') or {}
        after = [p for p in ph.get('after') or [] if p]
        before = [p for p in ph.get('before') or [] if p]
        if not after:
            errs.append('附页第 %d 条（%s）没有整改后照片' % (i, it.get('no')))
        if not before:
            warns.append('附页第 %d 条没有整改前照片，该组只放整改后照片与描述（不留整改前空栏）' % i)
        for p in after + before:
            if not os.path.exists(p):
                errs.append('照片不存在：%s' % p)

    known = {it.get('from') for it in annex if it.get('from')}
    if r.get('no_annex'):
        return errs, warns   # 整改情况直接写主表，不需要 from 引用
    missing = [i for i in range(1, len(n.get('items') or []) + 1) if i not in known]
    if n.get('items') and missing:
        warns.append('通知单第 %s 条未被任何整改条目引用（from 字段）' % missing)
    return errs, warns




# ---------------- 湖南：监理 2015-4 回复单 ----------------
def _set_run_fmt(r, size=10.5, underline=False, ascii_font=None):
    r.font.size = Pt(size)
    r.font.name = BODY_FONT
    rPr = r._element.get_or_add_rPr()
    rf = rPr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rPr.append(rf)
    rf.set(qn('w:eastAsia'), BODY_FONT)
    if ascii_font:
        # 中文走宋体、数字与字母走西文字体，才不会出现"2026年10月"里数字忽宽忽窄
        rf.set(qn('w:ascii'), ascii_font)
        rf.set(qn('w:hAnsi'), ascii_font)
    if underline:
        r.font.underline = True


def _fill_tab(p, text, size=10.5, which=0):
    """把段落里第 which 个“制表符 run”换成带下划线的文字（模板用 leader 下划线画空栏）。"""
    idx = [i for i, r in enumerate(p.runs) if '\t' in r.text]
    if len(idx) <= which:
        raise RuntimeError('段落没有第 %d 个制表符：%r' % (which, p.text))
    r = p.runs[idx[which]]
    r.text = text
    _set_run_fmt(r, size, underline=True)
    return r


def _no_with_prefix(prefix, no):
    """表号行拼接：编号本身已含表号时不再重复前缀。

    统表表号行长这样：``GDAQ30309  □`` / ``GD-B-216□□□``，方格原本是填短序号用的。
    但用户给编号的习惯不一：有人写 "GDAQ30309 2026 014"，有人写 "014"。若一律
    ``prefix + 编号``，前者会变成 "GDAQ30309  GDAQ30309 2026 014"（2026-11-30 实测发现）。
    通知单侧早有这个判断，回复单侧漏了，这里统一成一处实现。
    """
    no = (no or '').strip()
    if not no:
        return prefix
    return no if no.startswith(prefix) else '%s  %s' % (prefix, no)


def _build_reply_official_style(case, tpl_path, out_path=None,
                                head_label_starts=('工程名称', '工程项目名称'),
                                attach_prefix='附件：', table_no_prefix=None):
    """湖南 2015-4 / 广东 GD-B-216 共用：复制官方空表，填表头、致、正文、整改情况、附件行。

    两张表都是 1 列多行的单表，行序一致：致 / 正文 / 附件 / 说明 / 空白 / 签字 / 复查意见。
    差异只在表号行、表头标签、附件行前缀，全部由参数控制，版式仍锁在各自模板里。
    """
    doc = docx.Document(tpl_path)
    n, r = case['notice'], case['reply']
    reply_no = r.get('no') or n.get('no') or ''

    # 表号行（广东 GD-B-216：GD-B-216□□□ → GD-B-216  编号）
    if table_no_prefix:
        p_no = next((p for p in doc.paragraphs[:4]
                     if p.text.strip().startswith(table_no_prefix)), None)
        if p_no is not None and p_no.runs:
            p_no.runs[0].text = _no_with_prefix(table_no_prefix, reply_no)
            for extra in p_no.runs[1:]:
                extra.text = ''
            _set_run_fmt(p_no.runs[0], 10.5)

    # 表头：工程（项目）名称 / 编号
    # 统表用两个制表位定位：第 2 个 tab 专门把“编号：”送到右边。不能把它替换掉，
    # 否则编号会紧跟工程名称跑到左边——只在名称标签后插入工程名即可。
    head = next((p for p in doc.paragraphs
                 if '编号' in p.text and any(s in p.text for s in head_label_starts)), None)
    if head is None:
        raise RuntimeError('模板表头找不到工程名称/编号行')
    pPr_h = head._p.get_or_add_pPr()
    old_tabs = pPr_h.find(qn('w:tabs'))
    if old_tabs is not None:
        pPr_h.remove(old_tabs)
    head.paragraph_format.tab_stops.add_tab_stop(Cm(0.15), WD_TAB_ALIGNMENT.LEFT)
    try:
        sec = doc.sections[0]
        right_cm = (sec.page_width - sec.left_margin - sec.right_margin) / 360000
    except Exception:
        right_cm = 19.0
    head.paragraph_format.tab_stops.add_tab_stop(Cm(right_cm - 0.1), WD_TAB_ALIGNMENT.RIGHT)

    name_label = next((x for x in head.runs
                       if any(x.text.startswith(s) for s in head_label_starts)), None)
    if name_label is None:
        raise RuntimeError('模板表头找不到工程名称标签')
    nr = OxmlElement('w:r')
    name_label._element.addnext(nr)
    from docx.text.run import Run
    name_run = Run(nr, head)
    name_run.text = case['project']
    _set_run_fmt(name_run, 10.5, underline=True)

    if reply_no:
        tail = head.add_run(reply_no)
        _set_run_fmt(tail, 10.5, underline=True)
    else:
        # 编号留空：行末空格与 leader 制表符都不出线，改用全角下划线字符画可手填的横线
        _set_run_fmt(head.add_run('＿' * 7), 10.5)

    t = doc.tables[0]
    # 致：____（项目监理机构）
    _fill_tab(t.rows[0].cells[0].paragraphs[0], r['to'])
    # 我方接到编号为____的监理通知单后。
    # 例外：原单没有编号、只有日期时写"我方接到<日期>的整改通知单后"，不能写"接到编号为<日期>"
    # （SKILL.md 步骤 4 的措辞规则，脚本在这里落地，各 form 通用）。
    p_body = t.rows[1].cells[0].paragraphs[0]
    body_no = reply_no or n.get('no') or ''
    if body_no and not _parse_cn_date(body_no):
        _fill_tab(p_body, body_no)
    else:
        for run in p_body.runs:
            if '接到编号为' in run.text:
                run.text = run.text.replace('接到编号为', '接到')
        _fill_tab(p_body, body_no or (n.get('date') or ''))

    # 主表内容顺序：正文 → 整改情况（直接写，不带“需要说明的情况：”提示标签）→ 附件行。
    # 模板提示文字不进成品；附件行挪到内容之后（正式文件惯例：附件在最后）。
    note = r.get('note') or ''
    paras = [x for x in note.split('\n') if x.strip()]
    if not paras:
        paras = ['%s、%s' % (it.get('no'), it['text'])
                 for it in (r.get('items') or []) if it.get('text')]
    label = r.get('note_label', '')
    if label and paras:
        paras[0] = label + paras[0]

    c2 = t.rows[2].cells[0]
    p0 = c2.paragraphs[0]
    for extra in c2.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    for x in list(p0.runs):
        x._element.getparent().remove(x._element)
    for i, txt in enumerate(paras):
        p = p0 if i == 0 else c2.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        # 12 条整改情况要"条条一样"：模板原来只给首行加 21pt（空两格）缩进，
        # 第 1 条左边缘空一大块、和后面 11 条对不齐，用户反复指出这个空白。
        # 现在按标准文书统一首行缩进两字符（字号×2），条条对齐，回行回到左边。
        body_size = r.get('note_font', 9.5)
        p.paragraph_format.first_line_indent = Pt(body_size * 2)
        p.paragraph_format.left_indent = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = r.get('note_spacing', 1.15)
        _set_run_fmt(p.add_run(txt), body_size, ascii_font=BODY_ASCII_FONT)
    tr2 = t.rows[2]._tr.get_or_add_trPr()
    h2 = tr2.find(qn('w:trHeight'))
    if h2 is None:
        h2 = OxmlElement('w:trHeight'); tr2.append(h2)
    # 行高按实际行数＋字号估算，atLeast 允许内容自行撑开，不会切字。
    per_line = (r.get('note_font', 9.5) / 28.35) * r.get('note_spacing', 1.15)
    est = max(1.0, len(paras) * per_line * 1.06 + 0.15)
    h2.set(qn('w:val'), str(int(est * 567)))
    h2.set(qn('w:hRule'), 'atLeast')
    c2.vertical_alignment = WD_ALIGN_VERTICAL.TOP

    c3 = t.rows[3].cells[0]
    p3 = c3.paragraphs[0]
    for x in list(p3.runs):
        x._element.getparent().remove(x._element)
    for extra in c3.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    # 附件行：模板默认提示不是正式内容，按附页组数自动生成，或者用 attach_label 覆盖。
    n_annex = len(r.get('annex') or r.get('items') or [])
    attach = r.get('attach_label') or (
        ('%s整改照片及情况描述（共%d条）' % (attach_prefix, n_annex)) if n_annex
        else ('%s整改情况说明' % attach_prefix))
    _set_run_fmt(p3.add_run(attach), 10.5)

    # 原第 5 行（空白内容区）不再需要，删掉避免正文与签字行之间空一大截
    t._tbl.remove(t.rows[4]._tr)

    # 正文较长时脚注容易被挤到第 2 页形成孤页：压紧表前空距与脚注段前距
    if len(paras) > 6:
        for par in doc.paragraphs[:4]:
            par.paragraph_format.space_after = Pt(0)
        for par in doc.paragraphs:
            if par.text.startswith('注：'):
                par.paragraph_format.space_before = Pt(0)

    if out_path:
        doc.save(out_path)
    return doc


def build_reply_hunan(case, out_path=None):
    return _build_reply_official_style(case, TPL_HN_REPLY, out_path)


def build_reply_gd_quality(case, out_path=None):
    """复制广东 GD-B-216《监理通知回复单》（2024 版）空表，填表号/工程项目名称/致/正文。

    广东质量类（监理下发）用这张表。版式与湖南 2015-4 同构，但表号行、表头标签、
    附件行前缀不同（官方用“附：”）；签章与复查意见栏保持模板空白，附页仍走三行制。
    """
    return _build_reply_official_style(
        case, TPL_GD_QUALITY, out_path,
        head_label_starts=('工程项目名称', '工程名称'),
        attach_prefix='附：', table_no_prefix='GD-B-216')


# ---------------- 广东：安全类 GDAQ30309 回复单 ----------------
def build_reply_gd_safety(case, out_path=None):
    """复制广东 GDAQ30309 空白统表，填表号／工程名称／致／正文引句／逐条整改内容。

    签发方是项目监理机构的安全隐患整改通知 → 报监理复查用这张表；
    签章与审查栏一律保持模板空白。逐条内容与前后照片放附页（build_annex）。
    """
    doc = docx.Document(TPL_GD_REPLY)
    n, r = case['notice'], case['reply']

    # 表号行：GDAQ30309  □ → GDAQ30309  009
    p_no = doc.paragraphs[2]
    if p_no.runs:
        p_no.runs[0].text = _no_with_prefix('GDAQ30309', r.get('no', ''))
        _set_run_fmt(p_no.runs[0], 10.5)

    # 表头工程名称：保留前置制表位，只在“工程名称：”标签后插入工程名
    head = doc.paragraphs[3]
    name_label = next((x for x in head.runs if x.text.startswith('工程名称')), None)
    if name_label is None:
        raise RuntimeError('模板表头找不到“工程名称：”')
    nr = OxmlElement('w:r')
    name_label._element.addnext(nr)
    from docx.text.run import Run
    name_run = Run(nr, head)
    name_run.text = case['project']
    _set_run_fmt(name_run, 10.5, underline=True)

    t = doc.tables[0]
    # 致：　XXX　（项目监理机构）——参考 GDAQ30309 006 填好的样表：用全角空格，不用制表位
    p0 = t.rows[0].cells[0].paragraphs[0]
    p0.runs[0].text = '致：\u3000'
    _set_run_fmt(p0.runs[0], 10.5)
    if len(p0.runs) > 1:
        p0.runs[1].text = r['to']
        _set_run_fmt(p0.runs[1], 10.5, underline=True)
    if len(p0.runs) > 2:
        p0.runs[2].text = '\u3000（项目监理机构）'
        _set_run_fmt(p0.runs[2], 10.5)

    # 正文：参考 006 样表，编号/日期与后半句合成一段，中间不留制表位空档
    p1 = t.rows[1].cells[0].paragraphs[0]
    p2 = t.rows[2].cells[0].paragraphs[0]
    m = re.match(r'(\d{4})年(\d{1,2})月(\d{1,2})日', n.get('date') or '')
    y, mo, d = (m.group(1), m.group(2), m.group(3)) if m else ('', '', '')
    rest = p2.text or '安全隐患整改通知后，已按要求完成了整改工作，现报上，请予以复查。'
    for run in p1.runs:
        run.text = ''
    p1.runs[0].text = '我方接到编号为 '
    _set_run_fmt(p1.runs[0], 10.5)
    for seg, underline in [(n['no'], True), (' 的 ', False),
                           (y, True), (' 年 ', False),
                           (mo, True), (' 月 ', False),
                           (d, True), (' 日' + rest, False)]:
        rr = p1.add_run(seg)
        _set_run_fmt(rr, 10.5, underline=underline)
    p2.text = ''
    p2.paragraph_format.space_before = Pt(0)

    # 第 4 行：附：整改情况说明及整改前后照片对照（共 N 条）——与 006 样表一致；
    # 逐条情况写在附页描述行，主表不再堆长文（签章与审查栏保持空白）。
    # N 取附页组数（annex 优先），items 留空时也不会漏。
    n_items = len(r.get('annex') or r.get('items') or [])
    if n_items:
        c = t.rows[3].cells[0]
        p = c.paragraphs[0]
        for run in list(p.runs):
            run._element.getparent().remove(run._element)
        rr = p.add_run('附：整改情况说明及整改前后照片对照（共%d条）' % n_items)
        _set_run_fmt(rr, 10.5)

    if out_path:
        doc.save(out_path)
    return doc


# 湖南 2015-4 版式复用时的默认改写（内部整改单：没有监理参与）
HUNAN_ADAPT = {
    # 致行直接写发文单位全称（工程名称全称+项目部），不再额外挂"（发文单位）"说明
    'to_suffix': '',
    # 正文引句：有编号时保留"编号为"；无编号/只有日期的情况由
    # _build_reply_official_style 统一处理，这里默认不动，需要时再显式设 'body_no_lead': '接到'
    'body_no_lead': None,
    'body_word': '整改通知单',
    'sign_left': '整改单位（盖章）',
    'sign_left_person': '整改负责人（签字）：',
    'sign_right': '项目部（盖章）',
    'sign_right_person': '项目技术负责人（签字）：',
    'note_label': '整改情况说明：',
    'footnote': '注：本表一式三份，项目部、整改单位、存档各一份。',
}


def _replace_runs_text(paras, pairs):
    for p in paras:
        for r in p.runs:
            t = r.text
            if not t:
                continue
            new = t
            for a, b in pairs:
                new = new.replace(a, b)
            if new != t:
                r.text = new


def build_reply_hunan_adapted(case, out_path=None):
    """借湖南《监理通知回复单》监理2015-4 的版式，台头与签收人按实际内容改写。

    用于湖南质量类内部整改单：没有省统表，又不想只做"原单回填"时，
    保留 2015-4 的分栏与留白，把"监理"角色换成实际签发/验收方：
      表号（湘质监统编 / 监理 2015-4）→ 删除（避免冒用统表号）
      标题 → 按内容改（质量问题整改回复单 / 安全隐患整改回复单）
      致：（项目监理机构）→ 致：工程名称全称+项目部（原整改单发文单位）
      接到编号为XXX的监理通知单后 → 接到<日期>的整改通知单后（原单无编号时）
      施工项目经理部 / 项目经理 → 整改单位 / 整改负责人
      项目监理机构 / 总监理工程师 → 项目部 / 项目技术负责人
    以上各项均可在 reply.labels 里逐条覆盖。
    """
    lab = dict(HUNAN_ADAPT)
    lab.update(case['reply'].get('labels') or {})
    r = case['reply']

    c2 = json.loads(json.dumps(case, ensure_ascii=False, default=str))
    r2 = c2['reply']
    # 回复单的“致”＝整改单的发文单位（要求整改、负责复查的一方），不是被整改的劳务单位
    r2['to'] = r.get('to') or case['notice'].get('issuer') or ''
    if not r2.get('note'):
        res = r.get('result')
        if isinstance(res, (list, tuple)):
            r2['note'] = '\n'.join([str(x) for x in res if str(x).strip()])
        elif res:
            r2['note'] = str(res)

    # 提示标签改由 build_reply_hunan 直接加在正文首行（模板原提示行已挪作附件行）
    if c2['reply'].get('note') and not c2['reply'].get('note_label'):
        c2['reply']['note_label'] = lab['note_label']
    doc = build_reply_hunan(c2, None)

    # 1) 删掉统表表号两行，标题按内容改
    for p in list(doc.paragraphs):
        txt = p.text.strip()
        if txt == '湘质监统编' or txt.startswith('监理 2015') or txt.startswith('监理2015'):
            p._p.getparent().remove(p._p)
    is_q = case.get('category') == 'quality'
    title = r.get('title') or ('质量问题整改回复单' if is_q else '安全隐患整改回复单')
    for p in doc.paragraphs:
        if p.text.strip() == '监理通知回复单':
            p.runs[0].text = title
            for extra in p.runs[1:]:
                extra.text = ''

    # 2) 角色改写：致送对象、正文用词、签署块
    t = doc.tables[0]
    # 主表删掉了原“需要说明的情况”空白行（index 4），后续行号前移一位。
    # 行索引硬编码，模板行数不足时跳过，避免换模板直接抛 IndexError。
    idxs = [i for i in (0, 1, 3, 4, 5, 8, 10, 11) if i < len(t.rows)]
    cells = [t.rows[i].cells[0].paragraphs for i in idxs]
    paras = [p for ps in cells for p in ps]
    rules = [
        ('（项目监理机构）', lab['to_suffix']),
        ('的监理通知单后', '的%s后' % lab['body_word']),
        ('施工项目经理部（盖章）', lab['sign_left']),
        ('项目经理（签字）：', lab['sign_left_person']),
        ('项目监理机构（盖章）', lab['sign_right']),
        ('总监理工程师/专业监理工程师（签字）：', lab['sign_right_person']),
        ('需要说明的情况：', lab['note_label']),
    ]
    # body_no_lead 默认 None：有编号时保留"编号为"，只有显式设了才替换
    if lab.get('body_no_lead'):
        rules.insert(0, ('接到编号为', lab['body_no_lead']))
    _replace_runs_text(paras, rules)
    _replace_runs_text([p for p in doc.paragraphs if p.text.startswith('注：')], [])
    for p in doc.paragraphs:
        if p.text.startswith('注：') and p.runs:
            p.runs[0].text = lab['footnote']
            for extra in p.runs[1:]:
                extra.text = ''

    if out_path:
        doc.save(out_path)
    return doc


def build_reply(case, out_path=None):
    if case.get('form') == 'guangdong-safety':
        return build_reply_gd_safety(case, out_path)
    if case.get('form') == 'guangdong-quality':
        return build_reply_gd_quality(case, out_path)
    if case.get('form') == 'hunan-2015-4':
        return build_reply_hunan(case, out_path)
    if case.get('form') == 'hunan-2015-4-adapted':
        return build_reply_hunan_adapted(case, out_path)
    if case.get('form') == 'inline-original':
        return build_reply_inline(case, out_path)
    raise RuntimeError('case.json 缺少/未知 form，拒绝出表：%s' % case.get('form'))


# ================================================================
# 通知单（下发）：output = "notice"
# 三层结构与回复单相同，只是输出换成"下发通知单"，措辞主体从"我方已整改"换成
# "经检查发现…限于…前整改"。表式分支与回复单对称：
#   guangdong-safety-notice  → GDAQ30308 安全隐患整改通知（广东+监理+安全）
#   guangdong-quality-notice → GD-B-215  监理通知单（广东+监理+质量）
#   hunan-notice             → 监理2015-3 监理通知单（湖南+监理，不分安全/质量）
#   notice-adapted           → 外省/内部表无样表同意自制：借官方版式、删表号、按内容改台头
#   inline-notice            → 以用户给的内部整改单为底稿回填（照原单格式再下发一张），
#                              版式、表号、栏目全按原单，不套任何内置统表
# ================================================================
NOTICE_FORMS = ('guangdong-safety-notice', 'guangdong-quality-notice',
                'hunan-notice', 'notice-adapted', 'inline-notice')


def validate_notice(case):
    """通知单模式的校验：只需要 project / notice，不需要 reply。"""
    errs, warns = [], []
    form = case.get('form')
    if form not in NOTICE_FORMS:
        errs.append('通知单 case.json 缺少/未知 form（%s）；必须显式指定：%s'
                    % (form or '空', ' / '.join(NOTICE_FORMS)))
    # category 与 form 必须一致：form 决定用哪张表，category 决定措辞/附页标题。
    # 两者填反了会出"安全表写质量话"的错件，宁可报错也不静默猜（2026-12-01 评审指出）。
    cat = case.get('category')
    if ((form == 'guangdong-safety-notice' and cat != 'safety') or
            (form == 'guangdong-quality-notice' and cat != 'quality')):
        errs.append('form=%s 与 category=%s 不一致：广东安全表须 category=safety，'
                    '质量表须 category=quality；form 定表式、category 定措辞，两者必须相符'
                    % (form, cat or '空'))
    if not case.get('project'):
        errs.append('project（工程名称）为空')
    n = case.get('notice') or {}
    if not n:
        errs.append('缺少顶层字段 notice')
        return errs, warns
    # 编号：GDAQ30308/GD-B-215/监理2015-3 都要求编号；用户未给时留空手填，给 WARN
    if not n.get('no'):
        warns.append('notice.no（通知单编号）为空，表内将留手填横线')
    if not n.get('to'):
        warns.append('notice.to（致：施工单位/施工项目经理部）为空，将用模板默认对象')
    out_name = case.get('out_name') or ''
    if '（编号）' in out_name or '(编号)' in out_name:
        warns.append('out_name 含"（编号）"占位：脚本原样使用、不会替换成真实编号，'
                     '成品会真的叫这个名字；请把编号写进去或省略 out_name')
    if n.get('date') and not DATE_RE.match(n['date']):
        errs.append('notice.date 格式应为 2026年11月30日')
    if n.get('deadline') and not DATE_RE.match(n['deadline']):
        errs.append('notice.deadline 格式应为 2026年12月3日')
    items = n.get('items') or []
    if not items:
        errs.append('notice.items（逐条问题）为空')
    # 原单回填：必须有底稿，且底稿里要能找到项目名称/受检单位/整改内容三栏
    if form == 'inline-notice':
        src = n.get('source')
        if not src:
            errs.append('notice.source（作为底稿的内部整改单）为空')
        elif not os.path.exists(src):
            errs.append('底稿文件不存在：%s' % src)
        kind = _issuer_kind(n)
        if kind != 'internal':
            errs.append(
                '签发方为%s，不能用 inline-notice（内部单版式）：监理下发一律用省统表，'
                '建设单位/政府部门下发用 notice-adapted 并按签发单位改签署与注文'
                % ('监理机构' if kind == 'supervisor'
                   else '建设单位' if kind == 'owner' else '政府检查部门'))
        if '监理' in (n.get('title') or ''):
            errs.append('内部单（项目部/技术部下发）台头不能写"监理通知单"：'
                        '监理下发要走省统表，内部下发用《整改通知单》《质量整改通知单》')
    if n.get('issuer_type') and n['issuer_type'] not in ('supervisor', 'owner', 'gov', 'internal'):
        errs.append('notice.issuer_type 只能是 supervisor / owner / gov / internal')
    # 统表是监理表式：签发方是建设单位/政府却套省统表，等于冒用监理身份
    if form in ('guangdong-safety-notice', 'guangdong-quality-notice', 'hunan-notice') \
            and _issuer_kind(n) in ('owner', 'gov'):
        warns.append('签发方不是监理机构，却套了省统表（监理表式）；'
                     '建设单位/政府部门下发改用 notice-adapted 借版式、按签发单位改签署栏')
    seen = set()
    for i, it in enumerate(items, 1):
        if not it.get('text'):
            errs.append('问题第 %d 条描述为空' % i)
        if it.get('no') in seen:
            errs.append('问题编号重复：%s' % it.get('no'))
        seen.add(it.get('no'))
        before = [p for p in (it.get('photos') or {}).get('before') or [] if p]
        if not before:
            warns.append('问题第 %d 条没有现场照片，附页该组只有描述' % i)
        for p in before:
            if not os.path.exists(p):
                errs.append('照片不存在：%s' % p)
    return errs, warns


def _fill_notice_head(doc, case, label_starts, table_no_prefix=None):
    """通知单表头：工程名称/编号右对齐、表号行填编号。与回复单共用同一套制表位逻辑。"""
    n = case['notice']
    no = n.get('no') or ''
    # 表号行：GDAQ30308  □ → GDAQ30308  编号；GD-B-215□□□ → GD-B-215  编号；
    # 借版式改（notice-adapted）要删表号，不冒用统表号。
    if table_no_prefix:
        p_no = next((p for p in doc.paragraphs[:4]
                     if p.text.strip().startswith(table_no_prefix)), None)
        if p_no is not None and p_no.runs:
            if case.get('form') == 'notice-adapted':
                p_no.runs[0].text = ''
                for extra in p_no.runs[1:]:
                    extra.text = ''
            else:
                # 编号已含表号（如 "GDAQ30308 2026 007"）时不再重复前缀
                p_no.runs[0].text = _no_with_prefix(table_no_prefix, no)
                for extra in p_no.runs[1:]:
                    extra.text = ''
    head = next((p for p in doc.paragraphs
                 if '编号' in p.text and any(s in p.text for s in label_starts)), None)
    if head is None:
        raise RuntimeError('模板表头找不到工程名称/编号行')
    pPr_h = head._p.get_or_add_pPr()
    old_tabs = pPr_h.find(qn('w:tabs'))
    if old_tabs is not None:
        pPr_h.remove(old_tabs)
    head.paragraph_format.tab_stops.add_tab_stop(Cm(0.15), WD_TAB_ALIGNMENT.LEFT)
    try:
        sec = doc.sections[0]
        right_cm = (sec.page_width - sec.left_margin - sec.right_margin) / 360000
    except Exception:
        right_cm = 19.0
    head.paragraph_format.tab_stops.add_tab_stop(Cm(right_cm - 0.1), WD_TAB_ALIGNMENT.RIGHT)
    name_label = next((x for x in head.runs
                       if any(x.text.startswith(s) for s in label_starts)), None)
    if name_label is None:
        raise RuntimeError('模板表头找不到工程名称标签')
    nr = OxmlElement('w:r')
    name_label._element.addnext(nr)
    from docx.text.run import Run
    name_run = Run(nr, head)
    name_run.text = case['project']
    _set_run_fmt(name_run, 10.5, underline=True)
    if no:
        tail = head.add_run(no)
        _set_run_fmt(tail, 10.5, underline=True)
    else:
        _set_run_fmt(head.add_run('＿' * 7), 10.5)


def _fill_cell_lines(cell, lines, size=10.5, spacing=1.25, row=None,
                     indent_chars=0, line_pt=None, justify=False, hanging=False,
                     base_left=None):
    """把一组文字逐段写进单列单元格。

    支持的排版参数（按公文/标准文书习惯美化，缺省时行为与原来一致）：
      indent_chars —— 首行缩进字符数（2 = 空两格）；
      hanging      —— True 时按悬挂缩进排：编号顶格、回行与编号后的文字左对齐；
      line_pt      —— 固定行距（磅），给了就不用倍数行距；
      justify      —— 两端对齐（公文正文默认两端对齐，视觉更齐整）；
      base_left    —— 段落左缩进基准（一般取"内容："标签行的缩进），
                      让条目编号与上一行标签左对齐，不会缩到标签左边去。

    lines 的元素可以是字符串，也可以是 dict，用 text / indent_chars / hanging /
    space_before / space_after / justify 逐段覆盖上面的缺省值。
    """
    p0 = cell.paragraphs[0]
    if base_left is None:
        base_left = p0.paragraph_format.left_indent or 0
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    for x in list(p0.runs):
        x._element.getparent().remove(x._element)
    for i, item in enumerate(lines):
        spec = {'text': item} if isinstance(item, str) else dict(item)
        txt = spec.get('text') or ''
        p = p0 if i == 0 else cell.add_paragraph()
        hg = spec.get('hanging', hanging)
        ic = spec.get('indent_chars', indent_chars)
        p.alignment = (WD_ALIGN_PARAGRAPH.JUSTIFY if spec.get('justify', justify)
                       else WD_ALIGN_PARAGRAPH.LEFT)
        # 缩进：用 twips 直接写，字符数×字号才是真的"两格"，不受模板原有缩进干扰
        em = int(size * 12700)       # 一个汉字的宽度（EMU：磅×12700）
        left = int(base_left)
        first = 0
        if hg:
            # 悬挂宽度按编号的实际字宽算：数字半角约 0.5 字、顿号全角 1 字。
            # '1、'=1.5 字、'10、'=2 字——回行才与编号后的文字左对齐。
            # 固定 2 字时，'1、' 回行偏右、'10、' 回行偏左（2026-12-01 评审指出）。
            m = re.match(r'^\s*(\d+)[、.]', txt)
            width = (len(m.group(1)) * 0.5 + 1.0) if m else float(max(ic, 2))
            left = int(base_left + em * width)
            first = -int(em * width)
        elif ic:
            first = em * ic
        p.paragraph_format.left_indent = int(left)
        p.paragraph_format.first_line_indent = int(first)
        p.paragraph_format.space_before = Pt(spec.get('space_before', 0))
        p.paragraph_format.space_after = Pt(spec.get('space_after', 0))
        if line_pt:
            p.paragraph_format.line_spacing = Pt(line_pt)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        else:
            p.paragraph_format.line_spacing = spacing
        _set_run_fmt(p.add_run(txt), size, ascii_font=BODY_ASCII_FONT)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    if row is not None:
        trPr = row._tr.get_or_add_trPr()
        h = trPr.find(qn('w:trHeight'))
        if h is None:
            h = OxmlElement('w:trHeight'); trPr.append(h)
        per_line = (line_pt / 28.35) if line_pt else (size / 28.35) * spacing
        est = max(1.0, len(lines) * per_line * 1.08 + 0.2)
        h.set(qn('w:val'), str(int(est * 567)))
        h.set(qn('w:hRule'), 'atLeast')


def _notice_items_text(case, punct=True):
    """逐条问题转成"1、……；"的标准条目写法。

    punct=True 时统一句末标点：去掉用户原文末尾的花式标点，逐条以分号收尾
    （最后一条后面还要接整改要求，仍用分号），整段读起来是一句话，符合文书习惯。
    """
    lines = []
    for it in case['notice'].get('items') or []:
        if not it.get('text'):
            continue
        txt = it['text'].strip()
        if punct:
            txt = re.sub(r'[；;。，,、\s]+$', '', txt) + '；'
        lines.append('%s、%s' % (it.get('no'), txt))
    return lines


def _build_notice_safety(case, out_path=None):
    """GDAQ30308 安全隐患整改通知：致 / 经检查发现… / 逐条隐患 / 限于…前整改 / 签章签收留空。"""
    doc = docx.Document(TPL_GDAQ30308_NOTICE)
    n = case['notice']
    _fill_notice_head(doc, case, ('工程名称',), table_no_prefix='GDAQ30308')
    t = doc.tables[0]
    # 致：____（施工单位）——替换 tab run，并清掉"（施工单位）"提示
    p0 = t.rows[0].cells[0].paragraphs[0]
    _fill_tab(p0, n.get('to') or '（施工单位）')
    for r in p0.runs:
        if r is not p0.runs[0] and '（施工单位）' in r.text:
            r.text = ''
    # R1 固定句保留；R2 明细区填逐条隐患，行高按条数收缩（模板原本 9cm 空白）。
    # 条目同样走公文排版：悬挂缩进、分号收尾、两端对齐、固定行距。
    _fill_cell_lines(t.rows[2].cells[0], _notice_items_text(case),
                     size=10.5, row=t.rows[2], indent_chars=2,
                     line_pt=STD_LINE_PT, justify=True)
    # R3 限于____年__月__日前完成整改：填期限日期，保留官方措辞
    dl = _deadline_text(case)
    p3 = t.rows[3].cells[0].paragraphs[0]
    if p3.runs and dl:
        d = _parse_cn_date(dl)
        if d:
            # 只替换模板里的全角空格占位，保留"限于…前完成整改，并向我单位提出整改复查申请。"
            p3.runs[0].text = '限于%d年%d月%d日前完成整改，并向我单位提出整改复查申请。' % (
                d.year, d.month, d.day)
        else:
            p3.runs[0].text = '限于%s前完成整改，并向我单位提出整改复查申请。' % dl
    if out_path:
        doc.save(out_path)
    return doc


def _build_notice_general(case, tpl_path, out_path=None, table_no_prefix=None,
                          head_label=('工程名称',)):
    """GD-B-215 / 监理2015-3 / notice-adapted 共用单表：致 / 事由 / 内容 + 期限 / 签章留空。"""
    doc = docx.Document(tpl_path)
    n = case['notice']
    _fill_notice_head(doc, case, head_label, table_no_prefix=table_no_prefix)
    t = doc.tables[0]
    # 致
    p0 = t.rows[0].cells[0].paragraphs[0]
    _fill_tab(p0, n.get('to') or '（施工项目经理部）')
    for r in list(p0.runs):
        if '（施工项目经理部）' in r.text and r.text != (n.get('to') or ''):
            r.text = ''
    # 事由：直接写在"事由："标签后面，同一行（不再跳到下面的空白格）。
    # 模板原来把"事由："放一行、事由内容放下一行 8.2cm 大格，视觉上像空格堆出的留白，
    # 用户明确要"事由：主体结构钢筋施工质量检查"连成一行。
    reason = n.get('reason') or ''
    reason_row = next((i for i, row in enumerate(t.rows)
                       if row.cells[0].text.strip().startswith('事由')), None)
    if reason_row is not None:
        rp = t.rows[reason_row].cells[0].paragraphs[0]
        if reason:
            _set_run_fmt(rp.add_run(reason), 10.5)
    # 删掉"事由："与"内容："之间的空白内容行（模板 R2，8.2cm），
    # 事由与内容之间不再出现一大块假留白；删行后"内容"标题和内容区索引前移。
    if reason_row is not None and reason_row + 1 < len(t.rows):
        nxt = t.rows[reason_row + 1]
        if not nxt.cells[0].text.strip() and '内容' not in nxt.cells[0].text:
            t._tbl.remove(nxt._tr)
    # 定位"内容："标题与其后的空白内容区
    rows = t.rows
    content_idx = next((i for i, row in enumerate(rows)
                        if '内容' in row.cells[0].text), None)
    if content_idx is None:
        raise RuntimeError('模板找不到"内容："栏')
    # 正文按标准文书排：条目悬挂缩进（编号顶格、回行与文字对齐、逐条分号收尾），
    # 空一行后续"整改要求"并首行缩进两字符，两端对齐、固定行距、数字用西文字体。
    specs = [{'text': x, 'hanging': True} for x in _notice_items_text(case)]
    specs.append({
        'text': _rectify_requirement(case),
        'indent_chars': 2, 'space_before': STD_LINE_PT,   # 空一行再写整改要求
    })
    content_row = rows[content_idx + 1]
    base_left = (rows[content_idx].cells[0].paragraphs[0]
                 .paragraph_format.left_indent or 0)
    _fill_cell_lines(content_row.cells[0], specs, size=10.5, row=content_row,
                     indent_chars=2, line_pt=STD_LINE_PT, justify=True,
                     base_left=base_left)
    # 让整张表铺满 A4 纸：内容区行高撑到剩余高度，正文只写在行首、不塞空行/空格，
    # 视觉上的空白由单元格行高自然产生（用户：中间留空可以，但别用空格堆）。
    sec = doc.sections[0]
    usable = (sec.page_height - sec.top_margin - sec.bottom_margin) / 360000
    fixed = 0.0
    for row in rows:
        if row._tr is content_row._tr:
            continue
        trPr = row._tr.find(qn('w:trPr'))
        h = trPr.find(qn('w:trHeight')) if trPr is not None else None
        if h is not None:
            fixed += int(h.get(qn('w:val'))) / 567.0
    # 预留：标题区约 2.5cm、表下注文约 1.2cm、底部余量 0.9cm。
    # 注文不能被挤到下一页成孤行，宁可表格底边离页脚略远一点。
    target = usable - 2.5 - 1.2 - 0.9 - fixed
    if target > 3:
        trPr = content_row._tr.get_or_add_trPr()
        h = trPr.find(qn('w:trHeight'))
        if h is None:
            h = OxmlElement('w:trHeight'); trPr.append(h)
        h.set(qn('w:val'), str(int(target * 567)))
        h.set(qn('w:hRule'), 'atLeast')
    # 借版式改：标题按内容改（去统表表号、去掉不属于本地的表号文字）
    if case.get('form') == 'notice-adapted':
        title = n.get('title') or (
            '安全隐患整改通知单' if case.get('category') == 'safety' else '整改通知单')
        for p in doc.paragraphs[:3]:
            if p.text.strip() and p.runs:
                p.runs[0].text = title
                for extra in p.runs[1:]:
                    extra.text = ''
                break
        # 签发单位不是监理时，签署栏与注文不能还挂着"项目监理机构"——
        # 借的是版式，不是身份（2026-11-30 用户定：按下发单位调格式用语）。
        kind = _issuer_kind(n)
        if kind in ('owner', 'gov'):
            if kind == 'owner':
                sign1, sign2 = '建设单位（项目章）', '项目负责人（签字）：'
                foot = '注：本表一式三份，建设单位、监理单位、施工单位各一份。'
            else:
                sign1, sign2 = '检查单位（章）', '检查人（签字）：'
                foot = '注：本表一式三份，检查单位、建设单位、施工单位各一份。'
            for row in t.rows:
                for cell in row.cells:
                    txt = cell.text.strip()
                    if txt.startswith('项目监理机构'):
                        _set_run_fmt(_clear_cell(cell).add_run(sign1), 10.5)
                    elif txt.startswith(('总监理工程师', '总/专业监理工程师')):
                        _set_run_fmt(_clear_cell(cell).add_run(sign2), 10.5)
            for p in doc.paragraphs:
                if p.text.strip().startswith('注：') and p.runs:
                    p.runs[0].text = foot
                    for extra in p.runs[1:]:
                        extra.text = ''
    if out_path:
        doc.save(out_path)
    return doc


def build_notice(case, out_path=None):
    form = case.get('form')
    if form == 'guangdong-safety-notice':
        return _build_notice_safety(case, out_path)
    if form == 'guangdong-quality-notice':
        return _build_notice_general(case, TPL_GDB215_NOTICE, out_path,
                                     table_no_prefix='GD-B-215',
                                     head_label=('工程项目名称',))
    if form == 'hunan-notice':
        return _build_notice_general(case, TPL_HN_NOTICE, out_path,
                                     head_label=('工程名称',))
    if form == 'notice-adapted':
        # 借官方监理通知单版式改：删表号、改标题、致送/签署按内容，不冒用统表号。
        # 优先借 GD-B-215（事由+内容栏），无本省样表且用户同意自制时用。
        return _build_notice_general(case, TPL_GDB215_NOTICE, out_path,
                                     table_no_prefix='GD-B-215',
                                     head_label=('工程项目名称',))
    if form == 'inline-notice':
        return build_notice_inline(case, out_path)
    raise RuntimeError('通知单 case.json 缺少/未知 form，拒绝出表：%s' % form)


# ---------------- 内部整改单：原单回填 ----------------
def _to_docx(path):
    """统一成 docx。只有 `inline-original`（原单回填）才需要；其余分支完全不碰这里。

    .doc（Word 97-2003 二进制）python-docx 读不了，需先转成 .docx。按优先级尝试：
      1) LibreOffice / soffice --headless --convert-to docx（Windows/Mac/Linux 通用、免费）；
      2) Windows 且装了 Microsoft Word → PowerShell + Word COM；
      3) 都没有 → 明确报错，让用户先把 .doc 另存为 .docx 再跑（不要静默失败）。
    不覆盖原件，结果写到临时目录。
    """
    if path.lower().endswith('.docx'):
        return path
    if not os.path.exists(path):
        raise RuntimeError('原整改单不存在：%s' % path)
    import shutil
    import subprocess
    import tempfile
    work = tempfile.mkdtemp(prefix='src_docx_')

    # 1) LibreOffice（跨平台）
    soffice = (shutil.which('soffice') or shutil.which('libreoffice')
               or (r'C:\Program Files\LibreOffice\program\soffice.exe'
                   if os.name == 'nt' and os.path.exists(
                       r'C:\Program Files\LibreOffice\program\soffice.exe') else None))
    if soffice:
        try:
            subprocess.run([soffice, '--headless', '--convert-to', 'docx',
                            '--outdir', work, os.path.abspath(path)],
                           check=True, capture_output=True, timeout=180)
            made = [os.path.join(work, f) for f in os.listdir(work)
                    if f.lower().endswith('.docx')]
            if made:
                return made[0]
        except Exception:
            pass

    # 2) Windows + Microsoft Word COM
    if os.name == 'nt' and shutil.which('powershell'):
        out = os.path.join(work, 'source.docx')
        ps = ('$w=New-Object -ComObject Word.Application;$w.Visible=$false;'
              '$w.DisplayAlerts=0;$d=$w.Documents.Open("%s",$false,$true);'
              '$d.SaveAs([ref]"%s",[ref]16);$d.Close(0);$w.Quit()'
              % (os.path.abspath(path).replace('/', '\\'), out.replace('/', '\\')))
        try:
            subprocess.run(['powershell', '-NoProfile', '-Command', ps],
                           check=True, capture_output=True, timeout=180)
            if os.path.exists(out):
                return out
        except Exception:
            pass

    raise RuntimeError(
        '原单是 .doc 旧格式，当前电脑没有可用的转换工具。'
        '请二选一后再跑：① 用 Word/WPS 打开原单，另存为 .docx；'
        '② 安装 LibreOffice（https://www.libreoffice.org）后重试。'
        '注：只有 form="inline-original"（原单回填）才需要转 .doc，'
        '用统表模板生成回复单时输入 .doc 通知单不受影响。')


def _row_by_label(table, label):
    for row in table.rows:
        if row.cells[0].text.strip() == label:
            return row
    return None


def _fill_paragraphs(cell, texts, size=10.5, spacing=1.35, anchor=None):
    """往单元格里写若干段，插在 anchor（签名段）之前；保留签名段原样。"""
    for txt in texts:
        p = anchor.insert_paragraph_before() if anchor is not None else cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Pt(size * 2)
        p.paragraph_format.line_spacing = spacing
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(txt)
        _set_run_fmt(r, size)


def _drop_unused_images(doc):
    """删掉正文里已不再引用的图片关系，否则原单那几张几 MB 的照片会一直挂在包里。"""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    used = set()
    parts = [doc.element]
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer,
                   sec.even_page_header, sec.even_page_footer):
            try:
                parts.append(hf._element)
            except Exception:
                pass
    for el in parts:
        used.update(re.findall(r'r:(?:embed|id|link)="([^"]+)"', el.xml))
    rels = doc.part.rels
    for rId, rel in list(rels.items()):
        if rel.reltype == RT.IMAGE and rId not in used:
            rels.pop(rId)


def build_reply_inline(case, out_path=None):
    """以原整改单为底稿：删掉其后附的照片页，在“整改结果”栏写整改情况，签名行留空待签。"""
    n, r = case['notice'], case['reply']
    doc = docx.Document(_to_docx(n['source']))

    # 1) 原单后面附的问题照片页整段去掉，只留表
    body = doc.element.body
    tbl_el = doc.tables[0]._tbl
    drop = False
    for el in list(body.iterchildren()):
        if el is tbl_el:
            drop = True
            continue
        if drop and el.tag != qn('w:sectPr'):
            body.remove(el)

    # 2) 整改结果栏
    table = doc.tables[0]
    row = _row_by_label(table, '整改结果')
    if row is None:
        raise RuntimeError('原单里找不到“整改结果”栏')
    cell = row.cells[1]
    paras = cell.paragraphs
    anchor = None
    for p in paras:
        if '负责人' in p.text:
            anchor = p
            break
    # 清掉签名段之前的空段，给整改内容腾地方
    for p in list(paras):
        if p is anchor:
            break
        p._p.getparent().remove(p._p)
    _fill_paragraphs(cell, r['result'], size=r.get('result_font', 10.5),
                     spacing=r.get('result_spacing', 1.35), anchor=anchor)

    # 3) 原单“整改内容”栏底部多余空行收掉几行，避免正文被顶到第二页
    trim = r.get('trim_blank', 4)
    c2 = _row_by_label(table, '整改内容')
    if c2 is not None and trim:
        blanks = [p for p in c2.cells[1].paragraphs if not p.text.strip()]
        for p in blanks[-trim:]:
            p._p.getparent().remove(p._p)

    _drop_unused_images(doc)

    if out_path:
        doc.save(out_path)
    return doc


# ---------------- 内部整改单版式：下发通知单回填 ----------------
# 场景：项目部自己有一套整改单表格，监理要"照这张单的格式再下发一张"——版式、栏目、
# 表号全用用户的原单，只把内容换成本次检查发现的问题与整改要求。与 inline-original
# 的区别：那条是"填整改结果"（回复），这条是"填问题与要求"（下发），方向相反。
INLINE_NOTICE_LABELS = {
    'project': ('项目名称', '工程名称', '工程项目名称'),
    'to': ('整改分包（班组）', '整改分包', '分包单位', '受检单位', '施工单位', '致'),
    'content': ('整改内容', '存在问题', '问题描述', '检查情况', '隐患内容'),
    'no': ('编号', '单号', '通知单编号'),
}


def _norm_label(s):
    """标签归一化：去空白与冒号、全角半角括号统一，让"整改内容："与"整改内容 "都能命中。"""
    s = re.sub(r'[\s:：]+', '', s or '')
    return s.replace('(', '（').replace(')', '）')


def _label_row(table, names):
    """按标签找行：先全等，再前缀匹配（原单常写成"整改内容（问题描述）"）。"""
    wants = [_norm_label(x) for x in names]
    for row in table.rows:
        lab = _norm_label(row.cells[0].text)
        if lab and (lab in wants or any(lab.startswith(w) for w in wants)):
            return row
    return None


def _table_labels(table):
    return [row.cells[0].text.strip() for row in table.rows if row.cells[0].text.strip()]


def _value_cell(row):
    """标签右侧那一格。四列"标签｜值｜签发人｜空"取第 2 格；合并格同样从第 2 格开始。"""
    return row.cells[1] if len(row.cells) > 1 else row.cells[0]


def _clear_cell(cell):
    """清空单元格文字但保留段落属性（行高、对齐、底纹都还在）。"""
    for p in list(cell.paragraphs)[1:]:
        p._p.getparent().remove(p._p)
    p0 = cell.paragraphs[0]
    for r in list(p0.runs):
        r._element.getparent().remove(r._element)
    return p0


def build_notice_inline(case, out_path=None):
    """以内部整改单为底稿回填一张下发通知单（**只用于项目部/技术部内部下发**）。

    只认三栏：项目名称、受检单位（整改分包/施工单位）、整改内容；找不到就报错并列出
    底稿现有标签，让用户改名或用 `notice.inline_labels` 指定——不猜、不退回统表重画。
    整改结果/验收结果一律清空（留待回复），底稿表后的旧照片页整段丢弃（附页重新生成）。

    签发方分流（2026-11-30 用户定，别在这里兼容）：
    - 监理机构下发 → 只可能是监理通知单格式，走省统表 `guangdong-*-notice` / `hunan-notice`；
    - 建设单位（甲方）/ 政府检查部门下发 → `notice-adapted`（借官方版式改，签署与注文按单位改）；
    - 内部单版式仅限项目部/技术部对自己管理的班组。
    """
    n = case['notice']
    kind = _issuer_kind(n)
    if kind != 'internal':
        if kind == 'supervisor':
            raise RuntimeError(
                'form="inline-notice"（内部单版式）不能用于监理机构下发：监理下发的单子'
                '只会是监理通知单格式。请改 form 为工程所在地省统表——'
                '广东安全类 guangdong-safety-notice、广东质量类 guangdong-quality-notice、'
                '湖南 hunan-notice；外省无统表样表时用 notice-adapted。')
        raise RuntimeError(
            'form="inline-notice"（内部单版式）不能用于%s下发。请改 form 为 notice-adapted'
            '（借官方通知单版式、删表号），并在 notice 里写 issuer + '
            'issuer_type="%s"，脚本会按签发单位改签署栏、注文和"报谁复查"的措辞。'
            % ('建设单位（甲方）' if kind == 'owner' else '政府检查部门', kind))
    doc = docx.Document(_to_docx(n['source']))
    if not doc.tables:
        raise RuntimeError('底稿里没有表格，无法按原单回填：%s' % n['source'])

    # 1) 只留第一张表：原单后面附的照片页/续页整段丢弃
    body = doc.element.body
    tbl_el = doc.tables[0]._tbl
    drop = False
    for el in list(body.iterchildren()):
        if el is tbl_el:
            drop = True
            continue
        if drop and el.tag != qn('w:sectPr'):
            body.remove(el)

    table = doc.tables[0]
    labels = {k: list(v) for k, v in INLINE_NOTICE_LABELS.items()}
    for k, v in (n.get('inline_labels') or {}).items():
        if k in labels and v:
            labels[k] = list(v)
    row_project = _label_row(table, labels['project'])
    row_to = _label_row(table, labels['to'])
    row_content = _label_row(table, labels['content'])
    missing = [name for name, r in (('项目名称', row_project), ('受检单位', row_to),
                                    ('整改内容', row_content)) if r is None]
    if missing:
        raise RuntimeError(
            '底稿里找不到这些栏：%s。底稿现有标签：%s。'
            '请改底稿标签，或在 case.json 的 notice.inline_labels 里指定'
            '（如 "content": ["存在问题"]）' % ('、'.join(missing), _table_labels(table)))

    # 2) 表头三格
    p = _clear_cell(_value_cell(row_project))
    _set_run_fmt(p.add_run(case['project']), 10.5)
    if n.get('to'):
        p = _clear_cell(_value_cell(row_to))
        _set_run_fmt(p.add_run(n['to']), 10.5)
    row_no = _label_row(table, labels['no'])
    if row_no is not None and n.get('no'):
        p = _clear_cell(_value_cell(row_no))
        _set_run_fmt(p.add_run(n['no']), 10.5)
    elif not n.get('no'):
        LAYOUT_WARNS.append('底稿没有编号栏、notice.no 也为空，编号需手填')

    # 3) 整改内容：导语＋逐条问题（悬挂缩进、分号收尾）＋整改要求（空一行、缩进两字）
    #    行高不低于底稿原值，别把原本撑满的表格填矮了
    trPr = row_content._tr.find(qn('w:trPr'))
    h_el = trPr.find(qn('w:trHeight')) if trPr is not None else None
    h0 = (int(h_el.get(qn('w:val'))) / 567.0) if h_el is not None else None

    intro = n.get('intro') or ('经检查发现存在如下%s问题：'
                               % ('质量' if case.get('category') == 'quality' else '安全'))
    specs = [{'text': intro}]
    specs += [{'text': x, 'hanging': True} for x in _notice_items_text(case)]
    specs.append({'text': _rectify_requirement(case),
                  'indent_chars': 2, 'space_before': STD_LINE_PT})
    _fill_cell_lines(_value_cell(row_content), specs, size=10.5, row=row_content,
                     indent_chars=2, line_pt=STD_LINE_PT, justify=True)
    if h0:
        h_el = row_content._tr.find(qn('w:trPr')).find(qn('w:trHeight'))
        if h_el is not None and int(h_el.get(qn('w:val'))) / 567.0 < h0:
            h_el.set(qn('w:val'), str(int(h0 * 567)))

    # 4) 整改结果/验收结果留空待回复：底稿里若有上一版旧内容必须清掉，不能带进新通知单
    for row in table.rows:
        lab = _norm_label(row.cells[0].text)
        if lab.startswith(('整改结果', '验收结果', '复查结果', '整改反馈', '回复')):
            _clear_cell(_value_cell(row))

    # 4.5) 备注：本分支只服务内部（项目部/技术部）下发，"反馈给项目部/项目部留底"
    #      这个口径本来就对，不再告警；要改整段写 notice.note 覆盖。
    row_note = _label_row(table, ('备注', '说明'))
    if row_note is not None and n.get('note'):
        _clear_cell(_value_cell(row_note))
        nc = _value_cell(row_note)
        _fill_cell_lines(nc, [n['note']], size=10.5, row=row_note)

    # 4.6) 整张表铺满 A4：内容区行高吃掉剩余高度，表格底边落到页脚上方。
    #      原单的整改内容格本来就是撑满的，清空旧内容后会缩成一团、页底空大半页。
    sec = doc.sections[0]
    usable_h = (sec.page_height - sec.top_margin - sec.bottom_margin) / 360000
    fixed = 0.0
    for row in table.rows:
        if row._tr is row_content._tr:
            continue
        trPr_i = row._tr.find(qn('w:trPr'))
        h_i = trPr_i.find(qn('w:trHeight')) if trPr_i is not None else None
        if h_i is not None:
            fixed += int(h_i.get(qn('w:val'))) / 567.0
        else:
            # 没设行高的行按字数估（每行约 22 字、0.45cm），不算进去会把表格顶出纸面
            est = 0.6
            for c in row.cells:
                chars = sum(len(p.text) for p in c.paragraphs)
                est = max(est, 0.45 * max(1, (chars + 21) // 22) + 0.25)
            fixed += est
    target = usable_h - fixed - 2.4 - 0.9          # 标题约 2.4cm、表下留 0.9cm
    if target > 3:
        trPr = row_content._tr.get_or_add_trPr()
        h_el2 = trPr.find(qn('w:trHeight'))
        if h_el2 is None:
            h_el2 = OxmlElement('w:trHeight')
            trPr.append(h_el2)
        if int(h_el2.get(qn('w:val'))) / 567.0 < target:
            h_el2.set(qn('w:val'), str(int(target * 567)))
            h_el2.set(qn('w:hRule'), 'atLeast')

    # 5) 标题：默认沿用底稿（如"质量整改通知单"），需要改台头时用 notice.title 覆盖
    title = n.get('title')
    if title:
        for para in doc.paragraphs[:6]:
            if '通知单' in para.text or '整改单' in para.text:
                if para.runs:
                    para.runs[0].text = title
                    for extra in para.runs[1:]:
                        extra.text = ''
                break

    # 6) 底稿表格上方若还留着上一版的问题文字（复制粘贴常见），按原文清掉
    dup = {re.sub(r'\s+', '', it.get('text') or '') for it in n['items']}
    for para in list(doc.paragraphs):
        if para._p.getparent() is None:
            continue
        if re.sub(r'\s+', '', para.text) in dup and '通知单' not in para.text:
            para._p.getparent().remove(para._p)

    _drop_unused_images(doc)
    if out_path:
        doc.save(out_path)
    return doc


# ---------------- 附页 ----------------
# ------- 照片预处理：EXIF 定向 → 逐边裁纯白边 → 长边压缩 → 重存 JPEG -------
# 现场照片几乎都是手机拍的：竖拍时像素常是"横着存 + EXIF Orientation=6"，
# 直接按像素宽高算缩放会把竖图当横图，Word 旋转后高度超出格子、附页被迫推页；
# 手机原图 3~5MB，八条就 30MB 以上，DOCX 发不出去。故插图前统一预处理。
_LAND_PAD = 1.5     # 横图满宽后无法再高，行里补的内边距（缩小与竖图行的落差）
_PAGE_SAFE = 2.6    # 每页预留的硬缓冲（cm）：留 1.4 时 Word 装得下、其他渲染器溢出成空白页
_ANNEX_HEADER_H = 1.0   # 附页表头行实测高度（模板写 0.62 会算少 0.38cm，两页就差 0.76cm）
_PHOTO_MIN_H = 5.0      # 照片行下限：横图在 8.2cm 栏里约 5~6cm，再小就看不清
_PHOTO_ABS_MIN_H = 3.0  # 描述极长时的绝对下限（见 _plan_annex_chunks），低于此不压
_PAGE_SAFE_FILL = 1.5    # 定最终照片高度时用的缓冲：只用留 2.6 会让页底空 4cm 以上
_PHOTO_DPI_FLOOR = 120   # 照片最多放大到这个 dpi（150 时 350×470 的截图只能 8cm，页底空一大块）
_PHOTO_CACHE = {}
_PHOTO_DIR = None
PHOTO_WARNS = []
LAYOUT_WARNS = []       # 排版类告警（描述过长把照片压到下限等），与照片处理告警分开


def _photo_tmpdir():
    """本次运行的照片临时目录，进程退出时自动删除（docx 内嵌的是副本，删了不影响成品）。"""
    global _PHOTO_DIR
    if _PHOTO_DIR is None:
        _PHOTO_DIR = tempfile.mkdtemp(prefix='jltzd_photo_')
        atexit.register(shutil.rmtree, _PHOTO_DIR, True)
    return _PHOTO_DIR


def _trim_white_edge(im, tol=238, max_each=0.30, min_keep=0.55):
    """裁掉四周"整行/整列近乎纯白"的边（扫描件白边、截图留白、拼图边框）。

    判定在长边 600px 的缩略图上做（够快也够准），再按比例映射回原图：
    - 只认**整行都 ≥tol** 的白边，画面里的过曝天空、白墙不会造成整行全白，因此不会被判成边；
    - 任一边最多裁 30%，裁后宽高不得小于原图 55%，防止把白底图/文件照整块裁掉；
    - 任一边都不成立时原图返回，不做任何改动。
    只裁边，不裁画面内容——与"不拉伸、不裁切内容"并不冲突。
    """
    w, h = im.size
    if w < 40 or h < 40:
        return im
    tw = 600
    th = max(1, int(round(h * tw / float(w))))
    g = im.convert('L').resize((tw, th))
    data = g.tobytes()

    def row_white(y):
        return min(data[y * tw:(y + 1) * tw]) >= tol

    def col_white(x):
        return min(data[x::tw]) >= tol

    top = 0
    while top < th and row_white(top):
        top += 1
    bottom = th - 1
    while bottom > top and row_white(bottom):
        bottom -= 1
    left = 0
    while left < tw and col_white(left):
        left += 1
    right = tw - 1
    while right > left and col_white(right):
        right -= 1
    if top == 0 and bottom == th - 1 and left == 0 and right == tw - 1:
        return im

    l = int(round(left * w / float(tw)))
    t = int(round(top * h / float(th)))
    r = int(round((right + 1) * w / float(tw)))
    b = int(round((bottom + 1) * h / float(th)))
    l, t = min(l, int(w * max_each)), min(t, int(h * max_each))
    r, b = max(r, w - int(w * max_each)), max(b, h - int(h * max_each))
    if (r - l) < w * min_keep or (b - t) < h * min_keep:
        return im
    if (l, t, r, b) == (0, 0, w, h):
        return im
    return im.crop((l, t, r, b))


def _prepare_photo(path, max_px=1800, quality=88):
    """插图前处理单张照片，返回可直接插入的路径（同图只处理一次）。

    无 Pillow 或处理失败时返回原路径并记 WARN——宁可成品差一点，不能出不了表。
    """
    if isinstance(path, str) and path in _PHOTO_CACHE:
        return _PHOTO_CACHE[path]
    if not os.path.isfile(path):
        PHOTO_WARNS.append('照片不存在，已跳过：%s' % path)
        _PHOTO_CACHE[path] = path
        return path
    try:
        from PIL import Image, ImageOps
    except Exception:
        PHOTO_WARNS.append('未安装 Pillow，照片按原样插入（竖拍可能躺倒、DOCX 偏大）；'
                           '建议 python -m pip install Pillow')
        _PHOTO_CACHE[path] = path
        return path
    try:
        im = Image.open(path)
        im = ImageOps.exif_transpose(im) or im      # 按 EXIF 转正，竖拍不再躺倒
        im = _trim_white_edge(im)
        if im.mode not in ('RGB', 'L'):
            im = im.convert('RGB')                  # RGBA/P 存 JPEG 会报错
        w, h = im.size
        if max(w, h) > max_px:
            s = max_px / float(max(w, h))
            im = im.resize((max(1, int(round(w * s))), max(1, int(round(h * s)))),
                           Image.LANCZOS)
        name = hashlib.md5(os.path.abspath(path).encode('utf-8')).hexdigest()[:12] + '.jpg'
        out = os.path.join(_photo_tmpdir(), name)
        im.save(out, 'JPEG', quality=quality, optimize=True, progressive=True)
        _PHOTO_CACHE[path] = out
        return out
    except Exception as exc:
        PHOTO_WARNS.append('照片处理失败（%s），已按原图插入：%s'
                           % (exc, os.path.basename(path)))
        _PHOTO_CACHE[path] = path
        return path


def fit_size(path, box_w, box_h):
    im = DocxImage.from_file(_prepare_photo(path))
    w, h = im.px_width, im.px_height
    s = min(box_w / float(w), box_h / float(h))
    return Cm(w * s / 360000.0), Cm(h * s / 360000.0)




# ---------------- 湖南：整改情况对照表（附页） ----------------
def _append_body(target, src):
    """把 src（模板文档）的正文元素整体搬到 target 末尾（保留 sectPr 在最后）。"""
    body = target.element.body
    sect = body.find(qn('w:sectPr'))
    added = []
    for el in list(src.element.body):
        if el.tag == qn('w:sectPr'):
            continue
        new = copy.deepcopy(el)
        sect.addprevious(new)
        added.append(new)
    return added


def _clear_cell_text(cell):
    p = cell.paragraphs[0]
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    return p


def _put_photo(cell, paths, box_w=8.2, box_h=7.2):
    """格内放图：单张等比，多张并排等高；撑满格宽优先。"""
    if isinstance(paths, str):
        paths = [paths]
    paths = [_prepare_photo(p) for p in paths[:2]]
    p = _clear_cell_text(cell)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    if len(paths) == 1:
        w, h = fit_size(paths[0], box_w * 360000, box_h * 360000)
        p.add_run().add_picture(paths[0], width=w, height=h)
        return
    dims = []
    for path in paths:
        im = DocxImage.from_file(path)
        dims.append((path, im.px_width, im.px_height))
    h = box_h
    for _ in range(40):
        if sum(h * w / float(hh) for _, w, hh in dims) <= box_w - 0.1:
            break
        h *= 0.95
    for i, (path, w, hh) in enumerate(dims):
        if i:
            p.add_run(' ')
        p.add_run().add_picture(path, width=Cm(h * w / float(hh)), height=Cm(h))


def _fill_desc(cell, body_text, size=9.5):
    """描述格：第一段是加粗标签，第二段是占位提示，替换提示文字。"""
    paras = cell.paragraphs
    label = paras[0]
    for r in list(label.runs[1:]):
        r._element.getparent().remove(r._element)
    if len(paras) > 1:
        p = paras[1]
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
    else:
        p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(body_text)
    _set_run_fmt(run, size)


def _annex_header(sec, case):
    """附页第 2 页起加"工程名称…通知编号…（续）"页眉，散页也能认出是哪份文件的附页。

    第 1 页已有附页标题与"工程名称／通知编号"信息行，所以开"首页不同"，只在后续页显示。
    版式必须与第 1 页的信息行**完全一致**：左边工程名称、右边通知编号（右对齐制表位）、
    同为 10.5pt；只在编号后多一个"（续）"。早前用 9pt 居中一行，续页跟首页对不齐。
    """
    sec.different_first_page_header_footer = True
    sec.header.is_linked_to_previous = False
    hp = sec.header.paragraphs[0]
    for r in list(hp.runs):
        r._element.getparent().remove(r._element)
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(0)
    n = case['notice']
    lbl = n.get('no_label')
    val = n.get('no') or ''
    if not val and n.get('date'):
        lbl = lbl or '通知日期'
        val = n['date']
    _set_run_fmt(hp.add_run('工程名称：%s' % case['project']), 10.5)
    _set_run_fmt(hp.add_run('\t%s：%s（续）' % (lbl or '通知编号', val)), 10.5)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(17.0), WD_TAB_ALIGNMENT.RIGHT)
    # 页眉抬到上边距内：10.5pt 的行高约 0.55cm，若不压低会顶到表格边框
    sec.header_distance = Cm(1.05)


def _photo_h_cap(paths, box_w):
    """照片在 box_w 宽的格子里、按原比例最多能到多高（cm）；无图返回 None。

    两张并排各占半宽，所以高度上限按半宽算。EXIF 已在 _prepare_photo 里转正，
    这里读到的宽高就是显示方向。另加一道 **dpi 下限**：小截图（如 350×467）不能无限
    放大，按 A4 打印 120dpi 能撑住的尺寸封顶；150dpi 会让这类截图只到 8cm、页底空
    4cm 以上（实测），120dpi 能到 9.9cm，打印仍清晰可辨。
    """
    caps = []
    for p in [x for x in (paths or []) if x][:2]:
        im = DocxImage.from_file(_prepare_photo(p))
        by_width = box_w * im.px_height / float(im.px_width)
        by_dpi = im.px_height / _PHOTO_DPI_FLOOR * 2.54   # 该 dpi 下原图像素能撑的高度
        caps.append(min(by_width, by_dpi))
    if not caps:
        return None
    if len(caps) == 2:
        caps = [c / 2.0 for c in caps]
    return min(caps)


def _slot_kind(paths):
    """槽位里是横图还是竖图（并排两张按更宽的那张算）；无图返回 None。"""
    ratios = []
    for p in [x for x in (paths or []) if x][:2]:
        im = DocxImage.from_file(_prepare_photo(p))
        ratios.append(im.px_width / float(im.px_height))
    if not ratios:
        return None
    return 'land' if max(ratios) > 1.02 else 'port'


def _group_photo_h(it, h_land, h_port, dual=True):
    """该组照片行该多高：全横用横图高、全竖用竖图高、一横一竖取较大者。

    组内不硬撑成整页统一高度——横图在 8.2cm 栏里最高约 5cm（4:3 才 6.15），
    硬撑会让照片浮在大格子中间、上下各空 2cm，比页面底部留白更难看。
    """
    ph = it.get('photos') or {}
    before = [x for x in ph.get('before') or [] if x]
    after = [x for x in ph.get('after') or [] if x]
    kinds = ([_slot_kind(before), _slot_kind(after)] if (dual and before)
             else [_slot_kind(before or after)])
    kinds = [k for k in kinds if k]
    if not kinds:
        return h_port
    if all(k == 'land' for k in kinds):
        return h_land + _LAND_PAD
    if all(k == 'port' for k in kinds):
        return h_port
    return max(h_land, h_port)


def _annex_budget(sec, first_page):
    """附页单页可用高度（cm）：版心 − 首页标题信息行/续页页眉 − 安全池。

    这个数只用于**分组**（`_plan_annex_chunks`）——判断"这页还塞不塞得下第 2 组"要
    留足 2.6cm 的保守余量；照片最终高度另用 `_annex_fill_budget`，否则页底会空一截。
    """
    usable = sec.page_height.cm - sec.top_margin.cm - sec.bottom_margin.cm
    return usable - (1.6 if first_page else 0.7) - _PAGE_SAFE


def _annex_fill_budget(sec, first_page):
    """定最终照片高度时的可用高度（cm）：只留 1.5cm 缓冲，让照片把纸面占满。

    用户口径："依旧是 2 组一页，但照片适当扩大、页面尽量占满"（2026-11-30）。分组
    仍然按 2.6cm 的保守池判断，所以不会因为放大而多出组；放大只吃掉页底那圈空白。
    """
    usable = sec.page_height.cm - sec.top_margin.cm - sec.bottom_margin.cm
    return usable - (1.6 if first_page else 0.7) - _PAGE_SAFE_FILL


def _desc_h(case, it, dual=True):
    """该组描述行的估算高度（cm）：按最长一侧文字估行数，别一律按 1.1cm。

    双栏约 22 字/行、单栏约 44 字/行；两行就是 1.6cm，估小必溢出。
    """
    per_line = 22 if dual else 44
    lines = 1
    for txt in (_issue_text(case, it), it.get('text') or ''):
        lines = max(lines, (len(txt) + 8 + per_line - 1) // per_line)
    return max(1.3, 0.45 * lines + 0.35)


def _plan_annex_chunks(case, sec, items, dual=True, max_per_page=2):
    """按每页可用高度分组，不再死守"每页 2 组"。

    一组的最小占地 = 表头 + 描述（估行数）+ 照片下限 + 行内余量，一页所有组累加
    不超过 `_annex_budget`。描述写长了的那一页自动只放 1 组，而不是硬塞 2 组、
    让 Word 把后一组整体推到下一页、前一页空半页（踩坑 43）。
    描述行高度按该页最长的一组算——`_page_photo_plan` 扣费时也是取全页最大值，
    这里必须同口径，否则一长一短同页会算漏。
    """
    chunks, cur = [], []
    first = True
    for it in items:
        if not cur:
            # 单独一组都塞不进一页：照片已到绝对下限，怎么排都会溢页，
            # 只能提示精简文字（不是排版能解决的问题）
            alone = (_ANNEX_HEADER_H + _desc_h(case, it, dual)
                     + _PHOTO_ABS_MIN_H + 0.2)
            if alone > _annex_budget(sec, first):
                LAYOUT_WARNS.append(
                    '附页第 %s 组描述过长（估算需 %.1fcm，单页只有 %.1fcm），'
                    '照片压到下限仍会溢页，请精简该条或拆成两条'
                    % (it.get('no'), alone, _annex_budget(sec, first)))
        cand = cur + [it]
        desc = max(_desc_h(case, x, dual) for x in cand)
        cost = len(cand) * (_ANNEX_HEADER_H + desc + _PHOTO_MIN_H + 0.2)
        if cur and (cost > _annex_budget(sec, first) or len(cand) > max_per_page):
            chunks.append(cur)
            cur, first = [it], False
        else:
            cur = cand
    if cur:
        chunks.append(cur)
    return chunks


def _add_page_break(note_el):
    """在 given 锚点前插一个"段前分页"空段落。

    不能用 `w:br type=page`：那个换行符本身占一整行，首页排满时会被挤到下一页，
    生成一张只有页眉的空白页（2026-11-30 实测通知单 3 页变 4 页）。这里把行高压到
    1pt、段前后 0，段落本身不占可见高度。
    """
    pb = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    pPr.append(OxmlElement('w:pageBreakBefore'))
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:before'), '0')
    sp.set(qn('w:after'), '0')
    sp.set(qn('w:line'), '20')          # 20 twips = 1pt
    sp.set(qn('w:lineRule'), 'exact')
    pPr.append(sp)
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '2')            # 1pt
    rPr.append(sz)
    pPr.append(rPr)
    pb.append(pPr)
    note_el.addprevious(pb)


def _page_photo_plan(case, sec, chunk, first_page, dual=True, header_h=_ANNEX_HEADER_H,
                     max_h=12.0):
    """算这一页的（横图高, 竖图高, 行高），单位 cm。

    规则（2026-11-30 用户定）：
    - 整页都是横图 → 横图等高（取最"扁"那张能到的高度，都满宽）；
    - 整页都是竖图 → 竖图等高（尽量放大到铺满纸面）；
    - 一横一竖混排 → **分别**撑满：横图满栏宽（4:3 约 6.15cm、16:9 约 4.6cm），
      竖图按页高放大（约 9cm），行高取两者较大者、各图垂直居中。
      不硬性等高——16:9 横图在 8.2cm 栏里最高只有 4.6cm，硬等高会把同页竖图一起压到 4.6。
    尺寸取自模板实测：版心 26.4cm、表头行 1.0cm、标题＋信息行 1.46cm。

    **安全池必须留够 2.6cm（不是 1cm）**：只留 0.4cm 时两组差 1~2mm 就顶出纸面
    （Word 多插空白页）；只留 1.4cm 时 Word 勉强装下、但其他渲染器（预览面板、
    WPS、LibreOffice）装不下，会把整组推到下一页，前一页只剩标题和表头、后一页
    只剩页眉，看起来"整页空白"（2026-11-30 用户实测截图）。多留 1.2cm 只让照片
    小 0.6cm，但能保证任何渲染器都不溢出。
    """
    budget = _annex_fill_budget(sec, first_page)   # 定照片高用"占满"预算，不是分组预算
    groups = max(1, len(chunk))
    # 单组独占一页时（总组数为奇数，最后一页常只剩 1 组），12cm 上限会让页底空 12cm，
    # 与"照片要占满纸面"直接冲突；放到 20cm，页底只留约 4cm。小图由 dpi 封顶兜住
    # 不会因为放宽上限而发虚。
    max_h = 20.0 if groups == 1 else max_h

    # 按组收集：该组是横图组、竖图组还是混排，以及各组的高度上限（受格子宽）。
    # 必须在算 target 之前收齐——横图行的 `_LAND_PAD` 是行内边距，同样实实在在占页高，
    # 只扣照片高度、不扣内边距，照片就会把行顶出纸面（2026-11-30 十分支回归实测：
    # 单栏两横图组合计 25.1cm、上限 23.0cm，5 条通知单分支全部 FAIL）。
    info = []
    for it in chunk:
        ph = it.get('photos') or {}
        before = [x for x in ph.get('before') or [] if x]
        after = [x for x in ph.get('after') or [] if x]
        # 单栏分支：通知单的照片存在 photos.before，无整改前照片的回复单组存在 after
        slots = ([(8.2, before), (8.2, after)] if (dual and before)
                 else [(16.2, before or after)])
        caps_l, caps_p = [], []
        for box_w, paths in slots:
            cap = _photo_h_cap(paths, box_w)
            if cap is None:
                continue
            (caps_l if _slot_kind(paths) == 'land' else caps_p).append(cap)
        if caps_l and caps_p:
            info.append(('mix', min(caps_l), min(caps_p)))
        elif caps_l:
            info.append(('land', min(caps_l), None))
        elif caps_p:
            info.append(('port', None, min(caps_p)))
    # 只有整页都是横图组时才预留 `_LAND_PAD`：`_group_photo_h` 只给"全横"组加这笔
    # 行内边距，混排组取 max(h_land, h_port)、不加 pad。混排页若也扣 pad，竖图会被
    # 白压 1.5cm（实测：扣了以后照片行从 9.56 掉到 8.06，而页数并没有变化）。
    pad = _LAND_PAD if info and all(g[0] == 'land' for g in info) else 0.0

    desc_h = max(_desc_h(case, it, dual) for it in chunk)
    target = budget / float(groups) - header_h - desc_h - 0.2 - pad
    # 描述极长时 target 会低于照片下限：此时宁可让照片小一点，也不能让它撑破页面
    # （撑破的后果是整组被推到下一页、前一页空半页，比照片小更难看）。告警提示精简描述。
    floor = min(_PHOTO_MIN_H, max(_PHOTO_ABS_MIN_H, target))
    if target < _PHOTO_MIN_H:
        LAYOUT_WARNS.append(
            '附页某页描述过长（估算 %.1fcm/组），照片被压到 %.1fcm；'
            '建议精简描述或拆成两组' % (desc_h, floor))
    clamp = lambda v: max(floor, min(v, max_h))

    if not info:
        return clamp(target), clamp(target), clamp(target)

    # 横图高度受格宽锁死（8.2cm 栏里最高约 5cm），先定下来；省下的高度全给竖图组
    land_caps = [g[1] for g in info if g[1]]
    h_land = min(min(land_caps), target) if land_caps else None
    fixed, n_port = 0.0, 0
    for kind, cl, cp in info:
        if kind == 'land':
            fixed += header_h + desc_h + 0.15 + h_land + _LAND_PAD
        else:
            n_port += 1
    if n_port:
        h_port = (budget - fixed) / n_port - header_h - desc_h - 0.15
        port_caps = [g[2] for g in info if g[2]]
        if port_caps:
            h_port = min(h_port, min(port_caps))
    else:
        h_port = h_land
    if h_land is None:
        h_land = h_port
    row_h = max(h_land, h_port)
    return clamp(h_land), clamp(h_port), clamp(row_h)


def _issue_text(case, it):
    """附页左格"隐患问题描述"：优先 issue；没写就取通知单第 from 条原文。

    不能退到 it['text']（那是整改情况），否则左格会写成整改内容、语义颠倒。
    """
    if it.get('issue'):
        return it['issue']
    from_i = it.get('from')
    n_items = case['notice'].get('items') or []
    if isinstance(from_i, int) and 1 <= from_i <= len(n_items):
        src = n_items[from_i - 1]
        return src if isinstance(src, str) else (src.get('text') or '')
    return it.get('text') or ''


def build_annex_hunan(case, out_path=None, per_page=2, doc=None, has_before=True):
    """用湖南《安全隐患整改情况对照表（附页）》模板：每组＝表头＋照片＋描述三行。

    per_page 是**每页最多几组**（默认 2），实际按页高动态分组：描述长到一页放不下
    两组时，这页只放 1 组，不硬凑（`_plan_annex_chunks`）。

    has_before=False（只有整改后照片）时：每组只保留一栏，表头"整改情况（完成照片及情况描述）"，
    不放空的整改前照片格与问题描述，避免整页一半空白。
    """
    standalone = doc is None
    if standalone:
        doc = docx.Document(TPL_HN_ANNEX)
    else:
        src = docx.Document(TPL_HN_ANNEX)
        sec_src = src.sections[0]
        from docx.enum.section import WD_SECTION
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        sec.page_width = sec_src.page_width
        sec.page_height = sec_src.page_height
        sec.top_margin = sec_src.top_margin
        sec.bottom_margin = sec_src.bottom_margin
        sec.left_margin = sec_src.left_margin
        sec.right_margin = sec_src.right_margin
        _append_body(doc, src)
        _annex_header(sec, case)
    sec = doc.sections[-1]          # 算照片行高要用本节页高与页边距

    # 标题下的“工程名称／通知编号”行
    info = None
    for p in doc.paragraphs:
        if p.text.startswith('工程名称'):
            info = p
    if info is not None:
        for r in list(info.runs):
            r._element.getparent().remove(r._element)
        info.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = info.add_run('工程名称：%s' % case['project'])
        _set_run_fmt(r, 10.5)
        # 原单没有编号只有日期时，信息行写"通知日期：<日期>"，不能留一个空的"通知编号："
        no_lbl = case['notice'].get('no_label')
        no_val = case['notice'].get('no') or ''
        if not no_val and case['notice'].get('date'):
            no_lbl = no_lbl or '通知日期'
            no_val = case['notice']['date']
        r = info.add_run('\t%s：%s' % (no_lbl or '通知编号', no_val))
        _set_run_fmt(r, 10.5)
        info.paragraph_format.tab_stops.add_tab_stop(Cm(17.0), WD_TAB_ALIGNMENT.RIGHT)
        # 与下面的表格同页：万一整组放不下，标题跟着表格走，不留"标题孤零零一页"
        info.paragraph_format.keep_with_next = True

    # 整篇都没有整改前照片时，标题改成"（照片及描述）附页"，不再叫"对照表"
    # （对照意味着前后两栏；附页底部注文已按用户要求从模板删除，这里不再处理注文）
    for p in doc.paragraphs:
        if p.text.startswith('安全隐患整改情况对照表'):
            # 标题必须与下面的表格同页，否则可能出现"标题占页底、表格整块翻页"
            p.paragraph_format.keep_with_next = True
            if not has_before:
                for r in p.runs:
                    r.text = r.text.replace('安全隐患整改情况对照表（附页）',
                                            '安全隐患整改情况（照片及描述）附页')

    items = case['reply'].get('annex') or case['reply']['items']
    base = doc.tables[-1]
    # 插入锚点取 body 末尾的 sectPr（附页内容的真正结尾）。
    # 绝不能按“注：”段落定位：全篇第一个“注：”是主表自己的注文，插在它前面会把
    # 第 2 页起的附页表格塞到主表与注文之间——注文被挤进附页中间、第 1 组落到最后一页，
    # 附页超过 2 组必现（2026-11-30 用 12 条满页复现）。
    note_el = doc.element.body.find(qn('w:sectPr'))
    if note_el is None:
        raise RuntimeError('找不到 body 末尾的 sectPr，附页无法定位插入点')

    # 分组按页高动态算（描述长就少放一组），不再死守"每页 2 组"（踩坑 43）
    chunks = _plan_annex_chunks(case, sec, items, dual=True, max_per_page=per_page)
    tables = [base]
    for _ in chunks[1:]:
        _add_page_break(note_el)
        t_el = copy.deepcopy(base._tbl)
        note_el.addprevious(t_el)
        tables.append(Table(t_el, doc))

    for idx, (tbl, chunk) in enumerate(zip(tables, chunks)):
        # 该页照片高度：全横/全竖等高，横竖混排各自撑满一个方向（见 _page_photo_plan）
        h_land, h_port, row_h = _page_photo_plan(case, sec, chunk, first_page=(idx == 0), dual=True)
        for row in tbl.rows:
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn('w:cantSplit')) is None:
                trPr.append(OxmlElement('w:cantSplit'))
            # 三行全部垂直居中：照片、标签文字都不能贴顶留半格空白
            for c in row.cells:
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        need = 3 * len(chunk)
        for row in list(tbl.rows[need:]):
            row._tr.getparent().remove(row._tr)
        for gi, it in enumerate(chunk):
            r0 = 3 * gi
            g_h = _group_photo_h(it, h_land, h_port, dual=True)
            tbl.rows[r0 + 1].height = Cm(g_h + 0.15)
            tbl.rows[r0 + 1].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            ph = it.get('photos') or {}
            if not (ph.get('before') or []):
                # 逐条判断：该条没有整改前照片 → 合并三行两列为一栏，
                # 只放整改后照片＋描述，不留空的"整改前"半页
                hcell = tbl.cell(r0, 0).merge(tbl.cell(r0, 1))
                p = _clear_cell_text(hcell)
                rr = p.add_run('整改情况（完成照片及情况描述）')
                _set_run_fmt(rr, 10.5)
                rr.bold = True
                pcell = tbl.cell(r0 + 1, 0).merge(tbl.cell(r0 + 1, 1))
                after = [x for x in ph.get('after') or [] if x]
                if after:
                    _put_photo(pcell, after, box_w=16.2,
                               box_h=(h_land if _slot_kind(after) == 'land' else h_port))
                else:
                    pp = _clear_cell_text(pcell)
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    _set_run_fmt(pp.add_run('（本条未提供整改后照片）'), 9)
                dcell = tbl.cell(r0 + 2, 0).merge(tbl.cell(r0 + 2, 1))
                desc = tbl.rows[r0 + 2]
                desc.height = Cm(1.1)
                desc.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                pd = _clear_cell_text(dcell)
                rd = pd.add_run('整改情况描述：')
                _set_run_fmt(rd, 9.5)
                rd.bold = True
                pd2 = dcell.add_paragraph()
                pd2.paragraph_format.space_before = Pt(1)
                pd2.paragraph_format.space_after = Pt(0)
                pd2.paragraph_format.line_spacing = 1.12
                _set_run_fmt(pd2.add_run(it['text']), 9.5)
                continue
            for col, key in ((0, 'before'), (1, 'after')):
                cell = tbl.cell(r0 + 1, col)
                paths = [x for x in ph.get(key) or [] if x]
                if paths:
                    _put_photo(cell, paths,
                               box_h=(h_land if _slot_kind(paths) == 'land' else h_port))
                else:
                    # 缺照片的格子保持空白，不再写"整改前未留存"占位文字
                    _clear_cell_text(cell)
            # 描述行：模板默认 atLeast 2.3cm，一行文字贴顶后下面空一大截；
            # 压到 1.1cm 由内容撑开，单元格垂直居中，消除无谓空隙
            desc = tbl.rows[r0 + 2]
            desc.height = Cm(1.1)
            desc.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            _fill_desc(tbl.cell(r0 + 2, 0), _issue_text(case, it))
            _fill_desc(tbl.cell(r0 + 2, 1), it['text'])

    # 质量类：附页标题与提示语里的“隐患”改成“质量问题”
    if case.get('category') == 'quality':
        _retitle_annex(doc)

    if out_path:
        doc.save(out_path)
    return doc


def build_annex_notice(case, out_path=None, per_page=2, doc=None):
    """通知单附页：三行单栏（表头／问题照片／问题描述），每页最多 per_page 组。

    per_page 是上限，实际按页高动态分组（`_plan_annex_chunks`）；单栏描述约 44 字/行，
    通常仍是一页 2 组，只有描述特别长时才会变成 1 组。

    与回复单附页（整改前后左右对照）不同：通知单只有"问题照片"，所以每组两列合并成
    一栏，表头写"问题 N"，照片行放问题照片（撑满栏宽），描述行写问题描述。
    """
    standalone = doc is None
    if standalone:
        doc = docx.Document(TPL_HN_ANNEX)
    else:
        src = docx.Document(TPL_HN_ANNEX)
        sec_src = src.sections[0]
        from docx.enum.section import WD_SECTION
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        sec.page_width = sec_src.page_width
        sec.page_height = sec_src.page_height
        sec.top_margin = sec_src.top_margin
        sec.bottom_margin = sec_src.bottom_margin
        sec.left_margin = sec_src.left_margin
        sec.right_margin = sec_src.right_margin
        _append_body(doc, src)
        _annex_header(sec, case)
    sec = doc.sections[-1]          # 算照片行高要用本节页高与页边距

    # 标题与信息行：都要与下面的表格同页，避免"标题占了页底、表格整块跑到下一页"
    for p in doc.paragraphs:
        if p.text.startswith('安全隐患整改情况对照表'):
            for r in p.runs:
                r.text = r.text.replace('安全隐患整改情况对照表（附页）',
                                        '问题照片及描述（附页）')
            p.paragraph_format.keep_with_next = True
        if p.text.startswith('工程名称'):
            for r in list(p.runs):
                r._element.getparent().remove(r._element)
            info = p.add_run('工程名称：%s' % case['project'])
            _set_run_fmt(info, 10.5)
            info2 = p.add_run('\t通知编号：%s' % (case['notice'].get('no') or ''))
            _set_run_fmt(info2, 10.5)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(17.0), WD_TAB_ALIGNMENT.RIGHT)
            p.paragraph_format.keep_with_next = True

    items = case['notice'].get('items') or []
    base = doc.tables[-1]
    # 复制的附页表格必须追加到"附页末尾"，即 body 最后一个 sectPr 之前。
    # 不能按"注："段落定位：附页注文已按要求从模板删除，全篇第一个"注："是主表自己的
    # 注文，按它定位会把后续表格插到主表与附页标题之间，造成组顺序颠倒。
    note_el = doc.element.body.find(qn('w:sectPr'))

    chunks = _plan_annex_chunks(case, sec, items, dual=False, max_per_page=per_page)
    tables = [base]
    for _ in chunks[1:]:
        # 与回复单附页统一走"段前分页"空段落；原先这里用 w:br type=page，
        # 换行符本身占一行，首页排满时会多出一张只有页眉的空白页（踩坑 43）
        _add_page_break(note_el)
        t_el = copy.deepcopy(base._tbl)
        note_el.addprevious(t_el)
        tables.append(Table(t_el, doc))

    for idx, (tbl, chunk) in enumerate(zip(tables, chunks)):
        # 通知单附页是单栏：照片可用整幅版心宽，按页高均分可放大到约 10cm
        h_land, h_port, row_h = _page_photo_plan(case, sec, chunk, first_page=(idx == 0), dual=False)
        need = 3 * len(chunk)
        for row in list(tbl.rows[need:]):
            row._tr.getparent().remove(row._tr)
        for gi, it in enumerate(chunk):
            r0 = 3 * gi
            # 每行两列合并成单栏；cantSplit + 垂直居中
            head = tbl.cell(r0, 0).merge(tbl.cell(r0, 1))
            photo = tbl.cell(r0 + 1, 0).merge(tbl.cell(r0 + 1, 1))
            desc = tbl.cell(r0 + 2, 0).merge(tbl.cell(r0 + 2, 1))
            trs = [tbl.rows[r0], tbl.rows[r0 + 1], tbl.rows[r0 + 2]]
            for tr in trs:
                trPr = tr._tr.get_or_add_trPr()
                if trPr.find(qn('w:cantSplit')) is None:
                    trPr.append(OxmlElement('w:cantSplit'))
            for c in (head, photo, desc):
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            # 表头
            ph = _clear_cell_text(head)
            ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rr = ph.add_run('问题 %s' % it.get('no'))
            _set_run_fmt(rr, 10.5); rr.bold = True
            # 照片行：按整幅版心宽放大，横竖混排时各自撑满
            trs[1].height = Cm(_group_photo_h(it, h_land, h_port, dual=False) + 0.15)
            trs[1].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            paths = [x for x in (it.get('photos') or {}).get('before') or [] if x]
            if paths:
                _put_photo(photo, paths, box_w=16.2,
                           box_h=(h_land if _slot_kind(paths) == 'land' else h_port))
            else:
                # 无照片就是空格：不写"（本条未提供现场照片）"占位文字。
                # 缺照片由开工前问用户是否继续（继续才出稿），格子里不放任何说明。
                _clear_cell_text(photo)
            # 描述行：标签与问题原文写在同一段，"问题描述：xxx"读起来才连贯，
            # 不再标签一行、正文一行挤在 1.1cm 的窄格里；行高留 1.3cm 给两行文字。
            trs[2].height = Cm(1.3)
            trs[2].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            pd = _clear_cell_text(desc)
            pd.paragraph_format.left_indent = Pt(2)
            pd.paragraph_format.right_indent = Pt(2)
            pd.paragraph_format.line_spacing = 1.15
            rl = pd.add_run('问题描述：')
            _set_run_fmt(rl, 9.5, ascii_font=BODY_ASCII_FONT)
            rl.bold = True
            _set_run_fmt(pd.add_run(it['text']), 10.5, ascii_font=BODY_ASCII_FONT)

    if out_path:
        doc.save(out_path)
    return doc


def _retitle_annex(doc):
    pairs = (('安全隐患整改情况对照表', '质量问题整改情况对照表'),
             ('安全隐患整改情况（照片及描述）附页', '质量问题整改情况（照片及描述）附页'),
             ('隐患问题描述', '质量问题描述'))
    paras = list(doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                paras.extend(c.paragraphs)
    for p in paras:
        for r in p.runs:
            txt = r.text
            if not txt:
                continue          # 空 run 可能装着图片，改写 text 会把 w:drawing 清掉
            new = txt
            for a, b in pairs:
                new = new.replace(a, b)
            if new != txt:
                r.text = new
    # 附页底部注文（"本附页作为…支撑材料…照片用 A4 纸彩色打印"）已按用户要求删除：
    # 模板里不再保留该段，脚本也不得再写入，合并成一份文档时更不能覆盖主表脚注。


def _flush_photo_warns():
    for w in PHOTO_WARNS + LAYOUT_WARNS:
        print('WARN', w)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 1
    case_path = os.path.abspath(sys.argv[1])
    base = os.path.dirname(case_path)
    with open(case_path, encoding='utf-8') as f:
        case = json.load(f)

    # 相对路径按 JSON 所在目录解析
    is_notice = case.get('output') == 'notice'
    r = case.get('reply', {})
    if is_notice:
        photo_items = list((case.get('notice') or {}).get('items') or [])
    else:
        photo_items = list(r.get('items') or []) + list(r.get('annex') or [])
    for it in photo_items:
        ph = it.get('photos') or {}
        for k in ('before', 'after'):
            ph[k] = [p if os.path.isabs(p) else os.path.normpath(os.path.join(base, p))
                     for p in ph.get(k) or []]

    # 原单底稿也按 JSON 所在目录解析（inline-original / inline-notice 共用）。
    # 早前没做这步，case.json 里写 "src.docx" 会按当前工作目录找、报"原整改单不存在"。
    src = (case.get('notice') or {}).get('source')
    if src and not os.path.isabs(src):
        case['notice']['source'] = os.path.normpath(os.path.join(base, src))

    errs, warns = validate(case)
    for w in warns:
        print('WARN', w)
    if errs:
        for e in errs:
            print('ERROR', e)
        return 2

    out_dir = sys.argv[2] if len(sys.argv) > 2 else (case.get('out_dir') or base)
    os.makedirs(out_dir, exist_ok=True)

    # ---------- 通知单（下发）分支 ----------
    if is_notice:
        name = case.get('out_name') or '监理通知单'
        notice_path = os.path.join(out_dir, name + '.docx')
        try:
            doc = build_notice(case)
        except RuntimeError as e:
            # 底稿缺栏、找不到模板栏目这类问题要报成 ERROR 而不是抛栈，
            # 用户看到的是"改哪里"，不是 Python traceback。
            print('ERROR', e)
            return 2
        items = case['notice'].get('items') or []
        has_photo = any((it.get('photos') or {}).get('before') for it in items)
        if has_photo and not (case.get('notice') or {}).get('no_annex'):
            build_annex_notice(case, doc=doc)
        doc.save(notice_path)
        print('OK', notice_path)
        print('通知单 %d 条问题，附页 %s，照片 %d 张' % (
            len(items),
            ('%d 组' % len(items)) if has_photo else '无',
            sum(len((it.get('photos') or {}).get('before') or []) for it in items)))
        _flush_photo_warns()
        return 0

    name = case.get('out_name') or '监理工程师通知回复单'
    reply_path = os.path.join(out_dir, name + '.docx')
    try:
        doc = build_reply(case)
    except RuntimeError as e:
        print('ERROR', e)
        return 2
    # 附页统一走三行制（表头／照片／描述）：广东 GDAQ30309 006 样表与湖南统表同版式，
    # 每页 2 组；不再用 build_annex 那种"标题行＋照片行"的两段式。
    # 附页规则：
    # - 有整改前问题照片 → 三行制"整改前／整改后"对照（表头＋照片＋描述）；
    # - 只有整改后照片、没有问题照片 → 仍出附页，但不留空的问题照片格与问题描述，
    #   每组只一栏：整改后照片＋整改情况描述（可用 reply.no_annex 强制不出附页）；
    # - 一条照片都没有 → 不出附页，整改情况直接写主表。
    annex = case['reply'].get('annex') or case['reply']['items']
    has_before = any((it.get('photos') or {}).get('before') for it in annex)
    has_any_photo = any((it.get('photos') or {}).get(k)
                        for it in annex for k in ('before', 'after'))
    skip_annex = bool(r.get('no_annex')) or not annex or not has_any_photo
    if not skip_annex:
        if case.get('form') not in ('hunan-2015-4', 'hunan-2015-4-adapted', 'inline-original',
                                    'guangdong-safety', 'guangdong-quality'):
            raise RuntimeError('未知 form，无法生成附页：%s' % case.get('form'))
        build_annex_hunan(case, doc=doc, has_before=has_before)
    doc.save(reply_path)
    print('OK', reply_path)
    print('主表 %d 条，附页 %d 组，照片 %d 张%s' % (
        len(case['reply'].get('items') or []),
        0 if skip_annex else len(annex),
        0 if skip_annex else sum(len((it.get('photos') or {}).get(k) or []) for it in annex
                                 for k in ('before', 'after')),
        '' if has_before else '（仅整改后照片，附页不留整改前空栏）'))
    _flush_photo_warns()
    return 0


if __name__ == '__main__':
    sys.exit(main())
