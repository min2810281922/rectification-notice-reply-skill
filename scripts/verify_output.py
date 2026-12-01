# -*- coding: utf-8 -*-
"""出稿校验：把踩坑清单第 16/17 条落地成可执行检查。

用法：python scripts/verify_output.py <生成的.docx> [通知单编号] [--notice]
例：  python scripts/verify_output.py 成果.docx SCHY2026 0058
      python scripts/verify_output.py 通知单.docx GDAQ30308 2026 007 --notice
--notice：校验下发通知单（附页三行单栏、致=施工单位、不套回复单规则）。
回复单模式另做语义弱校验：附页左栏问题描述与右栏整改情况须有共同中文片段，
命中不到只 WARN（同义改写会误判，交人工复核）。

退出码：0 = 全部通过；1 = 有 FAIL（不要交付，回去改 case.json 或脚本）。
说明：这是结构校验，不替代 Word 打开后的视觉检查；两者都做才算完成踩坑 16。
"""
import os
import re
import sys

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn

BANNED = ('整改前未留存', '需要说明的情况', '附件：相关说明资料',
          '【此处插入照片', '（逐条抄录', '待用户确认',
          '本附页作为整改', '照片用 A4 纸彩色打印')
OK, FAIL, WARN = [], [], []


def check(name, cond, detail=''):
    (OK if cond else FAIL).append('[%s] %s%s' % (
        'PASS' if cond else 'FAIL', name, (' — ' + detail) if detail else ''))


def height_cm(row):
    trPr = row._tr.find(qn('w:trPr'))
    h = trPr.find(qn('w:trHeight')) if trPr is not None else None
    return (int(h.get(qn('w:val'))) / 567.0, h.get(qn('w:hRule'))) if h is not None else (None, None)


# 语义弱校验用的通用词：左右两栏必然出现，拿来比对等于没比。
# 只列"任何整改描述里都可能出现"的行政/工程通用词，不列具体部位名词。
_STOP_GRAMS = set("""
整改 问题 描述 情况 现场 施工 按照 要求 进行 已经 完成 存在 部分 个别 现象 部位
工程 项目 通知 照片 安全 隐患 质量 人员 作业 措施 管理 落实 发现 检查 目前 以及
相关 立即 及时 全面 认真 单位 班组 交底 技术 规范 设计 图纸 监理 复查 验收 合格
上述 该处 对此 已按 并按 同时 并且 保证 确保 加强 完善 处理 整改后 该部位 项目部
""".split())


def _cn_grams(text):
    """取中文 2~4 字片段（去掉"隐患问题描述："这类标签），用于粗略比对语义。"""
    text = re.sub(r'^[^：:]{0,10}[：:]', '', (text or '').strip())
    grams = set()
    for seg in re.findall(r'[\u4e00-\u9fa5]{2,}', text):
        for n in (2, 3, 4):
            for i in range(len(seg) - n + 1):
                g = seg[i:i + n]
                if g not in _STOP_GRAMS:
                    grams.add(g)
    return grams


def _is_inline_form(doc):
    """原单回填（inline-notice）：主表按用户原单的"项目名称／整改内容"栏走，
    没有统表的表号行与"工程名称"段落，后面那些统表专属检查要跳过。

    只认"项目名称"（统表一律写"工程名称/工程项目名称"）与"整改分包（班组）"这两个
    内部单专有标签；不能靠"有没有工程名称段落"判断——附页自己的信息行就写着工程名称。
    """
    if not doc.tables:
        return False
    labels = {re.sub(r'[\s:：]', '', r.cells[0].text) for r in doc.tables[0].rows}
    return bool(labels & {'项目名称', '整改分包', '整改分包（班组）'})


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 1
    path = os.path.abspath(sys.argv[1])
    if not os.path.exists(path):
        print('FAIL 文件不存在：%s' % path)
        return 1
    doc = Document(path)
    args = sys.argv[2:]
    is_notice = '--notice' in args
    args = [a for a in args if a not in ('--notice', '--no', '-n')]
    # 容错：写成 `--notice --no <编号>` / `-n <编号>` 也能认出编号（2026-12-01 实测踩过：
    # 参数写成 `--no <编号>` 时 no 被取成字面量 '--no'，编号核对就对着错误值比对，
    # 一次跑出 4 条假 FAIL，白折腾一轮）。
    no = args[0] if args else None

    # 1) 全文占位文字
    all_text = '\n'.join(
        [p.text for p in doc.paragraphs]
        + [c.text for t in doc.tables for row in t.rows for c in row.cells])
    hits = [w for w in BANNED if w in all_text]
    check('无模板提示/占位文字残留', not hits,
          '命中：%s' % ', '.join(hits) if hits else '')

    is_inline = _is_inline_form(doc)

    # 没传编号时，广东表号行那条 check 会因 `no is None` 直接算通过，
    # 等于把"编号是否与用户给的逐字一致"这条最重要的核对静默跳过 —— 必须留痕。
    if no is None and not is_inline:
        WARN.append('未传通知单编号：已跳过编号核对。编号须与用户给的逐字一致，'
                    '正式出稿请把编号作为第 2 个参数传进来')

    # 2) 表头编号在右上角（第 2 个制表位右对齐、贴近版心右缘）
    head = next((p for p in doc.paragraphs
                 if '工程名称' in p.text or '工程项目名称' in p.text), None)
    if is_inline:
        # 原单回填：表头是"项目名称｜值｜签发人｜空"这类栏，不存在统表的制表位排版，
        # 只要求项目名称栏已填、编号（底稿有编号栏时）已填。
        t0 = doc.tables[0]
        proj = next((r.cells[1].text.strip() for r in t0.rows
                     if re.sub(r'[\s:：]', '', r.cells[0].text) in ('项目名称', '工程名称')), '')
        check('原单"项目名称"栏已填', bool(proj), '单元格文本：%s' % proj[:30])
        if no:
            check('全文含通知单编号', no in all_text, '期望 %s' % no)
    elif head is None:
        check('表头存在', False, '找不到"工程名称"行')
    else:
        pPr = head._p.find(qn('w:pPr'))
        tabs = pPr.find(qn('w:tabs')) if pPr is not None else None
        stops = [(t.get(qn('w:val')), int(t.get(qn('w:pos'))) / 567.0)
                 for t in (list(tabs) if tabs is not None else [])]
        right = [p for a, p in stops if a == 'right']
        sec = doc.sections[0]
        usable = (sec.page_width - sec.left_margin - sec.right_margin) / 360000
        # 湖南 2015-4 与通用模板：编号在表头行第 2 个制表位（右对齐、贴版心右缘）；
        # 广东 GDAQ30309 / GD-B-216：编号在标题上方独立表号行，表头只有工程名称一个左制表位。
        # 先按全篇是否有 GDAQ / GD-B-216 表号行判别，别对广东表误报。
        is_gd = any(('GDAQ' in p.text or 'GD-B-216' in p.text or 'GD-B-215' in p.text)
                    for p in doc.paragraphs[:6])
        if is_gd:
            check('广东表号行含编号', no is None or any(
                (('GDAQ' in p.text or 'GD-B-216' in p.text or 'GD-B-215' in p.text)
                 and (no in p.text if no else True))
                for p in doc.paragraphs[:6]),
                '广东表编号在表号行，非表头右制表位')
        else:
            check('表头第 2 制表位右对齐', bool(right), '制表位：%s' % stops)
            if right:
                check('编号贴版心右缘', abs(right[-1] - (usable - 0.1)) < 0.5,
                      '右制表位 %.2fcm / 版心 %.2fcm' % (right[-1], usable))
        if no:
            check('全文含通知单编号', no in all_text,
                  '期望 %s' % no)

    # 3) 主表正文：缩进条条一致（通知单悬挂/首行两字，回复单一致且≤两字）、空段落与行高
    if doc.tables:
        t = doc.tables[0]
        body_row = next((r for r in t.rows
                         if re.match(r'^\s*[0-9]+[、.]', r.cells[0].text)), None)
        if body_row is None:
            # 官方统表回复单（GDAQ30309 / GD-B-216 / 2015-4）逐条内容本该在附页，
            # 主表只有"致/正文/附件"，永远不会有"1、…"——对这几张表天天报 WARN 等于
            # 教人忽略 WARN（2026-11-30 自测发现）。改为：附页已有逐条内容就静默跳过，
            # 只有"既无编号条目、附页也空"才提示（那才可能是内容没填进去）。
            has_annex = any(
                ('问题照片及描述' in tb.rows[0].cells[0].text)
                or any('隐患问题描述' in c.text for r in tb.rows for c in r.cells[:1])
                for tb in doc.tables[1:] if tb.rows)
            if is_notice or not has_annex:
                WARN.append('主表首段不以"1、"开头（inline-original 原单回填、或 adapted 带'
                            '"整改情况说明："标签时属正常），跳过缩进检查')
        else:
            cell = body_row.cells[0]
            indents = [p.paragraph_format.first_line_indent
                       for p in cell.paragraphs if p.text.strip()]
            if is_notice:
                # 通知单正文按标准文书排：条目悬挂缩进按编号实际字宽（'1、'1.5字、'10、'2字），
                # 说明段首行缩进两字（+2em）。只卡明显异常，不强制固定值。
                em = int(10.5 * 12700)          # 五号字一个字宽
                bad = [x for x in indents
                       if x not in (None, 0)
                       and abs(abs(int(x)) - em * 2) > em * 1.5]
                check('通知单正文缩进合规（悬挂按编号字宽）', not bad,
                      '异常缩进(EMU)：%s' % bad)
            else:
                # 回复单：每条缩进必须一致（都 0 或都首行两字），且不得超过两字。
                # 真正的坑是"只有第一条缩进 21pt、后面 11 条顶格"，看着空一大块。
                em2 = int(9.5 * 12700 * 2)
                vals = sorted({0 if x is None else int(x) for x in indents})
                too_big = [x for x in vals if abs(x) > em2 + 5000]
                check('逐条正文缩进统一且不超过两字',
                      not too_big and len(vals) <= 1,
                      '缩进取值(EMU)：%s' % vals)
            lines = len([p for p in cell.paragraphs if p.text.strip()])
            h, rule = height_cm(body_row)
            if is_notice:
                # 通知单按用户要求把内容区行高撑满 A4，留白由行高自然产生，
                # 不能用"行高不过度留白"去卡；真正要防的是正文里塞空段落/纯空格段落。
                blanks = [i for i, p in enumerate(cell.paragraphs) if not p.text.strip()]
                check('通知单正文无空段落/空格堆留白', not blanks,
                      '空段落索引：%s' % blanks[:6])
            elif h is not None:
                # 回复单：9.5pt×1.15≈0.385cm/行，留 1.5cm 余量以内视为没留大空白
                expect = max(1.0, lines * 0.385 * 1.06 + 0.15)
                check('正文行高不过度留白', h <= expect + 1.5,
                      '%d 行，实际 %.2fcm，估算 %.2fcm' % (lines, h, expect))
            before = [p.paragraph_format.space_before for p in cell.paragraphs]
            if is_notice:
                # 末段（现要求…）允许加段前距，把"整改要求"与问题清单分段；
                # 但只允许末段有间距，且上限不超过内容区高度的一小部分，防再次堆出假留白。
                body_h = (h * 28.35) if h else 500.0          # cm → pt
                cap = min(body_h * 0.4, 140.0) * 12700
                bad_before = [b for i, b in enumerate(before)
                              if i < len(before) - 1 and b not in (None, 0)]
                last_ok = (not before) or before[-1] in (None, 0) or before[-1] <= cap
                check('通知单正文段前距合规（仅末段分段）', not bad_before and last_ok,
                      '段前距(pt)：%s' % [None if b is None else round(b / 12700.0, 1)
                                          for b in before])
            else:
                check('正文段前距已清零', all(x in (None, 0) for x in before))

    # 4) 附页：垂直居中、cantSplit、单栏合并、照片存在
    annex = doc.tables[1:]
    if not annex:
        WARN.append('没有附页（no_annex 分支，跳过附页检查）')
    else:
        bad_va, bad_split = [], []
        merged_groups = 0
        for ti, tb in enumerate(annex, 1):
            for ri, row in enumerate(tb.rows):
                if any(c.vertical_alignment != WD_ALIGN_VERTICAL.CENTER for c in row.cells):
                    bad_va.append((ti, ri))
                trPr = row._tr.find(qn('w:trPr'))
                if trPr is None or trPr.find(qn('w:cantSplit')) is None:
                    bad_split.append((ti, ri))
                spans = []
                for tc in row._tr.findall(qn('w:tc')):
                    pr = tc.find(qn('w:tcPr'))
                    g = pr.find(qn('w:gridSpan')) if pr is not None else None
                    spans.append(int(g.get(qn('w:val'))) if g is not None else 1)
                if spans and spans[0] == 2:
                    merged_groups += 1
        check('附页单元格全部垂直居中', not bad_va, '异常：%s' % bad_va[:6])
        check('附页各行 cantSplit', not bad_split, '异常：%s' % bad_split[:6])
        if merged_groups:
            INFO = '发现 %d 行合并为单栏（无整改前照片的组）' % merged_groups
            OK.append('[PASS] ' + INFO)

        # 描述行高度与照片行高度
        desc_h, photo_h, photo_tight = [], [], []
        for tb in annex:
            groups = max(1, len(tb.rows) // 3)
            for ri, row in enumerate(tb.rows):
                h, rule = height_cm(row)
                if h is None:
                    continue
                if ri % 3 == 2 and h > 1.6:
                    desc_h.append((ri, h))
                if ri % 3 == 1 and h < 5.0:
                    # 单组页遇到超长描述时，脚本会把照片压到 3~5cm 保页面不溢出
                    # （见 build_case._plan_annex_chunks），这是有意为之，只提醒；
                    # 一页两组还低于 5cm 就是算错了，必须拦下。
                    if groups == 1 and h >= 3.0:
                        photo_tight.append((ri, round(h, 2)))
                    else:
                        photo_h.append((ri, h))
        check('描述行未留模板大空白', not desc_h, '异常：%s' % desc_h[:6])
        check('照片行高 >= 5cm（横图受栏宽限制时下限）', not photo_h, '异常：%s' % photo_h[:6])
        if photo_tight:
            WARN.append('单组页描述过长，照片被压到 3~5cm（页面仍装满，可接受）：%s'
                        % photo_tight[:6])

        # 单页合计高度必须留够缓冲：每张附页表即一页，合计贴到版心时 Word 勉强装下、
        # 其他渲染器（预览面板／WPS／LibreOffice）会把整组翻到下一页，前一页只剩标题、
        # 后一页只剩页眉，看起来"整页空白"（2026-11-30 用户实测）。缓冲从 1.8 收到 1.5
        # 是为了让照片把页底空白吃掉（用户要求"照片适当扩大、页面尽量占满"），别再往上顶。
        sec_a = doc.sections[-1]
        usable = sec_a.page_height.cm - sec_a.top_margin.cm - sec_a.bottom_margin.cm
        over_page = []
        for ti, tb in enumerate(annex, 1):
            tot = sum((height_cm(r)[0] or 0) for r in tb.rows)
            # 首页另有标题＋信息行 1.6；续页有页眉 0.7；再留 1.5cm 缓冲（与
            # build_case._annex_fill_budget 同口径，照片放大到"占满纸面"后的上限）
            lim = usable - (1.6 if ti == 1 else 0.7) - 1.5
            if tot > lim:
                over_page.append((ti, round(tot, 2), round(lim, 2)))
        check('附页单页高度留够缓冲（合计 ≤ 版心−页眉−1.5cm）', not over_page,
              '异常（表, 合计, 上限 cm）：%s' % over_page[:4])

        # 图片数量 = 组数（单栏 1 张，双栏 2 张）
        n_photos = sum(len(t._element.findall('.//' + qn('w:drawing'))) for t in annex)
        check('附页含照片', n_photos > 0, '共 %d 张' % n_photos)

        # 插入后的图片不得超出照片格（高 ≤20.2、宽 ≤16.3cm；单组页放宽到 20cm 后以高 20.2 判定）。
        # 超高的典型原因：手机竖拍照片没按 EXIF 转正，竖图被当横图算缩放，
        # Word 转正后高度溢出格子（见踩坑 38）。这条能拦住同类回归。
        over = [(round(s.width.cm, 2), round(s.height.cm, 2)) for s in doc.inline_shapes
                if s.height.cm > 20.2 or s.width.cm > 16.3]
        check('照片插入尺寸不超格（高≤20.2 / 宽≤16.2cm）', not over,
              '异常（宽×高 cm）：%s' % over[:5])

        # 插入的图片不应再带 EXIF 旋转标记：残留 Orientation≠1 说明绕过了
        # _prepare_photo 的转正，Word 会替它转、实际占位与声明尺寸不符（踩坑 38）。
        # 声明尺寸只有 6.15cm 高、看着合规，所以上面那条尺寸检查拦不住，必须查源头。
        try:
            import io as _io
            import zipfile as _zip
            from PIL import Image as _Img
            rot = []
            with _zip.ZipFile(path) as z:
                for nm in z.namelist():
                    if nm.startswith('word/media/'):
                        o = _Img.open(_io.BytesIO(z.read(nm))).getexif().get(274)
                        if o not in (None, 1):
                            rot.append((nm.split('/')[-1], o))
            check('插入照片已按 EXIF 转正（无残留旋转标记）', not rot, '异常：%s' % rot[:5])
        except ImportError:
            pass

        # 语义弱校验：左栏问题描述与右栏整改情况至少要有共同关键词。
        # 结构校验查不出"第 3 条的整改描述答的是第 5 条的问题"——两栏格式都合规。
        # 这里只做 2~4 字片段命中（去掉通用词），命中不到只 WARN 不 FAIL：
        # 规范写法常用同义改写（"马镫"写成"定位筋"），硬判会误杀。
        if not is_notice:
            mis, gno = [], 0
            for ti, tb in enumerate(annex, 1):
                for ri in range(2, len(tb.rows), 3):
                    row = tb.rows[ri]
                    if len(row._tr.findall(qn('w:tc'))) != 2:
                        continue        # 单栏合并组（无整改前照片）没有对照关系
                    gno += 1
                    left = tb.cell(ri, 0).text.strip()
                    right = tb.cell(ri, 1).text.strip()
                    grams = _cn_grams(left)
                    if not grams:
                        continue
                    if not any(g in right for g in grams):
                        mis.append((gno, left[:18], right[:18]))
            if mis:
                WARN.append('附页 %d 组左右栏无共同关键词，疑似答错条（组号, 左, 右）：%s'
                            % (len(mis), mis[:4]))
            else:
                OK.append('[PASS] 附页每组问题与整改描述语义对应（关键词命中）')

    # 5) 通知单专属检查（--notice）
    if is_notice:
        if is_inline:
            # 原单回填没有"致"行和（章）栏，改查：受检单位已填、签发/签收留空待签
            t0 = doc.tables[0]
            to_txt = next((r.cells[1].text.strip() for r in t0.rows
                           if re.sub(r'[\s:：]', '', r.cells[0].text)
                           .startswith(('整改分包', '分包单位', '受检单位', '施工单位', '致'))), '')
            check('原单"受检单位"栏已填（非监理机构）', bool(to_txt) and '监理' not in to_txt,
                  '单元格文本：%s' % to_txt[:40])
            sign = []
            for r in t0.rows:
                cs = r.cells
                for i, c in enumerate(cs):
                    lab = re.sub(r'[\s:：]', '', c.text)
                    if lab.startswith(('签发人', '签收人')):
                        val = cs[i + 1].text.strip() if i + 1 < len(cs) else ''
                        if (c.text.strip(), val) not in sign:
                            sign.append((c.text.strip(), val))
            check('原单签发人/签收人留空待签', bool(sign) and all(not v for _, v in sign),
                  '找到：%s' % sign)
        else:
            # 致=施工单位，不能写成监理机构
            t0 = doc.tables[0] if doc.tables else None
            if t0:
                zhi = t0.rows[0].cells[0].text
                check('通知单"致"=施工单位（非监理）',
                      '监理机构' not in zhi and '项目监理' not in zhi,
                      '单元格文本：%s' % zhi[:40])
        # 附页每行两列合并为单栏（表头／问题照片／问题描述）
        if annex:
            bad_span = []
            for ti, tb in enumerate(annex, 1):
                for ri, row in enumerate(tb.rows):
                    spans = []
                    for tc in row._tr.findall(qn('w:tc')):
                        pr = tc.find(qn('w:tcPr'))
                        g = pr.find(qn('w:gridSpan')) if pr is not None else None
                        spans.append(int(g.get(qn('w:val'))) if g is not None else 1)
                    if spans != [2]:  # 单栏：每段合并两列
                        bad_span.append((ti, ri, spans))
            check('通知单附页三行单栏（每行合并两列）', not bad_span,
                  '异常：%s' % bad_span[:6])
            # 附页组顺序：按文档顺序读取每张附页表的"问题 N"，必须是 1,2,3... 递增。
            # 曾经的 bug：按"注："定位插入点，第二组被插到主表后，导致 3,4 排在 1,2 前。
            import re as _re
            group_nos = []
            for tb in annex:
                for row in tb.rows:
                    txt = row.cells[0].text.strip()
                    m = _re.match(r'^问题\s*(\d+)', txt)
                    if m:
                        group_nos.append(int(m.group(1)))
            # 每张表内按组递增即可（问题1,2 在前、问题3,4 在后）
            ok_order = group_nos == sorted(group_nos) and len(group_nos) == len(set(group_nos))
            check('通知单附页组顺序递增（无颠倒）', ok_order,
                  '读到的问题序号：%s' % group_nos)
        if not is_inline:
            # 签章栏留空：项目监理机构（章）/（项目章）/签名/签字行，都不应被填上具体姓名。
            # 甲方或政府下发的借版式改会写成"建设单位（项目章）""检查人（签字）"，
            # 所以"项目章""签字"也要算进来，否则会误报"找不到签章栏"。
            sign_rows = [c.text for t in doc.tables for row in t.rows for c in row.cells
                         if '（章）' in c.text or '（盖章）' in c.text or '（项目章）' in c.text
                         or '签名' in c.text or '签字' in c.text]
            check('通知单签章栏为待签模板文字', bool(sign_rows),
                  '找到 %d 处签章栏' % len(sign_rows))

    print('=' * 62)
    print('出稿校验：%s' % os.path.basename(path))
    print('=' * 62)
    for x in OK + FAIL:
        print(x)
    for x in WARN:
        print('[WARN] ' + x)
    print('=' * 62)
    if FAIL:
        print('结论：%d 项 FAIL，禁止交付，回去改 case.json 或脚本。' % len(FAIL))
    else:
        print('结论：结构校验通过。仍需用 Word 打开目检排版（踩坑 16）。')
    return 1 if FAIL else 0


if __name__ == '__main__':
    sys.exit(main())
