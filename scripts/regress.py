# -*- coding: utf-8 -*-
"""十分支回归：5 类通知单 + 5 类回复单，一次跑完 build + verify。

改完 build_case.py / verify_output.py 后先跑这个，再出正式稿 —— 只测一条分支
最容易出现"改了通知单、悄悄弄坏回复单"。

用法：
    python scripts/regress.py                       # 9 条分支（跳过两条原单回填）
    python scripts/regress.py --src 底稿.docx        # 10 条全跑（原单回填要用底稿）
    python scripts/regress.py --keep out_dir        # 保留产物，方便打开目检

照片用 Pillow 现场生成纯色块（1800×1350），不依赖任何外部素材，换台机器也能跑。
退出码：0 = 全部构建成功且 0 项 FAIL；1 = 有失败。
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
BUILD = os.path.join(HERE, 'build_case.py')
VERIFY = os.path.join(HERE, 'verify_output.py')


def make_photos(d):
    """生成 4 张纯色测试照片：够大、无纯白边，走通裁边与压缩链路。"""
    from PIL import Image
    os.makedirs(d, exist_ok=True)
    colors = [(196, 176, 140), (150, 158, 168), (176, 150, 150), (140, 168, 152)]
    out = []
    for i, c in enumerate(colors, 1):
        p = os.path.join(d, 'ph%d.jpg' % i)
        Image.new('RGB', (1800, 1350), c).save(p, quality=88)
        out.append(p)
    return out


def notice_case(form, photos, cat='safety', **kw):
    def item(i):
        return {'no': str(i),
                'text': '第%d条：框架柱屋面节点处柱边梁上部钢筋锚固长度不足，'
                        '未按图集 16G101 要求施工' % i,
                'photos': {'before': [photos[i - 1]]}}
    n = {'no': 'GDAQ30308 2026 007', 'date': '2026年11月28日', 'deadline_days': 3,
         'to': '××建筑工程有限公司××项目部', 'reason': '主体结构施工质量检查',
         'items': [item(1), item(2)]}
    n.update(kw)
    return {'output': 'notice', 'form': form, 'category': cat,
            'project': '某市某区某项目（1#楼、2#楼及地下室）', 'notice': n}


def reply_case(form, photos, cat='safety', **kw):
    n = {'no': 'SCHY2026 0058', 'date': '2026年6月21日', 'title': '监理工程师通知单',
         'issuer': '××工程监理咨询有限公司', 'to': '××消防工程有限公司',
         'items': ['框架柱节点钢筋锚固长度不足', '地下室顶板马镫钢筋间距超标']}
    n.update(kw.pop('notice', {}))
    r = {'no': 'SCHY2026 0058', 'to': '××工程监理咨询有限公司',
         'contractor': '××消防工程有限公司',
          'date': '2026年6月25日', 'body': '',
         'note': '1、框架柱节点钢筋已按图集补强；\n2、地下室顶板马镫钢筋已重新绑扎。',
         'items': [{'no': 1, 'from': 1, 'text': '框架柱节点钢筋已按图集补强并复检合格'},
                   {'no': 2, 'from': 2, 'text': '地下室顶板马镫钢筋已重新绑扎并验收通过'}],
         'annex': [{'no': '1', 'from': 1, 'issue': '框架柱节点钢筋锚固长度不足',
                    'text': '已按图集 16G101 补强，锚固长度复检合格',
                    'photos': {'before': [photos[0]], 'after': [photos[1]]}},
                   {'no': '2', 'from': 2, 'issue': '地下室顶板马镫钢筋间距超标',
                    'text': '已重新绑扎马镫钢筋，间距验收合格',
                    'photos': {'before': [], 'after': [photos[2]]}}]}
    r.update(kw)
    return {'form': form, 'category': cat, 'project': '某市某区某项目（1#楼、2#楼及地下室）',
            'out_name': '回归-%s' % form, 'notice': n, 'reply': r}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', help='原单底稿 .docx，给了才跑 inline-notice / inline-original')
    ap.add_argument('--keep', help='产物目录（默认临时目录，跑完删掉）')
    a = ap.parse_args()

    out = a.keep or tempfile.mkdtemp(prefix='regress-')
    photos = make_photos(os.path.join(out, '_photos'))
    src = os.path.abspath(a.src) if a.src else None
    if src and not os.path.exists(src):
        print('FAIL 底稿不存在：%s' % src)
        return 1

    cases = [
        ('通知单-广东安全', notice_case('guangdong-safety-notice', photos)),
        ('通知单-广东质量', notice_case('guangdong-quality-notice', photos, 'quality')),
        ('通知单-湖南统表', notice_case('hunan-notice', photos, 'quality', no='001')),
        ('通知单-借版式(甲方)', notice_case('notice-adapted', photos, 'quality',
                                    issuer_type='owner', issuer='××置业有限公司')),
        ('回复单-湖南统表', reply_case('hunan-2015-4', photos)),
        ('回复单-湖南借版式', reply_case('hunan-2015-4-adapted', photos)),
        ('回复单-广东安全', reply_case('guangdong-safety', photos)),
        ('回复单-广东质量', reply_case('guangdong-quality', photos, 'quality')),
    ]
    if src:
        cases.insert(4, ('通知单-原单回填(内部)', notice_case(
            'inline-notice', photos, 'quality', source=src, title='质量整改通知单',
            issuer_type='internal', issuer='××项目部')))
        cases.append(('回复单-原单回填(内部)', reply_case(
            'inline-original', photos, notice={'source': src}, result='已全部整改完成',
            issuer_type='internal')))
    else:
        print('SKIP inline-notice / inline-original：没给 --src 底稿\n')

    rows = []
    for label, case in cases:
        form = case['form']
        d = os.path.join(out, form)
        os.makedirs(d, exist_ok=True)
        cp = os.path.join(d, 'case.json')
        with open(cp, 'w', encoding='utf-8') as f:
            json.dump(case, f, ensure_ascii=False, indent=1)

        r = subprocess.run([sys.executable, BUILD, cp, d],
                           capture_output=True, text=True, encoding='utf-8', cwd=d)
        ok = r.returncode == 0
        out_lines = (r.stdout or r.stderr or '').strip().splitlines()
        docx = [x for x in os.listdir(d) if x.endswith('.docx') and not x.startswith('~$')]
        vinfo, fails, warns = '', [], []
        if ok and docx:
            # 编号一定要传：不传则校验器只打 WARN 跳过核对，等于这条最要紧的
            # 检查在回归里从来没被执行过（2026-11-30 自测发现）。
            # 通知单核通知编号；回复单核回复编号（没写则退回通知编号）。
            no = (case.get('notice') or {}).get('no')
            if case.get('output') != 'notice':
                no = (case.get('reply') or {}).get('no') or no
            cmd = [sys.executable, VERIFY, os.path.join(d, docx[0])]
            if no:
                cmd.append(no)
            if case.get('output') == 'notice':
                cmd.append('--notice')
            vr = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', cwd=d)
            vt = (vr.stdout or '').splitlines()
            fails = [x for x in vt if x.startswith('[FAIL]')]
            warns = [x for x in vt if x.startswith('[WARN]')]
            vinfo = 'verify %s' % ('PASS' if not fails else '%d FAIL' % len(fails))
            if warns:
                vinfo += ' / %d WARN' % len(warns)
            ok = not fails
        elif ok:
            ok, vinfo = False, '未生成 docx'
        rows.append((label, form, ok, out_lines[-1] if out_lines else '', vinfo, fails, warns))
        shutil.rmtree(os.path.join(d, '_photos'), ignore_errors=True)

    print('=' * 74)
    for label, form, ok, msg, vinfo, fails, warns in rows:
        print('%-6s %-20s %-24s %s' % ('OK' if ok else 'FAIL', label, form, vinfo))
        if not ok:
            print('       build> %s' % msg[:140])
        for x in fails + warns:
            print('       %s' % x)
    print('=' * 74)
    bad = sum(1 for x in rows if not x[2])
    print('合计：%d/%d 通过%s' % (len(rows) - bad, len(rows),
                                 '' if a.keep else '（产物在临时目录，已跑完即弃）'))
    if a.keep:
        print('产物：%s' % out)
    elif bad == 0:
        shutil.rmtree(out, ignore_errors=True)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
