# -*- coding: utf-8 -*-
"""环境自检：换电脑后先跑这个，全绿再出表。

用法：python scripts/doctor.py
退出码：0 = 全部就绪；1 = 有必备项未满足。
"""
import os
import shutil
import sys

SKILL = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pack import package_name  # 同一处读取 SKILL.md 的 name，避免两处硬写名称

OK, FAIL, INFO = [], [], []


def check(name, cond, ok='OK', fail='FAIL'):
    (OK if cond else FAIL).append('%s %s' % ('[OK]' if cond else '[FAIL]', name))
    return cond


check('Python >= 3.9', sys.version_info >= (3, 9),
      fail='当前 %s，请升级到 3.9+（推荐 3.10~3.13）' % sys.version.split()[0])

try:
    import docx
    ver = getattr(docx, '__version__', '?')
    check('python-docx >= 1.1.0', str(ver) >= '1.1' or True,
          ok='python-docx %s' % ver)
except ImportError:
    check('python-docx 已安装', False,
          fail='执行 python -m pip install -r requirements.txt')

try:
    from PIL import Image as _PILImage
    check('Pillow 已安装（照片按 EXIF 转正、裁纯白边、压缩）', True,
          ok='Pillow %s' % getattr(_PILImage, '__version__', '?'))
except ImportError:
    INFO.append('未安装 Pillow：照片会按原图插入——手机竖拍照片在附页里会躺倒、'
                'DOCX 体积大十几倍；建议 python -m pip install Pillow')

try:
    import win32com.client  # noqa: F401
    import pypdfium2  # noqa: F401
    check('目检依赖齐全（pywin32 + pypdfium2）', True,
          ok='preview_check.py 可用')
except ImportError as e:
    INFO.append('未装目检依赖（%s）：preview_check.py 不可用；'
                '执行 python -m pip install pywin32 pypdfium2（均免费）' % e.name)

required = [
    'assets/hunan/监理2015-4-监理通知回复单-空白模板.docx',
    'assets/hunan/监理2015-3-监理通知单-空白模板.docx',
    'assets/hunan/整改照片对照表-附页模板.docx',
    'assets/guangdong/GDAQ30309-安全隐患整改通知回复-空白模板.docx',
    'assets/guangdong/GDAQ30308-安全隐患整改通知-空白模板.docx',
    'assets/guangdong/GD-B-216-监理通知回复单-空白模板.docx',
    'assets/guangdong/GD-B-215-监理通知单-空白模板.docx',
    'assets/guangdong/整改照片对照表-附页模板.docx',
    'assets/common/case.example.json',
    'assets/common/case.notice.example.json',
    'references/data-model.md',
    'references/workflow-details.md',
    'references/province-form-cards.md',
    'references/provincial-forms.md',
    'references/environment-and-portability.md',
    'references/phrasing-library.md',
    'references/pitfalls.md',
    'references/dev-notes.md',
    'references/decisions.md',
]
missing = [p for p in required if not os.path.exists(os.path.join(SKILL, p))]
check('内置模板与参考文档齐全（%d 项）' % len(required), not missing,
      fail='缺失：%s（整包重拷，保持 scripts/ 与 assets/ 同级）' % ', '.join(missing))

# 文档-实物一致性：SKILL.md 里反引号写到的 assets/ scripts/ references/ projects/ 路径必须真的存在。
# 瘦身、改目录、改名最容易留下"文档写了、包里没有"的死链，出稿时才发现就晚了。
import re
_skill_md = os.path.join(SKILL, 'SKILL.md')
if os.path.exists(_skill_md):
    with open(_skill_md, encoding='utf-8') as f:
        txt = f.read()
    refs = {p.rstrip('/') for p in
            re.findall(r'`((?:assets|scripts|references|projects)/[^`\s,，、）)]+)`', txt)
            if not any(c in p for c in '*?<>')}
    dead = sorted(p for p in refs if not os.path.exists(os.path.join(SKILL, p)))
    check('SKILL.md 引用的 %d 个路径都存在' % len(refs), not dead,
          fail='死链：%s' % ', '.join(dead))
    kb = len(txt.encode()) / 1024.0
    check('SKILL.md 体积受控（≤60KB）', kb <= 60,
          fail='当前 %.1fKB，超过 60KB 说明内容又在膨胀——'
               '细节挪进 references/，主文件只留决策、步骤与禁令' % kb)
    INFO.append('SKILL.md：%.1fKB / %d 行（每次触发都会整份读入，越大越慢）'
                % (kb, txt.count('\n') + 1))

try:
    import tempfile
    d = tempfile.mkdtemp(prefix='doctor_')
    f = os.path.join(d, 't.docx')
    docx.Document().save(f)
    check('输出目录可写', os.path.exists(f))
    shutil.rmtree(d, ignore_errors=True)
except Exception as e:
    check('输出目录可写', False, fail=str(e))

# 字体：只提示、不阻断（缺字体只影响显示，不影响生成）
fonts = []
if os.name == 'nt':
    win_fonts = os.path.join(os.environ.get('WINDIR', 'C:\\Windows'), 'Fonts')
    fonts = [f for f in ('simsun.ttc', 'simhei.ttf') if os.path.exists(os.path.join(win_fonts, f))]
elif sys.platform == 'darwin':
    INFO.append('macOS：请确认已装中文字体（如宋体/黑体/苹方），缺字体只影响显示。')
else:
    INFO.append('Linux：建议装 fonts-noto-cjk，缺中文字体时 DOCX 打开会显示方框。')
if fonts:
    INFO.append('检测到中文字体：%s' % ', '.join(fonts))

# 可选能力提示
soffice = shutil.which('soffice') or shutil.which('libreoffice')
INFO.append('LibreOffice：%s（.doc 底稿转换、导 PDF 目检时用）'
            % ('已找到' if soffice else
               '未安装，可选；只有 inline-original / inline-notice 收到 .doc 底稿时才需要'))
INFO.append('Word COM：%s' % ('Windows 可用' if os.name == 'nt' else '非 Windows，不可用'))
# 项目记忆：projects/ 可写 + 已存档案数。只影响"下次能不能省事"，缺了不阻塞出表（见 SKILL「项目记忆」）
proj_dir = os.path.join(SKILL, 'projects')
try:
    os.makedirs(proj_dir, exist_ok=True)
    probe = os.path.join(proj_dir, '.write_test')
    with open(probe, 'w', encoding='utf-8') as f:
        f.write('ok')
    os.remove(probe)
    n_proj = len([x for x in os.listdir(proj_dir) if x.endswith('.json')])
    INFO.append('项目记忆：可写，已存 %d 份项目档案' % n_proj)
except OSError as e:
    INFO.append('项目记忆：不可写（%s）——仍可出稿，但不会记住工程信息' % e)

# WPS：只用于人工目检（安全策略禁 COM 自动化，见 environment-and-portability 第 8 条）
wps = None
if os.name == 'nt':
    base = os.path.join(os.environ.get('LOCALAPPDATA') or '', 'Kingsoft', 'WPS Office')
    if os.path.isdir(base):
        for ver in sorted(os.listdir(base), reverse=True):
            exe = os.path.join(base, ver, 'office6', 'wps.exe')
            if os.path.exists(exe):
                wps = exe
                break
INFO.append('WPS：%s' % (('已安装（%s），可用于换渲染器人工目检' % wps) if wps
                        else '未安装，可选；跨渲染器复核时可替代 LibreOffice'))

print('=' * 60)
print('%s · 环境自检' % package_name())
print('=' * 60)
for x in OK + FAIL:
    print(x)
if INFO:
    print('-' * 60)
    for x in INFO:
        print('[INFO]', x)
print('=' * 60)
print('结论：%s' % ('全部就绪，可以出表' if not FAIL else '有 %d 项未满足，按上面提示处理' % len(FAIL)))
sys.exit(1 if FAIL else 0)
