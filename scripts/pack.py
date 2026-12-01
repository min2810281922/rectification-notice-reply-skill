# -*- coding: utf-8 -*-
"""打包交付：先跑十分支回归，再打成 zip，自动剔除缓存、锁文件与项目档案。

用法：python scripts/pack.py [输出路径] [--skip-regress]
      缺省输出到当前目录的 <SKILL.md 的 name>.zip（当前为 整改单及其回复 V1.2.zip）
      --skip-regress 仅供排查打包本身的问题，正常交付不许用

排除规则（不要改，改了会把隐私或垃圾带进包）：
  - __pycache__/、.git/、*.pyc     运行时缓存，重装无意义
  - ~$*.docx                         WPS/Word 打开时生成的锁文件
  - projects/*.json                 项目档案（含真实工程与单位名称），只留 README.md
"""
import os
import subprocess
import sys
import zipfile

SKILL = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def package_name():
    """包内根目录名：优先取 SKILL.md 的 name（中文技能名），取不到退回目录名。"""
    try:
        with open(os.path.join(SKILL, 'SKILL.md'), encoding='utf-8') as f:
            for line in f:
                if line.startswith('name:'):
                    v = line.split(':', 1)[1].strip()
                    if v:
                        return v
    except OSError:
        pass
    return os.path.basename(SKILL)


NAME = package_name()
EXCLUDE_DIRS = {'__pycache__', '.git'}
PRIVATE_PREFIX = 'projects/'


def run_regress():
    """回归不过就拒绝打包，避免发出去一个改坏了的包。"""
    script = os.path.join(SKILL, 'scripts', 'regress.py')
    print('打包前十分支回归（约 17 秒）…')
    r = subprocess.run([sys.executable, script], cwd=SKILL,
                       capture_output=True, encoding='utf-8', errors='replace')
    for line in (r.stdout or '').strip().splitlines()[-4:]:
        print('  ' + line)
    if r.returncode != 0:
        print('回归未通过，拒绝打包。先修脚本再打。', file=sys.stderr)
        if r.stderr:
            print((r.stderr or '').strip()[-1000:], file=sys.stderr)
        return False
    return True


def main():
    argv = sys.argv[1:]
    skip = '--skip-regress' in argv
    argv = [a for a in argv if a != '--skip-regress']
    out = argv[0] if argv else os.path.join(os.getcwd(), NAME + '.zip')
    if skip:
        print('[WARN] 跳过回归，仅供排查打包问题，此包不得交付', file=sys.stderr)
    elif not run_regress():
        return 1
    n, skipped_private = 0, 0
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for root, dirs, files in os.walk(SKILL):
            dirs[:] = [d for d in dirs if d not in EXCLUDE_DIRS]
            for f in sorted(files):
                rel = os.path.relpath(os.path.join(root, f), SKILL).replace('\\', '/')
                if f.startswith('~$') or f.endswith('.pyc'):
                    continue
                if rel.startswith(PRIVATE_PREFIX) and f.endswith('.json'):
                    skipped_private += 1
                    continue
                z.write(os.path.join(root, f), NAME + '/' + rel)
                n += 1
    with zipfile.ZipFile(out) as z:
        bad = z.testzip()
    print('已打包 %d 个文件 / %.0f KB → %s' % (n, os.path.getsize(out) / 1024.0, out))
    if skipped_private:
        print('已排除 %d 份项目档案（projects/*.json，仅存本机）' % skipped_private)
    print('完整性：%s' % ('通过' if bad is None else '损坏于 ' + str(bad)))
    return 0 if bad is None else 1


if __name__ == '__main__':
    sys.exit(main())
