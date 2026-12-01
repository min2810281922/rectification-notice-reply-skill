# -*- coding: utf-8 -*-
"""一条命令出目检图：DOCX → PDF → 每页 PNG（全部是中间产物，看完即删）。

用法：
  python scripts/preview_check.py <成品.docx> [输出目录] [--dpi 150]

输出目录缺省为系统临时目录下的 wb_preview_<时间戳>，路径会打印出来。
依赖：pywin32（Windows 调 Word 导 PDF）、pypdfium2（渲染 PNG）。
只用 Word COM——本机安全策略禁止实例化 WPS 的 COM 对象，不要改成 WPS。
"""
import argparse
import os
import sys
import tempfile
import time


def word_to_pdf(docx_path, pdf_path):
    """用 Word COM 导出 PDF，返回 Word 自己算出的页数。"""
    import win32com.client as win32

    app = win32.Dispatch('Word.Application')
    app.Visible = False
    app.DisplayAlerts = 0
    doc = None
    try:
        doc = app.Documents.Open(os.path.abspath(docx_path), False, True)
        doc.ExportAsFixedFormat(os.path.abspath(pdf_path), 17)
        return doc.ComputeStatistics(2)
    finally:
        if doc is not None:
            doc.Close(0)
        app.Quit()


def render_png(pdf_path, out_dir, dpi):
    import pypdfium2 as pdfium

    pdf = pdfium.PdfDocument(pdf_path)
    paths = []
    for i in range(len(pdf)):
        img = pdf[i].render(scale=dpi / 72.0).to_pil()
        p = os.path.join(out_dir, 'page_%02d.png' % (i + 1))
        img.save(p)
        paths.append(p)
    return len(pdf), paths


def main():
    ap = argparse.ArgumentParser(description='DOCX 导 PDF 并逐页渲染 PNG，供出稿目检')
    ap.add_argument('docx', help='要目检的 DOCX 绝对路径或相对路径')
    ap.add_argument('outdir', nargs='?', default=None, help='PNG/PDF 输出目录，缺省用系统临时目录')
    ap.add_argument('--dpi', type=int, default=150, help='渲染 dpi，默认 150')
    args = ap.parse_args()

    docx = os.path.abspath(args.docx)
    if not os.path.exists(docx):
        print('找不到文件：%s' % docx, file=sys.stderr)
        return 2

    out_dir = args.outdir or os.path.join(
        tempfile.gettempdir(), 'wb_preview_%s' % time.strftime('%Y%m%d_%H%M%S'))
    os.makedirs(out_dir, exist_ok=True)
    pdf_path = os.path.join(out_dir, 'preview.pdf')

    word_pages = word_to_pdf(docx, pdf_path)
    pdf_pages, images = render_png(pdf_path, out_dir, args.dpi)

    print('Word 页数：%d；PDF 页数：%d' % (word_pages, pdf_pages))
    if word_pages != pdf_pages:
        print('[WARN] 两种渲染器页数不一致，必须人工核对是否多出空白页', file=sys.stderr)
    for p in images:
        print(p)
    print('目检完请删掉整个目录：%s' % out_dir)
    print('提示：PDF/PNG 都是中间产物，不要放进交付；再用 WPS 打开 DOCX 看一眼页数（踩坑 40）。')
    return 0


if __name__ == '__main__':
    sys.exit(main())
