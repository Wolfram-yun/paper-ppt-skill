# -*- coding: utf-8 -*-
"""
把 docx 渲染成 PDF + 逐页 PNG（走本机 Word COM），用于**视觉验收**。

用法：
    python render_docx.py <docx> [--outdir DIR] [--dpi 150]

产出：
    <outdir>/<stem>.pdf
    <outdir>/<stem>-p1.png, -p2.png, ...
装了 Word 才能跑；无 Word 时退化为报错提示（不静默失败）。
"""
import os
import sys

import fitz  # pymupdf


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    src = os.path.abspath(sys.argv[1])
    outdir = sys.argv[sys.argv.index("--outdir") + 1] if "--outdir" in sys.argv \
        else os.path.dirname(src)
    # 必须绝对路径：Word 的工作目录和本进程不同，相对路径会报「目录名无效」
    outdir = os.path.abspath(outdir)
    dpi = int(sys.argv[sys.argv.index("--dpi") + 1]) if "--dpi" in sys.argv else 150
    os.makedirs(outdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(src))[0]
    pdf = os.path.join(outdir, stem + ".pdf")

    import win32com.client as win32
    app = win32.DispatchEx("Word.Application")
    app.Visible = False
    app.DisplayAlerts = 0
    errs = []
    try:
        d = app.Documents.Open(src, ReadOnly=True, AddToRecentFiles=False,
                               ConfirmConversions=False, Visible=False)
        # Word 的 SaveAs 在不同版本/账号下常报「命令失败」，按优先级依次尝试
        for how in ("ExportAsFixedFormat", "SaveAs2", "SaveAs"):
            try:
                if how == "ExportAsFixedFormat":
                    d.ExportAsFixedFormat(pdf, 17)      # wdExportFormatPDF
                else:
                    getattr(d, how)(pdf, FileFormat=17)  # wdFormatPDF
                errs.clear()
                break
            except Exception as e:                       # noqa: BLE001
                errs.append(f"{how}: {e}")
        d.Close(False)
    finally:
        app.Quit()
    if errs:
        raise RuntimeError("Word 导出 PDF 失败：\n  " + "\n  ".join(errs))
    if not os.path.exists(pdf):
        raise RuntimeError("Word 未产出 PDF：可能是文件被保护视图拦截或无写权限")

    doc = fitz.open(pdf)
    for i, page in enumerate(doc, 1):
        png = os.path.join(outdir, f"{stem}-p{i}.png")
        page.get_pixmap(dpi=dpi).save(png)
    print(f"✔ {pdf}（{doc.page_count} 页）")
    print("  PNG:", ", ".join(f"{stem}-p{i}.png" for i in range(1, doc.page_count + 1)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
