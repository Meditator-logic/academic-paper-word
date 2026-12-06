# -*- coding: utf-8 -*-
"""生成后用 Word 更新目录域、重排页码（需要本机安装 Word + pywin32）。

单独调用：
    python postprocess.py 论文.docx
"""
import os
import sys

WD_DO_NOT_SAVE = 0


def update_fields(path):
    import win32com.client as win32
    path = os.path.abspath(path)
    word = win32.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    doc = None
    try:
        doc = word.Documents.Open(path)
        doc.Fields.Update()
        for i in range(1, doc.TablesOfContents.Count + 1):
            doc.TablesOfContents(i).Update()
        doc.Repaginate()
        pages = doc.ComputeStatistics(2)     # wdStatisticPages
        doc.Save()
        return pages
    finally:
        if doc is not None:
            doc.Close(WD_DO_NOT_SAVE)
        word.Quit()


if __name__ == '__main__':
    p = sys.argv[1]
    n = update_fields(p)
    print('已更新目录与页码：%s（%s 页）' % (p, n))
