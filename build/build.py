#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
組建腳本：將函式庫、核心邏輯與範本內嵌進單一 index.html
用法：python3 build.py
輸出：../index.html
"""
import base64
import pathlib

HERE = pathlib.Path(__file__).parent


def rd(p):
    return (HERE / p).read_text(encoding='utf8')


def b64(p):
    return base64.b64encode((HERE / p).read_bytes()).decode()


def lib(name, *fallbacks):
    """優先使用 lib/ 目錄，其次 node_modules。"""
    for cand in (('lib/' + name),) + fallbacks:
        if (HERE / cand).exists():
            return rd(cand)
    raise FileNotFoundError(name)


def main():
    tpl = rd('index_template.html')
    out = (tpl
           .replace('{{LIB_XLSX}}', lib('xlsx.full.min.js', 'node_modules/xlsx/dist/xlsx.full.min.js'))
           .replace('{{LIB_JSZIP}}', lib('jszip.min.js', 'node_modules/jszip/dist/jszip.min.js'))
           .replace('{{XLSX_PATCH}}', rd('xlsx_patch.js'))
           .replace('{{APP_CORE}}', rd('app_core.js'))
           .replace('{{TPL_XLSX}}', b64('template_monthly.xlsx'))
           .replace('{{TPL_DOCX}}', b64('template_summary_tagged.docx')))
    dest = HERE.parent / 'index.html'
    dest.write_text(out, encoding='utf8')
    print('已輸出 %s（%.1f MB）' % (dest, dest.stat().st_size / 1e6))


if __name__ == '__main__':
    main()
