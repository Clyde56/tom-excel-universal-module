# -*- coding: utf-8 -*-
r"""
把解包出的 Electron 应用从「杰瑞Ribbon设计器」彻底改名为「汤姆EXCEL万能模块」。
支持 1.0.9 / 1.1.0：递归处理 dist 下所有 js/cjs/html/css，
同时覆盖 Unicode 转义（\uXXXX）与明文两套品牌写法。
"""
import os, json

BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'electron')
DIST = os.path.join(BASE, 'dist')

# 通用替换：先长后短，避免前缀冲突。ASCII 与 Unicode 转义两套并行。
COMMON = [
    # ---- Unicode 转义的中文（main.cjs / mcp-entry.cjs 里是 \uXXXX 字面量）----
    (r'\u6770\u745E Ribbon \u8BBE\u8BA1\u5668', r'\u6C64\u59C6 EXCEL \u4E07\u80FD\u6A21\u5757'),
    (r'\u6770\u745ERibbon\u8BBE\u8BA1\u5668', r'\u6C64\u59C6EXCEL\u4E07\u80FD\u6A21\u5757'),
    (r'\u6770\u745E\u529E\u516C\u5F00\u53D1', r'\u6C64\u59C6\u529E\u516C\u5F00\u53D1'),
    (r'\u6770\u745E', r'\u6C64\u59C6'),
    # ---- 明文品牌（renderer / html）----
    ('杰瑞 Ribbon 设计器', '汤姆 EXCEL 万能模块'),
    ('杰瑞Ribbon设计器', '汤姆EXCEL万能模块'),
    ('杰瑞办公开发', '汤姆办公开发'),
    ('杰瑞办公', '汤姆办公'),
    ('杰瑞', '汤姆'),
    # ---- MCP / 标识符：长的在前 ----
    ('jr-ribbon-designer', 'tom-excel-module'),
    ('JR_RIBBON_CLIENT_HOME', 'TOM_EXCEL_CLIENT_HOME'),
    ('JR_RIBBON_DEVTOOLS', 'TOM_EXCEL_DEVTOOLS'),
    ('JRRibbonCallbacks', 'TOMExcelCallbacks'),
    ('JR-VBA-FAIL', 'TOM-VBA-FAIL'),
    ('JR_VBA_FAIL', 'TOM_VBA_FAIL'),
    ('JR-Ribbon-Installer', 'TOM-Excel-Installer'),
    ('JR-Ribbon-Preview', 'TOM-Excel-Preview'),
    ('JR-Ribbon-xml', 'TOM-Excel-Module'),
    ('jr-ribbon-backup', 'tom-excel-backup'),
    ('.jr-ribbon-', '.tom-excel-'),
    ('jr-ribbon', 'tom-excel'),
    ('JR Ribbon Designer', 'TOM EXCEL Module'),
    ('JR Ribbon Installer', 'TOM EXCEL Installer'),
    ('JR Ribbon', 'TOM EXCEL'),
    ('JRRibbon', 'TOMExcel'),
    ('jrbghome.cn', 'tom-excel.example'),
    ('jrRibbon', 'tomExcel'),
]

EXT = ('.js', '.cjs', '.html', '.css', '.json')

def apply(path):
    s = open(path, encoding='utf-8', errors='replace').read()
    n = 0
    for a, b in COMMON:
        c = s.count(a)
        if c:
            s = s.replace(a, b)
            n += c
    if n:
        with open(path, 'w', encoding='utf-8') as f:
            f.write(s)
    return n

total = 0
for root, _, files in os.walk(DIST):
    for fn in files:
        if fn.endswith(EXT) and not fn.endswith('.orig'):
            p = os.path.join(root, fn)
            n = apply(p)
            if n:
                total += n
                print(f'{os.path.relpath(p, BASE)}: {n} replacements')

# 打赏/宣传文案中性化（renderer 主 bundle）
main_js = os.path.join(DIST, 'renderer', 'assets', 'main-EDqZOar-.js')
if os.path.exists(main_js):
    s = open(main_js, encoding='utf-8', errors='replace').read()
    for a, b in [
        ('关闭赞赏窗口', '关闭关于窗口'),
        ('支持作者', '关于项目'),
        ('如果这个工具帮到了你，可以扫码支持汤姆办公开发', '汤姆EXCEL万能模块 · 开源版 · 基于 Apache-2.0 协议发布'),
        ('微信赞赏码', '项目徽标'),
        ('站UP主 汤姆办公开发，公益产品，承诺永久免费', '开源项目 · 欢迎 Star 与贡献'),
    ]:
        s = s.replace(a, b)
    open(main_js, 'w', encoding='utf-8').write(s)
    print('main-EDqZOar-.js: sponsor notices neutralized')

PKG = os.path.join(BASE, 'package.json')
with open(PKG, encoding='utf-8') as f:
    pkg = json.load(f)
pkg['name'] = 'tom-excel-universal-module'
pkg['displayName'] = '汤姆EXCEL万能模块'
pkg['version'] = '1.1.0'
pkg['description'] = 'A desktop Ribbon XML designer (CodeMirror source editor + MCP server) - open-source fork.'
pkg['author'] = 'Tom Excel Module contributors (fork of jerry-office/jr-ribbon-xml-editor)'
pkg['productName'] = '汤姆EXCEL万能模块'
with open(PKG, 'w', encoding='utf-8') as f:
    json.dump(pkg, f, ensure_ascii=False, indent=2)
print('package.json updated to', pkg['version'])
print('TOTAL replacements:', total)
