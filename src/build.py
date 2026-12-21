#!/usr/bin/env python3
"""Build the single-file offline HTML from src/ + vendor/ + assets/.

    python3 src/build.py

Output: docs/index.html  (self-contained, no internet needed)
"""
import base64
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

TEMPLATES = {
    'TEMPLATE_PURCHASE_B64': 'Master_Purchase_Templet.xlsx',
    'TEMPLATE_SALES_B64': 'master_sales_template.xlsx',
    'TEMPLATE_SERVICE_B64': 'vouchrit_sample_sales_excel_format_non_itemize_1.xlsx',
}


def read(*p):
    with open(os.path.join(ROOT, *p), encoding='utf-8') as f:
        return f.read()


def b64(*p):
    with open(os.path.join(ROOT, *p), 'rb') as f:
        return base64.b64encode(f.read()).decode('ascii')


def main():
    html = read('src', 'index.src.html')
    libs = read('vendor', 'xlsx.full.min.js') + '\n</script>\n<script>\n' + read('vendor', 'jszip.min.js')
    tpl = '\n'.join('var %s="%s";' % (k, b64('assets', v)) for k, v in TEMPLATES.items())
    app = read('src', 'app.js')

    html = html.replace('/*__XLSX_LIB__*/', libs)
    html = html.replace('/*__TEMPLATES__*/', tpl)
    html = html.replace('/*__APP__*/', app)

    out_dir = os.path.join(ROOT, 'docs')
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, 'index.html')
    with open(out, 'w', encoding='utf-8') as f:
        f.write(html)

    # PWA files (install shortcut + offline) docs me copy karo
    pwa = os.path.join(ROOT, 'src', 'pwa')
    for name in sorted(os.listdir(pwa)):
        with open(os.path.join(pwa, name), 'rb') as f:
            data = f.read()
        with open(os.path.join(out_dir, name), 'wb') as f:
            f.write(data)

    print('built %s (%d KB) + PWA files' % (out, len(html) // 1024))


if __name__ == '__main__':
    main()
