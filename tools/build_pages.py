"""src/Index.html から GitHub Pages 用の docs/index.html を作る。
使い方: python3 tools/build_pages.py
"""
import pathlib, re

root = pathlib.Path(__file__).resolve().parent.parent
src = (root / 'src' / 'Index.html').read_text(encoding='utf-8')

html = src.replace('<?= appUrl ?>', '')
html = html.replace('<base target="_top">', '')
html = html.replace(
    '<meta charset="utf-8">',
    '<meta charset="utf-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1">\n'
    '  <title>さわやか請求書</title>\n'
    '  <meta name="robots" content="noindex, nofollow">\n'
    '  <meta name="apple-mobile-web-app-capable" content="yes">\n'
    '  <meta name="apple-mobile-web-app-title" content="さわやか請求書">\n'
    '  <script src="config.js"></script>', 1)
assert '<?' not in html, 'テンプレートの記号が残っています'
html = html.replace('<!DOCTYPE html>', '<!DOCTYPE html>\n<!-- このファイルは tools/build_pages.py で src/Index.html から自動生成しています。直接編集しないでください。 -->', 1)
(root / 'docs' / 'index.html').write_text(html, encoding='utf-8')
print('docs/index.html を作成しました')
