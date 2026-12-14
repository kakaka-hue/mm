#!/usr/bin/env python3
"""診療圏調査マップを組み立てる。追加ライブラリ不要。
  python3 build.py
出力:
  dist/index.html            … data/*.json を読み込む版（Claudeのページ用。PDFはhtml2canvas+jsPDF）
  dist/standalone.html       … データを内蔵した1ファイル版（GitHub Pages・配布用。PDFはブラウザの印刷）
"""
import json, re, pathlib
R = pathlib.Path(__file__).resolve().parent
out = R / 'dist'; out.mkdir(exist_ok=True)
K = json.loads((R / 'consts.json').read_text(encoding='utf-8'))
t = (R / 'template.html').read_text(encoding='utf-8')
assert t.count('/*DATA*/null') == 1
html = t.replace('/*DATA*/null', json.dumps(K, ensure_ascii=False, separators=(',', ':')))
(out / 'index.html').write_text(html, encoding='utf-8', newline='\n')
D = {k: json.loads((R / 'data' / f).read_text(encoding='utf-8')) for k, f in [('towns', 'towns.json'), ('wards', 'wards.json'), ('fac', 'facilities.json'), ('bus', 'bus.json')]}
inl = '<script>window.__DATA=' + json.dumps(D, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/') + ';</script>'
s = re.sub(r'<script src="https://cdnjs[^>]+></script>\n', '', html)
assert s.count('<script>\nconst K=') == 1
s = s.replace('<script>\nconst K=', inl + '\n<script>\nconst K=', 1)
a = '<meta name="viewport"'; assert s.count(a) == 1
(out / 'standalone.html').write_text(s, encoding='utf-8', newline='\n')
(out / 'pages.html').write_text(s.replace(a, '<meta name="robots" content="noindex,nofollow">\n' + a), encoding='utf-8', newline='\n')
print('index', len(html), 'standalone', len(s))
