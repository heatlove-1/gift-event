"""Code.gs(서버)를 index.html 안의 미리보기용 DemoServer에 그대로 복사합니다.
   서버 코드를 고친 뒤:  python3 tools/sync-demo.py"""
import re, pathlib
root = pathlib.Path(__file__).resolve().parent.parent
gs = (root / 'Code.gs').read_text(encoding='utf8')
html = (root / 'index.html').read_text(encoding='utf8')
a = html.index('function DemoServer(')
body_start = html.index('{', a) + 1
end = html.index('\nfunction FakeGAS()', a)
ret_start = html.rindex('  return {', a, end)
api = re.search(r'const API = \{([^}]*)\}', gs).group(1)
names = ['setup'] + [n.strip() for n in api.split(',') if n.strip()]
new = '\n' + gs.rstrip() + '\n\n  return { ' + ', '.join(names) + ' };\n}'
html = html[:body_start] + new + html[end:]
(root / 'index.html').write_text(html, encoding='utf8')
print('synced', len(names), 'functions')
