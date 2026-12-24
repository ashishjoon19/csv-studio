import pathlib
r = pathlib.Path(__file__).parent
t = (r/'src/template.html').read_text(encoding='utf-8')
for key, f in [('/*__CSS__*/','style.css'),('/*__ENGINE__*/','engine.js'),('/*__XLSX__*/','xlsx.js'),('/*__APP__*/','app.js')]:
    body=(r/'src'/f).read_text(encoding='utf-8')
    assert '</script' not in body.lower(), f
    assert t.count(key)==1, key
    t=t.replace(key, body)
(r.parent/'CSV-Studio.html').write_text(t, encoding='utf-8')
print('built', len(t)//1024, 'KB')
