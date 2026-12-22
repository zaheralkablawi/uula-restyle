# Builds UULA Restyle into one self-contained page (so the update check covers everything).
#   python3 src/build.py            → build/app.html        (not kept in the repository)
#   python3 src/build.py --publish  → also copies it to app.html at the root (the page GitHub Pages serves,
#                                      and the copy UULA Toolkit's build reads from ../uula-restyle/app.html)
import pathlib, shutil, sys
SRC = pathlib.Path(__file__).resolve().parent          # src/
ROOT = SRC.parent
OUT = ROOT / 'build' / 'app.html'
t = (SRC / 'app.template.html').read_text(encoding='utf8')
for key, f in [('JSZIP', 'jszip.min.js'), ('ASSETS', 'assets.js'), ('SG44', 'sg44.js'), ('TOC', 'toc.js'), ('EXAMQR', 'examqr.js'), ('ENGINE', 'engine.js'), ('SUBJECTS', 'subjects.js'), ('TEMPLATES', 'templates.js'), ('OBJECTIVE', 'objective.js'), ('QUIET', 'quiet.js'), ('WORD', 'word.js'), ('APP', 'app.js')]:
    code = (SRC / f).read_text(encoding='utf8').replace('</script', '<\\/script')
    t = t.replace('/*' + key + '*/', code)
# visible version (Design test 2026-12-22: every build showed «1.1»): VER in app.js + the build time, Kuwait
import datetime
stamp = (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=3)).strftime('%Y-%m-%d %H:%M')
t = t.replace('__BUILD__', stamp)
OUT.parent.mkdir(exist_ok=True)
OUT.write_text(t, encoding='utf8')
print('build/app.html', len(t))
if '--publish' in sys.argv:
    shutil.copyfile(OUT, ROOT / 'app.html')
    print('app.html (published copy) updated')
