import re
from pathlib import Path
from docx import Document
from docxcompose.composer import Composer

def natural_key(p):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', p.name)]

files = [f for f in sorted(Path('.').glob('*.docx'), key=natural_key)
         if f.name != 'zusammen.docx' and not f.name.startswith('~$')]

master = Document(files[0])
composer = Composer(master)
for f in files[1:]:
    master.add_page_break()          # optional: jede Datei auf neuer Seite
    composer.append(Document(f))
    print('hinzugefügt:', f.name)
composer.save('zusammen.docx')
