import re
from pathlib import Path
from pypdf import PdfWriter

def natural_key(p):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', p.name)]

ausgabe = 'zusammen.pdf'
files = [f for f in sorted(Path('.').glob('*.pdf'), key=natural_key)
         if f.name != ausgabe]

writer = PdfWriter()
for f in files:
    writer.append(str(f))
    print('hinzugefügt:', f.name)

writer.write(ausgabe)
writer.close()
print(f'Fertig: {ausgabe} ({len(files)} Dateien)')
