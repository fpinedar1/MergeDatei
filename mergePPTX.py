import re
from pathlib import Path
import win32com.client

def natural_key(p):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', p.name)]

files = [f for f in sorted(Path('.').glob('*.pptx'), key=natural_key)
         if f.name != 'zusammen.pptx' and not f.name.startswith('~$')]

ppt = win32com.client.Dispatch('PowerPoint.Application')
pres = ppt.Presentations.Open(str(files[0].resolve()))
for f in files[1:]:
    pres.Slides.InsertFromFile(str(f.resolve()), pres.Slides.Count)
    print('hinzugefügt:', f.name)
pres.SaveAs(str(Path('zusammen.pptx').resolve()))
pres.Close()
ppt.Quit()
