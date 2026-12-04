# MergeDatei
there are different script to merge the files according to its type

# Dateien zusammenfügen (PDF, Word, PowerPoint)

Kleine Python-Skripte, die mehrere nummerierte Dateien (z. B. `1.pdf` … `10.pdf`) **in der richtigen Reihenfolge nach Dateiname** zu einer Datei zusammenfügen.
Die Sortierung ist „natürlich“: `2` kommt vor `10`.

| Skript          | Dateityp        | Ergebnis         |
|-----------------|-----------------|------------------|
| `mergePDF.py`   | `.pdf`          | `zusammen.pdf`   |
| `mergeDOCX.py`  | `.docx` (Word)  | `zusammen.docx`  |
| `mergePPTX.py`  | `.pptx` (PowerPoint) | `zusammen.pptx` |

---

## 1. Voraussetzungen

1. **Python 3** installieren: <https://www.python.org/downloads/>
   Beim Installieren das Häkchen **„Add Python to PATH“** setzen.
2. **Git** installieren (optional, nur für Variante A unten): <https://git-scm.com/downloads>
3. Für `mergePPTX.py`: **Microsoft PowerPoint** muss installiert sein (nur Windows).

Prüfen, ob alles da ist. Terminal öffnen (Windows-Taste → `PowerShell` eintippen → Enter):

```powershell
python --version
git --version
```

Es sollte jeweils eine Versionsnummer erscheinen.

---

## 2. Skripte von GitHub herunterladen

### Variante A: mit Git (empfohlen)

```powershell
cd $HOME\Documents
git clone https://github.com/BENUTZERNAME/REPO-NAME.git
cd REPO-NAME
```

> `BENUTZERNAME/REPO-NAME` durch die echte Adresse des Repositorys ersetzen
> (auf GitHub: grüner Button **„Code“** → URL kopieren).

Später neue Versionen holen:

```powershell
git pull
```

### Variante B: als ZIP (ohne Git)

1. Repository auf GitHub öffnen.
2. Grüner Button **„Code“** → **„Download ZIP“**.
3. ZIP entpacken, z. B. nach `C:\Users\<Name>\Documents\REPO-NAME`.

---

## 3. Benötigte Pakete installieren (einmalig)

Im Terminal in den Ordner mit den Skripten wechseln und installieren:

```powershell
cd $HOME\Documents\REPO-NAME
pip install pypdf docxcompose pywin32
```

| Paket         | Wird gebraucht für |
|---------------|--------------------|
| `pypdf`       | `mergePDF.py`     |
| `docxcompose` | `mergeDOCX.py`    |
| `pywin32`     | `mergePPTX.py`    |

---

## 4. Skript starten – Schritt für Schritt

Die Skripte arbeiten immer im **aktuellen Ordner des Terminals**. Deshalb:

**Schritt 1:** Alle Dateien, die zusammengefügt werden sollen, in **einen** Ordner legen, z. B. `C:\Users\<Name>\Desktop\PDFs`.
Nur diese Dateien sollten dort liegen (vom gleichen Typ).

**Schritt 2:** Terminal öffnen und in diesen Ordner wechseln:

```powershell
cd $HOME\Desktop\PDFs
```

> Tipp: Im Explorer in den Ordner gehen, oben in die Adressleiste klicken,
> `powershell` eintippen und Enter drücken – das Terminal öffnet sich direkt dort.

**Schritt 3:** Das passende Skript mit vollem Pfad starten:

```powershell
python $HOME\Documents\REPO-NAME\mergePDF.py
```

Für andere Dateitypen entsprechend:

```powershell
python $HOME\Documents\REPO-NAME\mergeDOCX.py
```

```powershell
python $HOME\Documents\REPO-NAME\mergePPTX.py
```

**Schritt 4:** Ausgabe prüfen. Das Skript zeigt die Reihenfolge an, z. B.:

```
hinzugefügt: 1.pdf
hinzugefügt: 2.pdf
...
hinzugefügt: 10.pdf
Fertig: zusammen.pdf (10 Dateien)
```

Die fertige Datei (`zusammen.pdf`, `zusammen.docx` …) liegt im selben Ordner.

> Alternative: Skript in den Ordner mit den Dateien kopieren und dort einfach
> `python mergePDF.py` ausführen.

---

## 5. Häufige Probleme

| Problem | Lösung |
|---------|--------|
| `python` wird nicht erkannt | Python neu installieren mit **„Add Python to PATH“**, Terminal neu öffnen. Alternativ `py` statt `python` verwenden. |
| `ModuleNotFoundError: No module named 'pypdf'` (o. ä.) | Schritt 3 ausführen: `pip install pypdf docxcompose pywin32` |
| Falsche Reihenfolge | Dateinamen prüfen – die Zahl muss im Namen stehen (z. B. `Teil 1.pdf`, `Teil 2.pdf`). |
| Fehler bei Word/PowerPoint | Alle Dateien vorher in Word/PowerPoint **schließen**. |
| PDF-Fehler „encrypted“ | Passwortgeschützte PDFs vorher entsperren. |
| `zusammen.*` existiert schon | Wird beim nächsten Lauf überschrieben – bei Bedarf vorher umbenennen. |
