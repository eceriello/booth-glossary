# Booth Glossary (offline search app)

- `docs/` (published by GitHub Pages) the web app to publish (index.html, sw.js, manifest, icons, `data/glossary.enc`). Works offline after the first visit; the passphrase is asked once per device.
- `converter/convert.py` turns every file in the GLOSSARI folder into `build/glossary.json` (+ `build/import-report.txt`). It skips `_`-folders and `~$` lock files, and never changes the source files.
- `converter/encrypt.py` encrypts `build/glossary.json` into `docs/data/glossary.enc` (it keeps the salt, so devices that are already unlocked stay unlocked).

Rebuild after adding glossaries:
    python3 converter/convert.py "<GLOSSARI folder>" build
    python3 converter/encrypt.py build/glossary.json docs/data/glossary.enc "<passphrase>"
then publish `docs/` (published by GitHub Pages) again. Open devices show "Updated glossaries available" the next time they are online.

Needs: python3, openpyxl, xlrd, python-docx, cryptography, LibreOffice (for .doc/.ods), poppler pdftotext.
Per-file layout hints for files without a header row are in OVERRIDES at the top of convert.py.
