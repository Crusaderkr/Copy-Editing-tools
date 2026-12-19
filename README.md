# ToolsRibbon

A custom **"My Tools"** ribbon tab for Microsoft Word that automates repetitive copy-editing tasks on research papers: journal title abbreviation, sentence/title casing, cleanup, and packaging.

<!-- SCREENSHOT: full ribbon tab -->
![My Tools ribbon tab](<img width="1352" height="130" alt="image" src="https://github.com/user-attachments/assets/8ae3dbb3-b68a-40c5-8460-f5bd22c2b0cf" />


---

## Features

| Group | Button | What it does |
|---|---|---|
| **Abbreviation** | Abbreviate | Replaces full journal titles with their ISO-4 abbreviation (runs locally, no internet needed) |
| | Add Dots to Abbreviation | Adds the correct full stops to already-abbreviated journal titles |
| **Sentence case** | Article Title | Converts article titles to sentence case, keeping proper nouns and acronyms |
| | Surname | Capitalises the first letter of each name part (handles hyphens and apostrophes) |
| | Table/Figure Caption | Sentence case for table and figure captions |
| **Title case** | Journal Title / Proceedings / Book Title | Title case that leaves small joining words (of, in, the...) lowercase |
| **Other** | Remove Underline | Removes underline from DOI-styled text |
| | Remove Lock | Removes document protection and content-control locks |
| | Upload | *Planned, not yet implemented* |
| **Packaging** | Create ZIP | Zips `filename.docx`, `.xml`, `-qa.html` and `-compare.docx` into one archive |

<!-- SCREENSHOT: before/after example -->

> Tools act only on text that carries the matching Word style (for example `JournalTitle`, `ArticleTitle`, `Surname`, `TableCaption`, `FigureCaption`, `Proceedings`, `BookTitle`, `DOI`). Formatting, highlights and spacing are left untouched.

---

## Requirements

- Windows with Microsoft Word 2016 or later (desktop version)
- [Node.js](https://nodejs.org) LTS, only for the **Abbreviate** button
- Macros allowed to run from Word's STARTUP folder (see Troubleshooting)

---

## Installation (recommended)

1. Download the latest `ToolsRibbon-Installer.zip` from the [Releases]([../../releases](https://github.com/Crusaderkr/Copy-Editing-tools/releases/tag/InstallerCopyEditingTools)) page.
2. Right-click the zip, choose **Properties**, tick **Unblock** if shown, then click OK.
3. Right-click the zip and choose **Extract All**.
4. Close **all** Word windows.
5. Double-click **`INSTALL.bat`**. If Windows shows "Windows protected your PC", click **More info** then **Run anyway**.
6. Open Word. The **My Tools** tab appears on the ribbon.

<!-- SCREENSHOT: installer window -->
![Installer](<img width="1446" height="741" alt="image" src="https://github.com/user-attachments/assets/658f8d58-9d09-4c42-a204-08e771f7fed4" />
)

To update, run `INSTALL.bat` from the new version. The previous copy is kept as `toolsRibbon.dotm.bak`.
To remove, double-click `UNINSTALL.bat`.

### Manual installation

1. Close Word.
2. Open `%APPDATA%\Microsoft\Word\STARTUP` in File Explorer.
3. Copy `toolsRibbon.dotm`, `abbrev_lookup.txt` and the `abbrevIso` folder into it.
4. Run in PowerShell: `Get-ChildItem "$env:APPDATA\Microsoft\Word\STARTUP" -Recurse -File | Unblock-File`
5. Install Node.js (LTS), then restart your PC.
6. Open Word.

---

## Usage

1. Open your document.
2. Go to the **My Tools** tab and click a button. No text selection is needed; each tool finds its styled text automatically.

Typical journal-title workflow:

1. **Abbreviate**: full title to abbreviation without dots
2. **Add Dots to Abbreviation**: adds the periods

<!-- SCREENSHOT: abbreviation workflow -->
![Abbreviation workflow](<img width="336" height="156" alt="image" src="https://github.com/user-attachments/assets/39cd490a-3197-443b-a20b-c7a00be24a97" />
)

---

## How it works

- **Ribbon**: a custom `customUI14.xml` part inside a macro-enabled template (`.dotm`) loaded from Word's STARTUP folder.
- **Logic**: VBA modules, one per tool, found by Word style rather than by selection.
- **Abbreviation data**: ISO-4 / LTWA word list via [AbbrevIso](https://github.com/marcinwrochna/abbrevIso), run locally through Node.js.
- **Add Dots lookup**: `abbrev_lookup.txt`, built from the LTWA list and kept next to the template.
- **Article/caption casing**: optional proper-noun detection through a named-entity-recognition API. Without a token the tools fall back to rule-based casing only.

```
ToolsRibbon/
  src/            VBA modules (.bas)
  ribbon/         customUI14.xml
  installer/      INSTALL.bat, install.ps1, uninstall scripts
  data/           abbrev_lookup.txt, abbrevIso engine files
  docs/screenshots/
```

---

## Troubleshooting

| Problem | Fix |
|---|---|
| No **My Tools** tab | Close Word fully (check Task Manager for `WINWORD.EXE`), run `INSTALL.bat` again, reopen Word |
| "Macros have been blocked" bar | Run `INSTALL.bat` again (removes the downloaded-file flag). If it persists, your organisation may block macros by policy; ask IT to allow Word's STARTUP folder |
| Button says macro cannot be found | Install is incomplete; run `INSTALL.bat` again with Word closed |
| Abbreviate says Node.js not found | Install Node.js LTS and restart your PC |
| Tool reports 0 items found | The document does not contain text with that style |

---

## Known limitations

- Proper-noun detection in article titles is approximate. Review the output.
- Scientific nomenclature (species names, gene symbols) may be lowercased incorrectly.
- Windows only.

---

## Credits and licences

- ISO-4 abbreviation engine: [AbbrevIso](https://github.com/marcinwrochna/abbrevIso)
- Word list: LTWA, ISSN International Centre

<!-- Check the licences of the above before redistributing their files in this repository. -->

## Licence

This project is released under the [MIT Licence](LICENSE).

The MIT licence covers the code in this repository only. Third-party components keep their own licences: see **Credits and licences** above.

<!-- Add your licence, e.g. MIT -->
