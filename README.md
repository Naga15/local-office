# Local Office

Free documents, spreadsheets and slides that stay on your own computer.

**Try them in your browser, nothing to install:** [Local Docs](https://naga15.github.io/local-apps/docs/) · [Local Sheets](https://naga15.github.io/local-apps/sheets/) · [Local Slides](https://naga15.github.io/local-apps/slides/). It loads once and then works offline; files still stay on your computer.  
They are also part of **[Local Apps](https://naga15.github.io/local-apps/)**, seven free offline apps in one download.

![Local Docs](screenshots/docs.png)
![Local Sheets with a chart](screenshots/sheets.png)
![Local Slides](screenshots/slides.png)

- **Local Docs** writes documents and opens and saves Word files (.docx).
- **Local Sheets** opens and saves Excel files (.xlsx) and CSV, with formulas and charts.
- **Local Slides** makes and presents slides and opens and saves PowerPoint files (.pptx).

Each app is one HTML file that runs in your browser. There is no server, no account, no tracking and no ads.
Each page carries a Content-Security-Policy that blocks every network connection, so nothing you open or type can be sent anywhere, even by mistake.

## Install

Download from the [Releases page](../../releases):

| System | File |
|---|---|
| Windows 10 / 11 | **Local-Office.exe**: run it and choose Yes to install Local Docs, Sheets and Slides in the Start menu and on the desktop (for your account, no admin rights). They also appear under **Open with** when you right-click a Word, Excel, PowerPoint, CSV or text file. Remove it in Settings > Apps. |
| Mac | **Local-Office-mac.zip**: unzip and drag the three apps into Applications. |
| Ubuntu, Debian, Mint | **Local-Office-linux.deb**: `sudo apt install ./Local-Office-linux.deb` |
| Other Linux | **Local-Office-linux.tar.gz**: unpack, then `bash linux/install-linux.sh` |
| Any computer | **Local-Docs.html**, **Local-Sheets.html**, **Local-Slides.html**: double-click to open; nothing to install. |

Chrome or Edge is recommended. There, **Save** writes straight back into a file you opened with the app's **Open** button. Other browsers download a copy instead.

**AutoSave** (the switch at the top, on unless you turn it off) writes your changes into the file a moment after each change, like Word's AutoSave. It works in Chrome and Edge once a file is open or saved; a file that lost parts on opening is never overwritten. Without a file, your work is kept in the browser until you press Save.

On Windows, a file opened from File Explorer (**Open with** > Local Docs, or after you make Local Docs the default app for .docx in Settings > Apps > Default apps) opens straight away. A web page cannot write to a file it was handed this way, so **Save** then asks where to keep it: choose the same file to replace it.
The installed apps open each page from one fixed place, so the browser keeps your unsaved work between launches.

## What they can do

**Local Docs**: headings, lists, tables, pictures, links, fonts and colors, page size and margins, page numbers, find and replace, print or save as PDF, and export to web page or text.

**Local Sheets**: 130 formula functions, number and date formats, sorting, fill series, frozen rows and columns, merged cells, borders, charts, several sheets, find and replace, and print or save as PDF.

**Local Slides**: layouts and themes, text boxes, shapes, lines and arrows, pictures, tables, bullets and numbering, speaker notes, hidden slides, a full-screen slide show, print or save as PDF, and export the outline as text.

When a file holds something an app cannot edit, such as comments, pivot tables, or charts and SmartArt in slides, the app says what was left out. Saving then makes a new file, so the original stays as it was.

**OpenDocument files** from LibreOffice and others open too: .odt in Local Docs and .ods in Local Sheets, with formulas, formatting, lists, tables and pictures. Saving makes a .docx or .xlsx, which LibreOffice opens as well. OpenDocument presentations (.odp) and old binary formats (.doc, .xls, .ppt) are not opened; save them as .pptx, .docx or .xlsx first.

## Build from source

Needs Python 3. No other tools or packages are needed to build the pages.

```
python build.py                 # writes dist/Local-Docs.html, dist/Local-Sheets.html, dist/Local-Slides.html
python build.py slides          # just one app
```

- **Windows program:** `powershell -ExecutionPolicy Bypass -File windows\build-exe.ps1` uses the C# compiler that ships with Windows. `windows\install.ps1` builds it and installs it.
- **Mac:** `bash mac/install-mac.sh` after `python3 build.py`.
- **Linux:** `bash linux/build-deb.sh` after `python3 build.py`.

## Tests

- `python tests/run_selftest.py [docs|sheets|slides] --engine chromium|firefox|webkit` runs each app's built-in self-test. It needs Playwright.
- `tests/word_check.py`, `tests/excel_check.py` and `tests/pptx_check.py` compare with real Microsoft Word, Excel and PowerPoint, in both directions. They run on Windows only, with Office installed.

Pushing a version tag (`v1.0.0`) makes GitHub Actions run the self-tests, build every download and publish a release with checksums.

## Licence

MIT. Provided "as is", without warranty of any kind. Keep copies of important files.
