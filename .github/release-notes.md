Free documents, spreadsheets and slides that stay on your own computer. Nothing is uploaded: the apps block every internet connection.

**New in 1.2**: open **OpenDocument files** from LibreOffice: .odt in Local Docs (headings, formatting, lists, tables, links, pictures) and .ods in Local Sheets (formulas, dates, formatting, merged cells, several sheets). On Windows they are also offered in **Open with**. Saving makes .docx or .xlsx.

**New in 1.1.1**: the **?** (About) window shows the version and a **Check for updates** link that opens this page. The apps still never connect to anything by themselves.

**Mac without the warning**: paste `curl -fsSL https://naga15.github.io/local-apps/install-mac.sh | bash` into Terminal to install all seven Local Apps, checked against their SHA-256 checksums. Or use the apps in your browser at https://naga15.github.io/local-apps/docs/, https://naga15.github.io/local-apps/sheets/ and https://naga15.github.io/local-apps/slides/.

- **Local Docs** writes documents and opens and saves Word files (.docx): headings, lists, tables, pictures, links, page setup and page numbers, find and replace, print to PDF.
- **Local Sheets** opens and saves Excel files (.xlsx) and CSV: 130 formula functions, number and date formats, sorting, frozen rows, merged cells, charts, several sheets, print to PDF.
- **Local Slides** makes and presents slides and opens and saves PowerPoint files (.pptx): layouts and themes, text, shapes, pictures, tables, speaker notes, slide show, print to PDF.
- Unsaved work is kept in the browser until you save it, so a closed window or a crash does not lose it.

| System | File |
|---|---|
| Windows 10 / 11 | **Local-Office.exe**: run it and choose Yes to install Local Docs, Sheets and Slides in the Start menu (no admin rights needed), or No to just use it once. Once installed, they appear under **Open with** when you right-click a Word, Excel, PowerPoint, CSV or text file |
| Mac | **Local-Office-mac.zip**: unzip and drag the three apps into Applications |
| Ubuntu, Debian, Mint | **Local-Office-linux.deb**: `sudo apt install ./Local-Office-linux.deb` |
| Other Linux | **Local-Office-linux.tar.gz**: unpack, then `bash linux/install-linux.sh` |
| Any computer | **Local-Docs.html**, **Local-Sheets.html**, **Local-Slides.html**: double-click to open in your browser, nothing to install |

Chrome or Edge is recommended: there, Save writes straight back into the file you opened, and the **AutoSave** switch saves your changes into it as you work. In other browsers, saving downloads a copy.

The downloads are not code-signed. On Windows, if you see "Windows protected your PC", click **More info** > **Run anyway**. On a Mac, if it says it cannot check the app, open **System Settings > Privacy & Security** and click **Open Anyway**.

Every file was built by GitHub Actions from this release's source code, after each app's self-test passed in Chromium, Firefox and WebKit. Check a file against `SHA256SUMS.txt`.
