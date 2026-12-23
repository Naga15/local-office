"""Check Local Docs against real Microsoft Word (Windows, Word installed). Not part of CI.

1. Local Docs writes a sample .docx; Word opens it (no repair prompt allowed) and reports what it sees.
2. Word writes its own .docx; Local Docs reads it and reports what it sees.

    python build.py docs && python tests/word_check.py <work folder>
"""
import base64, json, pathlib, subprocess, sys, textwrap
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parent.parent
WORK = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else ROOT / "dist" / "word-check").resolve()
WORK.mkdir(parents=True, exist_ok=True)

SAMPLE = """<p class="title">Quarterly report</p><h1>Summary</h1>
<p style="text-align:justify">Plain <b>bold</b> <i>italic</i> <u>underline</u> <span style="color:#c00000;font-size:16pt;font-family:Georgia">red Georgia 16</span>
<span style="background-color:#ffff00">highlight</span> H<sub>2</sub>O and x<sup>2</sup>. <a href="https://example.com/?a=1&amp;b=2">A link</a>.</p>
<ul><li>Bullet one</li><li>Bullet two<ul><li>Nested bullet</li></ul></li></ul>
<ol><li>Step one</li><li>Step two<ol><li>Sub step</li></ol></li><li>Step three</li></ol>
<table><thead><tr><th>Name</th><th>Qty</th><th>Note</th></tr></thead>
<tbody><tr><td>Apples</td><td>3</td><td rowspan="2">Fresh</td></tr><tr><td colspan="2" style="background-color:#d9ead3">Two wide</td></tr></tbody></table>
<p style="text-align:center">PICTURE</p><div class="page-break" contenteditable="false"></div>
<h2>Details</h2><blockquote>Quoted words.</blockquote><pre>code line 1\ncode line 2</pre><hr><p style="margin-left:96px">Indented one inch</p>"""

PS_OPEN = textwrap.dedent(r"""
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
  $d = $w.Documents.Open('{path}', $false, $true, $false)
  $r = [ordered]@{
    paragraphs = $d.Paragraphs.Count; tables = $d.Tables.Count; pictures = $d.InlineShapes.Count
    links = $d.Hyperlinks.Count; listItems = $d.ListParagraphs.Count
    firstStyle = $d.Paragraphs(1).Style.NameLocal; h1 = $d.Paragraphs(2).Style.NameLocal
    tableRows = $d.Tables(1).Rows.Count; tableCols = $d.Tables(1).Columns.Count
    linkAddress = $d.Hyperlinks(1).Address
    pageWidthIn = $d.PageSetup.PageWidth / 72; footers = $d.Sections(1).Footers(1).Range.Fields.Count
    text = $d.Content.Text.Substring(0, [Math]::Min(400, $d.Content.Text.Length))
  }
  $d.Close($false)
  $r | ConvertTo-Json -Compress
} finally { $w.Quit() }
""")

PS_MAKE = textwrap.dedent(r"""
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
  $d = $w.Documents.Add()
  $s = $w.Selection
  $s.Style = $d.Styles.Item(-63); $s.TypeText('Made in Word'); $s.TypeParagraph()          # Title
  $s.Style = $d.Styles.Item(-2); $s.TypeText('First heading'); $s.TypeParagraph()          # Heading 1
  $s.Style = $d.Styles.Item(-1); $s.TypeText('Normal text with ')
  $s.Font.Bold = 1; $s.TypeText('bold words'); $s.Font.Bold = 0; $s.TypeText(' and ')
  $s.Font.Italic = 1; $s.Font.Color = 255; $s.TypeText('red italic'); $s.Font.Italic = 0; $s.Font.Color = -16777216; $s.TypeText('.'); $s.TypeParagraph()
  $s.Range.ListFormat.ApplyBulletDefault(); $s.TypeText('Word bullet A'); $s.TypeParagraph(); $s.TypeText('Word bullet B'); $s.TypeParagraph()
  $s.Range.ListFormat.RemoveNumbers()
  $s.Range.ListFormat.ApplyNumberDefault(); $s.TypeText('Word number 1'); $s.TypeParagraph(); $s.TypeText('Word number 2'); $s.TypeParagraph()
  $s.Range.ListFormat.RemoveNumbers()
  $t = $d.Tables.Add($s.Range, 2, 3)
  $t.Cell(1,1).Range.Text = 'R1C1'; $t.Cell(2,3).Range.Text = 'R2C3'
  $t.Cell(1,2).Merge($t.Cell(1,3))
  $d.Content.InsertParagraphAfter()
  $end = $d.Content; $end.Collapse(0)
  $d.Hyperlinks.Add($end, 'https://example.org/', $null, $null, 'Word link') | Out-Null
  $d.Content.InsertParagraphAfter(); $end = $d.Content; $end.Collapse(0); $end.InsertBreak(7)
  $d.Content.InsertAfter('After the page break')
  $d.SaveAs2('{path}', 16)
  $d.Close($false)
  'saved'
} finally { $w.Quit() }
""")

def ps(script):
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
                       capture_output=True, text=True, timeout=180)
    if r.returncode:
        raise RuntimeError(r.stderr or r.stdout)
    return r.stdout.strip()

def main():
    out_docx, word_docx = WORK / "from-local-docs.docx", WORK / "from-word.docx"
    with sync_playwright() as pw:
        b = pw.chromium.launch()
        page = b.new_page()
        page.goto((ROOT / "dist" / "Local-Docs.html").as_uri())
        page.wait_for_timeout(800)
        b64 = page.evaluate("""async (html) => {
            const c = document.createElement('canvas'); c.width = 120; c.height = 60; const g = c.getContext('2d');
            g.fillStyle = '#2563eb'; g.fillRect(0, 0, 120, 60);
            ed.innerHTML = html.replace('PICTURE', `<img src="${c.toDataURL('image/png')}" width="120" data-nw="120" data-nh="60" alt="blue box">`);
            normalize();
            const blob = await exportDocx(ed, { size: 'letter', orient: 'portrait', margin: 'normal', pageNumbers: true }, 'Quarterly report');
            return bytesToB64(new Uint8Array(await blob.arrayBuffer()));
        }""", SAMPLE)
        out_docx.write_bytes(base64.b64decode(b64))
        print("Word opened the Local Docs file:")
        print(json.dumps(json.loads(ps(PS_OPEN.replace("{path}", str(out_docx)))), indent=1))

        word_docx.unlink(missing_ok=True)
        ps(PS_MAKE.replace("{path}", str(word_docx)))
        data = base64.b64encode(word_docx.read_bytes()).decode()
        seen = page.evaluate("""async (b64) => {
            const bin = atob(b64), bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
            const r = await importDocx(new Blob([bytes]));
            const box = document.createElement('div'); box.append(r.frag);
            return { title: (box.querySelector('p.title') || {}).textContent, h1: (box.querySelector('h1') || {}).textContent,
              bold: !!box.querySelector('span[style*="bold"]'), red: /color: ?(#FF0000|rgb\\(255, 0, 0\\))/i.test(box.innerHTML),
              bullets: box.querySelectorAll('ul > li').length, numbers: box.querySelectorAll('ol > li').length,
              tableCells: box.querySelectorAll('td,th').length, colspan: !!box.querySelector('[colspan="2"]'),
              link: (box.querySelector('a') || {}).href || null, pageBreak: !!box.querySelector('.page-break'), notes: r.notes,
              text: box.textContent.replace(/\\s+/g, ' ').slice(0, 300) };
        }""", data)
        print("Local Docs read the Word file:")
        print(json.dumps(seen, indent=1))
        b.close()

if __name__ == "__main__":
    main()
