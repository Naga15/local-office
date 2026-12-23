"""Check Local Slides against real Microsoft PowerPoint (Windows, PowerPoint installed). Not part of CI.

1. Local Slides writes a presentation with one of everything; PowerPoint opens it and reports what it sees,
   and saves a picture of each slide next to Local Slides' own picture of it.
2. PowerPoint makes its own presentation; Local Slides reads it, and what each program sees is compared.

    python build.py slides && python tests/pptx_check.py <work folder>
"""
import base64, json, pathlib, subprocess, sys, textwrap
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parent.parent
WORK = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else ROOT / "dist" / "pptx-check").resolve()
WORK.mkdir(parents=True, exist_ok=True)

# Reads every slide of the open presentation $p into JSON, and saves a picture of each slide.
PS_READ = r"""
function Rgb($v) { if ($v -eq $null) { return $null }; $n = [int]$v; return ('{0:X2}{1:X2}{2:X2}' -f ($n -band 255), (($n -shr 8) -band 255), (($n -shr 16) -band 255)) }
function ReadDeck($p, $pics) {
  $slides = @()
  foreach ($s in $p.Slides) {
    $shapes = @()
    foreach ($x in $s.Shapes) {
      $o = [ordered]@{ name = $x.Name; type = $x.Type; l = [math]::Round($x.Left, 2); t = [math]::Round($x.Top, 2); w = [math]::Round($x.Width, 2); h = [math]::Round($x.Height, 2); rot = $x.Rotation }
      try { $o.auto = $x.AutoShapeType } catch {}
      if ($x.HasTextFrame -and $x.TextFrame.HasText) {
        $tr = $x.TextFrame.TextRange; $c1 = $tr.Characters(1, 1)
        $o.size = $c1.Font.Size; $o.bold = $c1.Font.Bold; $o.italic = $c1.Font.Italic; $o.font = $c1.Font.Name; $o.color = Rgb $c1.Font.Color.RGB
        $o.paras = @(for ($i = 1; $i -le $tr.Paragraphs().Count; $i++) { $q = $tr.Paragraphs($i); [ordered]@{ t = $q.Text.TrimEnd("`r"); lvl = $q.IndentLevel; bullet = $q.ParagraphFormat.Bullet.Visible; btype = $q.ParagraphFormat.Bullet.Type; align = $q.ParagraphFormat.Alignment; size = $q.Font.Size } })
      }
      if ($x.HasTable) {
        $tb = $x.Table; $o.rows = $tb.Rows.Count; $o.cols = $tb.Columns.Count
        $o.cells = @(for ($r = 1; $r -le $tb.Rows.Count; $r++) { ,@(for ($c = 1; $c -le $tb.Columns.Count; $c++) { $tb.Cell($r, $c).Shape.TextFrame.TextRange.Text }) })
        $o.cellFill11 = Rgb $tb.Cell(1, 1).Shape.Fill.ForeColor.RGB
      }
      if ($x.Type -ne 19) { try { $o.fillVis = $x.Fill.Visible; if ($x.Fill.Visible) { $o.fill = Rgb $x.Fill.ForeColor.RGB } } catch {} }
      try { $o.lineVis = $x.Line.Visible; if ($x.Line.Visible) { $o.lineW = $x.Line.Weight; $o.lineColor = Rgb $x.Line.ForeColor.RGB; $o.arrowEnd = $x.Line.EndArrowheadStyle; $o.arrowStart = $x.Line.BeginArrowheadStyle; $o.dash = $x.Line.DashStyle } } catch {}
      $shapes += ,$o
    }
    $notes = ''
    try { $notes = $s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text } catch {}
    $bg = $null; try { $bg = Rgb $s.Background.Fill.ForeColor.RGB } catch {}
    $slides += ,([ordered]@{ hidden = $s.SlideShowTransition.Hidden; follow = $s.FollowMasterBackground; bg = $bg; bgType = $s.Background.Fill.Type; notes = $notes; shapes = $shapes })
    $s.Export((Join-Path $pics ('slide{0}.png' -f $s.SlideIndex)), 'PNG', 1280, 720)
  }
  return [ordered]@{ w = $p.PageSetup.SlideWidth; h = $p.PageSetup.SlideHeight; slides = $slides }
}
"""

PS_OPEN = PS_READ + textwrap.dedent(r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
try {
  $p = $app.Presentations.Open('{path}', -1, 0, 0)
  $out = ReadDeck $p '{pics}'
  $p.Close()
  $out | ConvertTo-Json -Compress -Depth 9
} finally { $app.Quit() }
""")

PS_MAKE = PS_READ + textwrap.dedent(r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
try {
  $p = $app.Presentations.Add(0)
  $lay = $p.SlideMaster.CustomLayouts
  $s1 = $p.Slides.AddSlide(1, $lay.Item(1))
  $s1.Shapes.Item(1).TextFrame.TextRange.Text = 'Made in PowerPoint'
  $s1.Shapes.Item(2).TextFrame.TextRange.Text = 'A subtitle'
  $s2 = $p.Slides.AddSlide(2, $lay.Item(2))
  $s2.Shapes.Item(1).TextFrame.TextRange.Text = 'Agenda'
  $tr = $s2.Shapes.Item(2).TextFrame.TextRange
  $tr.Text = "Point one`rSub point`rPoint three"
  $tr.Paragraphs(2).IndentLevel = 2; $tr.Paragraphs(1).Font.Bold = -1; $tr.Paragraphs(3).Font.Color.RGB = 255
  $s2.Shapes.Item(2).Width = 420
  $box = $s2.Shapes.AddShape(5, 600, 150, 220, 110); $box.TextFrame.TextRange.Text = 'Rounded'; $box.Rotation = 15
  $tb = $s2.Shapes.AddTable(3, 3, 480, 330, 420, 90)
  $tb.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = 'H1'; $tb.Table.Cell(1, 2).Shape.TextFrame.TextRange.Text = 'H2'
  $tb.Table.Cell(2, 2).Shape.TextFrame.TextRange.Text = 'mid'
  $tb.Table.Cell(3, 1).Merge($tb.Table.Cell(3, 2)); $tb.Table.Cell(3, 1).Shape.TextFrame.TextRange.Text = 'merged'
  $pic = $s2.Shapes.AddPicture('{png}', 0, -1, 820, 30, 100, 50)
  $ln = $s2.Shapes.AddLine(80, 470, 420, 500); $ln.Line.EndArrowheadStyle = 2; $ln.Line.Weight = 3; $ln.Line.ForeColor.RGB = 32768
  $s2.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = 'PowerPoint notes'
  $s3 = $p.Slides.AddSlide(3, $lay.Item(6))
  $s3.Shapes.Item(1).TextFrame.TextRange.Text = 'Hidden one'
  $s3.SlideShowTransition.Hidden = -1
  $s3.FollowMasterBackground = 0; $s3.Background.Fill.Solid(); $s3.Background.Fill.ForeColor.RGB = 3351057
  $p.SaveAs('{path}', 24)
  $out = ReadDeck $p '{pics}'
  $p.Close()
  $out | ConvertTo-Json -Compress -Depth 9
} finally { $app.Quit() }
""")

def ps(script):
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script], capture_output=True, text=True, timeout=300)
    if r.returncode:
        raise RuntimeError(r.stderr or r.stdout)
    return r.stdout.strip()

# Local Slides' own picture of each slide, the same size as PowerPoint's.
SNAP_JS = """(i) => {
  let box = document.getElementById('snap'); if (box) box.remove();
  box = h('div', { id: 'snap', style: 'position:fixed;left:0;top:0;width:1280px;height:720px;z-index:999;overflow:hidden;background:#fff' });
  const n = renderSlide(deck.slides[i]); n.style.transform = `scale(${1280 / deck.w})`; n.style.transformOrigin = '0 0';
  box.append(n); document.body.append(box);
}"""

def main():
    ours_path, pp_path = WORK / "from-local-slides.pptx", WORK / "from-powerpoint.pptx"
    pics1, pics2 = WORK / "pics-local-file", WORK / "pics-powerpoint-file"
    pics1.mkdir(exist_ok=True); pics2.mkdir(exist_ok=True)
    with sync_playwright() as pw:
        b = pw.chromium.launch()
        page = b.new_page(viewport={"width": 1400, "height": 900})
        page.goto((ROOT / "dist" / "Local-Slides.html").as_uri())
        page.wait_for_timeout(800)
        res = page.evaluate("""async () => {
          const c = document.createElement('canvas'); c.width = 200; c.height = 100; const g = c.getContext('2d');
          g.fillStyle = '#e8590c'; g.fillRect(0, 0, 200, 100); g.fillStyle = '#fff'; g.font = 'bold 40px sans-serif'; g.fillText('PIC', 60, 65);
          const png = c.toDataURL('image/png');
          const d = newDeck('plain'), m = new Map(); m.set('mp', { data: png, mime: 'image/png' });
          d.slides[0].els[0].text.paras[0].runs = [{ t: 'Made in Local Slides' }];
          d.slides[0].els[1].text.paras[0].runs = [{ t: 'Plain ' }, { t: 'bold', b: true }, { t: ' red italic', i: true, c: 'FF0000' }];
          const s2 = makeSlide('content', d);
          s2.els[0].text.paras[0].runs = [{ t: 'Agenda' }];
          s2.els[1].w = 420;
          s2.els[1].text.paras = [{ bu: '•', runs: [{ t: 'Point one', b: true }] }, { bu: '•', lvl: 1, runs: [{ t: 'Sub point' }] }, { bu: 'num', runs: [{ t: 'Numbered' }] }, { bu: 'num', runs: [{ t: 'Numbered two' }] }, { al: 'r', runs: [{ t: 'Right aligned', c: 'FF0000' }] }];
          s2.els.push({ id: 'shp', type: 'shape', shape: 'roundRect', x: 600, y: 150, w: 220, h: 110, rot: 15, fill: '2563EB', line: { c: '000000', w: 2, dash: 'dash' }, text: { anchor: 'ctr', paras: [{ al: 'ctr', runs: [{ t: 'Rounded' }] }] } });
          s2.els.push({ id: 'img', type: 'image', x: 820, y: 30, w: 100, h: 50, rot: 0, img: 'mp' });
          s2.els.push({ id: 'ln', type: 'line', x: 80, y: 470, w: 340, h: 30, rot: 0, line: { c: '008000', w: 3 }, arrow: 'end' });
          s2.els.push({ id: 'tb', type: 'table', x: 480, y: 330, w: 420, h: 90, rot: 0, text: { sz: 16, paras: [] }, table: { cols: [140, 140, 140], border: 'FFFFFF', rows: [
            { h: 30, cells: [{ paras: [{ runs: [{ t: 'H1', b: true }] }], fill: '2563EB' }, { paras: [{ runs: [{ t: 'H2', b: true }] }], fill: '2563EB' }, { paras: [{ runs: [] }], fill: '2563EB' }] },
            { h: 30, cells: [{ paras: [{ runs: [] }], fill: 'DBEAFE' }, { paras: [{ runs: [{ t: 'mid' }] }], fill: 'DBEAFE' }, { paras: [{ runs: [] }], fill: 'DBEAFE' }] },
            { h: 30, cells: [{ paras: [{ runs: [{ t: 'merged' }] }], cs: 2, fill: 'EFF6FF' }, { paras: [{ runs: [] }], hm: true, fill: 'EFF6FF' }, { paras: [{ runs: [] }], fill: 'EFF6FF' }] }] } });
          s2.els.push({ id: 'star', type: 'shape', shape: 'star5', x: 60, y: 380, w: 80, h: 80, rot: 0, fill: 'F59E0B' });
          s2.notes = 'Local Slides notes\\nsecond line';
          d.slides.push(s2);
          const s3 = makeSlide('titleOnly', d); s3.els[0].text.paras[0].runs = [{ t: 'Hidden one' }]; s3.hidden = true; s3.bg = '112233'; d.slides.push(s3);
          const s4 = makeSlide('section', d); s4.els[0].text.paras[0].runs = [{ t: 'Picture background' }]; s4.bgImg = 'mp'; d.slides.push(s4);
          loadDeck({ d, m, name: 'check' });
          const blob = await exportPptx(deck, media, 'check');
          return { b64: bytesToB64(new Uint8Array(await blob.arrayBuffer())), png };
        }""")
        ours_path.write_bytes(base64.b64decode(res["b64"]))
        png_path = WORK / "pic.png"
        png_path.write_bytes(base64.b64decode(res["png"].split(",", 1)[1]))
        for i in range(4):
            page.evaluate(SNAP_JS, i); page.wait_for_timeout(150)
            page.screenshot(path=str(pics1 / f"local{i + 1}.png"), clip={"x": 0, "y": 0, "width": 1280, "height": 720})
        page.evaluate("document.getElementById('snap').remove()")

        seen1 = json.loads(ps(PS_OPEN.replace("{path}", str(ours_path)).replace("{pics}", str(pics1))))
        print("1. PowerPoint opened the Local Slides file:")
        print(json.dumps(seen1, indent=1)[:9000])
        print("   Pictures:", pics1)

        pp_path.unlink(missing_ok=True)
        theirs = json.loads(ps(PS_MAKE.replace("{path}", str(pp_path)).replace("{pics}", str(pics2)).replace("{png}", str(png_path))))
        data = base64.b64encode(pp_path.read_bytes()).decode()
        mine = page.evaluate("""async (b64) => {
          const bin = atob(b64), bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
          const r = await importPptx(new Blob([bytes]));
          loadDeck({ d: r.deck, m: r.media, name: 'from-powerpoint' });
          const text = el => el.type === 'table' ? el.table.rows.map(row => row.cells.map(c => c.paras.map(p => p.runs.map(x => x.t).join('')).join('\\r'))) : (el.text ? el.text.paras.map(p => p.runs.map(x => x.t).join('')).join('\\r') : null);
          return { notes: r.notes, ownFile: r.ownFile, w: r.deck.w, h: r.deck.h, slides: r.deck.slides.map(s => ({ hidden: !!s.hidden, bg: s.bg || null, notes: s.notes,
            els: s.els.map(el => { const p0 = el.text && el.text.paras[0], r0 = p0 && p0.runs[0];
              return { type: el.type, shape: el.shape, role: el.role, l: el.x, t: el.y, w: el.w, h: el.h, rot: el.rot || 0, text: text(el), size: r0 && r0.sz, bold: !!(r0 && r0.b), color: r0 && r0.c, font: r0 && r0.f,
                fill: el.fill || null, line: el.line || null, arrow: el.arrow || null,
                paras: el.text ? el.text.paras.map(p => ({ lvl: p.lvl || 0, bu: p.bu || null, al: p.al || 'l', size: p.runs[0] && p.runs[0].sz, bold: !!(p.runs[0] && p.runs[0].b), color: p.runs[0] && p.runs[0].c })) : null }; }) })) };
        }""", data)
        for i in range(len(theirs["slides"])):
            page.evaluate(SNAP_JS, i); page.wait_for_timeout(150)
            page.screenshot(path=str(pics2 / f"local{i + 1}.png"), clip={"x": 0, "y": 0, "width": 1280, "height": 720})
        print("2. PowerPoint made a file. PowerPoint sees:")
        print(json.dumps(theirs, indent=1)[:9000])
        print("   Local Slides sees:")
        print(json.dumps(mine, indent=1)[:9000])
        print("   Pictures:", pics2)
        b.close()

if __name__ == "__main__":
    main()
