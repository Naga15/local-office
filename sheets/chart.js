/* Drawing charts on a canvas: column, bar, line and pie. */
function niceScale(min, max, ticks = 5) {
  if (min === max) { if (min === 0) { max = 1; } else if (min > 0) min = 0; else max = 0; }
  const span = max - min, raw = span / ticks, mag = Math.pow(10, Math.floor(Math.log10(raw))), norm = raw / mag;
  const step = (norm < 1.5 ? 1 : norm < 3 ? 2 : norm < 7 ? 5 : 10) * mag;
  const lo = Math.floor(min / step) * step, hi = Math.ceil(max / step) * step;
  return { lo, hi, step };
}
const shortNum = v => { const a = Math.abs(v); return a >= 1e9 ? +(v / 1e9).toFixed(1) + 'B' : a >= 1e6 ? +(v / 1e6).toFixed(1) + 'M' : a >= 1e4 ? +(v / 1e3).toFixed(1) + 'K' : formatGeneral(+v.toPrecision(6)); };
function drawChart(cv, ch, data) {
  const dpr = window.devicePixelRatio || 1, W = ch.w, H = ch.h;
  cv.width = Math.round(W * dpr); cv.height = Math.round(H * dpr); cv.style.width = W + 'px'; cv.style.height = H + 'px';
  const g = cv.getContext('2d'); g.setTransform(dpr, 0, 0, dpr, 0, 0);
  g.fillStyle = '#fff'; g.fillRect(0, 0, W, H);
  g.strokeStyle = '#d9d9d9'; g.lineWidth = 1; g.strokeRect(0.5, 0.5, W - 1, H - 1);
  const font = (sz, bold) => `${bold ? '600 ' : ''}${sz}px "Segoe UI", system-ui, sans-serif`;
  let top = 12;
  if (ch.title) { g.fillStyle = '#404040'; g.font = font(15); g.textAlign = 'center'; g.textBaseline = 'top'; g.fillText(ch.title, W / 2, 10, W - 20); top = 36; }
  const series = ch.type === 'pie' ? data.series.slice(0, 1) : data.series;
  if (!series.length || !data.cats.length) { g.fillStyle = '#888'; g.font = font(13); g.textAlign = 'center'; g.fillText('Select numbers to chart', W / 2, H / 2); return; }
  const color = i => '#' + CHART_COLORS[i % CHART_COLORS.length];
  g.font = font(11.5);
  if (ch.type === 'pie') {
    const vals = series[0].values.map(v => Math.max(0, v || 0)), total = vals.reduce((a, b) => a + b, 0) || 1;
    const legendW = Math.min(170, W * 0.38), cx = (W - legendW) / 2, cy = top + (H - top - 12) / 2, rad = Math.max(10, Math.min(cx - 16, (H - top - 24) / 2));
    let a0 = -Math.PI / 2;
    vals.forEach((v, i) => {
      const a1 = a0 + v / total * Math.PI * 2;
      g.beginPath(); g.moveTo(cx, cy); g.arc(cx, cy, rad, a0, a1); g.closePath(); g.fillStyle = color(i); g.fill();
      g.strokeStyle = '#fff'; g.lineWidth = 1.5; g.stroke();
      if (v / total > 0.05) { const m = (a0 + a1) / 2; g.fillStyle = '#fff'; g.font = font(11, true); g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillText(Math.round(v / total * 100) + '%', cx + Math.cos(m) * rad * 0.65, cy + Math.sin(m) * rad * 0.65); }
      a0 = a1;
    });
    g.font = font(11.5); g.textAlign = 'left'; g.textBaseline = 'middle';
    const lx = W - legendW + 4, rows = Math.min(data.cats.length, Math.floor((H - top - 10) / 18));
    for (let i = 0; i < rows; i++) { const y = top + 8 + i * 18; g.fillStyle = color(i); g.fillRect(lx, y - 5, 10, 10); g.fillStyle = '#404040'; g.fillText(data.cats[i], lx + 16, y, legendW - 24); }
    return;
  }
  const all = series.flatMap(s => s.values).filter(v => v != null);
  const sc = niceScale(Math.min(0, ...all), Math.max(0, ...all));
  const legendH = series.length > 1 || data.headerRow ? 24 : 6;
  const horiz = ch.type === 'bar';
  g.font = font(11);
  const labelW = horiz ? Math.min(W * 0.3, Math.max(...data.cats.map(c => g.measureText(c).width)) + 10) : Math.max(...[sc.lo, sc.hi].map(v => g.measureText(shortNum(v)).width)) + 12;
  const left = 10 + labelW, right = W - 14, bottom = H - legendH - (horiz ? 20 : 22), ptop = top + 4;
  const pw = Math.max(10, right - left), ph = Math.max(10, bottom - ptop);
  const vpos = v => horiz ? left + (v - sc.lo) / (sc.hi - sc.lo) * pw : bottom - (v - sc.lo) / (sc.hi - sc.lo) * ph;
  // grid lines and value labels
  g.strokeStyle = '#e6e6e6'; g.lineWidth = 1; g.fillStyle = '#595959'; g.font = font(11);
  for (let v = sc.lo; v <= sc.hi + sc.step / 2; v += sc.step) {
    const p = Math.round(vpos(v)) + 0.5;
    g.beginPath(); if (horiz) { g.moveTo(p, ptop); g.lineTo(p, bottom); } else { g.moveTo(left, p); g.lineTo(right, p); } g.stroke();
    if (horiz) { g.textAlign = 'center'; g.textBaseline = 'top'; g.fillText(shortNum(v), p, bottom + 5); }
    else { g.textAlign = 'right'; g.textBaseline = 'middle'; g.fillText(shortNum(v), left - 6, p); }
  }
  const n = data.cats.length, band = (horiz ? ph : pw) / n;
  // category labels
  g.fillStyle = '#595959';
  const every = Math.max(1, Math.ceil(n / Math.max(1, (horiz ? ph / 16 : pw / 60))));
  data.cats.forEach((c, i) => {
    if (i % every) return;
    const mid = (horiz ? ptop : left) + band * (i + 0.5);
    if (horiz) { g.textAlign = 'right'; g.textBaseline = 'middle'; g.fillText(c, left - 6, mid, labelW - 8); }
    else { g.textAlign = 'center'; g.textBaseline = 'top'; g.fillText(c, mid, bottom + 6, band * every - 4); }
  });
  const zero = vpos(0);
  if (ch.type === 'line') {
    series.forEach((s, k) => {
      g.strokeStyle = color(k); g.lineWidth = 2.25; g.beginPath(); let started = false;
      s.values.forEach((v, i) => { if (v == null) { started = false; return; } const x = left + band * (i + 0.5), y = vpos(v); if (!started) { g.moveTo(x, y); started = true; } else g.lineTo(x, y); });
      g.stroke(); g.fillStyle = color(k);
      s.values.forEach((v, i) => { if (v == null) return; g.beginPath(); g.arc(left + band * (i + 0.5), vpos(v), 3, 0, Math.PI * 2); g.fill(); });
    });
  } else {
    const inner = band * 0.7, bw = inner / series.length;
    series.forEach((s, k) => {
      g.fillStyle = color(k);
      s.values.forEach((v, i) => {
        if (v == null) return;
        const start = (horiz ? ptop : left) + band * i + (band - inner) / 2 + bw * k, p = vpos(v);
        if (horiz) g.fillRect(Math.min(zero, p), start, Math.abs(p - zero), Math.max(1, bw - 1));
        else g.fillRect(start, Math.min(zero, p), Math.max(1, bw - 1), Math.abs(p - zero));
      });
    });
  }
  g.strokeStyle = '#bfbfbf'; g.beginPath(); if (horiz) { g.moveTo(Math.round(zero) + 0.5, ptop); g.lineTo(Math.round(zero) + 0.5, bottom); } else { g.moveTo(left, Math.round(zero) + 0.5); g.lineTo(right, Math.round(zero) + 0.5); } g.stroke();
  // legend
  if (legendH > 6) {
    g.font = font(11.5); g.textBaseline = 'middle'; g.textAlign = 'left';
    const widths = series.map(s => Math.min(140, g.measureText(s.name).width) + 26), total = widths.reduce((a, b) => a + b, 0);
    let x = Math.max(8, (W - total) / 2); const y = H - 13;
    series.forEach((s, k) => { g.fillStyle = color(k); g.fillRect(x, y - 5, 10, 10); g.fillStyle = '#404040'; g.fillText(s.name, x + 15, y, 120); x += widths[k]; });
  }
}
