const $ = s => document.querySelector(s);
const KEY = 'casecraft';
let S = { deck: null, c: ['#14213D', '#89CCD4', '#FF90BB', '#F8F8E1', '#FFC0D9'] };
try { S = JSON.parse(localStorage.getItem(KEY)) || S; } catch {}
let cur = 0, pending = null, history = [];
let save = () => { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch {} };
const snap = () => { history.push(JSON.stringify(S.deck)); if (history.length > 20) history.shift(); };

// One geometry (inches, 13.333 x 7.5) drives both preview and PowerPoint.
function shapes(s, i) {
  const [navy, blue, rose, cream, pink] = S.c, o = [];
  const box = (x, y, w, h, fill, text = '', size = 14, color = navy, bold = false) => o.push({ x, y, w, h, fill, text: String(text), size, color, bold });
  const items = s.items || [], n = items.length || 1;
  if (s.layout === 'cover') {
    box(0, 0, 8.8, 7.5, navy); box(8.8, 0, 4.533, 5, blue); box(8.8, 5, 4.533, 2.5, pink);
    box(.6, .6, 7.6, .5, null, s.section, 16, blue, true);
    box(.6, 1.6, 7.6, 2.8, null, s.headline, 40, '#FFFFFF', true);
    box(.6, 4.6, 7.6, 1, null, s.subtitle, 18, cream);
    box(.6, 6, 7.6, 1, null, items.map(t => [t.h, t.b].filter(Boolean).join(': ')).join('\n'), 13, '#FFFFFF');
    return o;
  }
  box(0, 0, 13.333, .38, navy, (s.appendix ? 'Appendix: ' : '') + (s.section || ''), 12, '#FFFFFF', true);
  box(.4, .52, 12.5, .72, null, s.headline, 23, navy, true);
  box(.4, 1.24, 12.5, .34, null, s.subtitle, 13); box(.4, 1.64, 12.533, .05, rose);
  const card = (t, x, y, w, h, head) => { box(x, y, w, .65, head, t.h, 15, navy, true); box(x, y + .65, w, h - .65, cream, t.b, 14); };
  if (s.layout === 'table') {
    const rows = s.table || [], h = Math.min(.9, 4.7 / (rows.length || 1));
    rows.forEach((r, a) => r.forEach((v, b) => box(.4 + b * 12.533 / r.length, 1.9 + a * h, 12.533 / r.length - .05, h - .05, a ? cream : blue, v, 13, navy, !a)));
  } else if (s.layout === 'chart') {
    o.push({ chart: s.chart || { labels: [], values: [] }, x: .4, y: 1.9, w: 7.8, h: 4.7 });
    items.forEach((t, k) => card(t, 8.5, 1.9 + k * 4.7 / n, 4.43, 4.7 / n - .15, k % 2 ? pink : blue));
  } else if (s.layout === 'process') {
    const w = 12.533 / n;
    items.forEach((t, k) => { card(t, .4 + k * w, 2.5, w - .4, 3.4, k % 2 ? pink : blue); if (k < n - 1) box(.4 + k * w + w - .37, 3.9, .34, .4, null, '▶', 16, rose); });
  } else {
    const cols = s.layout === 'columns' ? n : n <= 4 ? 2 : 3, rows = Math.ceil(n / cols), w = 12.533 / cols, h = 4.75 / rows;
    items.forEach((t, k) => card(t, .4 + (k % cols) * w, 1.9 + Math.floor(k / cols) * h, w - .15, h - .15, k % 2 ? pink : blue));
  }
  box(.4, 6.68, 12.5, .25, null, s.source ? 'Source: ' + s.source : '', 9);
  const nav = [...new Set(S.deck.slides.filter(x => x.layout !== 'cover').map(x => x.appendix ? 'Appendix' : x.section))].slice(0, 8);
  const here = s.appendix ? 'Appendix' : s.section, nw = 12.533 / (nav.length || 1);
  nav.forEach((t, k) => box(.4 + k * nw, 7.02, nw - .04, .28, t === here ? navy : cream, t, 9, t === here ? '#FFFFFF' : navy, true));
  box(12.933, 7.02, .4, .28, rose, i + 1, 10, navy, true);
  return o;
}

function draw() {
  $('#editor').hidden = !S.deck;
  const stage = $('#stage'); stage.innerHTML = ''; $('#thumbs').innerHTML = ''; $('#reqs').innerHTML = '';
  if (!S.deck) { stage.textContent = 'Upload your case brief and generate a deck. It will appear here.'; return; }
  cur = Math.max(0, Math.min(cur, S.deck.slides.length - 1));
  const s = pending || S.deck.slides[cur];
  const el = (x, y, w, h) => { const d = document.createElement('div'); d.style.cssText = `left:${x / .13333}%;top:${y / .075}%;width:${w / .13333}%;height:${h / .075}%`; stage.append(d); return d; };
  for (const [k, p] of shapes(s, cur).entries()) {
    const d = el(p.x, p.y, p.w, p.h); d.dataset.k = k;
    if (p.img) { d.style.background = `url(${p.img}) center/contain no-repeat`; continue; }
    if (p.chart) {
      const v = p.chart.values || [], max = Math.max(...v, 1);
      v.forEach((n, k) => { const y = k * p.h / v.length, b = el(p.x, p.y + y, Math.max(.05, p.w * .9 * n / max), p.h / v.length - .1); b.style.background = S.c[1]; b.style.fontSize = '1.3cqw'; b.textContent = `${p.chart.labels[k]}: ${n}`; b.style.overflow = 'visible'; });
      continue;
    }
    d.textContent = p.text; d.style.background = p.fill || ''; d.style.color = p.color;
    d.style.fontSize = p.size / 9.6 + 'cqw'; d.style.fontWeight = p.bold ? 800 : 400;
    d.style.justifyContent = 'center'; if (p.fill) d.style.padding = '0 .6cqw';
  }
  S.deck.slides.forEach((x, k) => { const b = document.createElement('button'); b.textContent = `${k + 1}. ${x.headline}`; b.className = k === cur ? 'on' : ''; b.onclick = () => { cur = k; setPending(null); }; $('#thumbs').append(b); });
  for (const r of S.deck.requirements || []) { const p = document.createElement('p'); p.textContent = '• ' + r; $('#reqs').append(p); }
}
function fill() {
  const s = S.deck?.slides[cur]; if (!s) return;
  document.querySelectorAll('[data-f]').forEach(e => e.value = s[e.dataset.f] || '');
  $('#items').value = (s.items || []).map(t => `${t.h} | ${t.b}`).join('\n');
  $('#data').value = s.layout === 'chart' ? (s.chart?.labels || []).map((l, k) => `${l} | ${s.chart.values[k]}`).join('\n') : (s.table || []).map(r => r.join(' | ')).join('\n');
}
function setPending(p) { pending = p; $('#accept').hidden = $('#reject').hidden = !p; draw(); fill(); }

$('#editor').addEventListener('change', e => {
  if (e.target.id === 'ask') return;
  snap(); const s = S.deck.slides[cur], rows = v => v.split('\n').filter(Boolean).map(l => l.split('|').map(x => x.trim()));
  if (e.target.dataset.f) s[e.target.dataset.f] = e.target.value;
  if (e.target.id === 'items') s.items = rows(e.target.value).map(([h, ...b]) => ({ h, b: b.join(' | ') }));
  if (e.target.id === 'data') {
    if (s.layout === 'chart') { const r = rows(e.target.value); s.chart = { name: s.chart?.name || 'Value', labels: r.map(x => x[0]), values: r.map(x => Number(x[1]) || 0) }; }
    else s.table = rows(e.target.value);
  }
  save(); setPending(null);
});
document.querySelectorAll('[data-a]').forEach(b => b.onclick = () => {
  const a = b.dataset.a, L = S.deck.slides;
  if (a === 'undo') { if (history.length) S.deck = JSON.parse(history.pop()); }
  else {
    snap();
    if (a === 'left' && cur > 0) [L[cur - 1], L[cur]] = [L[cur], L[--cur + 1]];
    if (a === 'right' && cur < L.length - 1) { [L[cur], L[cur + 1]] = [L[cur + 1], L[cur]]; cur++; }
    if (a === 'add') L.splice(++cur, 0, { section: 'New', headline: 'New slide', layout: 'cards', items: [{ h: 'Heading', b: 'Text' }] });
    if (a === 'dup') L.splice(cur, 0, structuredClone(L[cur]));
    if (a === 'del' && L.length > 1) L.splice(cur, 1);
  }
  save(); setPending(null);
});

let read = async f => {
  if (/\.docx$/i.test(f.name)) return { name: f.name, type: 'text', text: (await mammoth.extractRawText({ arrayBuffer: await f.arrayBuffer() })).value };
  if (/\.txt$/i.test(f.name)) return { name: f.name, type: 'text', text: await f.text() };
  const url = await new Promise((ok, no) => { const r = new FileReader(); r.onload = () => ok(r.result); r.onerror = no; r.readAsDataURL(f); });
  return { name: f.name, type: f.type, data: url.split(',')[1] };
};
async function api(body) {
  const r = await fetch('/api/generate', { method: 'POST', headers: { 'content-type': 'application/json', 'x-app-password': $('#pw').value }, body: JSON.stringify(body) });
  const d = await r.json().catch(() => ({ error: `Server error ${r.status}. Try smaller files.` }));
  if (!r.ok) throw new Error(d.error); return d;
}
async function busy(btn, fn) {
  btn.disabled = true; $('#msg').textContent = 'Working. This can take a few minutes.';
  try { await fn(); $('#msg').textContent = 'Done.'; } catch (e) { $('#msg').textContent = e.message; }
  btn.disabled = false;
}
const info = () => ['company', 'comp', 'team', 'count', 'extra'].map(k => $('#' + k).value && `${k}: ${$('#' + k).value}`).filter(Boolean).join('\n');
$('#go').onclick = e => busy(e.target, async () => {
  const list = [...$('#files').files, ...$('#ref').files];
  if (!list.length && !info()) throw new Error('Add a case file or describe the case in Instructions.');
  const files = await Promise.all(list.map(read));
  if (JSON.stringify(files).length > 4e6) throw new Error('Files are too large. Keep PDFs and images under 3 MB in total.');
  const d = await api({ files, info: info(), research: $('#research').checked });
  if (!d.slides?.length) throw new Error('No slides came back. Try again.');
  if (S.deck) snap(); S.deck = d; cur = 0; save(); setPending(null);
});
$('#askgo').onclick = e => busy(e.target, async () => setPending(await api({ slide: S.deck.slides[cur], instruction: $('#ask').value })));
$('#accept').onclick = () => { snap(); S.deck.slides[cur] = pending; save(); setPending(null); };
$('#reject').onclick = () => setPending(null);

$('#pptx').onclick = () => {
  const p = new PptxGenJS(); p.layout = 'LAYOUT_WIDE'; const hex = c => c.slice(1);
  S.deck.slides.forEach((s, i) => {
    const sl = p.addSlide();
    for (const q of shapes(s, i)) {
      const at = { x: q.x, y: q.y, w: q.w, h: q.h };
      if (q.img) { sl.addImage({ data: q.img, ...at }); continue; }
      if (q.chart) { if (q.chart.values?.length) sl.addChart(p.ChartType.bar, [{ name: q.chart.name || 'Value', labels: q.chart.labels, values: q.chart.values }], { ...at, barDir: 'bar', chartColors: [hex(S.c[1])], showValue: true, catAxisOrientation: 'maxMin' }); continue; }
      sl.addText(q.text, { ...at, shape: p.ShapeType.rect, ...(q.fill && { fill: { color: hex(q.fill) } }), color: hex(q.color), fontSize: q.size * (q.size > 9 ? .95 : 1), bold: q.bold, fontFace: 'Arial', valign: 'middle', margin: 4, fit: 'shrink' });
    }
  });
  p.writeFile({ fileName: 'casecraft-deck.pptx' });
};
$('#prompt').onclick = () => {
  const [navy, blue, rose, cream, pink] = S.c;
  const text = `Create a consulting-style 16:9 case competition deck: "${S.deck.title}".
${info()}
Requirements:\n- ${(S.deck.requirements || []).join('\n- ')}
Design: white background; navy ${navy} header strip and text; ${blue} and ${pink} box headers; ${cream} box fills; ${rose} rules and slide numbers. No gradients. Arial. Insight headlines, structured grids, source footnotes, bottom section navigation with the current section highlighted, numbered footer. Do not invent data; label assumptions.
Slides:\n${JSON.stringify(S.deck.slides, null, 1)}
Before finishing, check for overlaps, clipped text, unsupported claims and the slide limit.`;
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], { type: 'text/plain' })); a.download = 'master-prompt.txt'; a.click();
};
S.c.forEach((c, k) => { const i = document.createElement('input'); i.type = 'color'; i.value = c; i.title = ['Main', 'Accent', 'Highlight', 'Box fill', 'Soft accent'][k]; i.style.padding = 0; i.style.height = '32px'; i.oninput = () => { S.c[k] = i.value.toUpperCase(); save(); draw(); }; $('#colors').append(i); });
draw(); fill();
