// PPTX and Excel become text in the browser.
const baseRead = read;
read = async f => {
  const ref = [...$('#ref').files].includes(f) ? 'STYLE REFERENCE, copy the design approach, not the content: ' : '';
  let out;
  if (/\.pptx$/i.test(f.name)) {
    const z = await JSZip.loadAsync(f), num = n => +n.match(/\d+/)[0];
    const names = Object.keys(z.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a, b) => num(a) - num(b));
    const text = await Promise.all(names.map(async (n, i) => `Slide ${i + 1}: ` + [...(await z.file(n).async('string')).matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(m => m[1]).join(' | ')));
    out = { name: f.name, type: 'text', text: text.join('\n') };
  } else if (/\.(xlsx|xls|csv)$/i.test(f.name)) {
    const wb = XLSX.read(await f.arrayBuffer());
    out = { name: f.name, type: 'text', text: wb.SheetNames.map(n => n + '\n' + XLSX.utils.sheet_to_csv(wb.Sheets[n])).join('\n') };
  } else out = await baseRead(f);
  return { ...out, name: ref + out.name };
};
const baseInfo = info;
info = () => [baseInfo(), $('#mode').value].filter(Boolean).join('\n');

// Logo and dragged positions apply to preview and every export.
const baseShapes = shapes;
shapes = (s, i) => {
  const o = baseShapes(s, i);
  if (S.logo) o.push(s.layout === 'cover' ? { img: S.logo, x: 9.6, y: 1.5, w: 2.9, h: 2 } : { img: S.logo, x: 12.1, y: .5, w: .9, h: .7 });
  o.forEach((p, k) => { const m = s.moves?.[k]; if (m) { p.x += m.x; p.y += m.y; } });
  return o;
};
$('#logo').onchange = e => { const r = new FileReader(); r.onload = () => { if (r.result.length > 7e5) return $('#msg').textContent = 'Use a logo under 500 KB.'; S.logo = r.result; save(); draw(); }; if (e.target.files[0]) r.readAsDataURL(e.target.files[0]); };
$('#stage').style.touchAction = 'none';
$('#stage').onpointerdown = e => {
  const d = e.target.closest('[data-k]'); if (!d || pending || !S.deck) return;
  const box = $('#stage').getBoundingClientRect(), s = S.deck.slides[cur];
  addEventListener('pointerup', u => {
    const x = (u.clientX - e.clientX) / box.width * 13.333, y = (u.clientY - e.clientY) / box.height * 7.5;
    if (Math.abs(x) + Math.abs(y) < .05) return;
    snap(); s.moves ||= {}; const m = s.moves[d.dataset.k] || { x: 0, y: 0 };
    s.moves[d.dataset.k] = { x: m.x + x, y: m.y + y }; save(); draw();
  }, { once: true });
};
$('#editor').addEventListener('change', e => { if (['items', 'data'].includes(e.target.id) || e.target.dataset.f === 'layout') { delete S.deck.slides[cur].moves; save(); draw(); } });
$('#reset').onclick = () => { snap(); delete S.deck.slides[cur].moves; save(); draw(); };

// Projects, stored in this browser.
const PKEY = 'casecraft-projects';
let P = {}; try { P = JSON.parse(localStorage.getItem(PKEY)) || {}; } catch {}
S.name ||= 'Project 1';
const baseSave = save;
save = () => { baseSave(); P[S.name] = S; try { localStorage.setItem(PKEY, JSON.stringify(P)); } catch { $('#msg').textContent = 'Browser storage is full. Download your decks.'; } };
const list = () => { $('#projects').replaceChildren(...Object.keys(P).map(n => new Option(n, n, false, n === S.name))); };
const open_ = p => { S = p; cur = 0; history = []; save(); list(); setPending(null); };
$('#projects').onchange = e => open_(P[e.target.value]);
$('#new').onclick = () => { let n = 1; while (P['Project ' + n]) n++; open_({ name: 'Project ' + n, deck: null, c: [...S.c] }); };

// Drag thumbnails to reorder; show sources and detected brand colors.
const baseDraw = draw;
draw = () => {
  baseDraw();
  [...$('#thumbs').children].forEach((b, k) => {
    b.draggable = true; b.ondragstart = e => e.dataTransfer.setData('text', k); b.ondragover = e => e.preventDefault();
    b.ondrop = e => { e.preventDefault(); snap(); const L = S.deck.slides; L.splice(k, 0, ...L.splice(+e.dataTransfer.getData('text'), 1)); cur = k; save(); setPending(null); };
  });
  const f = $('#found'); f.innerHTML = '';
  for (const l of S.deck?.links || []) { const a = document.createElement('a'); a.href = l.uri; a.textContent = l.title || l.uri; a.target = '_blank'; a.style.display = 'block'; f.append(a); }
  const cols = (S.deck?.brand?.colors || []).filter(c => /^#[0-9a-f]{6}$/i.test(c));
  if (cols.length) {
    const b = document.createElement('button'); b.textContent = `Use ${S.deck.brand.name} colors (${cols.join(', ')}). Check them first.`;
    const lum = c => [1, 3, 5].reduce((n, i, k) => n + parseInt(c.slice(i, i + 2), 16) * [.21, .72, .07][k], 0) / 255;
    b.onclick = () => { const v = [...cols].sort((x, y) => lum(x) - lum(y)); if (lum(v[0]) < .35) S.c[0] = v.shift(); if (v[0]) S.c[1] = v[0]; if (v[1]) S.c[2] = v[1]; save(); draw(); };
    f.append(b);
  }
};

// PDF and PNG are drawn on a canvas from the same shapes.
async function canvas(s, i) {
  const c = document.createElement('canvas'), g = c.getContext('2d'), u = 120; c.width = 1600; c.height = 900;
  g.fillStyle = '#fff'; g.fillRect(0, 0, 1600, 900); g.textBaseline = 'top';
  for (const p of shapes(s, i)) {
    const x = p.x * u, y = p.y * u, w = p.w * u, h = p.h * u;
    if (p.img) { const m = new Image(); m.src = p.img; await m.decode(); const r = Math.min(w / m.width, h / m.height); g.drawImage(m, x, y, m.width * r, m.height * r); continue; }
    if (p.chart) { const v = p.chart.values || [], max = Math.max(...v, 1), bh = h / v.length; v.forEach((n, k) => { g.fillStyle = S.c[1]; g.fillRect(x, y + k * bh, w * .9 * n / max, bh - 12); g.fillStyle = S.c[0]; g.font = '22px Arial'; g.fillText(`${p.chart.labels[k]}: ${n}`, x + 8, y + k * bh + 8); }); continue; }
    if (p.fill) { g.fillStyle = p.fill; g.fillRect(x, y, w, h); }
    let size = p.size * u / 72, lines;
    do {
      g.font = `${p.bold ? 'bold ' : ''}${size}px Arial`; lines = [];
      for (const para of p.text.split('\n')) { let l = ''; for (const word of para.split(' ')) { if (l && g.measureText(l + ' ' + word).width > w - 14) { lines.push(l); l = word; } else l = l ? l + ' ' + word : word; } lines.push(l); }
      size -= 1;
    } while (lines.length * (size + 1) * 1.2 > h && size > 9);
    g.fillStyle = p.color; lines.forEach((l, k) => g.fillText(l, x + 7, y + (h - lines.length * size * 1.2) / 2 + k * size * 1.2));
  }
  return c;
}
$('#pdf').onclick = async () => {
  const doc = new jspdf.jsPDF({ orientation: 'l', unit: 'in', format: [13.333, 7.5] });
  for (const [i, s] of S.deck.slides.entries()) { if (i) doc.addPage(); doc.addImage((await canvas(s, i)).toDataURL('image/jpeg', .92), 'JPEG', 0, 0, 13.333, 7.5); }
  doc.save('casecraft-deck.pdf');
};
$('#png').onclick = async () => {
  const z = new JSZip();
  for (const [i, s] of S.deck.slides.entries()) z.file(`slide-${i + 1}.png`, (await canvas(s, i)).toDataURL().split(',')[1], { base64: true });
  const a = document.createElement('a'); a.href = URL.createObjectURL(await z.generateAsync({ type: 'blob' })); a.download = 'slides.zip'; a.click();
};
save(); list(); draw(); fill();
