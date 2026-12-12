{
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const { CATS } = window.ExpenseExcel;
const { ECB, source, DATE } = window.Rates;
const KINDS = ['VAT', 'GST', 'Sales tax', 'City/tourism tax', 'Municipality fee', 'Other levy'];
const r2 = n => Math.round((+n || 0) * 100) / 100;
const eur = n => '€' + (+n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const uid = () => Math.random().toString(36).slice(2, 10);
const PDFJS = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js', PDFW = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
const KEY = 'expplan.v2', CODE = 'expplan.code';
const store = { get: k => { try { return localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch {} } };

// access code: from a link like https://site/?code=abc, remembered after first visit
const qp = new URLSearchParams(location.search).get('code');
if (qp) { store.set(CODE, qp); history.replaceState(null, '', location.pathname); }
const code = () => store.get(CODE) || '';
function askCode() { $('#gate').hidden = false; $('#code').focus(); }
$('#codeGo').onclick = () => { store.set(CODE, $('#code').value.trim()); $('#gate').hidden = true; errs.length = 0; prog(); };

let S = { projects: ['Alula', 'Villa Hegra', 'Atelier Cos'], bills: [] };
try { const d = JSON.parse(store.get(KEY) || 'null'); if (d && d.projects) S = d; } catch {}
const save = () => store.set(KEY, JSON.stringify(S));
const inEur = (b, v) => b.rate ? v / b.rate : null;

function opts(sel) { return `<option value=""${sel ? '' : ' selected'}>Choose project…</option>` + S.projects.map(p => `<option${p === sel ? ' selected' : ''}>${esc(p)}</option>`).join(''); }
function render() {
  $('#projs').innerHTML = S.projects.map((p, i) => `<span class="chip">${esc(p)}<button data-rm="${i}" aria-label="Remove ${esc(p)}">×</button></span>`).join('');
  const list = [...S.bills].sort((a, b) => (a.date || '').localeCompare(b.date || ''));
  const un = list.filter(b => !b.project).length;
  $('#list').innerHTML = list.length ? (un > 1 ? `<div class="all">${un} bills without a project. Set them all to <select id="setAll">${opts('')}</select></div>` : '') + list.map(b => {
    const t = inEur(b, b.total), x = inEur(b, b.tax);
    const amt = t == null ? `${esc(b.ccy)} ${b.total.toFixed(2)}` : `${eur(t)}${b.tax ? ` incl. ${eur(x)} tax` : ''}`;
    const d = b.date ? new Date(b.date + 'T12:00:00').toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' }) : 'No date';
    return `<div class="bill" data-id="${esc(b.id)}"><div><strong>${esc(b.vendor)}</strong><span class="sub">${esc(d)} · ${esc(b.category)} · ${esc(b.country || '?')} · ${amt}</span></div><select data-p class="${b.project ? '' : 'need'}" aria-label="Project for ${esc(b.vendor)}">${opts(b.project)}</select><button class="x" data-del aria-label="Remove bill">×</button></div>`;
  }).join('') : '<div class="empty">Bills you add will show up here.</div>';
  const ps = S.projects.filter(p => S.bills.some(b => b.project === p));
  $('#dls').innerHTML = ps.length ? ps.map(p => { const n = S.bills.filter(b => b.project === p).length; return `<button data-x="${esc(p)}"><span>${esc(p)} Excel</span><span style="font-weight:500">${n} bill${n > 1 ? 's' : ''}</span></button>`; }).join('') : '<div class="empty">Pick a project for your bills first.</div>';
  $('#msg').textContent = un && ps.length ? `${un} bill${un > 1 ? 's have' : ' has'} no project yet and won't be in any file.` : '';
}
render();

// adding bills
const zone = $('#zone'), fi = $('#file');
zone.onclick = () => fi.click(); zone.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fi.click(); } };
fi.onchange = () => { add([...fi.files]); fi.value = ''; };
zone.ondragover = e => { e.preventDefault(); zone.classList.add('over'); }; zone.ondragleave = () => zone.classList.remove('over');
zone.ondrop = e => { e.preventDefault(); zone.classList.remove('over'); add([...e.dataTransfer.files]); };
const Q = []; let running = 0, done = 0, total = 0; const errs = [];
function add(files) { for (const f of files) { Q.push(f); total++; } prog(); pump(); }
function prog() { $('#prog').textContent = total ? (done < total ? `Reading bill ${Math.min(done + 1, total)} of ${total}…` : `Done. ${total} file${total > 1 ? 's' : ''} read.`) : ''; $('#errs').innerHTML = errs.map(e => `<div>${esc(e)}</div>`).join(''); }
function pump() { while (running < 2 && Q.length) { const f = Q.shift(); running++; work(f).catch(e => errs.push(`${f.name}: ${(e && e.message) || 'could not read'}`)).finally(() => { running--; done++; prog(); pump(); }); } }

const loaded = {};
function loadScript(s) { return loaded[s] || (loaded[s] = new Promise((ok, no) => { const el = document.createElement('script'); el.src = s; el.onload = ok; el.onerror = () => { delete loaded[s]; no(new Error('could not load a helper, check your internet')); }; document.head.appendChild(el); })); }
const toJpeg = cv => new Promise(r => cv.toBlob(r, 'image/jpeg', .85));
const b64 = blob => new Promise((ok, no) => { const fr = new FileReader(); fr.onload = () => ok(String(fr.result).split(',')[1]); fr.onerror = no; fr.readAsDataURL(blob); });
async function pdfRead(file) {
  await loadScript(PDFJS); pdfjsLib.GlobalWorkerOptions.workerSrc = PDFW;
  const doc = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise; const imgs = []; let text = '';
  for (let i = 1; i <= Math.min(doc.numPages, 3); i++) {
    const pg = await doc.getPage(i); text += (await pg.getTextContent()).items.map(x => x.str).join(' ') + '\n';
    const v1 = pg.getViewport({ scale: 1 }), v = pg.getViewport({ scale: Math.min(2.2, 1600 / v1.width) });
    const cv = document.createElement('canvas'); cv.width = v.width; cv.height = v.height; const cx = cv.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height);
    await pg.render({ canvasContext: cx, viewport: v }).promise; imgs.push(await toJpeg(cv));
  }
  return { imgs, text };
}
async function imgJpeg(file) {
  let bm; try { bm = await createImageBitmap(file); } catch { throw new Error("this photo format can't be opened; save it as JPEG and try again"); }
  const k = Math.min(1, 1800 / Math.max(bm.width, bm.height)); const cv = document.createElement('canvas'); cv.width = Math.round(bm.width * k); cv.height = Math.round(bm.height * k);
  cv.getContext('2d').drawImage(bm, 0, 0, cv.width, cv.height); return toJpeg(cv);
}

function norm(b, f) {
  const lines = (Array.isArray(b.tax_lines) ? b.tax_lines : []).map(t => ({ name: String(t.name || t.kind || 'Tax').slice(0, 60), kind: KINDS.includes(t.kind) ? t.kind : 'Other levy', rate: t.rate == null || t.rate === '' || isNaN(+t.rate) ? null : +t.rate, base: t.base == null || isNaN(+t.base) ? null : r2(t.base), amount: r2(t.amount) })).filter(t => t.amount);
  const tax = r2(lines.reduce((s, t) => s + t.amount, 0)), total = r2(b.total), ccy = String(b.currency || '').toUpperCase().slice(0, 3);
  const h = S.projects.find(p => p.toLowerCase() === String(b.project_hint || '').toLowerCase().trim());
  const est = +b.eur_rate > 0 ? +b.eur_rate : null;
  return { id: uid(), file: f.name, project: h || '', date: /^\d{4}-\d{2}-\d{2}$/.test(b.date || '') ? b.date : '', vendor: String(b.vendor || 'Unknown vendor').slice(0, 120), category: CATS.includes(b.category) ? b.category : 'Other', country: String(b.country || ''), city: String(b.city || ''), ccy, total, tax, net: r2(total - tax), lines, taxInvoice: ['Yes', 'No', 'Unclear'].includes(b.tax_invoice) ? b.tax_invoice : 'Unclear', taxId: String(b.supplier_tax_id || ''), billedTo: String(b.billed_to || ''), invoice: String(b.invoice_no || ''), est: !!b.tax_estimated, conf: isNaN(+b.confidence) ? 0 : +b.confidence, note: String(b.finance_note || ''), rate: ECB[ccy] || est, rateSrc: ECB[ccy] ? source(ccy) : est ? 'Estimated by AI, please confirm' : '' };
}

async function work(f) {
  let imgs = [], text = '';
  if (f.type === 'application/pdf' || /\.pdf$/i.test(f.name)) { const r = await pdfRead(f); imgs = r.imgs; text = r.text; } else imgs = [await imgJpeg(f)];
  const r = await fetch('api/extract', { method: 'POST', headers: { 'content-type': 'application/json', 'x-access-code': code() }, body: JSON.stringify({ filename: f.name, text, projects: S.projects, images: await Promise.all(imgs.map(b64)) }) });
  const j = await r.json().catch(() => ({}));
  if (r.status === 401) { askCode(); throw new Error('access code needed, enter it above and add this bill again'); }
  if (!r.ok) throw new Error(j.error || 'the server could not read it');
  const bills = (j.bills || []).map(b => norm(b, f)); if (!bills.length) throw new Error(j.error || 'no bill found');
  S.bills.push(...bills); save(); render();
}

// projects & assignment
$('#addP').onclick = () => { const n = $('#newP').value.trim(); if (n && !S.projects.some(p => p.toLowerCase() === n.toLowerCase())) { S.projects.push(n); save(); render(); } $('#newP').value = ''; };
$('#newP').onkeydown = e => { if (e.key === 'Enter') $('#addP').click(); };
$('#projs').onclick = e => { const b = e.target.closest('[data-rm]'); if (!b) return; const p = S.projects[+b.dataset.rm]; S.projects.splice(+b.dataset.rm, 1); S.bills.forEach(x => { if (x.project === p) x.project = ''; }); save(); render(); };
$('#list').addEventListener('change', e => {
  if (e.target.id === 'setAll') { const v = e.target.value; if (v) S.bills.forEach(b => { if (!b.project) b.project = v; }); save(); render(); return; }
  if (!e.target.matches('[data-p]')) return; const b = S.bills.find(x => x.id === e.target.closest('.bill').dataset.id); b.project = e.target.value; save(); render();
});
$('#list').addEventListener('click', e => { if (!e.target.closest('[data-del]')) return; const id = e.target.closest('.bill').dataset.id; S.bills = S.bills.filter(b => b.id !== id); save(); render(); });
let armed = 0; $('#clear').onclick = () => { const b = $('#clear'); if (!armed) { armed = 1; b.textContent = 'Tap again to remove all bills'; setTimeout(() => { armed = 0; b.textContent = 'Start over'; }, 4000); return; } S.bills = []; errs.length = 0; total = done = 0; armed = 0; b.textContent = 'Start over'; save(); render(); prog(); };

// download
function saveFile(name, buf) {
  const url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 10000);
}
$('#dls').addEventListener('click', async e => {
  const b = e.target.closest('[data-x]'); if (!b) return; b.disabled = true; $('#msg').textContent = 'Making the Excel file…';
  try { const w = await window.ExpenseExcel.build(window.ExcelJS, b.dataset.x, S.bills, DATE); saveFile(w.name, w.buf); $('#msg').textContent = 'Downloaded: ' + w.name; }
  catch (err) { $('#msg').textContent = 'Could not make the file: ' + ((err && err.message) || 'please try again'); }
  b.disabled = false;
});
}
