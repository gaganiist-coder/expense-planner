// Reads bills with the Anthropic API. The API key stays on the server.
const KINDS = ['VAT', 'GST', 'Sales tax', 'City/tourism tax', 'Municipality fee', 'Other levy'];
const MAX_IMAGES = 4, MAX_IMAGE_B64 = 3_000_000, MAX_TEXT = 20000;

function fail(status, message) { const e = new Error(message); e.status = status; return e; }

function clean(body) {
  if (!body || typeof body !== 'object') throw fail(400, 'Bad request');
  const images = Array.isArray(body.images) ? body.images : [];
  if (images.length > MAX_IMAGES) throw fail(400, 'Too many pages in one file');
  for (const im of images) if (typeof im !== 'string' || im.length > MAX_IMAGE_B64 || !/^[A-Za-z0-9+/=]+$/.test(im)) throw fail(400, 'Bad image');
  const text = typeof body.text === 'string' ? body.text.slice(0, MAX_TEXT) : '';
  if (!images.length && !text.trim()) throw fail(400, 'Nothing to read');
  const projects = (Array.isArray(body.projects) ? body.projects : []).filter(p => typeof p === 'string').slice(0, 50).map(p => p.slice(0, 80));
  const filename = typeof body.filename === 'string' ? body.filename.slice(0, 200) : 'bill';
  return { images, text, projects, filename };
}

function prompt({ filename, text, projects, n }) {
  return `You extract data from travel and business expense bills (EU, Middle East, Asia; any language).
Projects: ${projects.join(', ') || '(none)'}.
File: ${filename}. ${n ? `${n} image(s) attached.` : ''}
${text ? `Text from the file (may be partial):\n"""\n${text}\n"""` : ''}
Return ONLY JSON: {"bills":[{...}],"error":""}. One object per separate bill or receipt (a photo may show several). Fields:
"vendor","invoice_no","date" (YYYY-MM-DD),"country" (English),"city",
"category": Hotel|Taxi|Flight|Food|Entertainment|Other (ride-hailing, car hire, transfers = Taxi; hotel folio extras stay in the Hotel bill),
"currency": ISO 4217 code of the amounts,
"total": final amount charged incl. all taxes and fees,
"tax_lines": government taxes/levies only, each {"name" as printed,"kind": one of ${KINDS.map(k => `"${k}"`).join(', ')},"rate": percent or null,"base": taxable amount or null,"amount"}. India CGST/SGST/IGST are separate GST lines. Airline taxes and airport charges are "Other levy". Service charge and tips are NOT tax.
"tax_estimated": true only if the total includes VAT/GST the bill doesn't show and you computed it from the country's standard rate (then add that line to tax_lines),
"tax_invoice": "Yes" if a proper tax invoice (supplier VAT/GST/TRN number and invoice number shown), else "No" or "Unclear",
"supplier_tax_id","billed_to",
"project_hint": exactly one project name ONLY if the bill is addressed to it or names it as company/project, else "",
"finance_note": one short line on the tax treatment for a finance team,
"eur_rate": your best estimate of units of this currency per 1 EUR around the bill date,
"confidence": 0 to 1 for the amounts.
Numbers as plain numbers. If nothing readable: {"bills":[],"error":"reason"}.`;
}

async function extract(body) {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) throw fail(500, 'The server has no ANTHROPIC_API_KEY set');
  const b = clean(body);
  const content = [
    ...b.images.map(data => ({ type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data } })),
    { type: 'text', text: prompt({ ...b, n: b.images.length }) }
  ];
  const r = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    body: JSON.stringify({ model: process.env.ANTHROPIC_MODEL || 'claude-sonnet-5-5', max_tokens: 4000, messages: [{ role: 'user', content }] })
  });
  if (!r.ok) {
    const detail = (await r.text()).slice(0, 300);
    console.error('Anthropic API error', r.status, detail);
    throw fail(r.status === 429 ? 429 : 502, r.status === 429 ? 'Busy, try again in a minute' : 'The AI service could not read this bill');
  }
  const j = await r.json();
  const out = (j.content || []).filter(c => c.type === 'text').map(c => c.text).join('');
  const a = out.indexOf('{'), z = out.lastIndexOf('}');
  if (a < 0 || z < a) throw fail(502, 'No bill found');
  try { return JSON.parse(out.slice(a, z + 1)); } catch { throw fail(502, 'Could not understand the result, try again'); }
}

function allowed(headers) {
  const need = process.env.ACCESS_CODE;
  return !need || headers['x-access-code'] === need;
}

async function handle(method, headers, body) {
  if (method !== 'POST') return [405, { error: 'POST only' }];
  if (!allowed(headers)) return [401, { error: 'Access code needed' }];
  try { return [200, await extract(body)]; }
  catch (e) { return [e.status || 500, { error: e.status ? e.message : 'Server error' }]; }
}

module.exports = { handle, extract };
