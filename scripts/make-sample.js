// Builds a sample workbook from made-up bills:  npm install && npm run sample
const fs = require('fs');
const ExcelJS = require('exceljs');
const { build } = require('../public/excel.js');
const { ECB, source, DATE } = require('../public/rates.js');

const P = 'Alula (sample)';
const L = (name, kind, rate, base, amount) => ({ name, kind, rate, base, amount });
const raw = [
  ['2026-11-02', 'Saudia', 'Flight', 'Saudi Arabia', 'Riyadh', 'SAR', 1092.5, [L('VAT 15%', 'VAT', 15, 950, 142.5)], 'Yes', '300000XXXX00003', 'Domestic flight RUH-ULH: KSA VAT 15% on valid tax invoice, recoverable for a KSA VAT-registered client'],
  ['2026-11-02', 'Careem', 'Taxi', 'Saudi Arabia', 'AlUla', 'SAR', 86.25, [L('VAT 15%', 'VAT', 15, 75, 11.25)], 'Yes', '310000XXXX00003', 'KSA VAT 15% on tax invoice'],
  ['2026-11-02', 'Habitas AlUla', 'Hotel', 'Saudi Arabia', 'AlUla', 'SAR', 7590, [L('VAT 15%', 'VAT', 15, 6600, 990)], 'Yes', '310000XXXX00003', '3 nights; KSA VAT 15% on valid tax invoice'],
  ['2026-11-03', 'Maraya restaurant', 'Food', 'Saudi Arabia', 'AlUla', 'SAR', 920, [L('VAT 15%', 'VAT', 15, 800, 120)], 'Yes', '310000XXXX00003', 'Client dinner; KSA VAT 15%'],
  ['2026-11-04', 'Maraya concert hall', 'Entertainment', 'Saudi Arabia', 'AlUla', 'SAR', 1150, [L('VAT 15%', 'VAT', 15, 1000, 150)], 'Unclear', '', 'Tickets; check entertainment is allowed under the client contract'],
  ['2026-11-06', 'Emirates', 'Flight', 'United Arab Emirates', 'Dubai', 'AED', 4285, [L('Airport and passenger charges', 'Other levy', null, null, 385)], 'No', '', 'International flight DXB-CDG: zero-rated for VAT; airport charges are not reclaimable'],
  ['2026-11-06', 'Jumeirah Emirates Towers', 'Hotel', 'United Arab Emirates', 'Dubai', 'AED', 2329.78, [L('Municipality fee 7%', 'Municipality fee', 7, 1650, 115.5), L('VAT 5%', 'VAT', 5, 1980, 99), L('Tourism Dirham', 'City/tourism tax', null, null, 40)], 'Yes', '100XXXXXXXX0003', 'UAE VAT 5% plus Dubai municipality fee and Tourism Dirham; service charge counted as expense'],
  ['2026-11-07', 'Dubai Taxi', 'Taxi', 'United Arab Emirates', 'Dubai', 'AED', 74, [L('VAT 5%', 'VAT', 5, null, 3.52)], 'No', '', 'Simplified receipt; UAE VAT 5% estimated from total', true],
  ['2026-11-07', 'Zuma Dubai', 'Food', 'United Arab Emirates', 'Dubai', 'AED', 589.84, [L('Municipality fee 7%', 'Municipality fee', 7, 525, 36.75), L('VAT 5%', 'VAT', 5, 561.75, 28.09)], 'Yes', '100XXXXXXXX0003', 'UAE VAT 5% plus Dubai municipality fee'],
  ['2026-11-09', 'Hôtel du Marais', 'Hotel', 'France', 'Paris', 'EUR', 412.4, [L('TVA 10%', 'VAT', 10, 360, 36), L('Taxe de séjour', 'City/tourism tax', null, null, 16.4)], 'Yes', 'FR00XXXXXXXXX', 'Foreign EU VAT: not claimable in a Saudi return; may qualify for an EU refund claim'],
  ['2026-11-09', 'Uber', 'Taxi', 'France', 'Paris', 'EUR', 38.5, [L('TVA 10%', 'VAT', 10, 35, 3.5)], 'Yes', 'FR00XXXXXXXXX', 'French VAT 10% on passenger transport'],
  ['2026-11-10', 'Le Comptoir', 'Food', 'France', 'Paris', 'EUR', 154, [L('TVA 10%', 'VAT', 10, 140, 14)], 'No', '', 'Restaurant receipt; French VAT 10%'],
  ['2026-11-10', 'Philharmonie de Paris', 'Entertainment', 'France', 'Paris', 'EUR', 211, [L('TVA 5.5%', 'VAT', 5.5, 200, 11)], 'No', '', 'Concert tickets; reduced French VAT 5.5%'],
  ['2026-11-14', 'Taj Mahal Palace', 'Hotel', 'India', 'Mumbai', 'INR', 35400, [L('CGST 9%', 'GST', 9, 30000, 2700), L('SGST 9%', 'GST', 9, 30000, 2700)], 'Yes', '27AAXXXXXXXX1ZX', 'India GST 18% split CGST/SGST; input credit needs a GSTIN on the invoice'],
  ['2026-11-15', 'IndiGo', 'Flight', 'India', 'Mumbai', 'INR', 7350, [L('IGST 5%', 'GST', 5, 6000, 300), L('Airport and user development fees', 'Other levy', null, null, 1050)], 'Yes', '07AAXXXXXXXX1ZX', 'Domestic economy flight: IGST 5%'],
  ['2026-11-15', 'Uber', 'Taxi', 'India', 'Mumbai', 'INR', 640, [L('GST 5%', 'GST', 5, 609.52, 30.48)], 'Yes', '', 'India GST 5% on ride-hailing'],
  ['2026-11-16', 'Grab', 'Taxi', 'Singapore', 'Singapore', 'SGD', 27.25, [L('GST 9%', 'GST', 9, 25, 2.25)], 'Yes', 'M9-XXXXXXX-X', 'Singapore GST 9%'],
  ['2026-11-16', 'Lau Pa Sat', 'Food', 'Singapore', 'Singapore', 'SGD', 18.6, [], 'No', '', 'Hawker receipt, no GST charged']
];
const bills = raw.map(([date, vendor, category, country, city, ccy, total, lines, taxInvoice, taxId, note, est], i) => {
  const tax = Math.round(lines.reduce((s, t) => s + t.amount, 0) * 100) / 100;
  return { id: 'b' + i, project: P, file: `bill-${String(i + 1).padStart(2, '0')}.jpg`, date, vendor, category, country, city, ccy, total, tax, net: Math.round((total - tax) * 100) / 100, lines, taxInvoice, taxId, invoice: `INV-${24000 + i * 37}`, est: !!est, note, rate: ECB[ccy], rateSrc: source(ccy) };
});

build(ExcelJS, P, bills, DATE).then(w => { fs.writeFileSync(w.name, Buffer.from(w.buf)); console.log('Wrote', w.name); });
