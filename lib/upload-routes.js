'use strict';

// Module 1 – the "Upload a Receipt" page (Phase 4).
//
// Working BACKWARDS: a receipt already written by hand in the practice's
// receipt book becomes the invoice it settles, plus that invoice's typed
// receipt — exactly the pair the Invoice page makes, with one shared number.
//
//   1. POST /api/upload/scan     – the photo or PDF goes straight into the
//                                  Cash Receipts folder in Google Drive
//   2. POST /api/upload/extract  – the AI reads it. Every field is shown on
//                                  screen and can be corrected
//   3. POST /api/upload/invoice  – the checked fields fill the practice's own
//                                  invoice template; its PDF is shown on screen.
//                                  Nothing is filed yet
//   4. POST /api/upload/save     – the invoice (Word + PDF) goes to the
//                                  Invoices folder, its receipt (Word + PDF)
//                                  and the scan to Cash Receipts, and ONE row
//                                  to the Invoices tab — the same row the
//                                  Invoice page writes, so Module 2 posts it
//                                  the same way: a Sales voucher, then a
//                                  Receipt voucher against it
//
// Dates: the receipt date is read from the scan. The invoice date is that
// date minus RECEIPT_OFFSET_DAYS (3) — the Invoice page's rule run in reverse —
// and can be changed on screen.
//
// The AI only READS. It uses the same GEMINI_API_KEY and models.json list as
// the Petty-cash page.

const fs = require('fs');
const path = require('path');
const { Readable } = require('stream');
const express = require('express');
const JSZip = require('jszip');

const g = require('./google');
const docx = require('./docxtool');
const petty = require('./pettycash-routes');      // the shared AI model list
const invoices = require('./invoice-routes');     // the Invoices tab writer

const router = express.Router();

/* ---------- settings (the same ones the Invoice page uses) ---------- */
const GEMINI_KEY = (process.env.GEMINI_API_KEY || '').trim();
const GEMINI_URL = m => `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(m)}:generateContent`;

const FOLDER_INVOICES = (process.env.DRIVE_FOLDER_INVOICES || '').trim();
const FOLDER_RECEIPTS = (process.env.DRIVE_FOLDER_CASH_RECEIPTS || '').trim();
const TEMPLATE_FILE_ID = (process.env.INVOICE_TEMPLATE_FILE_ID || '').trim();
const LOCAL_TEMPLATE = path.join(__dirname, '..', 'templates', 'invoice-template.docx');
const OFFSET_DAYS = Number(process.env.RECEIPT_OFFSET_DAYS) || 3;

const HAS_GOOGLE = g.authMode() !== 'none';
const DRIVE_READY = HAS_GOOGLE && !!FOLDER_INVOICES && !!FOLDER_RECEIPTS;

const MAX_BYTES = 10 * 1024 * 1024;            // one receipt photo or PDF
const AI_TIMEOUT_MS = 90 * 1000;
const TTL_MS = 2 * 60 * 60 * 1000;             // scans and invoices in progress: 2 hours
const BYTES_CAP = 80 * 1024 * 1024;

/* ---------- helpers ---------- */
const clean = (v, max = 300) => String(v ?? '').replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
const safeName = s => clean(s, 80).replace(/[\\/:*?"<>|]/g, '-').trim();
const pad = n => String(n).padStart(2, '0');
const newId = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
const xmlEsc = s => String(s ?? '').replace(/[&<>"']/g, ch =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[ch]));

// '' -> ''; a valid amount -> Number with 2 dp; anything else -> NaN
function money(v) {
  const s = clean(v, 20).replace(/[,\s$]/g, '');
  if (!s) return '';
  if (!/^\d+(\.\d{1,2})?$/.test(s)) return NaN;
  const n = Math.round(parseFloat(s) * 100) / 100;
  return n <= 9999999.99 ? n : NaN;
}
const fmtMoney = n => n.toLocaleString('en-SG', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

// "28/10/2026", "28-10-2026", "2026-10-28" -> "28-10-2026"; a date that does
// not exist (31-02-2026) -> ''.
function dmy(value) {
  const s = clean(value, 20);
  let d, m, y;
  let hit = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(s);
  if (hit) { d = +hit[1]; m = +hit[2]; y = +hit[3]; }
  else if ((hit = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s))) { y = +hit[1]; m = +hit[2]; d = +hit[3]; }
  else return '';
  const t = new Date(Date.UTC(y, m - 1, d));
  if (t.getUTCFullYear() !== y || t.getUTCMonth() !== m - 1 || t.getUTCDate() !== d) return '';
  return `${pad(d)}-${pad(m)}-${y}`;
}
const daysBetween = (a, b) => Math.round((docx.parseDmy(b) - docx.parseDmy(a)) / 86400000);

function sgtStamp() {
  const p = Object.fromEntries(new Intl.DateTimeFormat('en-GB', {
    timeZone: 'Asia/Singapore', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', hour12: false
  }).formatToParts(new Date()).map(x => [x.type, x.value]));
  return `${p.year}-${p.month}-${p.day} ${p.hour}${p.minute}`;
}

/* ---------- amount in words, the template's way: "SGD Five Thousand Only" ---------- */
const ONES = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten',
  'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
const TENS = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];
function under1000(n) {
  const parts = [];
  if (n >= 100) { parts.push(`${ONES[Math.floor(n / 100)]} Hundred`); n %= 100; }
  if (n >= 20) parts.push(TENS[Math.floor(n / 10)] + (n % 10 ? ` ${ONES[n % 10]}` : ''));
  else if (n > 0) parts.push(ONES[n]);
  return parts.join(' ');
}
function toWords(n) {
  if (n === 0) return 'Zero';
  const out = [];
  for (const [v, name] of [[1e6, 'Million'], [1e3, 'Thousand']]) {
    if (n >= v) { out.push(`${under1000(Math.floor(n / v))} ${name}`); n %= v; }
  }
  if (n) out.push(under1000(n));
  return out.join(' ');
}
function sgdWords(amount) {
  const cents = Math.round(amount * 100);
  const d = Math.floor(cents / 100), c = cents % 100;
  if (!d) return `SGD Cents ${toWords(c)} Only`;
  return `SGD ${toWords(d)}${c ? ` and Cents ${toWords(c)}` : ''} Only`;
}

/* ---------- what kind of file is it? ---------- */
// Judged by the bytes, never by the name the browser sent.
function sniff(buf) {
  if (buf.length < 12) return null;
  if (buf.slice(0, 5).toString('latin1') === '%PDF-') return { mime: 'application/pdf', ext: 'pdf' };
  if (buf[0] === 0xFF && buf[1] === 0xD8 && buf[2] === 0xFF) return { mime: 'image/jpeg', ext: 'jpg' };
  if (buf.slice(0, 8).equals(Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]))) return { mime: 'image/png', ext: 'png' };
  if (buf.slice(0, 4).toString('latin1') === 'RIFF' && buf.slice(8, 12).toString('latin1') === 'WEBP') return { mime: 'image/webp', ext: 'webp' };
  return null;
}
const isHeic = buf => /^ftyp(heic|heix|hevc|mif1|msf1)/.test(buf.slice(4, 12).toString('latin1'));

/* ---------- work in progress, held in memory ---------- */
// scans: the uploaded file, so the AI read does not need it sent twice.
// jobs:  a built invoice waiting for Save, so Save files exactly what was shown.
// A restart loses both; the page then falls back to Drive (scan) or rebuilds
// from the fields it still holds (invoice).
const scans = new Map();
const jobs = new Map();

function sweep() {
  const now = Date.now();
  for (const m of [scans, jobs]) for (const [id, v] of m) if (now - v.at > TTL_MS) m.delete(id);
  let total = 0;
  for (const s of scans.values()) total += s.buffer.length;
  for (const s of [...scans.values()].sort((a, b) => a.at - b.at)) {
    if (total <= BYTES_CAP) break;
    total -= s.buffer.length;
    scans.delete(s.id);
  }
}

/* ---------- Drive ---------- */
const folderUrl = id => `https://drive.google.com/drive/folders/${id}`;

function driveError(err) {
  const m = String((err && err.message) || err);
  if (/permission|forbidden|insufficient/i.test(m)) return 'a Drive folder is not shared with this app as Editor';
  if (/not found/i.test(m)) return 'check DRIVE_FOLDER_INVOICES and DRIVE_FOLDER_CASH_RECEIPTS on Render';
  if (/quota/i.test(m)) return 'Google Drive storage is full';
  return clean(m, 160);
}

// Word -> PDF through Google Docs, the same conversion the Invoice page uses,
// but the PDF comes back as bytes for the screen instead of being filed.
async function docxToPdfBytes(buffer, name) {
  const drive = g.getDrive();
  let tempId = null;
  try {
    const temp = await drive.files.create({
      requestBody: { name: `~preview ${name}`, mimeType: g.GDOC_MIME, parents: [FOLDER_INVOICES] },
      media: { mimeType: g.DOCX_MIME, body: Readable.from(buffer) },
      fields: 'id', supportsAllDrives: true
    });
    tempId = temp.data.id;
    const pdf = await drive.files.export({ fileId: tempId, mimeType: g.PDF_MIME }, { responseType: 'arraybuffer' });
    return Buffer.from(pdf.data);
  } finally {
    if (tempId) {
      try { await drive.files.delete({ fileId: tempId, supportsAllDrives: true }); }
      catch (e) { console.error('Upload a Receipt: could not remove the preview Google Doc:', e.message); }
    }
  }
}

/* ---------- the practice's invoice template ---------- */
let templateCache = null;

// Drive first (the practice can update the template without a redeploy),
// then the copy in the repo — the same order as the Invoice page.
async function loadTemplate() {
  if (templateCache) return templateCache;
  if (TEMPLATE_FILE_ID && HAS_GOOGLE) {
    try { templateCache = await g.downloadDoc(TEMPLATE_FILE_ID); return templateCache; }
    catch (err) { console.error('Upload a Receipt: template not readable from Drive, using the bundled copy:', err.message); }
  }
  templateCache = fs.readFileSync(LOCAL_TEMPLATE);
  return templateCache;
}

// Every sample value in the template, exactly as it sits in word/document.xml,
// and what replaces it. Each must be found the stated number of times: if the
// template is ever edited and a sample value moves, the invoice is REFUSED
// with the name of the missing piece, rather than going out with the sample
// client's name still on it.
const T = s => `<w:t xml:space="preserve">${xmlEsc(s)}</w:t>`;
const ADDR_GAP = '                 ';           // the template's own spacing before the address
const ATT_SAMPLE = '<w:t>CLARENCE ANTHONY</w:t><w:br/><w:t xml:space="preserve">                   RAMACHANDRAN</w:t>';
const ADDR_SAMPLE = `<w:t xml:space="preserve">${ADDR_GAP}156 Rivervale Crescent #02-148</w:t><w:br/><w:t xml:space="preserve">${ADDR_GAP}SINGAPORE 540156</w:t>`;

function placements(f) {
  const addr = [f.address1, f.address2].filter(Boolean);
  return [
    ['client (To)', '<w:t>CLARENCE ANTHONY RAMACHANDRAN</w:t>', 1, T(f.client)],
    // Each address line on a line of its own under the name, indented to match.
    ['address', ADDR_SAMPLE, 1, addr.length ? addr.map(a => '<w:br/>' + T(ADDR_GAP + a)).join('') : T('')],
    ['Att', ATT_SAMPLE, 1, T(f.att)],
    ['Re', '<w:t>CASE FC/S 1/2020 and FC/SUM 2574/2022</w:t>', 1, T(f.re)],
    ['Ref', '<w:t xml:space="preserve">            :    FC/SUM 2575/2022</w:t>', 1, T(`            :    ${f.ref}`)],
    ['payment description', '<w:t>Being Our Legal cost and Disbursements and Incidentals</w:t><w:br/><w:t>for FC/S 1/2020 and summons FC/SUM 2574/2022.</w:t>', 1, T(f.description)],
    ['legal cost', 'S$3,800.00', 1, xmlEsc(`S$${fmtMoney(f.legal)}`)],
    ['disbursements', 'S$1,200.00', 1, xmlEsc(`S$${fmtMoney(f.disb)}`)],
    ['sub-total and total', 'S$5,000.00', 2, xmlEsc(`S$${fmtMoney(f.total)}`)],
    ['amount in words', '<w:t xml:space="preserve">SGD Five Thousand Only       </w:t>', 1, T(sgdWords(f.total))]
  ];
}

async function fillInvoice(f) {
  // Serial, the two dates and the sample watermark: the Invoice page's own code.
  const stamped = await docx.buildInvoice(await loadTemplate(), { slNo: f.invoiceNo, issueDate: f.invoiceDate, dueDate: f.invoiceDate });
  const zip = await JSZip.loadAsync(stamped);
  let xml = await zip.file('word/document.xml').async('string');
  for (const [what, sample, times, rep] of placements(f)) {
    const found = xml.split(sample).length - 1;
    if (found !== times) {
      throw new Error(`The invoice template has changed: its sample ${what} could not be found, so the invoice was not made. The template needs updating in lib/upload-routes.js.`);
    }
    xml = xml.split(sample).join(rep);
  }
  zip.file('word/document.xml', xml);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/* ---------- the AI read ---------- */
const PROMPT = [
  'You are reading ONE receipt from a Singapore law practice\'s receipt book. It is a photo or scan;',
  'the printed form is filled in by hand. It may carry a rubber stamp, a logo and a signature.',
  '',
  'Return JSON only:',
  '- receiptNo: the number written after "No.", exactly as written, e.g. "ORG-0083-26".',
  '- date: the date written on the receipt, as dd-mm-yyyy. Singapore writes dates day first: 28/10/2026 is 28 October 2026.',
  '- receivedFrom: the name written after "Received from", exactly as written, including titles such as Mr, Mdm, (Mdm).',
  '- amount: the amount in FIGURES (usually in a box beside a $ sign), as a number, e.g. 2000.00.',
  '- amountWords: the amount in words exactly as written after "the sum of", e.g. "Two thousand only". "" if none.',
  '- amountFromWords: the number those words state, e.g. 2000. 0 if there are no words.',
  '- paymentFor: the text written after "in payment of", exactly as written.',
  '- paymentMode: how the money was paid, as a short phrase. Printed words that are STRUCK THROUGH do not apply.',
  '  Use what is written or ticked, e.g. "Cash", "Cheque", "PayNow", "From client A/C".',
  '- chequeNo: the cheque number if one is written, else "".',
  '- confidence: "high" if every field above is clear, "medium" if some are unclear, "low" if the amount or name is uncertain.',
  '',
  'Read only what is on the page. Never invent a name, number, amount or date. A field that cannot be read is "" (or 0).'
].join('\n');

const SCHEMA = {
  type: 'OBJECT',
  properties: {
    receiptNo: { type: 'STRING' },
    date: { type: 'STRING' },
    receivedFrom: { type: 'STRING' },
    amount: { type: 'NUMBER' },
    amountWords: { type: 'STRING' },
    amountFromWords: { type: 'NUMBER' },
    paymentFor: { type: 'STRING' },
    paymentMode: { type: 'STRING' },
    chequeNo: { type: 'STRING' },
    confidence: { type: 'STRING', enum: ['high', 'medium', 'low'] }
  },
  required: ['receiptNo', 'date', 'receivedFrom', 'amount', 'paymentFor', 'confidence']
};

const RETIRED = /no longer available|not found|does not exist|unsupported model|is not supported for|deprecat/i;
let active = null;

function modelList() {
  try { const m = petty.status().models; if (m && m.length) return m; } catch (_) {}
  return ['gemini-3.8-flash', 'gemini-3.7-flash'];
}

async function askModel(model, mime, base64) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), AI_TIMEOUT_MS);
  let res;
  try {
    res = await fetch(GEMINI_URL(model), {
      method: 'POST',
      signal: controller.signal,
      headers: { 'Content-Type': 'application/json', 'x-goog-api-key': GEMINI_KEY },
      body: JSON.stringify({
        contents: [{ role: 'user', parts: [{ inline_data: { mime_type: mime, data: base64 } }, { text: PROMPT }] }],
        generationConfig: { temperature: 0, responseMimeType: 'application/json', responseSchema: SCHEMA }
      })
    });
  } catch (err) {
    throw new Error(err.name === 'AbortError'
      ? 'The AI took too long to read the receipt. Press "Read again", or type the fields in by hand.'
      : `The AI service could not be reached: ${clean(err.message, 120)}`);
  } finally {
    clearTimeout(timer);
  }

  const raw = await res.text();
  if (!res.ok) {
    let why = clean(raw, 300);
    try { why = clean(JSON.parse(raw).error.message, 300); } catch (_) {}
    if (res.status === 404 || (res.status === 400 && RETIRED.test(why))) {
      const gone = new Error(why); gone.retired = true; throw gone;
    }
    if (res.status === 400 && /API key/i.test(why)) why = 'the AI key was refused — check GEMINI_API_KEY on Render';
    if (res.status === 429) why = 'the AI quota for this key is used up for now';
    if (res.status === 403) why = 'this key is not allowed to use the Gemini API';
    throw new Error(`The AI could not read the receipt (${clean(why, 200)}).`);
  }

  try {
    const body = JSON.parse(raw);
    const text = (((body.candidates || [])[0] || {}).content || {}).parts?.map(p => p.text).filter(Boolean).join('') || '';
    return JSON.parse(text);
  } catch (_) {
    throw new Error('The AI reply could not be understood. Type the fields in by hand.');
  }
}

// Same rule as Petty-cash: a retired model is stepped over, any other failure
// stops at once.
async function readReceipt(mime, base64) {
  if (!GEMINI_KEY) throw new Error('No AI key is set on the server (GEMINI_API_KEY). Type the fields in by hand.');
  const order = [active, ...modelList()].filter((m, i, a) => m && a.indexOf(m) === i);
  const skipped = [];
  for (const model of order) {
    try {
      const parsed = await askModel(model, mime, base64);
      active = model;
      return { fields: tidyAi(parsed), model };
    } catch (err) {
      if (!err.retired) throw err;
      console.error(`Upload a Receipt: AI model ${model} is retired: ${err.message}`);
      skipped.push(model);
      if (active === model) active = null;
    }
  }
  throw new Error(`None of the AI models in models.json answered (${skipped.join(', ')}). Update models.json, or type the fields in by hand.`);
}

// What the AI returned, made safe for the form. Anything doubtful is left
// blank rather than guessed, and a mismatch between the amount in words and
// the amount in figures is reported, never quietly resolved.
function tidyAi(p) {
  const num = v => { const n = Number(v); return Number.isFinite(n) && n > 0 ? Math.round(n * 100) / 100 : ''; };
  const f = {
    receiptNo: clean(p.receiptNo, 40),
    receiptDate: dmy(p.date),
    receivedFrom: clean(p.receivedFrom, 120),
    amount: num(p.amount),
    amountWords: clean(p.amountWords, 200),
    paymentFor: clean(p.paymentFor, 300),
    paymentMode: clean(p.paymentMode, 60),
    chequeNo: clean(p.chequeNo, 40),
    confidence: ['high', 'medium', 'low'].includes(p.confidence) ? p.confidence : 'low'
  };
  const fromWords = num(p.amountFromWords);
  const checks = [];
  if (f.amount !== '' && fromWords !== '' && Math.abs(f.amount - fromWords) >= 0.005) {
    checks.push(`The amount in words on the receipt ("${f.amountWords}") says S$ ${fmtMoney(fromWords)}, but the figures say S$ ${fmtMoney(f.amount)}. Check the scan and correct the Total.`);
  }
  if (p.date && !f.receiptDate) checks.push(`The date could not be read as a real date ("${clean(p.date, 20)}"). Please enter it.`);
  return { ...f, checks };
}

/* ---------- the fields, as the clerk left them ---------- */
function readFields(body) {
  const f = (body && body.fields) || {};
  const out = {
    invoiceNo: clean(f.invoiceNo, 40),
    receiptDate: dmy(f.receiptDate),
    invoiceDate: dmy(f.invoiceDate),
    client: clean(f.client, 120),
    address1: clean(f.address1, 80),
    address2: clean(f.address2, 80),
    att: clean(f.att, 120),
    re: clean(f.re, 160),
    ref: clean(f.ref, 80),
    description: clean(f.description, 300),
    total: money(f.total),
    disb: money(f.disb),
    remarks: clean(f.remarks, 200)
  };
  if (out.disb === '') out.disb = 0;
  if (!out.att) out.att = out.client;

  const errors = [];
  if (!out.invoiceNo) errors.push('Invoice / Receipt No');
  if (!out.receiptDate) errors.push('Receipt Date');
  if (!out.invoiceDate) errors.push('Invoice Date');
  if (out.receiptDate && out.invoiceDate && daysBetween(out.invoiceDate, out.receiptDate) < 0) {
    errors.push('Invoice Date must not be after the Receipt Date');
  }
  if (!out.client) errors.push('To (client)');
  if (!out.re) errors.push('Re');
  if (!out.description) errors.push('Payment description');
  if (out.total === '' || Number.isNaN(out.total) || out.total <= 0) errors.push('Total (numbers only, e.g. 2000.00)');
  if (Number.isNaN(out.disb)) errors.push('Disbursements (numbers only)');
  else if (typeof out.total === 'number' && out.disb > out.total) errors.push('Disbursements cannot be more than the Total');
  out.legal = typeof out.total === 'number' && typeof out.disb === 'number'
    ? Math.round((out.total - out.disb) * 100) / 100 : 0;
  return { fields: out, errors };
}

/* ================= routes ================= */

router.get('/config', (_req, res) => {
  res.json({
    ok: true,
    ai: !!GEMINI_KEY,
    model: GEMINI_KEY ? (active || modelList()[0]) : null,
    drive: DRIVE_READY,
    sheet: !invoices.DRY_RUN && invoices.status().sheetConfigured,
    offsetDays: OFFSET_DAYS,
    maxBytes: MAX_BYTES
  });
});

// 1. The scan, as raw bytes (not base64), straight into Cash Receipts.
const rawBody = express.raw({ type: () => true, limit: MAX_BYTES });
router.post('/scan', (req, res, next) => rawBody(req, res, err => {
  if (err) return res.status(413).json({ ok: false, error: 'That file is larger than 10 MB. Please take the photo at a lower resolution.' });
  next();
}), async (req, res) => {
  const buf = Buffer.isBuffer(req.body) ? req.body : Buffer.alloc(0);
  let name = 'receipt';
  try { name = clean(decodeURIComponent(String(req.get('x-file-name') || '')), 120) || name; } catch (_) {}

  if (!buf.length) return res.status(400).json({ ok: false, error: 'That file came through empty. Please try again.' });
  const kind = sniff(buf);
  if (!kind) {
    return res.status(400).json({
      ok: false,
      error: isHeic(buf)
        ? 'That is an iPhone HEIC photo. Please send it as JPG (on the iPhone: Settings › Camera › Formats › Most Compatible).'
        : 'Only PDF, JPG, PNG or WEBP files can be used.'
    });
  }

  sweep();
  const scan = { id: newId(), at: Date.now(), name, mime: kind.mime, ext: kind.ext, buffer: buf, driveId: null, url: null };
  scans.set(scan.id, scan);

  let warning = null;
  if (DRIVE_READY) {
    try {
      const stem = safeName(name.replace(/\.[a-z0-9]{2,5}$/i, '')) || 'receipt';
      const up = await g.uploadFile(buf, `Scan ${sgtStamp()} - ${stem}.${kind.ext}`, FOLDER_RECEIPTS, kind.mime);
      scan.driveId = up.id;
      scan.url = up.url;
    } catch (err) {
      console.error('Upload a Receipt: Drive upload failed:', err.message);
      warning = `The scan could not be filed in Google Drive yet (${driveError(err)}). It will be tried again on Save.`;
    }
  } else {
    warning = 'Google Drive is not set up on this server, so the scan was not filed.';
  }

  console.log(`Upload a Receipt: scan ${name} (${kind.mime}, ${buf.length} bytes) ${scan.driveId ? 'filed' : 'NOT filed'}`);
  res.json({ ok: true, scanId: scan.id, driveId: scan.driveId, url: scan.url, name, mime: kind.mime, ext: kind.ext, warning });
});

// 2. The AI reads the scan.
router.post('/extract', async (req, res) => {
  const body = req.body || {};
  try {
    let scan = scans.get(clean(body.scanId, 40));
    if (!scan && DRIVE_READY && /^[\w-]{10,100}$/.test(String(body.driveId || ''))) {
      // The server restarted since the upload: fetch the scan back from Drive.
      const buf = await g.downloadFile(body.driveId);
      const kind = sniff(buf);
      if (!kind) throw new Error('The scan in Google Drive is not a PDF or a picture.');
      scan = { id: newId(), at: Date.now(), name: 'receipt', mime: kind.mime, ext: kind.ext, buffer: buf, driveId: body.driveId, url: g.viewUrl(body.driveId) };
      scans.set(scan.id, scan);
    }
    if (!scan) throw new Error('The scan is no longer held on the server. Please upload it again.');
    scan.at = Date.now();

    const { fields, model } = await readReceipt(scan.mime, scan.buffer.toString('base64'));
    if (!fields.receiptNo && !fields.receivedFrom && fields.amount === '') {
      throw new Error('Nothing readable was found on that page. Check the photo, or type the fields in by hand.');
    }
    res.json({ ok: true, scanId: scan.id, fields, model });
  } catch (err) {
    console.error('Upload a Receipt: AI read failed:', err.message);
    res.status(400).json({ ok: false, error: clean(err.message, 300) });
  }
});

// 3. The checked fields fill the invoice template; its PDF comes back for the
//    screen. Nothing is filed.
router.post('/invoice', async (req, res) => {
  const { fields, errors } = readFields(req.body);
  if (errors.length) return res.status(400).json({ ok: false, error: `Please check: ${errors.join(', ')}` });
  if (!HAS_GOOGLE || !FOLDER_INVOICES) {
    return res.status(503).json({ ok: false, error: 'The invoice PDF is made through Google Drive, which is not set up on this server.' });
  }
  try {
    sweep();
    const invoiceDocx = await fillInvoice(fields);
    const invoicePdf = await docxToPdfBytes(invoiceDocx, `Invoice ${safeName(fields.invoiceNo)}`);
    const job = { id: newId(), at: Date.now(), fields, invoiceDocx, invoicePdf, filed: null, row: null };
    jobs.set(job.id, job);
    res.set({
      'Content-Type': 'application/pdf',
      'Content-Disposition': `inline; filename="Invoice ${safeName(fields.invoiceNo).replace(/"/g, '')}.pdf"`,
      'X-Job-Id': job.id,
      'Cache-Control': 'no-store'
    });
    res.send(invoicePdf);
  } catch (err) {
    console.error('Upload a Receipt: invoice failed:', err.message);
    res.status(500).json({ ok: false, error: `The invoice could not be made: ${clean(err.message, 240)}` });
  }
});

// 4. File everything, then write the row. Drive first: a row in the sheet is
//    what Module 2 posts to Tally, so it is written last, once the documents
//    it links to exist. Pressing Save again after a failure carries on from
//    where it stopped; it never files twice or writes a second row.
router.post('/save', async (req, res) => {
  const body = req.body || {};
  const { fields, errors } = readFields(body);
  if (errors.length) return res.status(400).json({ ok: false, error: `Please check: ${errors.join(', ')}` });
  if (!DRIVE_READY) {
    return res.status(503).json({ ok: false, error: 'Nothing was filed: DRIVE_FOLDER_INVOICES or DRIVE_FOLDER_CASH_RECEIPTS is not set on Render.' });
  }

  sweep();
  let job = jobs.get(clean(body.jobId, 40));
  // The fields must be the ones that were shown. If the page sends different
  // ones, or the server restarted, the invoice is built again from these.
  if (!job || JSON.stringify(job.fields) !== JSON.stringify(fields)) {
    try {
      const invoiceDocx = await fillInvoice(fields);
      job = { id: newId(), at: Date.now(), fields, invoiceDocx, invoicePdf: null, filed: null, row: null };
      jobs.set(job.id, job);
    } catch (err) {
      return res.status(500).json({ ok: false, error: `The invoice could not be made: ${clean(err.message, 240)}` });
    }
  }
  job.at = Date.now();
  if (job.row) return res.json({ ok: true, jobId: job.id, ...job.filed, row: job.row, already: true });

  const f = fields;
  const no = safeName(f.invoiceNo);
  const warnings = [];

  try {
    if (!job.filed) {
      // Invoice: Word + PDF in Invoices
      const invDoc = await g.uploadFile(job.invoiceDocx, `Invoice ${no}.docx`, FOLDER_INVOICES);
      let invoiceUrl;
      if (job.invoicePdf) {
        invoiceUrl = (await g.uploadFile(job.invoicePdf, `Invoice ${no}.pdf`, FOLDER_INVOICES, g.PDF_MIME)).url;
      } else {
        const pdf = await g.docxToPdf(job.invoiceDocx, `Invoice ${no}`, FOLDER_INVOICES);
        invoiceUrl = pdf.ok ? pdf.url : invDoc.url;
        if (!pdf.ok) warnings.push(`Invoice filed as Word only: ${clean(pdf.error, 100)}`);
      }

      // Its receipt: the Invoice page's own conversion, moved on to the
      // receipt date. Word + PDF in Cash Receipts.
      const made = await docx.invoiceToReceipt(job.invoiceDocx, daysBetween(f.invoiceDate, f.receiptDate));
      const rctDoc = await g.uploadFile(made.buffer, `Receipt ${no}.docx`, FOLDER_RECEIPTS);
      const rctPdf = await g.docxToPdf(made.buffer, `Receipt ${no}`, FOLDER_RECEIPTS);
      const receiptUrl = rctPdf.ok ? rctPdf.url : rctDoc.url;
      if (!rctPdf.ok) warnings.push(`Receipt filed as Word only: ${clean(rctPdf.error, 100)}`);

      // The scan: renamed to sit beside its receipt — or filed now, if the
      // upload to Drive failed earlier.
      let scanUrl = null;
      const held = scans.get(clean(body.scanId, 40));
      const driveId = /^[\w-]{10,100}$/.test(String(body.driveId || '')) ? body.driveId : (held && held.driveId);
      const ext = (held && held.ext) || clean(body.ext, 5).replace(/[^a-z]/gi, '') || 'jpg';
      const scanName = `Receipt ${no} - original scan.${ext}`;
      try {
        if (driveId) {
          const drive = g.getDrive();
          const meta = await drive.files.get({ fileId: driveId, fields: 'id,parents,webViewLink', supportsAllDrives: true });
          // Only a file in the Cash Receipts folder is ever renamed.
          if ((meta.data.parents || []).includes(FOLDER_RECEIPTS)) {
            await drive.files.update({ fileId: driveId, requestBody: { name: scanName }, supportsAllDrives: true });
          }
          scanUrl = meta.data.webViewLink || g.viewUrl(driveId);
        } else if (held) {
          scanUrl = (await g.uploadFile(held.buffer, scanName, FOLDER_RECEIPTS, held.mime)).url;
        } else {
          warnings.push('The scan was not in Google Drive and is no longer held, so it was not filed.');
        }
      } catch (err) {
        warnings.push(`The scan could not be renamed (${driveError(err)}).`);
      }

      job.filed = { invoiceUrl, receiptUrl, scanUrl, invoicesFolder: folderUrl(FOLDER_INVOICES), receiptsFolder: folderUrl(FOLDER_RECEIPTS) };
    }

    // The row: the Invoice page's own writer, so the two pages' rows are
    // identical and Module 2 cannot tell them apart.
    const row = await invoices.appendPair({
      slNo: f.invoiceNo,
      date: f.invoiceDate,
      receiptDate: f.receiptDate,
      client: f.client,
      description: clean(f.re, 160),
      total: f.total,
      remarks: f.remarks,
      invoiceUrl: job.filed.invoiceUrl,
      receiptUrl: job.filed.receiptUrl
    });
    job.row = row || 'dry-run';

    console.log(`Upload a Receipt: ${no} filed, Invoices row ${job.row}`);
    res.json({ ok: true, jobId: job.id, ...job.filed, row: job.row, warning: warnings.length ? warnings.join(' ') : null });
  } catch (err) {
    console.error('Upload a Receipt: save failed:', err.message);
    const part = job.filed ? 'The documents are filed, but the sheet row could not be written' : 'The documents could not be filed';
    res.status(502).json({ ok: false, jobId: job.id, error: `${part} (${driveError(err)}). Press Save again — nothing will be filed twice.` });
  }
});

function status() {
  return { ai: !!GEMINI_KEY, model: GEMINI_KEY ? (active || modelList()[0]) : null, drive: DRIVE_READY };
}

module.exports = { router, status, fillInvoice, tidyAi, readFields, sgdWords, dmy, sniff };
