// server.js – Node.js/Express-Server für Brevo-Versand (PDF an Kunde, Excel an Jochen)
const express = require('express');
const cors = require('cors');
const PDFDocument = require('pdfkit');
const XLSX = require('xlsx');
require('dotenv').config(); // liest .env
const fs = require('fs/promises');
const app = express();
app.use(cors()); // in Produktion: cors({ origin: 'https://deine-domain.tld' })
app.use(express.json({ limit: '10mb' }));

const BREVO_ENDPOINT = 'https://api.brevo.com/v3/smtp/email';

// Hilfsfunktion: Formular + Entscheidungsbaum in flache Record-Struktur (Excel: Zeile 1 Keys, Zeile 2 Values)
function flattenAllToRecord(form = {}, answers = {}, result = {}) {
  const base = { ...form };
  delete base.consumptions;
  const rec = { ...base };

  (form.consumptions || []).forEach((c = {}, idx) => {
    const n = idx + 1;
    rec[`consumptions_${n}_periodStart`] = c.periodStart || '';
    rec[`consumptions_${n}_periodEnd`]   = c.periodEnd   || '';
    rec[`consumptions_${n}_energyType`]  = c.energyType  || '';
    rec[`consumptions_${n}_amount`]      = c.amount      || '';
    rec[`consumptions_${n}_unit`]        = c.unit        || '';
    rec[`consumptions_${n}_notes`]       = c.notes       || '';
  });

  Object.keys(answers || {}).forEach((k) => {
    rec[`decision_${k}`] = String(answers[k]);
  });

  if (result) {
    rec['decision_eligible'] = String(!!result.eligible);
    rec['decision_reason']   = result.reason || '';
  }
  return rec;
}
async function loadLogoBuffer() {
  try {
    if (process.env.LOGO_PATH) {
      return await fs.readFile(process.env.LOGO_PATH);
    }
    if (process.env.LOGO_URL) {
      const r = await fetch(process.env.LOGO_URL);
      if (!r.ok) throw new Error(`Logo URL ${r.status}`);
      return Buffer.from(await r.arrayBuffer());
    }
  } catch (e) {
    console.warn('[PDF] Logo konnte nicht geladen werden:', e.message);
  }
  return undefined;
}
// PDF-Erzeugung (Bestätigung für Kund*in)
// >>> REPLACEMENT START: makePdfBuffer <<<
async function makePdfBuffer({ form = {}, result = {} }) {
  // Logo laden (setzt voraus, dass du Schritt 2.3.2 "loadLogoBuffer" bereits eingefügt hast
  // und in der .env LOGO_PATH oder LOGO_URL gesetzt ist)
  const logoBuf = await loadLogoBuffer();
  console.log('[PDF] Logo geladen:', !!logoBuf, 'Bytes:', logoBuf ? logoBuf.length : 0);
  return new Promise((resolve, reject) => {
    const doc = new PDFDocument({ size: 'A4', margin: 48 });
    const chunks = [];
    doc.on('data', (c) => chunks.push(c));
    doc.on('end', () => resolve(Buffer.concat(chunks)));
    doc.on('error', reject);

    // --- Kopf: Logo + Firmenadresse ---
    if (logoBuf) {
      doc.image(logoBuf, { fit: [160, 50] }); // Logo oben links
    }
    doc.moveDown(logoBuf ? 0.2 : 0.8);
    doc.fontSize(10).text('VENTATIO GmbH · Kirchstr. 23 · 40789 Monheim', { align: 'left' });
    doc.moveTo(48, doc.y + 6).lineTo(547, doc.y + 6).stroke(); // Trennlinie
    doc.moveDown();

    // --- Titel + Datum ---
    doc.fontSize(16).text('Bestätigung Ihrer Angaben – Energieverbrauchsausweis');
    doc.moveDown(0.5).fontSize(10).text(`Datum: ${new Date().toLocaleDateString('de-DE')}`);

    const show = (v) => (v === 0 || v === false ? String(v) : (v ?? '—'));
    const kv = (k, v) => doc.fontSize(10).text(`${k}: ${show(v)}`);

    // --- Inhalte ---
    doc.moveDown().fontSize(12).text('Objektdaten');
    kv('Straße', form.street);
    kv('PLZ', form.zip);
    kv('Ort', form.city);
    kv('Bundesland', form.bundesland);
    kv('Gebäudetyp', form.buildingType);
    kv('Wohneinheiten', form.units);
    kv('Beheizte Fläche', form.heatedArea);
    kv('Baujahr', form.yearBuilt);

    doc.moveDown().fontSize(12).text('Anlagentechnik');
    kv('Heizungssystem', form.heatingSystem);
    kv('Energieträger', form.energyCarrier);
    kv('Zentrale WW', form.dhwCentral ? 'Ja' : 'Nein');

    doc.moveDown().fontSize(12).text('Verbräuche (3 Jahre)');
    (form.consumptions || []).forEach((c = {}, i) => {
      doc.fontSize(10).text(
        `${i + 1}. ${show(c.periodStart)} – ${show(c.periodEnd)} | ${show(c.energyType)} | ${show(c.amount)} ${show(c.unit)}${c.notes ? ' | ' + c.notes : ''}`
      );
    });

    doc.moveDown().fontSize(12).text('Kontakt & Rechnung');
    kv('Name', form.ownerName);
    kv('E-Mail', form.ownerEmail);
    kv('Telefon', form.ownerPhone);
    kv('Rechnung – Name/Firma', form.billingName);
    kv('Rechnung – E-Mail', form.billingEmail);
    kv('Rechnung – Straße', form.billingStreet);
    kv('Rechnung – PLZ', form.billingZip);
    kv('Rechnung – Ort', form.billingCity);
    kv('USt-IdNr.', form.billingVatId);

    doc.moveDown().fontSize(10)
       .text(`Ergebnis: ${result?.eligible ? 'Verbrauchsausweis zulässig' : 'nicht zulässig'}`);
    if (result?.reason) doc.fontSize(10).text(`Begründung: ${result.reason}`);

    doc.end();
  });
}
// <<< REPLACEMENT END: makePdfBuffer >>>
// Mailversand via Brevo (Sendinblue)
async function brevoSend({ to, subject, text, html, attachments }) {
  const apiKey = process.env.BREVO_API_KEY;
  if (!apiKey) throw new Error('BREVO_API_KEY fehlt (.env)');

  const senderEmail = process.env.FROM_EMAIL || 'no-reply@ventatio.de';
  const body = {
    sender: { email: senderEmail, name: 'VENTATIO' },
    to: [{ email: to }],
    subject,
    textContent: text,
    htmlContent: html || `<p>${text}</p>`,
    attachment: attachments || [], // [{ name, content(base64) }]
  };

  // Node 18+ hat global fetch
  const res = await fetch(BREVO_ENDPOINT, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'api-key': apiKey },
    body: JSON.stringify(body),
  });
  if (!res.ok) {
    const errText = await res.text().catch(() => '');
    throw new Error(`Brevo ${res.status}: ${errText}`);
  }
}

// POST-Endpoint für den Frontend-Client
app.post('/api/ausweis-submit', async (req, res) => {
  try {
    const { form, answers, result } = req.body || {};
    if (!form) return res.status(400).json({ ok: false, error: 'Missing form body' });

    // PDF für Kund*in
    const pdfBuf = await makePdfBuffer({ form, result });

    // Excel für Jochen
    const rec = flattenAllToRecord(form, answers, result);
    const headers = Object.keys(rec);
    const values = headers.map((k) => (rec[k] == null ? '' : String(rec[k])));
    const ws = XLSX.utils.aoa_to_sheet([headers, values]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Daten');
    const xlsxBuf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });

    const customerEmail = form?.ownerEmail;
    const jochenEmail = process.env.JOCHEN_EMAIL || 'Jochen.Prinz@ventatio.de';

    // Kunde bekommt PDF-Bestätigung (falls E-Mail vorhanden)
    if (customerEmail) {
      await brevoSend({
        to: customerEmail,
        subject: 'Bestätigung – Ihre Daten zum Energieverbrauchsausweis',
        text: 'Vielen Dank für Ihre Angaben. Im Anhang finden Sie die Zusammenfassung als PDF.',
        attachments: [{ name: 'verbrauchsausweis-daten.pdf', content: Buffer.from(pdfBuf).toString('base64') }],
      });
    }

    // Jochen bekommt Excel
    await brevoSend({
      to: jochenEmail,
      subject: 'Neue Anfrage – Energieverbrauchsausweis',
      text: 'Im Anhang finden Sie die erfassten Daten als Excel (1. Zeile: Feldnamen, 2. Zeile: Werte).',
      attachments: [{ name: 'verbrauchsausweis-daten.xlsx', content: Buffer.from(xlsxBuf).toString('base64') }],
    });

    return res.json({ ok: true });
  } catch (e) {
    console.error(e);
    return res.status(500).json({ ok: false, error: String(e?.message || e) });
  }
});

const PORT = process.env.PORT || 3001;
app.listen(PORT, () => console.log(`Server läuft auf http://localhost:${PORT}`));
