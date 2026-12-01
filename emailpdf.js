// Builds a simple, text-only PDF of an email (headers + plain-text body) in Times Roman 11 pt, office style.
// Uses pdf-lib (vendored as lib/pdf-lib.min.js → global PDFLib; tests pass the npm module in).
// Formatting, inline images and tables in HTML mail are not reproduced; the original .eml can be saved alongside.
import { winAnsiSafe, wrapLines, tidyBody } from './matter.js?v=1.3.2';

export async function emailToPdf(PDFLib, email) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const doc = await PDFDocument.create();
  doc.setTitle(winAnsiSafe(email.subject || '(no subject)'));
  doc.setProducer('Kapadia Find & Attach add-in');
  doc.setCreator('Outlook');
  const font = await doc.embedFont(StandardFonts.TimesRoman);
  const bold = await doc.embedFont(StandardFonts.TimesRomanBold);
  const size = 11; const lh = 13.5;
  const W = 612; const H = 792; const M = 54; const maxW = W - 2 * M;
  let page = doc.addPage([W, H]); let y = H - M;
  const newPage = () => { page = doc.addPage([W, H]); y = H - M; };
  const line = (text, f = font) => { if (y < M + lh) newPage(); page.drawText(text, { x: M, y, size, font: f, color: rgb(0, 0, 0) }); y -= lh; };

  const header = [
    ['From', email.from], ['Sent', email.sent], ['To', email.to], ['Cc', email.cc], ['Subject', email.subject],
    ['Attachments', (email.attachmentNames || []).join('; ')],
  ].filter(([, v]) => v);
  for (const [k, v] of header) {
    const label = `${k}: `;
    const lw = bold.widthOfTextAtSize(label, size);
    const wrapped = wrapLines(winAnsiSafe(v), maxW - lw, (t) => font.widthOfTextAtSize(t, size));
    wrapped.forEach((t, i) => {
      if (y < M + lh) newPage();
      if (i === 0) page.drawText(label, { x: M, y, size, font: bold });
      page.drawText(t, { x: M + lw, y, size, font });
      y -= lh;
    });
  }
  y -= 4; page.drawLine({ start: { x: M, y: y + 8 }, end: { x: W - M, y: y + 8 }, thickness: 0.5, color: rgb(0.5, 0.5, 0.5) }); y -= 6;
  for (const t of wrapLines(winAnsiSafe(tidyBody(email.body)), maxW, (s) => font.widthOfTextAtSize(s, size))) line(t);
  return doc.save();
}
