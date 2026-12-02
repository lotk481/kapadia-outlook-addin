// Pure helpers for the read-mode features (File to Matter + Matter sidebar). No DOM, no Office, no network.
import { extractMatterNumbers } from './logic.js?v=1.3.3';

/* ---------------- Matter folders ---------------- */

const NAME_STOP = new Set(['and', 'from', 'to', 'the', 'llc', 'inc', 'corp', 'co', 'company', 'management', 'estate', 'of', 'trust',
  'seller', 'buyer', 'purchase', 'sale', 'properties', 'property', 'group', 'holdings', 'realty', 'development', 'investments', 'enterprises', 'mr', 'mrs', 'ms', 'jr', 'sr']);

/** Parse a root matter folder name like "4772 - Dodeja, Amit & Sarker, Tumpa from E-O Suralik", "186 - Abkari ...", or "KSG ... - 3789".
 * Accepts a leading or trailing 3–5 digit matter number; years 1900–2099 are ignored. */
export function parseMatterFolder(name) {
  const s = String(name || '').trim();
  const lead = s.match(/^#?(\d{3,5})\b/);
  const trail = !lead && s.match(/(?:^|[^\d])(\d{3,5})\s*$/);
  const raw = lead ? lead[1] : trail ? trail[1] : null;
  if (!raw) return null;
  const n = Number(raw);
  if (n >= 1900 && n <= 2099) return null;
  const number = raw;
  const rest = s.replace(/^#?\d{3,5}\s*[-–—:]*\s*/, '').replace(/[-–—\s]*\d{3,5}\s*$/, '');
  const tokens = [...new Set(rest.toLowerCase().split(/[^a-z0-9'-]+/).map((t) => t.replace(/^['-]+|['-]+$/g, ''))
    .filter((t) => t.length >= 4 && !NAME_STOP.has(t) && !/^\d+$/.test(t)))];
  return { number, name: s, label: rest, tokens };
}

/** Wire/bank folders are never offered as a destination. */
export function isBlockedFolderName(name) {
  return /\bwire|\bbank(ing)?\b|\bach\b|\bssn\b|social security/i.test(String(name || ''));
}

/* ---------------- Address helpers ---------------- */

const SUFFIX = { street: 'st', st: 'st', avenue: 'ave', ave: 'ave', av: 'ave', road: 'rd', rd: 'rd', drive: 'dr', dr: 'dr', lane: 'ln', ln: 'ln',
  place: 'pl', pl: 'pl', court: 'ct', ct: 'ct', boulevard: 'blvd', blvd: 'blvd', terrace: 'ter', ter: 'ter', way: 'way', circle: 'cir', cir: 'cir',
  parkway: 'pkwy', pkwy: 'pkwy', highway: 'hwy', hwy: 'hwy', square: 'sq', sq: 'sq', trail: 'trl', trl: 'trl', plaza: 'plz' };

/** "2343 Monica Pl, Scotch Plains" → "2343 monica" (street number + first street word). Null if none. */
export function addressKey(text) {
  const m = String(text || '').match(/\b(\d{1,6}[a-z]?)\s+((?:[nsew]\.?\s+)?[a-z0-9][a-z0-9'.-]*)(?:\s+[a-z][a-z'.-]*){0,3}?\s+(street|st|avenue|ave|av|road|rd|drive|dr|lane|ln|place|pl|court|ct|boulevard|blvd|terrace|ter|way|circle|cir|parkway|pkwy|highway|hwy|square|sq|trail|trl|plaza)\b/i);
  if (!m) return null;
  return `${m[1].toLowerCase()} ${m[2].toLowerCase().replace(/[.']/g, '')}`;
}

/** All street-address keys found in a text. */
export function addressKeys(text) {
  const out = new Set();
  const re = /\b\d{1,6}[a-z]?\s+(?:[nsew]\.?\s+)?[a-z0-9][a-z0-9'.-]*(?:\s+[a-z][a-z'.-]*){0,3}?\s+(?:street|st|avenue|ave|av|road|rd|drive|dr|lane|ln|place|pl|court|ct|boulevard|blvd|terrace|ter|way|circle|cir|parkway|pkwy|highway|hwy|square|sq|trail|trl|plaza)\b/gi;
  for (const m of String(text || '').matchAll(re)) { const k = addressKey(m[0]); if (k) out.add(k); }
  return [...out];
}
export { SUFFIX as STREET_SUFFIXES };

/* ---------------- Matter matching ---------------- */

const lc = (s) => String(s || '').toLowerCase();
const wordIn = (hay, w) => new RegExp(`(^|[^a-z0-9])${w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}([^a-z0-9]|$)`).test(hay);

/**
 * Rank matters for an email.
 * email: { subject, body, from, recipients: [emails], attachmentNames: [] }
 * matters: [{ number, name, tokens, address?, emails?: { client: [], opposing: [], realtor: [] } }]
 * Returns [{ matter, score, reasons }] best first (score > 0 only).
 */
export function rankMatters(email, matters) {
  const subject = lc(email.subject);
  const body = lc(email.body).slice(0, 20000);
  const attach = lc((email.attachmentNames || []).join(' | '));
  const addrs = (email.participants || [email.from, ...(email.recipients || [])]).map(lc).filter(Boolean);
  const subjNums = new Set(extractMatterNumbers(email.subject));
  const bodyNums = new Set(extractMatterNumbers(String(email.body || '').slice(0, 20000)));
  const attNums = new Set(extractMatterNumbers((email.attachmentNames || []).join(' ')));
  const subjAddr = new Set(addressKeys(email.subject));
  const bodyAddr = new Set(addressKeys(String(email.body || '').slice(0, 20000)));
  const out = [];
  for (const m of matters) {
    let score = 0; const reasons = [];
    if (subjNums.has(m.number)) { score += 100; reasons.push(`matter no. ${m.number} in subject`); }
    else if (attNums.has(m.number)) { score += 60; reasons.push(`matter no. ${m.number} in attachment name`); }
    else if (bodyNums.has(m.number)) { score += 50; reasons.push(`matter no. ${m.number} in body`); }
    const ak = m.address ? addressKey(m.address) : null;
    if (ak) {
      if (subjAddr.has(ak)) { score += 80; reasons.push('property address in subject'); }
      else if (bodyAddr.has(ak) || addressKeys(attach).includes(ak)) { score += 55; reasons.push('property address in email'); }
    }
    const em = m.emails || {};
    const hit = (list) => (list || []).map(lc).filter(Boolean).find((e) => addrs.includes(e));
    const c = hit(em.client); if (c) { score += 60; reasons.push('client email'); }
    const o = hit(em.opposing); if (o) { score += 12; reasons.push('other attorney email'); }
    const r = hit(em.realtor); if (r) { score += 10; reasons.push('realtor email'); }
    let nameScore = 0; const names = [];
    for (const t of m.tokens || []) {
      if (wordIn(subject, t)) { nameScore += 30; names.push(t); }
      else if (wordIn(attach, t)) { nameScore += 20; names.push(t); }
      else if (wordIn(body, t)) { nameScore += 10; names.push(t); }
    }
    if (nameScore) { score += Math.min(nameScore, 60); reasons.push(`party name${names.length > 1 ? 's' : ''}: ${names.join(', ')}`); }
    if (score > 0) out.push({ matter: m, score, reasons });
  }
  return out.sort((a, b) => b.score - a.score || Number(b.matter.number) - Number(a.matter.number));
}

/** Auto-pick only when the best match is clearly ahead (score ≥ 30, e.g. a party name in the subject, and ≥ 1.5× the runner-up). */
export function autoPick(ranked) {
  if (!ranked.length) return null;
  const [a, b] = ranked;
  if (a.score < 30) return null;
  if (b && b.score * 1.5 > a.score) return null;
  return a;
}

/* ---------------- Subfolders ---------------- */

export const STANDARD_SUBFOLDERS = ['C&R', 'Title', 'Deposit', 'Inspection', 'Mortgage', 'Commission', 'Closing', 'HOA', 'Addendum', 'CO&Smoke', 'Seller documents', 'Retainer', 'Correspondence'];

const SUB_RULES = [
  ['Inspection', /inspect|radon|termite|\bwdi\b|sewer scope|repair (estimate|request|credit)|engineer'?s report/i],
  ['Title', /\btitle\b|binder|survey|commitment for title|schedule [ab]\b|judgment search|tax search/i],
  ['Deposit', /deposit|escrow (receipt|money)|earnest money/i],
  ['Mortgage', /mortgage commitment|commitment letter|\blender\b|appraisal|loan approval|clear to close|\bctc\b/i],
  ['Commission', /commission|broker'?s? (fee|invoice)|\bcda\b/i],
  ['Closing', /closing disclosure|\bcd\b|settlement statement|\balta\b|\bhud\b|closing statement|payoff/i],
  ['CO&Smoke', /\bc\.?c\.?o\b|certificate of occupancy|smoke|carbon monoxide|fire extinguisher/i],
  ['HOA', /\bhoa\b|condo (docs|association)|homeowners'? association|resale certificate/i],
  ['C&R', /attorney review|rider|contract of sale|\bcontract\b|redline/i],
  ['Addendum', /addendum|amendment/i],
];

/** Suggest a subfolder from the email subject + attachment names. */
export function suggestSubfolder(subject, attachmentNames = [], body = '') {
  const s = `${subject || ''} ${(attachmentNames || []).join(' ')}`;
  for (const [f, re] of SUB_RULES) if (re.test(s)) return f;
  const b = String(body || '').slice(0, 4000);
  for (const [f, re] of SUB_RULES) if (re.test(b)) return f;
  return 'Correspondence';
}

const subKey = (n) => lc(n).replace(/&/g, ' and ').replace(/[^a-z0-9]+/g, '').replace(/s$/, '');

/** Find an existing subfolder equivalent to `want` ("Inspection" ≈ "Inspections", "Commissions" ≈ "Commission"). */
export function findExistingSubfolder(existingNames, want) {
  const k = subKey(want);
  return (existingNames || []).find((n) => subKey(n) === k) || null;
}

/* ---------------- Duplicate check ---------------- */

/**
 * Tejas rule: never copy a duplicate into SharePoint. A file is a duplicate if the destination folder already
 * holds a file with the same name (case-insensitive), OR a file with the same size in bytes AND the same
 * file extension (so a 5 KB .pdf is not "the same" as a 5 KB .docx).
 * existing: [{ name, size }]. Returns { duplicate: bool, reason, match }.
 */
export function duplicateCheck(existing, candidate) {
  const name = lc(candidate.name).trim();
  const byName = (existing || []).find((e) => lc(e.name).trim() === name);
  if (byName) return { duplicate: true, reason: 'same name', match: byName.name };
  if (candidate.size > 0) {
    const ext = extOfName(candidate.name);
    const bySize = (existing || []).find((e) => !e.isFolder && e.size === candidate.size && extOfName(e.name) === ext);
    if (bySize) return { duplicate: true, reason: `same size (${candidate.size} bytes) and type (.${ext || 'none'})`, match: bySize.name };
  }
  return { duplicate: false, reason: '', match: null };
}

function extOfName(n) {
  const m = String(n || '').trim().toLowerCase().match(/\.([a-z0-9]{1,8})$/);
  return m ? m[1] : '';
}

/* ---------------- File names ---------------- */

/** SharePoint-safe file name: strips " * : < > ? / \ | # % and control chars, trims dots/spaces, limits length. */
export function safeFileName(name, fallback = 'file') {
  let s = String(name || '').replace(/[\u0000-\u001f"*:<>?/\\|#%]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/^[.\s~]+|[.\s]+$/g, '').replace(/\s+(\.[a-z0-9]{1,6})$/i, '$1');
  if (!s) s = fallback;
  if (s.length > 180) {
    const m = s.match(/(\.[a-z0-9]{1,6})$/i);
    s = s.slice(0, 180 - (m ? m[1].length : 0)).trim() + (m ? m[1] : '');
  }
  return s;
}

/** "2026-11-26 - Re Inspection report 12 Main St.pdf" (date in America/New_York). */
export function emailFileName(subject, dateIso, ext = 'pdf', timeZone = 'America/New_York') {
  const d = new Date(dateIso || Date.now());
  const ymd = Number.isNaN(d.getTime()) ? '' : new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(d);
  const subj = String(subject || '(no subject)').replace(/^((re|fw|fwd)\s*:\s*)+/i, (m) => m.replace(/:/g, '').trim() + ' ');
  return safeFileName(`${ymd ? `${ymd} - ` : ''}Email - ${subj}`.slice(0, 170) + `.${ext}`);
}

/* ---------------- Wire / bank / SSN guard ---------------- */

const SENSITIVE = [
  /\b(aba|routing)\s*(no\.?|number|#)?\s*[:#]?\s*\d{9}\b/i,
  /\b(account|acct)\s*(no\.?|number|#)\s*[:#]?\s*[\dx*-]{6,}/i,
  /\bswift\s*(code)?\s*[:#]?\s*[a-z]{6}[a-z0-9]{2,5}\b/i,
  /\biban\s*[:#]?\s*[a-z]{2}\d{2}[a-z0-9 ]{10,}/i,
  /\b\d{3}-\d{2}-\d{4}\b/, // SSN pattern
  /social security (no|number)/i,
];

/** True when text appears to contain actual bank/wire numbers (routing, account, SWIFT, IBAN) or an SSN.
 * A wire-fraud disclaimer that merely mentions "wire instructions" does not trigger it. Such emails are never saved or shown. */
export function containsSensitive(text) {
  const t = String(text || '');
  return SENSITIVE.some((re) => re.test(t));
}

export function isSensitiveAttachmentName(name) {
  return /\bwire|bank (letter|info|instructions)|routing|\bssn\b|w-?9\b/i.test(String(name || ''));
}

/* ---------------- Matter details + deadlines (Case Milestones) ---------------- */

export function dateOnly(iso, timeZone = 'America/New_York') {
  if (!iso) return null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(String(iso))) return String(iso); // already a calendar date (e.g. from PracticePanther)
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return null;
  return new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(d);
}

/**
 * Normalise a Case Milestones list item (fields by internal name) into the sidebar model.
 * Optional future columns (Title Company, Lender, Mortgage Commitment date, Property Address, Other Attorney)
 * are read when present; otherwise the UI marks them as "not in Case Milestones yet".
 */
export function milestoneToMatter(fields, extra = {}) {
  const f = fields || {};
  const title = String(f.Title || '');
  const pm = parseMatterFolder(title) || { number: null, tokens: [], label: title };
  const folderDesc = f.FolderLink?.Description || '';
  const addrFromLink = (folderDesc.match(/—\s*(.+?)(\s*\(\$[\d,]+\))?$/) || [])[1] || '';
  const pick = (...keys) => { for (const k of keys) if (f[k] != null && f[k] !== '') return f[k]; return null; };
  return {
    number: pm.number,
    title,
    tokens: pm.tokens,
    caseType: f.CaseType || '',
    client: f.ClientName || '',
    clientPhone: pick('ClientPhone', 'Client_x0020_Phone', 'ClientPhoneNumber') || '',
    address: pick(extra.addressField, 'PropertyAddress', 'Premises') || addrFromLink || '',
    otherAttorney: pick(extra.otherAttorneyField, 'OtherAttorney', 'OpposingAttorney') || '',
    otherAttorneyEmail: f.OpposingAttorneyEmail || '',
    titleCompany: pick(extra.titleField, 'TitleCompany') || '',
    lender: pick(extra.lenderField, 'Lender') || '',
    folderUrl: f.FolderLink?.Url || '',
    emails: {
      client: [f.ClientEmail, f.ClientEmail2].filter(Boolean),
      opposing: [f.OpposingAttorneyEmail].filter(Boolean),
      realtor: [f['RealtorEmail_x0028_OurClients_x0']].filter(Boolean),
    },
    status: { ar: f.Completed || '', inspection: f.InsCompleted || '', deposit: f.Deposit || '', closing: f.Closing || '' },
    dates: {
      ar: f.Date || null,
      inspection: f['Date_x002d_Inspection'] || null,
      deposit: f['Date_x002d_Deposit'] || null,
      mortgage: pick(extra.mortgageField, 'Date_x002d_MortgageCommitment', 'MortgageCommitment', 'Date_x002d_Mortgage') || null,
      closing: f['Date_x002d_Closing'] || null,
    },
  };
}



/** Build a tel: href from a list phone value. Empty, SSNs, and non-phone strings return ''. */
export function telHref(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  if (/^\d{3}-\d{2}-\d{4}$/.test(s)) return ''; // SSN, not a phone
  if (!/^[+()0-9.\-\s#extEXT,/]+$/.test(s)) return '';
  const digits = s.replace(/[^\d+]/g, '');
  const just = digits.replace(/^\+/, '');
  if (just.length < 10 || just.length > 15) return '';
  return 'tel:' + (digits.startsWith('+') ? '+' + just : just);
}

/** True when a tracking-list row has a docket number (the matter has been filed). */
export function hasDocket(docket) {
  return String(docket == null ? '' : docket).trim().length > 0;
}

const pickField = (f, keys) => { for (const k of keys) if (f[k] != null && f[k] !== '') return f[k]; return null; };
const asUrl = (v) => (v && typeof v === 'object' ? (v.Url || v.url || '') : (typeof v === 'string' ? v : '')) || '';

/**
 * Normalize a non-RE tracking-list row (Wills and Trust List, Lease and Corporate List,
 * Litigation Matters, Quitclaim Tracker, Probate List) into the sidebar model.
 * Unknown but useful columns are returned in `extra` as { label, value } for the UI.
 */
export function genericListToMatter(fields) {
  const f = fields || {};
  const title = String(f.Title || f.LinkTitle || '');
  const pm = parseMatterFolder(title) || { number: pickField(f, ['Matter_x0023_', 'MatterNumber', 'MatterNo']) || null, tokens: [], label: title };
  const folder = f.FolderLink || f.Folder || f.Folder_x0020_Link || f.FolderLink0;
  const boolish = (v) => (v === true ? 'Yes' : v === false ? 'No' : v);
  const dates = {
    intro: pickField(f, ['Date']) || null,
    intake: pickField(f, ['DateIntakeReceived']) || null,
    retainerPaid: pickField(f, ['Retainer_x0020_Paid']) || null,
    signing: pickField(f, ['Date_x0020__x002d__x0020_Signing']) || null,
    commencement: pickField(f, ['Date_x0020__x002d__x0020_Commenc']) || null,
    expiration: pickField(f, ['Date_x0020__x002d__x0020_Expirat']) || null,
    closing: pickField(f, ['Date_x0020__x002d__x0020_Closing', 'Date_x002d_Closing']) || null,
    opened: pickField(f, ['Opened']) || null,
    filed: pickField(f, ['FiledDate']) || null,
    court: pickField(f, ['NextCourtDate']) || null,
    issuance: pickField(f, ['Issuance_x0020_Date_x0020_to_x00']) || null,
  };
  const court = pickField(f, ['Court']) || '';
  const docket = pickField(f, ['DocketNo_x002e_', 'DocketNo', 'DocketNumber', 'Docket']) || '';
  const judge = pickField(f, ['Judge', 'AssignedJudge', 'Assigned_x0020_Judge']) || '';
  const judgePhone = pickField(f, ['JudgePhone', 'Judge_x0020_Phone', 'ChambersPhone']) || '';
  const extra = [];
  const push = (label, value) => { if (value != null && value !== '') extra.push({ label, value: typeof value === 'boolean' ? boolish(value) : value }); };
  // Court / Docket / Judge / Judge Phone are first-class fields, shown in the sidebar only when a docket is present.
  push('Notes', pickField(f, ['Notes']));
  push('Retainer signed', boolish(pickField(f, ['Retainer_x0020_Signed'])));
  push('Retainer paid', pickField(f, ['Retainer_x0020_Paid']));
  push('Payment notes', pickField(f, ['Payment_x0020_Notes']));
  push('Drafted', boolish(pickField(f, ['Drafted'])));
  push('Sent', boolish(pickField(f, ['Sent'])));
  push('Payment received', boolish(pickField(f, ['Payment_x0020_Received'])));
  push('Deed received', boolish(pickField(f, ['Deed_x0020_Received', 'Received'])));
  return {
    number: pm.number ? String(pm.number) : null,
    title,
    tokens: pm.tokens,
    caseType: pickField(f, ['TestamentaryPlan', 'CaseType', 'Category', 'MatterType']) || '',
    client: pickField(f, ['ClientNames', 'ClientName', 'Client']) || (pm.label || title) || '',
    clientPhone: pickField(f, ['ClientPhone', 'Client_x0020_Phone', 'ClientPhoneNumber']) || '',
    court,
    docket,
    judge,
    judgePhone,
    address: pickField(f, ['PropertyAddress', 'Premises', 'Address']) || '',
    otherAttorney: pickField(f, ['OtherAttorney', 'OpposingAttorney']) || '',
    otherAttorneyEmail: pickField(f, ['OpposingAttorneyEmail', 'Opposing_x0020_Attorney_x0020_Em']) || '',
    titleCompany: '',
    lender: '',
    folderUrl: asUrl(folder),
    emails: {
      client: [...new Set([f.ClientEmail, f.ClientEmail2, ...splitEmails(f.ClientEmails)].filter(Boolean))],
      opposing: [pickField(f, ['OpposingAttorneyEmail', 'Opposing_x0020_Attorney_x0020_Em'])].filter(Boolean),
      realtor: [],
    },
    ...partiesFrom(f),
    status: { ar: '', inspection: '', deposit: '', closing: '', list: pickField(f, ['Status']) || '' },
    dates,
    notes: pickField(f, ['Notes']) || '',
    extra,
    listKind: 'generic',
  };
}

/* ---------------- Clients, contacts and last client email (Litigation Matters and any list with these columns) ---------------- */

const EMAIL_RE = /[A-Za-z0-9._%+'-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/;

/** Split a ClientEmails cell ("a@x.com; b@y.com" or comma/newline separated) into unique lower-case addresses. */
export function splitEmails(text) {
  const out = [];
  for (const part of String(text || '').split(/[;,\s]+/)) {
    const m = part.match(EMAIL_RE);
    if (m && !out.includes(m[0].toLowerCase())) out.push(m[0].toLowerCase());
  }
  return out;
}

/**
 * Parse a Clients / Contacts multi-line text cell. One person per line, either
 *   "Role: Name <email> (phone)"   e.g. "Opposing counsel: Skylar Abbott <sabbott@cqclaw.com> (973-555-0100)"
 *   "Role | Name | email | phone"
 *   "Name <email>"  /  "email"
 * Lines that look like SSNs or bank/wire numbers are dropped (never shown).
 */
export function parseContactLines(text, { defaultRole = '' } = {}) {
  const out = [];
  for (const raw of String(text || '').replace(/<br\s*\/?>/gi, '\n').split(/\r?\n/)) {
    const line = raw.replace(/<[^>@]*>/g, (t) => (EMAIL_RE.test(t) ? t : '')).trim();
    if (!line || containsSensitive(line)) continue;
    let role = defaultRole, name = '', email = '', phone = '';
    if (line.includes('|')) {
      const parts = line.split('|').map((x) => x.trim());
      const em = parts.findIndex((x) => EMAIL_RE.test(x));
      if (parts.length >= 3) { [role, name] = [parts[0] || defaultRole, parts[1] || '']; }
      else { name = parts[0] || ''; }
      email = em >= 0 ? parts[em].match(EMAIL_RE)[0] : '';
      phone = parts.slice(2).find((x) => !EMAIL_RE.test(x) && /\d{3}.*\d{4}/.test(x)) || '';
    } else {
      let rest = line;
      const rm = rest.match(/^([^:<@]{2,40}):\s*(.+)$/);
      if (rm) { role = rm[1].trim(); rest = rm[2]; }
      const em = rest.match(EMAIL_RE);
      if (em) email = em[0];
      const ph = rest.match(/\(([^)]*\d{3}[^)]*\d{4}[^)]*)\)/) || rest.match(/()(\+?1?[\s.-]?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4})(?!.*@)/);
      if (ph) phone = (ph[1] || ph[2] || '').trim();
      name = rest.replace(/<[^>]*>/g, '').replace(EMAIL_RE, '').replace(/\([^)]*\)/g, '').replace(ph?.[2] || '\u0000', '').replace(/[,;\s]+$/, '').replace(/^\s*[,;]\s*/, '').trim();
    }
    if (!name && !email) continue;
    out.push({ role, name: name || email, email: email.toLowerCase(), phone });
  }
  return out;
}

const OUTLOOK_LINK = /^https:\/\/(outlook\.office365\.com|outlook\.office\.com|outlook\.cloud\.microsoft)\//i;

/** Last-client-email columns written by the "BOT - Litigation Last Client Email" flows. Only Outlook web links are accepted. */
export function lastClientEmailFrom(f) {
  const link = f.LastClientEmailLink;
  const url = typeof link === 'object' && link ? (link.Url || link.url || '') : (typeof link === 'string' ? link : '');
  const date = f.LastClientEmailDate || null;
  const subject = f.LastClientEmailSubject || (typeof link === 'object' && link ? link.Description : '') || '';
  if (!url && !date && !subject) return null;
  return {
    url: OUTLOOK_LINK.test(url) ? url : '',
    date,
    subject,
    to: f.LastClientEmailTo || '',
    mailbox: f.LastClientEmailMailbox || '',
  };
}

/** clients / contacts / lastClientEmail for the sidebar. Clients listed only in ClientEmails are added as email-only entries. */
export function partiesFrom(f) {
  const clients = parseContactLines(f.Clients, { defaultRole: 'Client' });
  for (const e of [...splitEmails(f.ClientEmails), ...[f.ClientEmail, f.ClientEmail2].filter(Boolean).map((x) => String(x).toLowerCase())]) {
    if (!clients.some((c) => c.email === e)) clients.push({ role: 'Client', name: e, email: e, phone: '' });
  }
  return { clients, contacts: parseContactLines(f.Contacts), lastClientEmail: lastClientEmailFrom(f) };
}

export const GENERIC_DATE_LABELS = {
  intro: 'Intro date', intake: 'Intake received', retainerPaid: 'Retainer paid',
  signing: 'Signing', commencement: 'Commencement', expiration: 'Expiration',
  closing: 'Closing', opened: 'Opened', filed: 'Filed', court: 'Next court date', issuance: 'Issued to county',
};


/** True only for the Estate & Probate site (/sites/EstateProbate). Not the separate Probate site. */
export function isEstateProbateSite(matterOrKey) {
  if (matterOrKey == null) return false;
  if (typeof matterOrKey === 'string') return matterOrKey === 'estate';
  const key = matterOrKey.siteKey || '';
  const path = matterOrKey.sitePath || matterOrKey.path || '';
  return key === 'estate' || /\/sites\/EstateProbate\/?$/i.test(path);
}

/** Dispatch a tracking-list row to the RE Case Milestones mapper or the generic mapper. */
export function listRowToMatter(fields, { kind = 'generic', extra = {} } = {}) {
  if (kind === 'milestones') {
    const m = milestoneToMatter(fields, extra);
    return { ...m, listKind: 'milestones' };
  }
  return genericListToMatter(fields);
}

const LABELS = { ar: 'Attorney Review ends', inspection: 'Inspection', deposit: 'Deposit due', mortgage: 'Mortgage commitment', closing: 'Closing' };

/** Key dates list + next deadline. today = 'YYYY-MM-DD' (America/New_York). Completed items are not deadlines. */
export function keyDates(m, today) {
  const done = {
    ar: /concluded|complete/i.test(m.status.ar) && !/not/i.test(m.status.ar),
    inspection: /concluded|complete|waived/i.test(m.status.inspection) && !/not/i.test(m.status.inspection),
    deposit: /tendered|received|paid/i.test(m.status.deposit) && !/not/i.test(m.status.deposit),
    mortgage: false,
    closing: /closed|complete/i.test(m.status.closing),
  };
  const rows = Object.keys(LABELS).map((k) => {
    const d = dateOnly(m.dates[k]);
    return { key: k, label: LABELS[k], date: d, done: !!done[k], overdue: !!(d && !done[k] && d < today) };
  });
  const upcoming = rows.filter((r) => r.date && !r.done && r.date >= today).sort((a, b) => a.date.localeCompare(b.date));
  const overdue = rows.filter((r) => r.overdue).sort((a, b) => a.date.localeCompare(b.date));
  return { rows, next: upcoming[0] || null, overdue };
}

export function daysBetween(fromYmd, toYmd) {
  return Math.round((Date.parse(`${toYmd}T00:00:00Z`) - Date.parse(`${fromYmd}T00:00:00Z`)) / 86400000);
}

/* ---------------- Email → printable text ---------------- */

/** Characters the standard Times-Roman PDF font (WinAnsi) can't encode are replaced. */
export function winAnsiSafe(s) {
  return String(s || '')
    .replace(/[\u2018\u2019\u201a\u2032]/g, "'").replace(/[\u201c\u201d\u201e\u2033]/g, '"')
    .replace(/[\u2013\u2014\u2212]/g, '-').replace(/\u2026/g, '...').replace(/[\u00a0\u2000-\u200b\u202f\u205f\u3000]/g, ' ')
    .replace(/[\u200c-\u200f\u2028\u2029\ufeff]/g, '').replace(/\t/g, '    ').replace(/\r\n?/g, '\n')
    // eslint-disable-next-line no-control-regex
    .replace(/[^\n\x20-\x7e\u00a1-\u00ff\u20ac\u2022\u2122]/g, '?');
}

/** Greedy word-wrap using a width function (pt). */
export function wrapLines(text, maxWidth, widthOf) {
  const out = [];
  for (const para of String(text).split('\n')) {
    if (!para.trim()) { out.push(''); continue; }
    let line = '';
    for (const word of para.split(/ +/)) {
      const cand = line ? `${line} ${word}` : word;
      if (widthOf(cand) <= maxWidth) { line = cand; continue; }
      if (line) out.push(line);
      if (widthOf(word) <= maxWidth) { line = word; continue; }
      let chunk = '';
      for (const ch of word) { if (widthOf(chunk + ch) > maxWidth) { out.push(chunk); chunk = ch; } else chunk += ch; }
      line = chunk;
    }
    out.push(line);
  }
  return out;
}

/** Collapse quoted-reply noise a little and cap length so a PDF stays reasonable. */
export function tidyBody(text, maxChars = 200000) {
  return String(text || '').replace(/\n{4,}/g, '\n\n\n').slice(0, maxChars);
}

/* ---------------- PracticePanther merge (feature-flagged in config.pp.enabled) ---------------- */

/**
 * Overlay the token service's PracticePanther summary onto the Case Milestones matter.
 * PP wins where it has a value (PP is the system of record and the calendar drives dates); Case Milestones
 * fills the rest. Returns a new matter plus `sources` so the UI can say where each field came from.
 * If pp is null (feature off, matter not found, service down) the Case Milestones matter is returned unchanged.
 */
export function mergePp(ms, pp) {
  const base = ms || { number: pp?.number || null, title: pp?.name || '', tokens: [], caseType: '', client: '', clientPhone: '', address: '', otherAttorney: '', otherAttorneyEmail: '', titleCompany: '', lender: '', folderUrl: '', emails: {}, status: { ar: '', inspection: '', deposit: '', closing: '' }, dates: {} };
  const sources = {};
  if (!pp) return { ...base, sources };
  const out = { ...base, status: { ...base.status }, dates: { ...base.dates }, emails: { ...(base.emails || {}) } };
  const take = (key, ppVal, label = key) => { if (ppVal) { out[key] = ppVal; sources[label] = 'PracticePanther'; } else if (out[key]) sources[label] = 'Case Milestones'; };
  take('client', pp.client);
  take('clientPhone', pp.clientPhone);
  take('address', pp.propertyAddress, 'address');
  take('otherAttorney', pp.otherAttorney);
  take('otherAttorneyEmail', pp.otherAttorneyEmail);
  take('titleCompany', pp.titleCompany);
  take('lender', pp.lender);
  for (const k of ['ar', 'inspection', 'deposit', 'mortgage', 'closing']) {
    if (pp.dates?.[k]) { out.dates[k] = pp.dates[k]; sources[`date:${k}`] = 'PracticePanther'; }
    else if (base.dates?.[k]) sources[`date:${k}`] = 'Case Milestones';
  }
  const opp = [...(out.emails.opposing || []), pp.otherAttorneyEmail].filter(Boolean);
  out.emails.opposing = [...new Set(opp.map((e) => e.toLowerCase()))];
  out.ppParties = pp.parties || [];
  return { ...out, sources };
}
