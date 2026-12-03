/**
 * Alphabet Support Portal – Backend (code.gs) — v7
 * =================================================
 *  - DeepSeek API (deepseek-flash), thinking disabled for speed
 *  - Customer-stated time mentions extracted & enforced as hard constraints
 *  - Post-AI guard overrides AI if it ignores the customer's stated time
 *  - NEW: per-ticket content hash — AI is only called when the conversation
 *         actually changes (new message, new ticket, or status flip).
 *  - NEW: alert dedupe — escalation email fires once per proposal
 *  - All timestamps in IST (Asia/Kolkata)
 */

// ================== CONFIG ==================
const PROP_KEY            = 'ALPHABET_SUPPORT_SS_ID';
const PROP_MANAGER_EMAIL  = 'ALPHABET_MANAGER_EMAIL';
const PROP_API_KEY        = 'ALPHABET_AI_API_KEY';
const PROP_LAST_AI_SCAN   = 'ALPHABET_LAST_AI_SCAN';

const DEFAULT_MANAGER_EMAIL = 'aatifkhanjodhpur@gmail.com';

const AI_API_KEY  = '';

const AI_ENDPOINT = 'https://api.deepseek.com/chat/completions';
const AI_MODEL    = 'deepseek-flash';

const TICKETS_SHEET   = 'Tickets';
const CHATS_SHEET     = 'Chats';
const EMAILS_SHEET    = 'Emails';
const PROPOSALS_SHEET = 'CallProposals';
const SETTINGS_SHEET  = 'Settings';
const AI_TRACKER_SHEET = 'AIReviews';   // NEW: per-ticket review log

const TICKET_HEADERS   = ['id','subject','status','created','lastUpdated','lastMessage','customerEmail'];
const CHAT_HEADERS     = ['id','ticketId','sender','message','timestamp'];
const EMAIL_HEADERS    = ['id','subject','from','date','body','gmailId'];
const PROPOSAL_HEADERS = ['proposalId','ticketId','customerEmail','proposedTime','durationMin',
                          'reason','status','createdAt','decidedAt','calendarEventId','notifiedAt',
                          'decidedTime'];
// NEW: one row per ticket — remembers what the AI already saw
const AI_TRACKER_HEADERS = ['ticketId','lastMessageCount','lastMessageHash',
                            'lastReviewedAt','lastAiCalled','lastResult','lastProposalId'];

const EMAIL_PREFIX         = 'Google_Support';
const EMAIL_LOOKBACK_DAYS  = 7;
const ESCALATION_WINDOW_MS = 30 * 60 * 1000;
const AI_SCAN_INTERVAL_MS  = 2 * 60 * 1000;

// ================== TIMEZONE HELPERS ==================
const TZ = 'Asia/Kolkata';

function toISTIso(date) {
  const d = date instanceof Date ? date : new Date(date);
  const istMs = d.getTime() + (5.5 * 60 * 60 * 1000);
  const ist = new Date(istMs);
  const pad = n => String(n).padStart(2, '0');
  return `${ist.getUTCFullYear()}-${pad(ist.getUTCMonth()+1)}-${pad(ist.getUTCDate())}` +
         `T${pad(ist.getUTCHours())}:${pad(ist.getUTCMinutes())}:${pad(ist.getUTCSeconds())}+05:30`;
}
function parseAsIST(iso) {
  if (!iso) return new Date(NaN);
  const s = String(iso).trim();
  if (/[Zz]$|[+-]\d{2}:?\d{2}$/.test(s)) return new Date(s);
  return new Date(s + '+05:30');
}
function normalizeIST(dateLike) {
  const d = dateLike instanceof Date ? dateLike : parseAsIST(dateLike);
  if (isNaN(d.getTime())) return '';
  return toISTIso(d);
}

function fallbackSlotIST() {
  const now = new Date();
  let candidate = new Date(now.getTime() + 24 * 60 * 60 * 1000);
  while (candidate.getUTCDay() === 0 || candidate.getUTCDay() === 6) {
    candidate = new Date(candidate.getTime() + 24 * 60 * 60 * 1000);
  }
  const istMs = candidate.getTime() + (5.5 * 60 * 60 * 1000);
  const ist = new Date(istMs);
  ist.setUTCHours(10, 0, 0, 0);
  const finalUtc = new Date(ist.getTime() - (5.5 * 60 * 60 * 1000));
  return toISTIso(finalUtc);
}

function isValidProposedTime(iso) {
  const d = parseAsIST(iso);
  if (isNaN(d.getTime())) return false;
  const now = Date.now();
  const diff = d.getTime() - now;
  if (diff < 60 * 60 * 1000) return false;
  if (diff > 14 * 24 * 60 * 60 * 1000) return false;

  const istMs = d.getTime() + (5.5 * 60 * 60 * 1000);
  const ist = new Date(istMs);
  const day = ist.getUTCDay();
  const hour = ist.getUTCHours();
  const minute = ist.getUTCMinutes();
  if (day === 0) return false;
  if (hour < 9) return false;
  if (hour > 19) return false;
  if (hour === 19 && minute > 0) return false;
  return true;
}

// ================== SHEET BOOTSTRAP ==================
function getSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty(PROP_KEY);
  let ss;
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Alphabet Support Data');
    props.setProperty(PROP_KEY, ss.getId());
  }
  ensureSheets(ss);
  return ss;
}

function ensureSheets(ss) {
  let tickets = ss.getSheetByName(TICKETS_SHEET);
  if (!tickets) {
    tickets = ss.insertSheet(TICKETS_SHEET);
    tickets.appendRow(TICKET_HEADERS);
    tickets.setFrozenRows(1);
    tickets.getRange(1, 1, 1, TICKET_HEADERS.length).setFontWeight('bold');
  } else {
    const lastCol = Math.max(tickets.getLastColumn(), TICKET_HEADERS.length);
    const hdr = tickets.getRange(1, 1, 1, lastCol).getValues()[0];
    if (hdr.indexOf('customerEmail') === -1) {
      tickets.getRange(1, TICKET_HEADERS.length).setValue('customerEmail');
    }
  }

  let chats = ss.getSheetByName(CHATS_SHEET);
  if (!chats) {
    chats = ss.insertSheet(CHATS_SHEET);
    chats.appendRow(CHAT_HEADERS);
    chats.setFrozenRows(1);
    chats.getRange(1, 1, 1, CHAT_HEADERS.length).setFontWeight('bold');
  }

  let emails = ss.getSheetByName(EMAILS_SHEET);
  if (!emails) {
    emails = ss.insertSheet(EMAILS_SHEET);
    emails.appendRow(EMAIL_HEADERS);
    emails.setFrozenRows(1);
    emails.getRange(1, 1, 1, EMAIL_HEADERS.length).setFontWeight('bold');
  } else {
    try {
      const lastCol = emails.getLastColumn();
      const headerRow = emails.getRange(1, 1, 1, Math.max(lastCol, EMAIL_HEADERS.length)).getValues()[0];
      if (headerRow.indexOf('gmailId') === -1) {
        emails.getRange(1, EMAIL_HEADERS.length).setValue('gmailId');
      }
    } catch (e) {}
  }

  let prop = ss.getSheetByName(PROPOSALS_SHEET);
  if (!prop) {
    prop = ss.insertSheet(PROPOSALS_SHEET);
    prop.appendRow(PROPOSAL_HEADERS);
    prop.setFrozenRows(1);
    prop.getRange(1, 1, 1, PROPOSAL_HEADERS.length).setFontWeight('bold');
  } else {
    const lastCol = Math.max(prop.getLastColumn(), PROPOSAL_HEADERS.length);
    const hdr = prop.getRange(1, 1, 1, lastCol).getValues()[0];
    if (hdr.indexOf('decidedTime') === -1) {
      prop.getRange(1, PROPOSAL_HEADERS.length).setValue('decidedTime');
    }
  }

  // NEW: AI review tracker sheet
  let tracker = ss.getSheetByName(AI_TRACKER_SHEET);
  if (!tracker) {
    tracker = ss.insertSheet(AI_TRACKER_SHEET);
    tracker.appendRow(AI_TRACKER_HEADERS);
    tracker.setFrozenRows(1);
    tracker.getRange(1, 1, 1, AI_TRACKER_HEADERS.length).setFontWeight('bold');
  }

  let set = ss.getSheetByName(SETTINGS_SHEET);
  if (!set) {
    set = ss.insertSheet(SETTINGS_SHEET);
    set.appendRow(['key', 'value']);
    set.setFrozenRows(1);
    set.getRange(1, 1, 1, 2).setFontWeight('bold');
    set.appendRow(['managerEmail', DEFAULT_MANAGER_EMAIL]);
  }

  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) {
    try { if (def.getLastRow() <= 1) ss.deleteSheet(def); } catch (e) {}
  }
}

// ================== SETTINGS ==================
function getSetting(key) {
  const ss = getSpreadsheet();
  const set = ss.getSheetByName(SETTINGS_SHEET);
  const rows = set.getRange(2, 1, Math.max(set.getLastRow() - 1, 1), 2).getValues();
  for (const r of rows) if (String(r[0]) === key) return String(r[1] || '');
  return '';
}
function setSetting(key, value) {
  const ss = getSpreadsheet();
  const set = ss.getSheetByName(SETTINGS_SHEET);
  const lastRow = set.getLastRow();
  if (lastRow > 1) {
    const keys = set.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const idx = keys.indexOf(key);
    if (idx >= 0) { set.getRange(idx + 2, 2).setValue(value); return; }
  }
  set.appendRow([key, value]);
}
function getManagerEmail() {
  const fromSheet = getSetting('managerEmail');
  if (fromSheet) return fromSheet;
  return PropertiesService.getScriptProperties().getProperty(PROP_MANAGER_EMAIL) || DEFAULT_MANAGER_EMAIL;
}
function setManagerEmail(email) {
  if (!email || !email.includes('@')) throw new Error('Invalid email');
  setSetting('managerEmail', email);
  PropertiesService.getScriptProperties().setProperty(PROP_MANAGER_EMAIL, email);
}
function getApiKey() {
  const props = PropertiesService.getScriptProperties();
  const k = props.getProperty(PROP_API_KEY);
  if (k && k !== 'YOUR_API_KEY_HERE') return k;
  if (AI_API_KEY && AI_API_KEY !== 'YOUR_API_KEY_HERE') return AI_API_KEY;
  return '';
}
function setApiKey(key) {
  if (!key) throw new Error('Empty key');
  PropertiesService.getScriptProperties().setProperty(PROP_API_KEY, key);
}

// ================== GENERIC HELPERS ==================
function getTicketsSheet()    { return getSpreadsheet().getSheetByName(TICKETS_SHEET); }
function getChatsSheet()      { return getSpreadsheet().getSheetByName(CHATS_SHEET); }
function getEmailsSheet()     { return getSpreadsheet().getSheetByName(EMAILS_SHEET); }
function getProposalsSheet()  { return getSpreadsheet().getSheetByName(PROPOSALS_SHEET); }
function getAiTrackerSheet()  { return getSpreadsheet().getSheetByName(AI_TRACKER_SHEET); }

function readRows(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      let v = row[i];
      if (v instanceof Date) v = toISTIso(v);
      obj[h] = (v === null || v === undefined) ? '' : String(v);
    });
    return obj;
  });
}

function nextId(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat()
    .map(v => Number(v)).filter(n => !isNaN(n));
  return ids.length ? Math.max(...ids) + 1 : 1;
}

function findTicketRow(ticketId) {
  const sheet = getTicketsSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  for (let i = 0; i < ids.length; i++) if (String(ids[i]) === String(ticketId)) return i + 2;
  return -1;
}

function findProposalRow(proposalId) {
  const sheet = getProposalsSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  for (let i = 0; i < ids.length; i++) if (String(ids[i]) === String(proposalId)) return i + 2;
  return -1;
}

// ================== AI REVIEW TRACKER (NEW) ==================
/**
 * Deterministic hash of the conversation content for a ticket.
 * Changes iff a message is added, edited, or the ticket status flips.
 * Same content → same hash → we skip the API call entirely.
 */
function computeTicketContentHash(ticket, chats) {
  const parts = [
    'status=' + String(ticket.status || ''),
    'subject=' + String(ticket.subject || '')
  ];
  const sorted = [...chats].sort(
    (a, b) => parseAsIST(a.timestamp) - parseAsIST(b.timestamp)
  );
  for (const c of sorted) {
    parts.push(`${c.id}|${c.sender}|${c.timestamp}|${String(c.message || '').slice(0, 500)}`);
  }
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    parts.join('\n'),
    Utilities.Charset.UTF_8
  );
  // Base64 of first 12 bytes is plenty for a change-detector
  return Utilities.base64Encode(digest.slice(0, 12));
}

function getTrackerRow(ticketId) {
  const sheet = getAiTrackerSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i]) === String(ticketId)) {
      const rowVals = sheet.getRange(i + 2, 1, 1, AI_TRACKER_HEADERS.length).getValues()[0];
      const obj = {};
      AI_TRACKER_HEADERS.forEach((h, j) => {
        let v = rowVals[j];
        if (v instanceof Date) v = toISTIso(v);
        obj[h] = (v === null || v === undefined) ? '' : String(v);
      });
      obj._rowIndex = i + 2;
      return obj;
    }
  }
  return null;
}

function upsertTracker(ticketId, fields) {
  const sheet = getAiTrackerSheet();
  const existing = getTrackerRow(ticketId);
  const now = toISTIso(new Date());

  if (existing) {
    const rowIdx = existing._rowIndex;
    // Read current row and merge
    const rowVals = sheet.getRange(rowIdx, 1, 1, AI_TRACKER_HEADERS.length).getValues()[0];
    const map = {};
    AI_TRACKER_HEADERS.forEach((h, i) => {
      let v = rowVals[i];
      if (v instanceof Date) v = toISTIso(v);
      map[h] = (v === null || v === undefined) ? '' : String(v);
    });
    const merged = Object.assign(map, fields, { lastReviewedAt: now });
    sheet.getRange(rowIdx, 1, 1, AI_TRACKER_HEADERS.length).setValues([[
      merged.ticketId,
      merged.lastMessageCount,
      merged.lastMessageHash,
      merged.lastReviewedAt,
      merged.lastAiCalled,
      merged.lastResult,
      merged.lastProposalId
    ]]);
  } else {
    const merged = Object.assign({
      ticketId: String(ticketId),
      lastMessageCount: '',
      lastMessageHash: '',
      lastReviewedAt: now,
      lastAiCalled: 'false',
      lastResult: '',
      lastProposalId: ''
    }, fields);
    sheet.appendRow([
      merged.ticketId,
      merged.lastMessageCount,
      merged.lastMessageHash,
      merged.lastReviewedAt,
      merged.lastAiCalled,
      merged.lastResult,
      merged.lastProposalId
    ]);
  }
}

// ================== PUBLIC API ==================
function getAllData() {
  try {
    const ss = getSpreadsheet();
    return {
      tickets:   readRows(ss.getSheetByName(TICKETS_SHEET), TICKET_HEADERS),
      chats:     readRows(ss.getSheetByName(CHATS_SHEET), CHAT_HEADERS),
      emails:    readRows(ss.getSheetByName(EMAILS_SHEET), EMAIL_HEADERS),
      proposals: readRows(ss.getSheetByName(PROPOSALS_SHEET), PROPOSAL_HEADERS),
      managerEmail: getManagerEmail()
    };
  } catch (e) {
    throw new Error('getAllData failed: ' + e.message);
  }
}

function getEmails() {
  try {
    return readRows(getSpreadsheet().getSheetByName(EMAILS_SHEET), EMAIL_HEADERS);
  } catch (e) {
    throw new Error('getEmails failed: ' + e.message);
  }
}

function createTicket(subject, initialMessage, customerEmail) {
  if (!subject || !subject.trim()) throw new Error('Subject is required.');
  if (!initialMessage || !initialMessage.trim()) throw new Error('Initial message is required.');

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ticketsSheet = getTicketsSheet();
    const chatsSheet = getChatsSheet();
    const id = nextId(ticketsSheet);
    const now = toISTIso(new Date());
    const email = (customerEmail || '').trim();

    ticketsSheet.appendRow([id, subject.trim(), 'Open', now, now, initialMessage.trim().slice(0, 100), email]);
    chatsSheet.appendRow([nextId(chatsSheet), id, 'Customer', initialMessage.trim(), now]);

    return { success: true, ticketId: id };
  } finally {
    lock.releaseLock();
  }
}

function addMessage(ticketId, sender, message) {
  if (!ticketId) throw new Error('ticketId is required.');
  if (!sender || !message || !message.trim()) throw new Error('sender and message are required.');

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ticketsSheet = getTicketsSheet();
    const chatsSheet = getChatsSheet();
    const ticketRow = findTicketRow(ticketId);
    if (ticketRow === -1) throw new Error('Ticket not found: ' + ticketId);

    const now = toISTIso(new Date());
    const trimmed = message.trim();
    chatsSheet.appendRow([nextId(chatsSheet), ticketId, sender, trimmed, now]);
    ticketsSheet.getRange(ticketRow, 5).setValue(now);
    ticketsSheet.getRange(ticketRow, 6).setValue(trimmed.slice(0, 100));
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function updateTicketStatus(ticketId, newStatus) {
  if (!ticketId) throw new Error('ticketId is required.');
  const allowed = ['Open', 'Closed', 'Reopened'];
  if (!allowed.includes(newStatus)) throw new Error('Invalid status: ' + newStatus);

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ticketsSheet = getTicketsSheet();
    const ticketRow = findTicketRow(ticketId);
    if (ticketRow === -1) throw new Error('Ticket not found: ' + ticketId);
    ticketsSheet.getRange(ticketRow, 3).setValue(newStatus);
    ticketsSheet.getRange(ticketRow, 5).setValue(toISTIso(new Date()));
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function sendSupportEmail(subject, body) {
  if (!subject || !subject.trim()) throw new Error('Subject is required.');
  if (!body || !body.trim()) throw new Error('Body is required.');

  const userEmail = Session.getEffectiveUser().getEmail();
  if (!userEmail) throw new Error('Unable to determine owner email. Check deployment "Execute as: Me".');

  const fullSubject = EMAIL_PREFIX + ' ' + subject.trim();
  MailApp.sendEmail({ to: userEmail, subject: fullSubject, body: body.trim() });

  let lastSync = null;
  for (let attempt = 0; attempt < 8; attempt++) {
    Utilities.sleep(2000);
    lastSync = syncEmails();
    if (lastSync.success && lastSync.newEmails.some(e => e.subject === fullSubject)) {
      return { success: true, subject: fullSubject, sync: lastSync };
    }
  }
  return { success: true, subject: fullSubject,
           sync: lastSync || { success: false, added: 0, newEmails: [], newTickets: [] } };
}

function syncEmails() {
  try {
    const threads = GmailApp.search('newer_than:7d -in:chats', 0, 200);
    const emailsSheet  = getEmailsSheet();
    const ticketsSheet = getTicketsSheet();
    const chatsSheet   = getChatsSheet();

    const existingEmails = readRows(emailsSheet, EMAIL_HEADERS);
    const existingGmailIds = new Set(existingEmails.map(e => e.gmailId).filter(Boolean));
    const existingFingerprints = new Set(existingEmails.map(e => `${e.subject}||${e.date}`));
    const existingTicketSubjects = new Set(readRows(ticketsSheet, TICKET_HEADERS).map(t => t.subject));

    const cutoffMs = Date.now() - EMAIL_LOOKBACK_DAYS * 24 * 60 * 60 * 1000;
    let added = 0;
    const newEmails = [];
    const newTickets = [];

    threads.forEach(thread => {
      thread.getMessages().forEach(msg => {
        try {
          const subject = msg.getSubject() || '';
          if (!subject.startsWith(EMAIL_PREFIX)) return;
          const msgDate = msg.getDate();
          if (msgDate.getTime() < cutoffMs) return;
          const gmailId = msg.getId();
          if (existingGmailIds.has(gmailId)) return;

          const fp = `${subject}||${msgDate.toISOString()}`;
          if (existingFingerprints.has(fp)) {
            try {
              const lastRow = emailsSheet.getLastRow();
              if (lastRow > 1) {
                const vals = emailsSheet.getRange(2, 1, lastRow - 1, EMAIL_HEADERS.length).getValues();
                for (let i = 0; i < vals.length; i++) {
                  const rowSub = String(vals[i][1] || '');
                  const rowDate = vals[i][3] instanceof Date ? toISTIso(vals[i][3]) : String(vals[i][3]);
                  if (rowSub === subject && rowDate === fp.split('||')[1]) {
                    emailsSheet.getRange(i + 2, 6).setValue(gmailId);
                    break;
                  }
                }
              }
            } catch (e) {}
            return;
          }

          const emailId = nextId(emailsSheet);
          const isoDate = toISTIso(msgDate);
          const body = (msg.getPlainBody() || '').slice(0, 5000);
          const from = msg.getFrom();

          emailsSheet.appendRow([emailId, subject, from, isoDate, body, gmailId]);
          existingGmailIds.add(gmailId);
          existingFingerprints.add(fp);
          added++;

          newEmails.push({ id: String(emailId), subject, from, date: isoDate, body, gmailId });

          if (!existingTicketSubjects.has(subject)) {
            const ticketId = nextId(ticketsSheet);
            const customerEmail = (from.match(/<([^>]+)>/) || [])[1] || from;
            ticketsSheet.appendRow([ticketId, subject, 'Open', isoDate, isoDate, body.slice(0,100), customerEmail]);
            chatsSheet.appendRow([nextId(chatsSheet), ticketId, 'Customer', body.slice(0, 2000), isoDate]);
            existingTicketSubjects.add(subject);
            newTickets.push({ id: String(ticketId), subject, status: 'Open',
                              created: isoDate, lastUpdated: isoDate,
                              lastMessage: body.slice(0,100), customerEmail });
          }
        } catch (msgErr) { Logger.log('Error processing message: ' + msgErr.message); }
      });
    });

    return { success: true, added, totalThreads: threads.length, newEmails, newTickets };
  } catch (e) {
    Logger.log('syncEmails FAILED: ' + e.message);
    return { success: false, error: e.message, added: 0, newEmails: [], newTickets: [] };
  }
}

// ================== AI EVALUATION (DeepSeek) — customer-time aware ==================

function extractCustomerTimeMentions(conversationText) {
  if (!conversationText) return [];
  const mentions = [];
  const lines = conversationText.split('\n');

  const dayRe   = /\b(today|tomorrow|tonight|day\s+after\s+tomorrow|monday|tuesday|wednesday|thursday|friday|saturday|sunday|next\s+week|this\s+week)\b/gi;
  const clockRe = /\b(\d{1,2}(?::\d{2})?\s*(?:am|pm|a\.m\.|p\.m\.))\b/gi;
  const relRe   = /\b(after|before|around|by|at|between)\s+\d{1,2}(?::\d{2})?\s*(?:am|pm)?\b/gi;

  for (const line of lines) {
    if (!/\bCustomer\s*:/i.test(line)) continue;
    const hits = [];
    let m;
    while ((m = dayRe.exec(line)) !== null)   hits.push(m[0]);
    while ((m = clockRe.exec(line)) !== null) hits.push(m[0]);
    while ((m = relRe.exec(line)) !== null)   hits.push(m[0]);

    if (hits.length) {
      const sentence = line.replace(/^.*?Customer\s*:\s*/i, '').trim().slice(0, 200);
      mentions.push({ phrase: hits.join(' / '), sentence });
    }
  }

  const seen = new Set();
  const out = [];
  for (const m of mentions) {
    if (seen.has(m.sentence)) continue;
    seen.add(m.sentence);
    out.push(m);
  }
  return out.slice(0, 5);
}

function resolveCustomerMentionToIso(mention, nowDate) {
  if (!mention) return '';
  const text = (mention.phrase + ' ' + mention.sentence).toLowerCase();

  let dayOffset = null;
  if (/\btoday\b/.test(text)) dayOffset = 0;
  else if (/\btomorrow\b/.test(text)) dayOffset = 1;
  else if (/day\s+after\s+tomorrow/.test(text)) dayOffset = 2;
  else {
    const dayMap = { sunday:0, monday:1, tuesday:2, wednesday:3, thursday:4, friday:5, saturday:6 };
    for (const [name, idx] of Object.entries(dayMap)) {
      if (new RegExp('\\b' + name + '\\b').test(text)) {
        const cur = nowDate.getUTCDay();
        let delta = (idx - cur + 7) % 7;
        if (delta === 0) delta = 7;
        dayOffset = delta;
        break;
      }
    }
  }

  let hour = null, minute = 0;
  let cm;
  cm = text.match(/\b(\d{1,2})(?::(\d{2}))?\s*(am|pm|a\.m\.|p\.m\.)/);
  if (cm) {
    hour = parseInt(cm[1], 10);
    minute = cm[2] ? parseInt(cm[2], 10) : 0;
    const isPm = /p/.test(cm[3]);
    if (isPm && hour < 12) hour += 12;
    if (!isPm && hour === 12) hour = 0;
  } else {
    cm = text.match(/\b(?:after|around|by|at|between)\s+(\d{1,2})(?::(\d{2}))?\b/);
    if (cm) {
      hour = parseInt(cm[1], 10);
      minute = cm[2] ? parseInt(cm[2], 10) : 0;
      if (hour < 9) hour += 12;
    }
  }

  if (hour === null) return '';
  if (dayOffset === null) dayOffset = 1;

  const istNowMs = nowDate.getTime() + (5.5 * 60 * 60 * 1000);
  const istNow = new Date(istNowMs);
  const targetIst = new Date(istNowMs);
  targetIst.setUTCDate(istNow.getUTCDate() + dayOffset);
  targetIst.setUTCHours(hour, minute, 0, 0);

  let targetUtcMs = targetIst.getTime() - (5.5 * 60 * 60 * 1000);
  if (targetUtcMs - nowDate.getTime() < 60 * 60 * 1000) {
    targetUtcMs += 24 * 60 * 60 * 1000;
  }
  return toISTIso(new Date(targetUtcMs));
}

function evaluateConversationWithAI(ticket, chats) {
  const apiKey = getApiKey();
  const nowDate = new Date();
  const nowIso = toISTIso(nowDate);

  const sortedChats = [...chats].sort(
    (a, b) => parseAsIST(a.timestamp) - parseAsIST(b.timestamp)
  );
  const conversationText = sortedChats
    .map(c => `[${c.timestamp}] ${c.sender}: ${c.message}`)
    .join('\n')
    .slice(0, 8000);

  const customerMentions = extractCustomerTimeMentions(conversationText);
  const customerTimeBlock = customerMentions.length
    ? customerMentions.map((m, i) =>
        `${i + 1}. "${m.sentence}" (detected: ${m.phrase})`).join('\n')
    : '(none — customer did not state a time preference)';

  const customerPreferredIso = customerMentions.length
    ? resolveCustomerMentionToIso(customerMentions[0], nowDate)
    : '';

  const heuristic = () => {
    const stillOpen = (ticket.status || '').toLowerCase() !== 'closed';
    const mentionsCall = /call|phone|meet|schedule|appointment|discuss|talk|zoom|meet(ing)?/i.test(conversationText);
    const callRequired = (chats.length >= 4 && stillOpen) || mentionsCall;
    return {
      callRequired,
      proposedTime: callRequired ? (customerPreferredIso || fallbackSlotIST()) : '',
      durationMinutes: 30,
      reason: callRequired
        ? 'Multiple exchanges without resolution; live discussion recommended.'
        : 'Issue appears resolvable asynchronously.',
      _source: 'heuristic'
    };
  };

  if (!apiKey) {
    Logger.log('evaluateConversationWithAI: no API key, using heuristic.');
    return heuristic();
  }

  const exampleSlots = [];
  {
    let cur = new Date(Date.now() + 24 * 60 * 60 * 1000);
    while (exampleSlots.length < 3) {
      const istMs = cur.getTime() + (5.5 * 60 * 60 * 1000);
      const ist = new Date(istMs);
      if (ist.getUTCDay() !== 0 && ist.getUTCDay() !== 6) {
        ist.setUTCHours(10, 0, 0, 0);
        const utc = new Date(ist.getTime() - (5.5 * 60 * 60 * 1000));
        exampleSlots.push(toISTIso(utc));
      }
      cur = new Date(cur.getTime() + 24 * 60 * 60 * 1000);
    }
  }

const systemPrompt =
`You are a senior customer-support scheduling assistant in India (IST, UTC+05:30).
Read a ticket conversation and decide if a live call is needed. If yes, pick a time.

ABSOLUTE PRIORITY ORDER for choosing the call time:
  1. THE CUSTOMER'S EXPLICITLY STATED TIME/DATE — if the customer said "5 PM",
     "tomorrow", "Monday morning", "after 3", etc., you MUST honor it. Convert
     it to a concrete IST datetime. Do NOT substitute 10 AM or any example slot.
  2. The customer's implied preference (e.g. "I'm free in the evening").
  3. Default rule: next weekday (Mon–Sat) at 10:00 IST, 24–48 hours out.
  4. Only if all of the above fail, use one of the example slots.

HARD RULES:
- Time must be 1 hour to 14 days in the future.
- Mon–Sat only, 09:00–19:00 IST. Never Sunday.
- **CRITICAL: If the customer requests a time OUTSIDE business hours (e.g., 1:00 AM, 4:00 AM, or a Sunday), DO NOT schedule the call for that time. Instead, shift the call to the NEXT available business hour (09:00 IST) and explicitly state in the "reason" field that the customer requested an out-of-hours time and the call was moved to the earliest available slot.**
- Round to the nearest 30 minutes.
- Duration 30 min unless the chat clearly implies longer.
- If a call is NOT needed, output callRequired=false, proposedTime="".
- Output valid JSON only. No markdown, no prose, no backticks.`;

  const userPrompt =
`CURRENT IST TIME: ${nowIso}
TICKET SUBJECT: ${ticket.subject}
TICKET STATUS: ${ticket.status}
CUSTOMER EMAIL: ${ticket.customerEmail || '(not provided)'}

=== CUSTOMER-STATED TIME PREFERENCES (extracted from their messages) ===
${customerTimeBlock}
${customerPreferredIso ? `BEST-EFFORT RESOLUTION OF CUSTOMER PREFERENCE: ${customerPreferredIso}` : ''}

=== FULL CONVERSATION (oldest first) ===
${conversationText || '(no messages yet)'}

=== FALLBACK EXAMPLE SLOTS (use ONLY if customer gave no preference) ===
1) ${exampleSlots[0]}
2) ${exampleSlots[1]}
3) ${exampleSlots[2]}

INSTRUCTIONS:
1. Decide if a live call is required (repeated back-and-forth without resolution,
   conflicting info, complex multi-step problem, explicit call request, or
   emotional escalation). Simple Q&A, billing, password resets → NOT required.
2. If required, choose ONE time. Apply the PRIORITY ORDER strictly:
   - Customer said a time? → use it (convert to +05:30 ISO).
   - No customer time? → use the default 10 AM weekday rule.
3. The "reason" field MUST reference the customer's own words when a customer
   time was used (e.g. "Customer asked for 5 PM tomorrow, so scheduled then").

Reply with ONLY this JSON:
{"callRequired": <true|false>, "proposedTime": "<ISO-8601 +05:30>", "durationMinutes": <number>, "reason": "<one sentence>"}`;

  try {
    const payload = {
      model: AI_MODEL,
      messages: [
        { role: 'system', content: systemPrompt },
        { role: 'user', content: userPrompt }
      ],
      temperature: 0.1,
      response_format: { type: 'json_object' },
      thinking: { type: 'disabled' }
    };

    Logger.log('DeepSeek request → model=' + AI_MODEL + ' ticket=' + ticket.id +
               ' chars=' + conversationText.length +
               ' customerMentions=' + customerMentions.length +
               ' customerPreferredIso=' + (customerPreferredIso || 'none'));

    const resp = UrlFetchApp.fetch(AI_ENDPOINT, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'Authorization': 'Bearer ' + apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const code = resp.getResponseCode();
    const raw = resp.getContentText();
    Logger.log('DeepSeek response ← HTTP ' + code + ' body(0..400)=' + raw.slice(0, 400));

    if (code < 200 || code >= 300) {
      Logger.log('DeepSeek HTTP error, falling back to heuristic');
      return heuristic();
    }

    let json;
    try { json = JSON.parse(raw); } catch (e) {
      Logger.log('DeepSeek response not JSON: ' + raw.slice(0, 200));
      return heuristic();
    }

    let content = json?.choices?.[0]?.message?.content || '';
    content = String(content).trim()
      .replace(/^```json\s*/i, '')
      .replace(/^```\s*/i, '')
      .replace(/```$/i, '')
      .trim();

    let parsed;
    try { parsed = JSON.parse(content); } catch (e) {
      const m = content.match(/\{[\s\S]*\}/);
      if (m) { try { parsed = JSON.parse(m[0]); } catch (_) {} }
    }
    if (!parsed || typeof parsed.callRequired !== 'boolean') {
      Logger.log('DeepSeek content unparseable: ' + content.slice(0, 300));
      return heuristic();
    }

    let proposedTime = parsed.proposedTime
      ? normalizeIST(parsed.proposedTime)
      : '';

    if (parsed.callRequired && customerPreferredIso) {
      const aiMs = parseAsIST(proposedTime).getTime();
      const custMs = parseAsIST(customerPreferredIso).getTime();
      const driftHours = Math.abs(aiMs - custMs) / (60 * 60 * 1000);
      if (isNaN(aiMs) || driftHours > 2) {
        Logger.log('⚠️ Customer-intent guard triggered: AI proposed ' + proposedTime +
                   ' but customer asked for ' + customerPreferredIso +
                   ' (drift ' + driftHours.toFixed(1) + 'h). Overriding.');
        proposedTime = customerPreferredIso;
        if (parsed.reason) {
          parsed.reason = 'Customer-stated preference honored: ' + parsed.reason;
        }
      }
    }

    if (parsed.callRequired && !isValidProposedTime(proposedTime)) {
      Logger.log('AI proposed invalid time "' + proposedTime + '", using fallback slot');
      proposedTime = customerPreferredIso && isValidProposedTime(customerPreferredIso)
        ? customerPreferredIso
        : fallbackSlotIST();
    }

    return {
      callRequired: !!parsed.callRequired,
      proposedTime: parsed.callRequired ? proposedTime : '',
      durationMinutes: Number(parsed.durationMinutes) || 30,
      reason: parsed.reason || '',
      _source: 'deepseek'
    };
  } catch (e) {
    Logger.log('evaluateConversationWithAI failed: ' + e.message);
    return heuristic();
  }
}

function testDeepSeek() {
  const key = getApiKey();
  if (!key) {
    Logger.log('❌ No API key. Run setApiKey("...") first.');
    return { success: false, error: 'No API key' };
  }
  Logger.log('API key present: ' + key.slice(0, 6) + '…' + key.slice(-4));
  Logger.log('Endpoint: ' + AI_ENDPOINT);
  Logger.log('Model: ' + AI_MODEL);

  const payload = {
    model: AI_MODEL,
    messages: [
      { role: 'system', content: 'Reply with JSON only.' },
      { role: 'user', content: 'Return exactly {"ok": true, "echo": "hello"}' }
    ],
    temperature: 0,
    thinking: { type: 'disabled' }
  };

  let resp;
  try {
    resp = UrlFetchApp.fetch(AI_ENDPOINT, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'Authorization': 'Bearer ' + key },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
  } catch (e) {
    Logger.log('❌ UrlFetchApp threw: ' + e.message);
    return { success: false, error: e.message };
  }

  const code = resp.getResponseCode();
  const raw = resp.getContentText();
  Logger.log('HTTP status: ' + code);
  Logger.log('Raw response (first 800 chars):\n' + raw.slice(0, 800));

  if (code < 200 || code >= 300) {
    Logger.log('❌ DeepSeek API returned an error. Common causes:');
    Logger.log('   • Invalid/expired API key');
    Logger.log('   • Insufficient balance');
    Logger.log('   • Wrong model name (use deepseek-flash or deepseek-v4-pro)');
    return { success: false, httpStatus: code, body: raw };
  }

  Logger.log('✅ DeepSeek API reachable and returned HTTP 200.');
  return { success: true, httpStatus: code, body: raw };
}

function testEvaluation() {
  const ss = getSpreadsheet();
  const tickets = readRows(ss.getSheetByName(TICKETS_SHEET), TICKET_HEADERS);
  const chats = readRows(ss.getSheetByName(CHATS_SHEET), CHAT_HEADERS);
  if (!tickets.length) { Logger.log('No tickets to test.'); return; }

  const t = tickets.find(x => x.status !== 'Closed') || tickets[0];
  const convo = chats.filter(c => String(c.ticketId) === String(t.id));
  Logger.log('Testing ticket #' + t.id + ' ("' + t.subject + '") with ' + convo.length + ' messages');

  const sortedChats = [...convo].sort(
    (a, b) => parseAsIST(a.timestamp) - parseAsIST(b.timestamp)
  );
  const transcript = sortedChats
    .map(c => `[${c.timestamp}] ${c.sender}: ${c.message}`)
    .join('\n').slice(0, 8000);
  const mentions = extractCustomerTimeMentions(transcript);
  Logger.log('Customer time mentions: ' + JSON.stringify(mentions));

  const hash = computeTicketContentHash(t, convo);
  Logger.log('Content hash: ' + hash);
  const tracker = getTrackerRow(t.id);
  Logger.log('Tracker state: ' + JSON.stringify(tracker));

  const result = evaluateConversationWithAI(t, convo);
  Logger.log('Result: ' + JSON.stringify(result));
  if (result.callRequired) {
    const ok = isValidProposedTime(result.proposedTime);
    Logger.log('Proposed time valid? ' + ok + ' (' + result.proposedTime + ')');
    Logger.log('IST render: ' + new Date(result.proposedTime).toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }));
  }
  return result;
}

// ================== PROPOSAL SCAN / ACTIONS ==================

/**
 * Only calls the AI when the ticket's conversation content actually changed
 * since the last review, AND there isn't already a live Pending proposal.
 */
function scanTicketsForCallProposals() {
  const ss = getSpreadsheet();
  const tickets   = readRows(ss.getSheetByName(TICKETS_SHEET), TICKET_HEADERS);
  const chats     = readRows(ss.getSheetByName(CHATS_SHEET), CHAT_HEADERS);
  const proposals = readRows(ss.getSheetByName(PROPOSALS_SHEET), PROPOSAL_HEADERS);

  const pendingTicketIds = new Set(
    proposals.filter(p => p.status === 'Pending').map(p => String(p.ticketId))
  );

  const created = [];
  const skipped = [];

  tickets.forEach(t => {
    const tId = String(t.id);

    if (String(t.status).toLowerCase() === 'closed') return;
    if (pendingTicketIds.has(tId)) {
      skipped.push({ ticketId: tId, reason: 'pending proposal exists' });
      return;
    }

    const convo = chats.filter(c => String(c.ticketId) === tId);
    if (convo.length < 2) return;

    const hash = computeTicketContentHash(t, convo);
    const tracker = getTrackerRow(tId);

    // *** Core dedupe: same conversation as last time → do NOT call AI again ***
    if (tracker && tracker.lastMessageHash === hash) {
      skipped.push({ ticketId: tId, reason: 'content unchanged since last review' });
      return;
    }

    let evalResult;
    try { evalResult = evaluateConversationWithAI(t, convo); }
    catch (e) {
      Logger.log('AI eval error for ticket ' + tId + ': ' + e.message);
      return;
    }

    // Record that we called AI on this content, whether or not it proposed a call
    upsertTracker(tId, {
      lastMessageCount: String(convo.length),
      lastMessageHash: hash,
      lastAiCalled: 'true',
      lastResult: evalResult.callRequired ? 'callRequired=true' : 'callRequired=false',
      lastProposalId: ''   // filled below if we create one
    });

    if (!evalResult.callRequired) return;
    if (!evalResult.proposedTime || !isValidProposedTime(evalResult.proposedTime)) {
      Logger.log('Skipping proposal for ticket ' + tId + ': invalid time ' + evalResult.proposedTime);
      return;
    }

    const propSheet = ss.getSheetByName(PROPOSALS_SHEET);
    const proposalId = nextId(propSheet);
    const now = toISTIso(new Date());
    propSheet.appendRow([
      proposalId, tId, t.customerEmail || '', evalResult.proposedTime,
      evalResult.durationMinutes, evalResult.reason, 'Pending',
      now, '', '', '', ''
    ]);
    pendingTicketIds.add(tId);
    created.push({
      proposalId, ticketId: tId, customerEmail: t.customerEmail,
      proposedTime: evalResult.proposedTime,
      durationMin: evalResult.durationMinutes,
      reason: evalResult.reason, status: 'Pending', createdAt: now
    });

    // Remember which proposal this content produced (used by escalation guard)
    upsertTracker(tId, { lastProposalId: String(proposalId) });
  });

  if (skipped.length) {
    Logger.log('scanTicketsForCallProposals skipped: ' +
      skipped.map(s => `#${s.ticketId}(${s.reason})`).join(', '));
  }

  return { success: true, created, skipped };
}

function getPendingProposals() {
  return readRows(getProposalsSheet(), PROPOSAL_HEADERS)
    .filter(p => p.status === 'Pending');
}

function approveProposal(proposalId, overrideDuration, note) {
  return _decideProposal(proposalId, 'Approved', null, overrideDuration, note);
}
function rejectProposal(proposalId, note) {
  return _decideProposal(proposalId, 'Rejected', null, null, note);
}
function modifyProposal(proposalId, newTime, newDuration, note) {
  if (!newTime) throw new Error('newTime required for modify.');
  return _decideProposal(proposalId, 'Modified', newTime, newDuration || 30, note);
}

function _decideProposal(proposalId, status, overrideTime, overrideDuration, note) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = getProposalsSheet();
    const row = findProposalRow(proposalId);
    if (row === -1) throw new Error('Proposal not found: ' + proposalId);

    const rowValues = sheet.getRange(row, 1, 1, PROPOSAL_HEADERS.length).getValues()[0];
    const ticketId        = String(rowValues[1]);
    const customerEmail   = String(rowValues[2] || '');
    const aiProposedTime  = String(rowValues[3]);
    const aiDuration      = Number(rowValues[4]) || 30;
    const reason          = String(rowValues[5] || '');
    const currentStatus   = String(rowValues[6] || '');

    if (currentStatus && currentStatus !== 'Pending' && currentStatus !== 'Escalated') {
      return { success: false, error: 'Proposal already ' + currentStatus };
    }

    let bookedTime = '';
    let bookedDuration = overrideDuration || aiDuration;

    if (status === 'Approved') {
      bookedTime = aiProposedTime;
    } else if (status === 'Modified') {
      bookedTime = normalizeIST(overrideTime);
      if (!bookedTime) throw new Error('Invalid modified time.');
    }

    let calendarEventId = '';
    if (status === 'Approved' || status === 'Modified') {
      if (!customerEmail) throw new Error('No customer email on ticket; cannot invite.');
      const start = parseAsIST(bookedTime);
      if (isNaN(start.getTime())) throw new Error('Invalid booked time.');

      const end = new Date(start.getTime() + bookedDuration * 60000);
      const csrEmail = Session.getEffectiveUser().getEmail() || getManagerEmail();
      const ticket = readRows(getTicketsSheet(), TICKET_HEADERS)
        .find(t => String(t.id) === ticketId);
      const summary = 'Support Call — ' + (ticket ? ticket.subject : ('Ticket #' + ticketId));
      const desc = (reason ? reason + '\n\n' : '') +
                   (note ? note + '\n\n' : '') +
                   'Ticket: #' + ticketId +
                   '\nTime (IST): ' + bookedTime +
                   '\nStatus: ' + status;
      const event = CalendarApp.getDefaultCalendar().createEvent(summary, start, end, {
        description: desc,
        guests: [customerEmail, csrEmail].filter(Boolean).join(','),
        sendInvites: true
      });
      calendarEventId = event.getId();
    }

    const now = toISTIso(new Date());
    sheet.getRange(row, 7).setValue(status);
    sheet.getRange(row, 9).setValue(now);
    sheet.getRange(row, 10).setValue(calendarEventId);
    sheet.getRange(row, 12).setValue(status === 'Rejected' ? '' : bookedTime);

    return { success: true, status, calendarEventId, bookedTime, bookedDuration };
  } finally {
    lock.releaseLock();
  }
}

// ================== SCHEDULED CHECK ==================
// ================== SCHEDULED CHECK ==================
function checkPendingProposals() {
  try {
    const props = PropertiesService.getScriptProperties();
    const last = Number(props.getProperty(PROP_LAST_AI_SCAN) || 0);
    const now = Date.now();
    if (now - last >= AI_SCAN_INTERVAL_MS) {
      scanTicketsForCallProposals();
      props.setProperty(PROP_LAST_AI_SCAN, String(now));
    }
  } catch (e) { 
    Logger.log('scan err: ' + e.message); 
  }

  const proposals = readRows(getProposalsSheet(), PROPOSAL_HEADERS);
  const now = Date.now();
  const manager = getManagerEmail();

  Logger.log(`--- Checking ${proposals.length} proposals for escalation. Manager: ${manager} ---`);

  proposals.forEach(p => {
    // 1. Must be Pending
    if (p.status !== 'Pending') {
      // Logger.log(`Skipping Proposal ${p.proposalId}: Status is ${p.status}`);
      return;
    }

    // 2. Must not have been notified already
    if (p.notifiedAt) {
      // Logger.log(`Skipping Proposal ${p.proposalId}: Already notified at ${p.notifiedAt}`);
      return;
    }

    // 3. Time calculation check
    const due = parseAsIST(p.proposedTime).getTime();
    if (isNaN(due)) {
      Logger.log(`❌ Proposal ${p.proposalId} has invalid time format: "${p.proposedTime}"`);
      return;
    }

    const msUntilDue = due - now;
    const minsUntilDue = Math.round(msUntilDue / 60000);

    // 4. Must be within the 30-minute window
    if (msUntilDue > ESCALATION_WINDOW_MS) {
      Logger.log(`Skipping Proposal ${p.proposalId}: Due in ${minsUntilDue} mins (Window is ${ESCALATION_WINDOW_MS / 60000} mins). Time: ${p.proposedTime}`);
      return;
    }

    // 5. Prevent escalation if the time has already passed by a long shot (e.g., yesterday)
    // We give a 15-minute grace period after the meeting time before abandoning it.
    if (msUntilDue < -(15 * 60 * 1000)) {
      Logger.log(`Skipping Proposal ${p.proposalId}: Missed the window entirely (Due ${minsUntilDue} mins ago).`);
      return;
    }

    Logger.log(`🚨 ESCALATION TRIGGERED for Proposal ${p.proposalId} (Ticket #${p.ticketId})! Due in ${minsUntilDue} mins.`);

    const chats = readRows(getChatsSheet(), CHAT_HEADERS)
      .filter(c => String(c.ticketId) === String(p.ticketId))
      .sort((a, b) => parseAsIST(a.timestamp) - parseAsIST(b.timestamp));
    
    const ticket = readRows(getTicketsSheet(), TICKET_HEADERS)
      .find(t => String(t.id) === String(p.ticketId));

    const transcript = chats.map(c => `[${c.timestamp}] ${c.sender}: ${c.message}`).join('\n');
    const subject = `[Escalation] Unattended call proposal — Ticket #${p.ticketId}`;
    const body =
`Hi Manager,

The following call proposal has not been acted upon by the support representative and is due within 30 minutes (IST).

Ticket: #${p.ticketId}
Subject: ${ticket ? ticket.subject : '(unknown)'}
Customer email: ${p.customerEmail || '(not captured)'}
Proposed time (IST): ${p.proposedTime}
Duration: ${p.durationMin} minutes
Reason: ${p.reason}

--- Conversation ---
${transcript.slice(0, 8000)}

Please take appropriate action.
— Alphabet Support Portal`;

    try {
      MailApp.sendEmail({ to: manager, subject, body });
      
      // Stamp the notifiedAt column so it doesn't spam the manager
      const sheet = getProposalsSheet();
      const row = findProposalRow(p.proposalId);
      if (row > 0) {
        sheet.getRange(row, 11).setValue(toISTIso(new Date()));
      }
      
      Logger.log(`✅ Escalation email sent successfully for proposal ${p.proposalId} to ${manager}`);
    } catch (e) {
      Logger.log(`❌ Escalation email FAILED for proposal ${p.proposalId}: ` + e.message);
    }
  });
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'checkPendingProposals') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('checkPendingProposals')
    .timeBased().everyMinutes(1).create();
  Logger.log('Trigger installed: checkPendingProposals every 1 min');
}

// ================== DIAGNOSTICS ==================
function diagnoseGmail() {
  Logger.log('Effective user: ' + (Session.getEffectiveUser().getEmail() || '(unknown)'));
  Logger.log('Manager email: ' + getManagerEmail());
  Logger.log('API key present: ' + (getApiKey() ? 'yes' : 'no'));
  Logger.log('Script timezone: ' + Session.getScriptTimeZone());
  try {
    Logger.log('Gmail threads: ' + GmailApp.getInboxThreads(0, 5).length);
  } catch (e) { Logger.log('Gmail FAILED: ' + e.message); }
  try {
    const c = CalendarApp.getDefaultCalendar();
    Logger.log('Calendar: ' + c.getName() + ' / tz=' + c.getTimeZone());
  } catch (e) { Logger.log('Calendar FAILED: ' + e.message); }
}

function doGet() {
  getSpreadsheet();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Alphabet Support Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}