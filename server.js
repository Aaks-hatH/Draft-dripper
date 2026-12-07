import 'dotenv/config';
import express from 'express';
import { google } from 'googleapis';
import fs from 'fs';
import crypto from 'crypto';

const PORT = process.env.PORT || 3000;
const BASE = (process.env.BASE_URL || process.env.RENDER_EXTERNAL_URL || `http://localhost:${PORT}`).replace(/\/+$/, '');
const SECURE = BASE.startsWith('https') ? '; Secure' : '';
const oauth = new google.auth.OAuth2(process.env.GOOGLE_CLIENT_ID, process.env.GOOGLE_CLIENT_SECRET, `${BASE}/auth/callback`);
const FILE = 'state.json';
const def = { tokens: null, email: null, queue: [], sent: [], failed: [], running: false, day: '', todayCount: 0, nextAt: null, log: [], settings: { perDay: 200, startHour: 9, endHour: 19 } };
let S = fs.existsSync(FILE) ? { ...def, ...JSON.parse(fs.readFileSync(FILE, 'utf8')) } : { ...def };
const save = () => fs.writeFileSync(FILE, JSON.stringify(S, null, 1));
const log = (m) => { S.log.unshift({ t: new Date().toISOString(), m }); S.log = S.log.slice(0, 50); save(); };

oauth.on('tokens', (t) => { S.tokens = { ...S.tokens, ...t }; save(); });
const gmail = () => { oauth.setCredentials(S.tokens); return google.gmail({ version: 'v1', auth: oauth }); };

async function loadDrafts() {
  const g = gmail();
  let ids = [], pageToken;
  do {
    const r = await g.users.drafts.list({ userId: 'me', maxResults: 500, pageToken });
    ids.push(...(r.data.drafts || []).map((d) => d.id));
    pageToken = r.data.nextPageToken;
  } while (pageToken);
  const known = new Set([...S.queue, ...S.sent, ...S.failed].map((d) => d.id));
  const fresh = ids.filter((id) => !known.has(id));
  for (let i = 0; i < fresh.length; i += 10) {
    await Promise.all(fresh.slice(i, i + 10).map(async (id) => {
      try {
        const r = await g.users.drafts.get({ userId: 'me', id, format: 'metadata' });
        const h = Object.fromEntries((r.data.message.payload.headers || []).map((x) => [x.name.toLowerCase(), x.value]));
        S.queue.push({ id, to: h.to || '', subject: h.subject || '(no subject)' });
      } catch { /* skip unreadable draft */ }
    }));
  }
  const live = new Set(ids);
  S.queue = S.queue.filter((d) => live.has(d.id));
  save();
  log(`Loaded drafts: ${fresh.length} new, ${S.queue.length} queued`);
}

let timer;
function schedule(ms) {
  clearTimeout(timer);
  S.nextAt = Date.now() + ms;
  timer = setTimeout(tick, ms);
}

async function tick() {
  if (!S.running) return;
  const now = new Date();
  const day = now.toDateString();
  if (S.day !== day) { S.day = day; S.todayCount = 0; }
  const { perDay, startHour, endHour } = S.settings;
  const h = now.getHours() + now.getMinutes() / 60;
  if (!S.queue.length) { S.running = false; S.nextAt = null; log('Queue empty. All drafts sent.'); return; }
  if (S.todayCount >= perDay || h < startHour || h >= endHour) return schedule(60000);

  const item = S.queue[0];
  try { await refreshSheet(); } catch (e) { S.running = false; S.nextAt = null; log(`Paused: cannot read sheet (${e.message})`); return; }
  const why = screen(item);
  if (why) { S.queue.shift(); S.failed.push({ ...item, error: why }); log(`Skipped ${item.to}: ${why}`); return schedule(200); }
  if (!item.to) {
    S.queue.shift(); S.failed.push({ ...item, error: 'Draft has no recipient' });
    log(`Skipped "${item.subject}": no recipient`); return schedule(200);
  }
  try {
    await gmail().users.drafts.send({ userId: 'me', requestBody: { id: item.id } });
    S.queue.shift(); S.sent.push({ ...item, at: now.toISOString() }); S.todayCount++;
    log(`Sent to ${item.to}: ${item.subject}`);
    await markSent(item, now).catch((e) => log(`Sheet update failed for ${item.to}: ${e.message}`));
  } catch (e) {
    const code = e.code || e.response?.status;
    if (code === 404) {
      S.queue.shift(); S.failed.push({ ...item, error: 'Draft no longer exists' });
      log(`Skipped "${item.subject}": draft not found`);
    } else {
      S.running = false; S.nextAt = null;
      log(`Paused on error (${code || 'network'}): ${e.message}`);
      return;
    }
  }
  save();
  const interval = ((endHour - startHour) * 3600e3) / perDay;
  schedule(interval * (0.7 + Math.random() * 0.6));
}

// ---------- Google Sheet (Outreach Tracker + Do Not Contact) ----------
const SHEET_ID = process.env.SHEET_ID || '1UGnDIN-12sVfC6xAzn6WDEYV0SvyY9yccx529rBE2yU';
const TRACKER_TAB = process.env.TRACKER_TAB || 'Outreach Tracker';
const DNC_TAB = process.env.DNC_TAB || 'Do Not Contact';
const MAX_PER_DAY = +process.env.MAX_PER_DAY || 450;
const REQUIRE_MATCH = process.env.REQUIRE_MATCH === '1';
const BLOCKED = /opt(ed)?.?out|do not contact|dnc|bounc|interested|repl|unsubscrib|suppress|invalid|review/i;
const sheets = () => { oauth.setCredentials(S.tokens); return google.sheets({ version: 'v4', auth: oauth }); };
const emailOf = (v) => (String(v || '').match(/[^\s<>,;"']+@[^\s<>,;"']+\.[^\s<>,;"']+/) || [''])[0].toLowerCase();
const colLetter = (i) => { let n = i + 1, s = ''; while (n > 0) { s = String.fromCharCode(65 + ((n - 1) % 26)) + s; n = Math.floor((n - 1) / 26); } return s; };
const hasSheetScope = () => !!S.tokens?.scope?.includes('spreadsheets');
const readTab = async (tab) => (await sheets().spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `'${tab}'` })).data.values || [];
let SH = { at: 0, rows: new Map(), dnc: new Set(), cols: null };

async function refreshSheet(force) {
  if (!force && Date.now() - SH.at < 10 * 60e3) return;
  if (!hasSheetScope()) throw new Error('Click Reconnect and approve Google Sheets access');
  const [t, d] = await Promise.all([readTab(TRACKER_TAB), readTab(DNC_TAB)]);
  const header = t.slice(0, 15).findIndex((r) => r.some((c) => /e-?mail/i.test(c)));
  if (header < 0) throw new Error(`No "email" column found in "${TRACKER_TAB}"`);
  const h = t[header].map((c) => String(c).trim());
  const status = h.findIndex((c) => /^status$/i.test(c));
  if (status < 0) throw new Error(`No "Status" column in "${TRACKER_TAB}". Headers found: ${h.join(', ')}`);
  const cols = { email: h.findIndex((c) => /e-?mail/i.test(c)), status, sent: h.findIndex((c, i) => i !== status && /sent|date/i.test(c)) };
  const rows = new Map();
  t.slice(header + 1).forEach((r, i) => {
    const e = emailOf(r[cols.email]);
    if (e && !rows.has(e)) rows.set(e, { row: header + i + 2, status: String(r[status] || '') });
  });
  SH = { at: Date.now(), rows, cols, dnc: new Set(d.flat().map(emailOf).filter(Boolean)) };
}

function screen(item) {
  const e = emailOf(item.to);
  if (!e) return null;
  if (SH.dnc.has(e)) return 'On Do Not Contact list';
  const r = SH.rows.get(e);
  if (!r) return REQUIRE_MATCH ? 'Not in Outreach Tracker' : null;
  return BLOCKED.test(r.status) ? `Sheet status: ${r.status}` : null;
}

function screenQueue() {
  const keep = [];
  for (const d of S.queue) { const why = screen(d); if (why) S.failed.push({ ...d, error: why }); else keep.push(d); }
  const n = S.queue.length - keep.length;
  S.queue = keep; save();
  if (n) log(`Sheet check removed ${n} drafts from the queue`);
}

async function markSent(item, when) {
  const r = SH.rows.get(emailOf(item.to));
  if (!r) return;
  const next = /sent|follow/i.test(r.status) ? 'Follow-Up Sent' : 'Sent';
  const at = (c) => `'${TRACKER_TAB}'!${colLetter(c)}${r.row}`;
  const data = [{ range: at(SH.cols.status), values: [[next]] }];
  if (SH.cols.sent >= 0) data.push({ range: at(SH.cols.sent), values: [[when.toLocaleDateString('en-CA')]] });
  await sheets().spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: 'USER_ENTERED', data } });
  r.status = next;
}
const sheetInfo = () => ({ connected: hasSheetScope(), tab: TRACKER_TAB, tracked: SH.rows.size, dnc: SH.dnc.size });

// ---------- Password sign-in ----------
const PW = process.env.APP_PASSWORD;
if (!PW || PW.length < 8) { console.error('Set APP_PASSWORD (8+ characters) in .env'); process.exit(1); }
const SECRET = process.env.SESSION_SECRET || crypto.createHash('sha256').update('dd:' + PW).digest('hex');
const sign = (v) => crypto.createHmac('sha256', SECRET).update(v).digest('hex');
const hash = (v) => crypto.createHash('sha256').update(String(v)).digest();
const safeEq = (a, b) => crypto.timingSafeEqual(hash(a), hash(b));
const isAuthed = (req) => {
  const m = /(?:^|;\s*)dd_session=([^;]+)/.exec(req.headers.cookie || '');
  if (!m) return false;
  const [exp, sig] = m[1].split('.');
  return !!sig && Date.now() < +exp && safeEq(sig, sign(exp));
};
const fails = new Map();

const app = express();
app.set('trust proxy', 1);
app.use(express.json());
app.use((req, res, next) => {
  const o = req.headers.origin;
  if (req.method === 'POST' && o && o !== BASE) return res.status(403).json({ error: 'Bad origin' });
  next();
});
app.get('/health', (_req, res) => res.send('ok'));
app.get('/login', (req, res) => (isAuthed(req) ? res.redirect('/') : res.sendFile('login.html', { root: process.cwd() })));
app.post('/login', (req, res) => {
  const f = fails.get(req.ip) || { n: 0, until: 0 };
  if (Date.now() > f.until) f.n = 0;
  if (f.n >= 5) return res.status(429).json({ error: 'Too many attempts. Try again in 15 minutes.' });
  if (!safeEq(req.body?.password || '', PW)) {
    fails.set(req.ip, { n: f.n + 1, until: Date.now() + 15 * 60e3 });
    return res.status(401).json({ error: 'Wrong password' });
  }
  fails.delete(req.ip);
  const exp = Date.now() + 7 * 864e5;
  res.setHeader('Set-Cookie', `dd_session=${exp}.${sign(String(exp))}; HttpOnly; SameSite=Lax; Path=/; Max-Age=604800${SECURE}`);
  res.json({ ok: true });
});
app.post('/logout', (_req, res) => { res.setHeader('Set-Cookie', `dd_session=; HttpOnly; SameSite=Lax; Path=/; Max-Age=0${SECURE}`); res.json({ ok: true }); });
app.use((req, res, next) => isAuthed(req) ? next() : req.path.startsWith('/api') ? res.status(401).json({ error: 'Not signed in' }) : res.redirect('/login'));
const pageRoot = () => process.cwd() + (fs.existsSync('public/index.html') ? '/public' : '');
app.get(['/', '/index.html'], (_req, res) => res.sendFile('index.html', { root: pageRoot() }, (e) => e && res.status(404).send('index.html not found. Put it in a folder named "public" next to server.js.')));
app.use(express.static('public'));

app.get('/auth/login', (_req, res) =>
  res.redirect(oauth.generateAuthUrl({ access_type: 'offline', prompt: 'consent', scope: ['https://www.googleapis.com/auth/gmail.compose', 'https://www.googleapis.com/auth/spreadsheets'] })));

app.get('/auth/callback', async (req, res) => {
  try {
    const { tokens } = await oauth.getToken(String(req.query.code));
    S.tokens = { ...S.tokens, ...tokens };
    S.email = (await gmail().users.getProfile({ userId: 'me' })).data.emailAddress;
    log(`Connected ${S.email}`);
    res.redirect('/');
  } catch (e) { res.status(500).send('Sign-in failed: ' + e.message); }
});

const wrap = (fn) => async (req, res) => { try { res.json(await fn(req)); } catch (e) { res.status(500).json({ error: e.message }); } };
const status = () => ({
  authed: !!S.tokens, email: S.email, running: S.running, nextAt: S.nextAt,
  queued: S.queue.length, sent: S.sent.length, failed: S.failed.length, todayCount: S.todayCount,
  sheet: sheetInfo(), settings: S.settings, upcoming: S.queue.slice(0, 25), failedList: S.failed.slice(-10), log: S.log,
});

app.get('/api/status', (_req, res) => res.json(status()));
app.post('/api/load', wrap(async () => { await loadDrafts(); await refreshSheet(true); screenQueue(); return status(); }));
app.post('/api/start', wrap(async () => { if (!S.tokens) throw new Error('Connect Gmail first'); S.running = true; save(); log('Started'); schedule(500); return status(); }));
app.post('/api/pause', wrap(async () => { S.running = false; S.nextAt = null; clearTimeout(timer); save(); log('Paused'); return status(); }));
app.post('/api/skip', wrap(async (req) => { S.queue = S.queue.filter((d) => d.id !== req.body.id); save(); return status(); }));
app.post('/api/retry-failed', wrap(async () => { S.queue.push(...S.failed.map(({ error, ...d }) => d)); S.failed = []; save(); return status(); }));
app.post('/api/settings', wrap(async (req) => {
  const c = (v, lo, hi, d) => Math.min(hi, Math.max(lo, Number.isFinite(+v) ? +v : d));
  const s = req.body;
  S.settings = { perDay: c(s.perDay, 1, MAX_PER_DAY, 200), startHour: c(s.startHour, 0, 23, 9), endHour: c(s.endHour, 1, 24, 19) };
  if (S.settings.endHour <= S.settings.startHour) S.settings.endHour = Math.min(24, S.settings.startHour + 1);
  save(); return status();
}));

if (S.running) schedule(2000);
app.listen(PORT, process.env.BASE_URL || process.env.RENDER ? '0.0.0.0' : '127.0.0.1', () => console.log(`Draft Dripper running at ${BASE}`));
