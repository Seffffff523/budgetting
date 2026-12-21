'use strict';
/*
 * Household budget — single-file Express app for two people.
 *
 * Storage:
 *   - Online (Vercel): Upstash Redis, used automatically when its env vars are present
 *     (KV_REST_API_URL + KV_REST_API_TOKEN, or UPSTASH_REDIS_REST_URL + UPSTASH_REDIS_REST_TOKEN).
 *     The data can always be downloaded as / restored from an Excel file.
 *   - Local: budget.xlsx next to this file (sheets: Income, Debts, Payments).
 *
 * Local:   npm install && npm start   -> http://localhost:3000
 * Vercel:  see README.md
 *
 * Settings (environment variables):
 *   APP_USERS       username:password:Display Name, comma separated
 *                   e.g.  owen:s3cret:Owen,angie:an0ther:Angie
 *   SESSION_SECRET  optional; random string used to sign login cookies
 *   APP_TZ          optional; time zone for "today" (default Asia/Manila)
 *   APP_START_MONTH optional; first month of the budget, YYYY-MM (default 2027-01)
 */
const express = require('express');
const ExcelJS = require('exceljs');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');

const PORT = Number(process.env.PORT) || 3000;
const ON_VERCEL = !!process.env.VERCEL;
const DATA_FILE = process.env.BUDGET_FILE || path.join(__dirname, 'budget.xlsx');
const TZ = process.env.APP_TZ || 'Asia/Manila';
// Budget starts here: earlier months are never shown or counted.
const START_MONTH = /^\d{4}-(0[1-9]|1[0-2])$/.test(process.env.APP_START_MONTH || '') ? process.env.APP_START_MONTH : '2027-01';
const REDIS_URL = process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL;
const REDIS_TOKEN = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;

// ---- Users --------------------------------------------------------------------
// Local fallback only. Online, set APP_USERS in Vercel instead (never commit real passwords).
const LOCAL_USERS = 'owen:change-me-1:Owen,angie:change-me-2:Angie';
function parseUsers(spec) {
  const users = {};
  for (const part of String(spec || '').split(',')) {
    const [u, pw, ...rest] = part.split(':');
    const username = (u || '').trim().toLowerCase();
    if (!/^[a-z0-9_-]{1,40}$/.test(username) || !pw) continue;
    users[username] = { password: pw.trim(), name: (rest.join(':').trim() || username).slice(0, 30) };
  }
  return users;
}
const USERS = parseUsers(process.env.APP_USERS || (ON_VERCEL ? '' : LOCAL_USERS));
const USER_KEYS = Object.keys(USERS);
const ownerName = (u) => (USERS[u] ? USERS[u].name : u || 'Unknown');

// ---- Session secret -----------------------------------------------------------
const SECRET_FILE = path.join(__dirname, '.session-secret');
const SECRET = (() => {
  if (process.env.SESSION_SECRET) return process.env.SESSION_SECRET;
  if (ON_VERCEL) {
    // Stable across cold starts without extra setup: derived from other secrets.
    return crypto.createHash('sha256').update(`budget|${process.env.APP_USERS}|${REDIS_TOKEN}`).digest('hex');
  }
  try {
    return fs.readFileSync(SECRET_FILE, 'utf8').trim();
  } catch {
    const s = crypto.randomBytes(32).toString('hex');
    fs.writeFileSync(SECRET_FILE, s);
    return s;
  }
})();
const COOKIE = 'budget_session';
const SESSION_DAYS = 30;

// ---- Data schema (also the Excel layout) --------------------------------------
const SCHEMA = {
  Income: [
    { key: 'id', header: 'ID', width: 11 },
    { key: 'date', header: 'Date', type: 'date', width: 12 },
    { key: 'source', header: 'Source', width: 24 },
    { key: 'type', header: 'Type', width: 14 },
    { key: 'amount', header: 'Amount', type: 'number', money: true, width: 14 },
    { key: 'addedBy', header: 'Added By', width: 12 },
    { key: 'createdAt', header: 'Created At', width: 22 },
    { key: 'owner', header: 'Owner', width: 10 },
  ],
  Debts: [
    { key: 'id', header: 'ID', width: 11 },
    { key: 'name', header: 'Name', width: 24 },
    { key: 'monthly', header: 'Monthly Amount', type: 'number', money: true, width: 16 },
    { key: 'dueDay', header: 'Due Day', type: 'number', width: 9 },
    { key: 'totalBalance', header: 'Total Balance', type: 'number', money: true, optional: true, width: 16 },
    { key: 'startMonth', header: 'Start Month', type: 'month', width: 12 },
    { key: 'endMonth', header: 'End Month', type: 'month', width: 12 },
    { key: 'notes', header: 'Notes', width: 28 },
    { key: 'createdAt', header: 'Created At', width: 22 },
    { key: 'owner', header: 'Owner', width: 10 },
  ],
  Payments: [
    { key: 'id', header: 'ID', width: 11 },
    { key: 'debtId', header: 'Debt ID', width: 11 },
    { key: 'debtName', header: 'Debt Name', width: 24 },
    { key: 'month', header: 'For Month', type: 'month', width: 11 },
    { key: 'amount', header: 'Amount', type: 'number', money: true, width: 14 },
    { key: 'paidDate', header: 'Paid Date', type: 'date', width: 12 },
    { key: 'paidBy', header: 'Paid By', width: 12 },
    { key: 'createdAt', header: 'Created At', width: 22 },
  ],
  Expenses: [
    { key: 'id', header: 'ID', width: 11 },
    { key: 'date', header: 'Date', type: 'date', width: 12 },
    { key: 'category', header: 'Category', width: 14 },
    { key: 'note', header: 'Note', width: 28 },
    { key: 'amount', header: 'Amount', type: 'number', money: true, width: 14 },
    { key: 'spentBy', header: 'Spent By', width: 12 },
    { key: 'createdAt', header: 'Created At', width: 22 },
    { key: 'owner', header: 'Owner', width: 10 },
  ],
  Savings: [
    { key: 'id', header: 'ID', width: 11 },
    { key: 'date', header: 'Date', type: 'date', width: 12 },
    { key: 'kind', header: 'In/Out', width: 8 },
    { key: 'amount', header: 'Amount', type: 'number', money: true, width: 14 },
    { key: 'note', header: 'Note', width: 28 },
    { key: 'owner', header: 'By', width: 10 },
    { key: 'createdAt', header: 'Created At', width: 22 },
  ],
};
const OPTIONAL_SHEETS = ['Expenses', 'Savings'];
const emptyDb = () => ({ Income: [], Debts: [], Payments: [], Expenses: [], Savings: [] });

class UserError extends Error {}

function cellVal(v, type) {
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if ('result' in v) v = v.result; // formula
    else if (Array.isArray(v.richText)) v = v.richText.map((t) => t.text).join('');
    else if ('text' in v) v = v.text; // hyperlink
  }
  if (v instanceof Date) {
    const s = v.toISOString(); // exceljs dates are UTC
    return type === 'month' ? s.slice(0, 7) : s.slice(0, 10);
  }
  if (type === 'number') {
    const n = typeof v === 'number' ? v : parseFloat(String(v ?? '').replace(/[^0-9.-]/g, ''));
    return Number.isFinite(n) ? n : 0;
  }
  return v == null ? '' : String(v).trim();
}

/** Coerce any stored/imported record set into the schema's shape. */
function normalizeDb(raw) {
  const db = emptyDb();
  for (const [name, cols] of Object.entries(SCHEMA)) {
    for (const r of (raw && Array.isArray(raw[name]) && raw[name]) || []) {
      const rec = {};
      for (const c of cols) rec[c.key] = cellVal(r[c.key], c.type);
      if (rec.id) db[name].push(rec);
    }
  }
  fillOwners(db);
  return db;
}

/** Older records have no owner: match the display name they were saved with, else the first user. */
function fillOwners(db) {
  const byName = {};
  for (const u of USER_KEYS) byName[USERS[u].name.toLowerCase()] = u;
  const pick = (rec, nameField) => {
    const o = String(rec.owner || '').toLowerCase();
    if (USERS[o]) return (rec.owner = o);
    const fromName = byName[String(rec[nameField] || '').toLowerCase()];
    rec.owner = fromName || (rec.owner ? o : USER_KEYS[0] || '');
  };
  db.Income.forEach((r) => pick(r, 'addedBy'));
  db.Expenses.forEach((r) => pick(r, 'spentBy'));
  db.Debts.forEach((r) => pick(r, '-'));
  db.Savings.forEach((r) => {
    pick(r, '-');
    if (r.kind !== 'out') r.kind = 'in';
  });
}

function workbookToDb(wb, { strict = false } = {}) {
  const raw = emptyDb();
  for (const [name, cols] of Object.entries(SCHEMA)) {
    const ws = wb.getWorksheet(name);
    if (!ws) {
      if (strict && !OPTIONAL_SHEETS.includes(name)) throw new UserError(`That file has no "${name}" sheet. Upload a file downloaded from this app.`);
      continue;
    }
    ws.eachRow((row, i) => {
      if (i === 1) return;
      const rec = {};
      cols.forEach((c, j) => (rec[c.key] = row.getCell(j + 1).value));
      raw[name].push(rec);
    });
  }
  return normalizeDb(raw);
}

function dbToWorkbook(db) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Household Budget';
  const income = [...db.Income].sort((a, b) => a.date.localeCompare(b.date));
  const payments = [...db.Payments].sort((a, b) => a.month.localeCompare(b.month) || a.paidDate.localeCompare(b.paidDate));
  const expenses = [...db.Expenses].sort((a, b) => a.date.localeCompare(b.date));
  const savings = [...db.Savings].sort((a, b) => a.date.localeCompare(b.date));
  const rows = { Income: income, Debts: db.Debts, Payments: payments, Expenses: expenses, Savings: savings };
  for (const [name, cols] of Object.entries(SCHEMA)) {
    const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1 }] });
    ws.columns = cols.map((c) => ({
      header: c.header,
      key: c.key,
      width: c.width || 14,
      style: c.money ? { numFmt: '"₱"#,##0.00' } : {},
    }));
    const head = ws.getRow(1);
    head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1D2330' } };
    for (const r of rows[name]) ws.addRow(cols.map((c) => (c.optional && !r[c.key] ? null : r[c.key])));
  }
  return wb;
}

// ---- Storage backends ---------------------------------------------------------
// Each store: load() -> { db, version }, save(db, version) -> true, or false if
// someone else saved in between (the caller then retries on fresh data).

const PW_FILE = path.join(path.dirname(DATA_FILE), '.passwords.json');
const excelStore = {
  kind: 'excel',
  // Changed passwords live in their own git-ignored file, never in budget.xlsx.
  async getAuth(username) {
    try {
      return JSON.parse(await fs.promises.readFile(PW_FILE, 'utf8'))[username] || null;
    } catch {
      return null;
    }
  },
  async setAuth(username, rec) {
    let all = {};
    try {
      all = JSON.parse(await fs.promises.readFile(PW_FILE, 'utf8'));
    } catch {}
    all[username] = rec;
    await fs.promises.writeFile(PW_FILE + '.tmp', JSON.stringify(all, null, 2));
    await fs.promises.rename(PW_FILE + '.tmp', PW_FILE);
  },
  async load() {
    if (!fs.existsSync(DATA_FILE)) return { db: emptyDb(), version: null };
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(DATA_FILE);
    return { db: workbookToDb(wb), version: null };
  },
  async save(db) {
    const tmp = DATA_FILE + '.tmp';
    await dbToWorkbook(db).xlsx.writeFile(tmp);
    try {
      await fs.promises.rename(tmp, DATA_FILE);
    } catch (e) {
      await fs.promises.unlink(tmp).catch(() => {});
      if (['EBUSY', 'EPERM', 'EACCES'].includes(e.code)) {
        throw new UserError('budget.xlsx is open in another program (Excel?). Close it and try again.');
      }
      throw e;
    }
    return true;
  },
};

const KEY_DATA = 'budget:data';
const KEY_VER = 'budget:version';
const KEY_AUTH = 'budget:auth';
// Compare-and-set: only write if nobody saved since we read.
const CAS_SCRIPT = `
local v = redis.call('GET', KEYS[2])
if (v or '0') ~= ARGV[1] then return 0 end
redis.call('SET', KEYS[1], ARGV[2])
redis.call('SET', KEYS[2], ARGV[3])
return 1`;

function makeRedisStore() {
  const { Redis } = require('@upstash/redis');
  const redis = new Redis({ url: REDIS_URL, token: REDIS_TOKEN, automaticDeserialization: false });
  return {
    kind: 'redis',
    async load() {
      const [data, ver] = await redis.mget(KEY_DATA, KEY_VER);
      return { db: data ? normalizeDb(JSON.parse(data)) : emptyDb(), version: ver || '0' };
    },
    async save(db, version) {
      const next = String(Number(version || 0) + 1);
      const ok = await redis.eval(CAS_SCRIPT, [KEY_DATA, KEY_VER], [version || '0', JSON.stringify(db), next]);
      return Number(ok) === 1;
    },
    async getAuth(username) {
      const v = await redis.hget(KEY_AUTH, username);
      return v ? JSON.parse(v) : null;
    },
    async setAuth(username, rec) {
      await redis.hset(KEY_AUTH, { [username]: JSON.stringify(rec) });
    },
  };
}

const store = REDIS_URL && REDIS_TOKEN ? makeRedisStore() : ON_VERCEL ? null : excelStore;

async function loadDb() {
  return (await store.load()).db;
}

// Serialize writes inside this process, and retry if another server instance won a race.
let queue = Promise.resolve();
function mutate(fn) {
  const run = queue.then(async () => {
    for (let attempt = 0; attempt < 5; attempt++) {
      const { db, version } = await store.load();
      const result = await fn(db);
      if (await store.save(db, version)) return result;
    }
    throw new UserError('Your partner was saving at the same moment. Please try again.');
  });
  queue = run.catch(() => {});
  return run;
}

// ---- Helpers ------------------------------------------------------------------
const peso = new Intl.NumberFormat('en-PH', { style: 'currency', currency: 'PHP' });
const fmt = (n) => peso.format(Math.round((n || 0) * 100) / 100);
const esc = (s) =>
  String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const pad = (n) => String(n).padStart(2, '0');
const sum = (arr, f = (x) => x.amount) => arr.reduce((t, x) => t + (f(x) || 0), 0);
const newId = () => crypto.randomBytes(4).toString('hex');
const nowIso = () => new Date().toISOString();
const EPS = 0.005;

// Dates follow APP_TZ (default Asia/Manila), not the server's clock zone (UTC on Vercel).
const ymdFmt = new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' });
const dayStr = (offsetDays = 0) => ymdFmt.format(new Date(Date.now() + offsetDays * 864e5));
const todayStr = () => dayStr(0);
function addMonths(m, n) {
  let [y, mo] = m.split('-').map(Number);
  mo += n;
  y += Math.floor((mo - 1) / 12);
  mo = (((mo - 1) % 12) + 12) % 12 + 1;
  return `${y}-${pad(mo)}`;
}
function daysInMonth(m) {
  const [y, mo] = m.split('-').map(Number);
  return new Date(y, mo, 0).getDate();
}
function monthLabel(m) {
  const [y, mo] = m.split('-').map(Number);
  return new Date(y, mo - 1, 1).toLocaleString('en-US', { month: 'long', year: 'numeric' });
}
function shortMonth(m) {
  const [y, mo] = m.split('-').map(Number);
  return new Date(y, mo - 1, 1).toLocaleString('en-US', { month: 'short', year: 'numeric' });
}
function dateLabel(d) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return esc(d);
  const [y, mo, da] = d.split('-').map(Number);
  return new Date(y, mo - 1, da).toLocaleString('en-US', { month: 'short', day: 'numeric' });
}
const daysBetween = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 86400000);
const isMonth = (s) => /^\d{4}-(0[1-9]|1[0-2])$/.test(s || '');
const isDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(s || '') && !Number.isNaN(Date.parse(s));
function parseAmount(s, { allowZero = false } = {}) {
  const n = parseFloat(String(s ?? '').replace(/[₱,\s]/g, ''));
  if (!Number.isFinite(n) || n < 0 || (!allowZero && n === 0)) return null;
  return Math.round(n * 100) / 100;
}
const clean = (s, max = 120) => String(s ?? '').trim().slice(0, max);

// ---- Budget math --------------------------------------------------------------
/** Debts that fall due in month `m`, with payment status. */
function debtsForMonth(db, m) {
  const today = todayStr();
  const out = [];
  for (const d of db.Debts) {
    if (!isMonth(d.startMonth) || m < d.startMonth) continue;
    if (d.endMonth && m > d.endMonth) continue;
    const pays = db.Payments.filter((p) => p.debtId === d.id);
    const paidBefore = sum(pays.filter((p) => p.month < m));
    const thisPays = pays.filter((p) => p.month === m);
    const paidNow = sum(thisPays);

    let due = d.monthly;
    let balanceLeft = null;
    if (d.totalBalance > 0) {
      const remainingBefore = d.totalBalance - paidBefore;
      if (remainingBefore <= EPS && paidNow <= EPS) continue; // already paid off
      due = Math.max(0, Math.min(d.monthly, remainingBefore));
      balanceLeft = Math.max(0, d.totalBalance - paidBefore - paidNow);
    }
    const unpaid = Math.max(0, due - paidNow);
    const day = Math.min(Math.max(1, d.dueDay || 1), daysInMonth(m));
    const dueDate = `${m}-${pad(day)}`;
    const daysLeft = daysBetween(today, dueDate);

    let status;
    if (unpaid <= EPS) status = 'paid';
    else if (daysLeft < 0) status = 'overdue';
    else if (paidNow > EPS) status = 'partial';
    else if (daysLeft <= 3) status = 'soon';
    else status = 'upcoming';

    out.push({ debt: d, due, paidNow, unpaid, dueDate, daysLeft, status, payments: thisPays, balanceLeft });
  }
  const rank = { overdue: 0, soon: 1, partial: 2, upcoming: 3, paid: 4 };
  return out.sort((a, b) => rank[a.status] - rank[b.status] || a.dueDate.localeCompare(b.dueDate));
}

function monthSummary(db, m) {
  const income = db.Income.filter((r) => r.date.slice(0, 7) === m).sort((a, b) => b.date.localeCompare(a.date));
  const debts = debtsForMonth(db, m);
  const totalIncome = sum(income);
  const debtsDue = sum(debts, (x) => x.due);
  const paid = sum(debts, (x) => x.paidNow);
  const unpaid = sum(debts, (x) => x.unpaid);
  const expenses = db.Expenses.filter((e) => e.date.slice(0, 7) === m).sort((a, b) => b.date.localeCompare(a.date) || b.createdAt.localeCompare(a.createdAt));
  const spent = sum(expenses);
  const sav = db.Savings.filter((r) => r.date.slice(0, 7) === m);
  const savedIn = sum(sav.filter((r) => r.kind === 'in'));
  const savedOut = sum(sav.filter((r) => r.kind === 'out'));
  const saved = savedIn - savedOut;
  // Money on hand: bills are deducted only once they are marked paid.
  // Money put into savings leaves your hands; money taken out comes back.
  const cashOnHand = totalIncome - paid - spent - saved;
  const leftAfterDebts = cashOnHand - unpaid;
  const overdueCount = debts.filter((x) => x.status === 'overdue').length;
  return { income, debts, expenses, totalIncome, debtsDue, paid, unpaid, spent, savedIn, savedOut, saved, cashOnHand, leftAfterDebts, overdueCount };
}

/** Only one person's records (bills, their payments, income, spending, savings moves). */
function personDb(db, u) {
  const debts = db.Debts.filter((d) => d.owner === u);
  const ids = new Set(debts.map((d) => d.id));
  return {
    Income: db.Income.filter((r) => r.owner === u),
    Debts: debts,
    Payments: db.Payments.filter((p) => ids.has(p.debtId)),
    Expenses: db.Expenses.filter((r) => r.owner === u),
    Savings: db.Savings.filter((r) => r.owner === u),
  };
}

/** Joint savings balance up to the end of month m (or all time), with each person's net share. */
function savingsBalance(db, m) {
  const rows = m ? db.Savings.filter((r) => r.date.slice(0, 7) <= m) : db.Savings;
  const byPerson = {};
  let balance = 0;
  for (const r of rows) {
    const v = r.kind === 'out' ? -r.amount : r.amount;
    balance += v;
    byPerson[r.owner] = (byPerson[r.owner] || 0) + v;
  }
  return { balance, byPerson };
}

/** Unpaid debts from months before the current one (last 24 months). */
function pastOverdue(db) {
  const cur = todayStr().slice(0, 7);
  const starts = db.Debts.map((d) => d.startMonth).filter(isMonth).sort();
  if (!starts.length) return [];
  let m = starts[0] < addMonths(cur, -24) ? addMonths(cur, -24) : starts[0];
  if (m < START_MONTH) m = START_MONTH;
  const out = [];
  for (; m < cur; m = addMonths(m, 1)) {
    for (const x of debtsForMonth(db, m)) if (x.unpaid > EPS) out.push({ month: m, ...x });
  }
  return out;
}

// ---- Auth ---------------------------------------------------------------------
const hmac = (v) => crypto.createHmac('sha256', SECRET).update(v).digest('base64url');
const safeEq = (a, b) => {
  const ha = crypto.createHash('sha256').update(String(a)).digest();
  const hb = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(ha, hb);
};
function parseCookies(header = '') {
  const out = {};
  for (const part of header.split(';')) {
    const i = part.indexOf('=');
    if (i > 0) out[part.slice(0, i).trim()] = decodeURIComponent(part.slice(i + 1).trim());
  }
  return out;
}
// Passwords: the configured one (APP_USERS / LOCAL_USERS) unless the person changed it
// in the app. A changed password is stored as an scrypt hash, tagged with a fingerprint
// of the configured password it replaced; editing the configured password therefore
// resets it (the admin's way to recover a forgotten password).
const scrypt = (pw, salt) =>
  new Promise((ok, fail) => crypto.scrypt(String(pw), salt, 32, (e, k) => (e ? fail(e) : ok(k.toString('base64url')))));
const baseFp = (salt, configured) => crypto.createHmac('sha256', salt).update(configured).digest('base64url');

async function authState(username) {
  const u = USERS[username];
  if (!u) return null;
  const rec = await store.getAuth(username);
  const active = rec && rec.base === baseFp(rec.salt, u.password) ? rec : null;
  // Changes whenever the effective password changes -> older login cookies stop working.
  const stamp = hmac(`stamp|${username}|${active ? active.hash : 'cfg|' + u.password}`).slice(0, 16);
  return { u, rec: active, stamp };
}
async function checkPassword(username, pw) {
  const st = await authState(username);
  if (!st) {
    await scrypt(pw, 'dummy-salt'); // same work as a real check
    return null;
  }
  const ok = st.rec ? safeEq(await scrypt(pw, st.rec.salt), st.rec.hash) : safeEq(pw, st.u.password);
  return ok ? st : null;
}
async function setPassword(username, pw) {
  const salt = crypto.randomBytes(16).toString('base64url');
  await store.setAuth(username, { hash: await scrypt(pw, salt), salt, base: baseFp(salt, USERS[username].password), changedAt: nowIso() });
  return authState(username);
}
function makeSession(user, stamp) {
  const v = `${user}.${Date.now() + SESSION_DAYS * 864e5}.${stamp}`;
  return `${v}.${hmac(v)}`;
}
async function readSession(token) {
  const [user, exp, stamp, sig] = String(token || '').split('.');
  if (!user || !exp || !stamp || !sig) return null;
  if (!safeEq(sig, hmac(`${user}.${exp}.${stamp}`))) return null;
  if (Date.now() > Number(exp)) return null;
  const st = await authState(user);
  return st && safeEq(stamp, st.stamp) ? user : null;
}
function setCookie(res, value, maxAgeSec) {
  res.setHeader(
    'Set-Cookie',
    `${COOKIE}=${encodeURIComponent(value)}; Path=/; HttpOnly; SameSite=Strict; Max-Age=${maxAgeSec}${ON_VERCEL ? '; Secure' : ''}`
  );
}

// ---- Visual vocabulary --------------------------------------------------------
// Categorical slots (validated default palette, fixed order — never cycled).
const SERIES = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
const GRAY = '#8b95a5';

const INCOME_TYPE_META = [
  { name: 'Salary', icon: 'briefcase' },
  { name: 'Freelance', icon: 'laptop' },
  { name: 'Business', icon: 'store' },
  { name: 'Bonus', icon: 'star' },
  { name: 'Allowance', icon: 'wallet' },
  { name: 'Gift', icon: 'gift' },
  { name: 'Refund', icon: 'undo' },
  { name: 'Other', icon: 'coins' },
];
const EXPENSE_CATS = [
  { name: 'Food', icon: 'utensils' },
  { name: 'Groceries', icon: 'cart' },
  { name: 'Load', icon: 'phone' },
  { name: 'Transport', icon: 'bus' },
  { name: 'Shopping', icon: 'bag' },
  { name: 'Health', icon: 'heart' },
  { name: 'Household', icon: 'home' },
  { name: 'Personal', icon: 'user' },
  { name: 'Others', icon: 'coins' },
];
function expenseCat(c) {
  let i = EXPENSE_CATS.findIndex((x) => x.name.toLowerCase() === String(c || '').toLowerCase());
  if (i < 0) i = EXPENSE_CATS.length - 1; // unknown categories fold into "Others"
  return { ...EXPENSE_CATS[i], color: i === EXPENSE_CATS.length - 1 ? GRAY : SERIES[i] };
}

function incomeType(t) {
  let i = INCOME_TYPE_META.findIndex((x) => x.name.toLowerCase() === String(t || '').toLowerCase());
  if (i < 0) i = INCOME_TYPE_META.length - 1; // unknown types fold into "Other"
  const last = i === INCOME_TYPE_META.length - 1;
  return { ...INCOME_TYPE_META[i], index: i, color: last ? GRAY : SERIES[i] };
}

const DEBT_CATS = [
  { re: /rent|house|home|condo|apartment|amorti[sz]ation|pag-?ibig|mortgage/i, icon: 'home', color: SERIES[0] },
  { re: /card|credit/i, icon: 'card', color: SERIES[6] },
  { re: /\bcar\b|auto|vehicle|motor|tricab|tricycle|trike|mcbeat|scooter|bike/i, icon: 'car', color: SERIES[1] },
  { re: /electric|meralco|power|kuryente/i, icon: 'zap', color: SERIES[3] },
  { re: /water|maynilad|tubig/i, icon: 'droplet', color: SERIES[2] },
  { re: /internet|wi-?fi|pldt|globe|converge|sky|dito/i, icon: 'wifi', color: SERIES[4] },
  { re: /phone|mobile|postpaid|smart/i, icon: 'phone', color: SERIES[4] },
  { re: /school|tuition|educ/i, icon: 'school', color: SERIES[5] },
  { re: /insurance|health|philhealth|sss|hmo|life/i, icon: 'shield', color: SERIES[2] },
  { re: /netflix|spotify|subscription|youtube|disney|hbo/i, icon: 'tv', color: SERIES[7] },
  { re: /loan|lend|utang|bank/i, icon: 'bank', color: SERIES[5] },
];
const debtCat = (name) => DEBT_CATS.find((c) => c.re.test(name || '')) || { icon: 'receipt', color: GRAY };

const ICONS = {
  grid: '<rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/>',
  trend: '<polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/><polyline points="16 7 22 7 22 13"/>',
  card: '<rect x="2" y="5" width="20" height="14" rx="2"/><line x1="2" y1="10" x2="22" y2="10"/>',
  history: '<path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l4 2"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  chevL: '<path d="m15 18-6-6 6-6"/>',
  chevR: '<path d="m9 18 6-6-6-6"/>',
  back: '<path d="M19 12H5M12 19l-7-7 7-7"/>',
  logout: '<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/>',
  utensils: '<path d="M3 2v7c0 1.1.9 2 2 2h4a2 2 0 0 0 2-2V2"/><path d="M7 2v20"/><path d="M21 15V2a5 5 0 0 0-5 5v6c0 1.1.9 2 2 2h3Zm0 0v7"/>',
  cart: '<circle cx="8" cy="21" r="1"/><circle cx="19" cy="21" r="1"/><path d="M2.05 2.05h2l2.66 12.42a2 2 0 0 0 2 1.58h9.78a2 2 0 0 0 1.95-1.57l1.65-7.43H5.12"/>',
  bus: '<path d="M8 6v6M15 6v6M2 12h19.6"/><path d="M18 18h3s.5-1.7.8-2.8c.1-.4.2-.8.2-1.2 0-.4-.1-.8-.2-1.2l-1.4-5C20.1 6.8 19.1 6 18 6H4a2 2 0 0 0-2 2v10h3"/><circle cx="7" cy="18" r="2"/><path d="M9 18h5"/><circle cx="16" cy="18" r="2"/>',
  bag: '<path d="M6 2 3 6v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V6l-3-4Z"/><path d="M3 6h18"/><path d="M16 10a4 4 0 0 1-8 0"/>',
  heart: '<path d="M19 14c1.49-1.46 3-3.21 3-5.5A5.5 5.5 0 0 0 16.5 3c-1.76 0-3 .5-4.5 2-1.5-1.5-2.74-2-4.5-2A5.5 5.5 0 0 0 2 8.5c0 2.3 1.5 4.05 3 5.5l7 7Z"/>',
  upload: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>',
  download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>',
  home: '<path d="m3 9 9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/>',
  car: '<path d="M19 17h2c.6 0 1-.4 1-1v-3c0-.9-.7-1.7-1.5-1.9C18.7 10.6 16 10 16 10s-1.3-1.4-2.2-2.3c-.5-.4-1.1-.7-1.8-.7H5c-.6 0-1.1.4-1.4.9l-1.4 2.9A3.7 3.7 0 0 0 2 12v4c0 .6.4 1 1 1h2"/><circle cx="7" cy="17" r="2"/><path d="M9 17h6"/><circle cx="17" cy="17" r="2"/>',
  zap: '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>',
  droplet: '<path d="M12 22a7 7 0 0 0 7-7c0-2-1-3.9-3-5.5s-3.5-4-4-6.5c-.5 2.5-2 4.9-4 6.5C6 11.1 5 13 5 15a7 7 0 0 0 7 7z"/>',
  wifi: '<path d="M5 13a10 10 0 0 1 14 0"/><path d="M8.5 16.5a5 5 0 0 1 7 0"/><path d="M2 8.82a15 15 0 0 1 20 0"/><line x1="12" y1="20" x2="12.01" y2="20"/>',
  phone: '<rect x="5" y="2" width="14" height="20" rx="2"/><path d="M12 18h.01"/>',
  school: '<path d="M22 10v6M2 10l10-5 10 5-10 5z"/><path d="M6 12v5c3 3 9 3 12 0v-5"/>',
  shield: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>',
  bank: '<line x1="3" y1="22" x2="21" y2="22"/><line x1="6" y1="18" x2="6" y2="11"/><line x1="10" y1="18" x2="10" y2="11"/><line x1="14" y1="18" x2="14" y2="11"/><line x1="18" y1="18" x2="18" y2="11"/><polygon points="12 2 20 7 4 7"/>',
  tv: '<rect x="2" y="7" width="20" height="15" rx="2"/><polyline points="17 2 12 7 7 2"/>',
  receipt: '<path d="M4 2v20l2-1 2 1 2-1 2 1 2-1 2 1 2-1 2 1V2l-2 1-2-1-2 1-2-1-2 1-2-1-2 1Z"/><path d="M16 8h-6a2 2 0 1 0 0 4h4a2 2 0 1 1 0 4H8"/><path d="M12 17.5v-11"/>',
  briefcase: '<rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"/>',
  laptop: '<rect x="3" y="4" width="18" height="12" rx="2"/><line x1="2" y1="20" x2="22" y2="20"/>',
  store: '<path d="M3 9l1-5h16l1 5"/><path d="M3 9a3 3 0 0 0 6 0 3 3 0 0 0 6 0 3 3 0 0 0 6 0"/><path d="M5 12v9h14v-9"/>',
  star: '<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/>',
  wallet: '<path d="M20 12V8H6a2 2 0 0 1-2-2c0-1.1.9-2 2-2h12v4"/><path d="M4 6v12c0 1.1.9 2 2 2h14v-4"/><path d="M18 12a2 2 0 0 0 0 4h4v-4Z"/>',
  gift: '<rect x="3" y="8" width="18" height="4" rx="1"/><path d="M12 8v13"/><path d="M19 12v7a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2v-7"/><path d="M7.5 8a2.5 2.5 0 0 1 0-5C10 3 12 8 12 8s2-5 4.5-5a2.5 2.5 0 0 1 0 5"/>',
  undo: '<path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"/>',
  coins: '<circle cx="8" cy="8" r="6"/><path d="M18.09 10.37A6 6 0 1 1 10.34 18"/><path d="M7 6h1v4"/>',
  trash: '<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>',
  alert: '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"/><path d="M12 9v4M12 17h.01"/>',
  check: '<polyline points="20 6 9 17 4 12"/>',
  checkCircle: '<circle cx="12" cy="12" r="10"/><polyline points="16 9 10.5 15 8 12.5"/>',
  calendar: '<rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>',
  edit: '<path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/>',
  clock: '<circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>',
  half: '<circle cx="12" cy="12" r="10"/><path d="M12 2a10 10 0 0 1 0 20z" fill="currentColor"/>',
  target: '<circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/>',
  tag: '<path d="M12 2H2v10l9.29 9.29a1 1 0 0 0 1.41 0l8.59-8.59a1 1 0 0 0 0-1.41Z"/><circle cx="7" cy="7" r="1.5"/>',
  user: '<path d="M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/>',
  users: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75"/>',
  note: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="13" y2="17"/>',
  arrowUp: '<path d="M12 19V5M5 12l7-7 7 7"/>',
  arrowDown: '<path d="M12 5v14M19 12l-7 7-7-7"/>',
  repeat: '<path d="m17 2 4 4-4 4"/><path d="M3 11v-1a4 4 0 0 1 4-4h14"/><path d="m7 22-4-4 4-4"/><path d="M21 13v1a4 4 0 0 1-4 4H3"/>',
  lock: '<rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/>',
  piggy: '<path d="M19 5c-1.5 0-2.8 1.4-3 2-3.5-1.5-11-.3-11 5 0 1.8 0 3 2 4.5V20h4v-2h3v2h4v-4c1-.5 1.7-1 2-2h2v-4h-2c0-1-.5-1.5-1-2V5z"/><path d="M2 9v1c0 1.1.9 2 2 2h1"/><circle cx="16" cy="11" r=".6" fill="currentColor"/>',
  flag: '<path d="M4 15s1-1 4-1 5 2 8 2 4-1 4-1V3s-1 1-4 1-5-2-8-2-4 1-4 1z"/><line x1="4" y1="22" x2="4" y2="15"/>',
};
const ico = (name, size = 20) =>
  `<svg class="i" width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICONS[name] || ''}</svg>`;
const avatar = (icon, color, size = 40) =>
  `<span class="av" style="--c:${color};--s:${size}px">${ico(icon, Math.round(size * 0.48))}</span>`;

const STATUS = {
  paid: ['Paid', 'check', 'good'],
  overdue: ['Overdue', 'alert', 'crit'],
  soon: ['Due soon', 'clock', 'warn'],
  partial: ['Partial', 'half', 'info'],
  upcoming: ['Upcoming', 'calendar', 'neutral'],
};
const statusBadge = (s) => `<span class="st st-${STATUS[s][2]}">${ico(STATUS[s][1], 12)}${STATUS[s][0]}</span>`;

function compact(n) {
  const a = Math.abs(n);
  if (a >= 1e6) return `₱${+(n / 1e6).toFixed(1)}M`;
  if (a >= 1e3) return `₱${+(n / 1e3).toFixed(a >= 1e4 ? 0 : 1)}K`;
  return `₱${Math.round(n)}`;
}
function niceStep(max, ticks = 4) {
  if (max <= 0) return 1000;
  const raw = max / ticks;
  const p = 10 ** Math.floor(Math.log10(raw));
  return [1, 2, 2.5, 5, 10].map((k) => k * p).find((s) => s >= raw);
}
function longDate() {
  return new Date().toLocaleDateString('en-US', { timeZone: TZ, weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
}
function whenText(x) {
  if (x.status === 'paid') return 'Paid';
  if (x.daysLeft < 0) return `${-x.daysLeft} day${x.daysLeft === -1 ? '' : 's'} late`;
  if (x.daysLeft === 0) return 'Due today';
  if (x.daysLeft === 1) return 'Due tomorrow';
  return `Due in ${x.daysLeft} days`;
}

// ---- Charts -------------------------------------------------------------------
const R = 46;
const CIRC = 2 * Math.PI * R;

/** Donut: segments in fixed category order, 2px surface gaps, hover tooltips. */
function donut(segments, centerValue, centerLabel) {
  const total = sum(segments, (s) => s.value);
  let arcs = `<circle cx="60" cy="60" r="${R}" fill="none" stroke="#eef0f3" stroke-width="13"/>`;
  if (total > 0) {
    const live = segments.filter((s) => s.value > 0);
    const gap = live.length > 1 ? 2 : 0;
    let start = 0;
    arcs = live
      .map((s) => {
        const len = (s.value / total) * CIRC;
        const pct = Math.round((s.value / total) * 100);
        const a = `<circle cx="60" cy="60" r="${R}" fill="none" stroke="${s.color}" stroke-width="13"
          stroke-dasharray="${Math.max(0.01, len - gap).toFixed(2)} ${CIRC.toFixed(2)}" stroke-dashoffset="${(-start).toFixed(2)}"
          transform="rotate(-90 60 60)" data-tip="${esc(`${s.label}\n${fmt(s.value)} · ${pct}%`)}"/>`;
        start += len;
        return a;
      })
      .join('');
  }
  return `<div class="donut"><svg viewBox="0 0 120 120" role="img" aria-label="${esc(centerLabel)}">${arcs}</svg>
<div class="donut-c"><b>${centerValue}</b><span>${esc(centerLabel)}</span></div></div>`;
}

// ---- Page chrome --------------------------------------------------------------
const CSS = `
:root{--bg:#f3f5f9;--surface:#fff;--ink:#191919;--ink2:#666;--ink3:#8a8f98;--line:#e7e7e7;--line2:#eef0f3;
--brand:#257de0;--brand-d:#1b64be;--brand-l:#cce3fd;--brand-xl:#eef5fe;--good:#0aac23;--good-t:#006c10;--crit:#dc3c3d;--crit-t:#b42828;
--income:#12a150;--radius:16px;--shadow:0 1px 2px rgba(16,24,40,.04),0 4px 16px rgba(16,24,40,.05);color-scheme:light}
*{box-sizing:border-box}
html,body{margin:0}
body{font:14.5px/1.45 Inter,system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;background:var(--bg);color:var(--ink);-webkit-font-smoothing:antialiased}
a{color:var(--brand);text-decoration:none}
.i{flex:none;display:block}
h1,h2,h3{margin:0}
button{font:inherit}
.num{font-variant-numeric:tabular-nums}

/* ---------- layout ---------- */
.app{min-height:100vh}
.side{display:none}
.main{min-width:0}
.hdr{background:linear-gradient(160deg,#2a86ea,#1b64be);color:#fff;padding:14px 16px 30px;position:relative}
.hdr-row{display:flex;align-items:center;justify-content:space-between;gap:10px}
.hdr h1{font-size:19px;font-weight:700}
.hdr .sub{font-size:12.5px;opacity:.8;margin-top:1px}
.hdr .acts{display:flex;gap:6px}
.iconbtn{width:38px;height:38px;border-radius:12px;display:grid;place-items:center;background:rgba(255,255,255,.16);color:#fff;border:0;cursor:pointer}
.msw{display:flex;align-items:center;justify-content:space-between;gap:6px;margin-top:14px}
.msw-gap{width:36px;height:36px}
.msw a{width:36px;height:36px;border-radius:50%;display:grid;place-items:center;color:inherit}
.msw a:hover{background:rgba(255,255,255,.15)}
.msw-label{position:relative;display:flex;align-items:center;gap:8px;font-weight:600;font-size:15px;padding:8px 14px;border-radius:999px;background:rgba(255,255,255,.16);border:0;color:inherit;cursor:pointer}
.msw-label input{position:absolute;inset:0;opacity:0;pointer-events:none;width:100%}
.content{background:var(--bg);border-radius:22px 22px 0 0;margin-top:-16px;position:relative;padding:16px 14px 110px}

/* bottom nav (mobile) */
.bnav{position:fixed;left:0;right:0;bottom:0;z-index:20;background:#fff;border-top:1px solid var(--line);display:grid;grid-template-columns:1fr 1fr 76px 1fr 1fr;align-items:end;padding:6px 6px calc(6px + env(safe-area-inset-bottom))}
.bnav a{display:flex;flex-direction:column;align-items:center;gap:3px;font-size:11px;color:var(--ink3);padding:4px 0;font-weight:500}
.bnav a.on{color:var(--brand)}
.fab{justify-self:center;width:58px;height:58px;border-radius:50%;background:var(--brand);color:#fff!important;display:grid!important;place-items:center;box-shadow:0 8px 20px rgba(37,125,224,.4);transform:translateY(-16px);padding:0!important}

.datalinks{display:grid;gap:4px;padding:0 4px}
.datalinks a,.datalinks button{display:flex;gap:8px;align-items:center;padding:6px 4px;color:var(--ink2);font-size:12.5px;background:none;border:0;cursor:pointer;text-align:left;border-radius:8px}
.datalinks a:hover,.datalinks button:hover{color:var(--brand)}
.setup{max-width:560px}.setup ol{padding-left:20px;line-height:1.7}.setup code{background:#f1f3f6;padding:1px 6px;border-radius:6px;font-size:13px}
.hdr .dl{display:none;align-items:center;gap:6px;background:#fff;border:1px solid var(--line);border-radius:12px;padding:9px 12px;color:var(--ink2);font-weight:500;font-size:13px}
.hdr .dl:hover{color:var(--brand)}
@media(min-width:960px){
  .app{display:grid;grid-template-columns:248px 1fr}
  .side{display:flex;flex-direction:column;position:sticky;top:0;height:100vh;background:#fff;border-right:1px solid var(--line);padding:22px 16px}
  .brand{display:flex;align-items:center;gap:10px;font-weight:800;font-size:17px;padding:0 8px 22px}
  .brand .logo{width:34px;height:34px;border-radius:10px;background:linear-gradient(140deg,#2a86ea,#1b64be);color:#fff;display:grid;place-items:center}
  .side .addbtn{display:flex;align-items:center;justify-content:center;gap:8px;background:var(--brand);color:#fff;border-radius:12px;padding:11px;font-weight:600;margin-bottom:18px;box-shadow:0 6px 14px rgba(37,125,224,.25)}
  .side .addbtn:hover{background:var(--brand-d)}
  .side nav{display:flex;flex-direction:column;gap:2px}
  .side nav a{display:flex;align-items:center;gap:12px;padding:10px 12px;border-radius:10px;color:#4b5563;font-weight:500}
  .side nav a:hover{background:#f5f7fa}
  .side nav a.on{background:var(--brand-xl);color:var(--brand);font-weight:600}
  .side .foot{margin-top:auto;display:grid;gap:12px}
  .side .tipbox{background:var(--bg);border-radius:12px;padding:12px;font-size:12.5px;color:var(--ink2)}
  .side .tipbox b{color:var(--ink)}
  .side .me{display:flex;align-items:center;gap:10px;padding:8px;border-top:1px solid var(--line);padding-top:14px}
  .side .me .nm{font-weight:600;font-size:13.5px;flex:1}
  .side .me button{background:none;border:0;color:var(--ink3);cursor:pointer;padding:6px;border-radius:8px}
  .side .me button:hover{background:#f5f7fa;color:var(--crit)}
  .hdr{background:transparent;color:var(--ink);padding:26px 32px 4px;width:100%;max-width:1320px;margin:0 auto;display:flex;align-items:center;justify-content:space-between;gap:16px}
  .hdr-row{flex:1}
  .hdr h1{font-size:24px}
  .hdr .sub{opacity:1;color:var(--ink3)}
  .hdr .acts{display:none}
  .msw{margin:0;background:#fff;border:1px solid var(--line);border-radius:12px;padding:3px}
  .msw a{color:var(--ink2);border-radius:9px}
  .msw a:hover{background:#f3f5f9}
  .msw-label{background:transparent;color:var(--ink);font-size:14px;min-width:170px;justify-content:center}
  .content{margin:0 auto;border-radius:0;padding:18px 32px 40px;max-width:1320px;width:100%}
  .bnav{display:none}
  .hdr .dl{display:flex}
}

/* ---------- surfaces ---------- */
.grid{display:grid;gap:14px;grid-template-columns:1fr}
@media(min-width:700px){.grid{grid-template-columns:repeat(2,1fr)}}
@media(min-width:1200px){.grid{grid-template-columns:repeat(12,1fr)}
 .c3{grid-column:span 3}.c4{grid-column:span 4}.c5{grid-column:span 5}.c6{grid-column:span 6}.c7{grid-column:span 7}.c8{grid-column:span 8}.c12{grid-column:span 12}}
@media(min-width:700px) and (max-width:1199px){.w2{grid-column:span 2}}
@media(max-width:699px){.o1{order:-3}.o2{order:-2}.o3{order:-1}.donut{width:136px;height:136px}.split>.legend{min-width:140px}}
.panel{background:var(--surface);border-radius:var(--radius);box-shadow:var(--shadow);padding:18px;min-width:0}
.panel-h{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:14px}
.panel-h h2{font-size:15px;font-weight:700}
.panel-h .more{font-size:12.5px;color:var(--ink3);display:flex;align-items:center;gap:2px}
.panel-h .more:hover{color:var(--brand)}
.muted{color:var(--ink3)}
.small{font-size:12.5px}

/* hero + stat tiles */
.hero{background:linear-gradient(140deg,#2f8cf0 0%,#1b64be 70%);color:#fff;border-radius:var(--radius);padding:20px;position:relative;overflow:hidden;box-shadow:0 10px 28px rgba(27,100,190,.28)}
.hero:after{content:"";position:absolute;right:-50px;top:-60px;width:200px;height:200px;border-radius:50%;background:rgba(255,255,255,.08)}
.hero:before{content:"";position:absolute;right:40px;bottom:-90px;width:180px;height:180px;border-radius:50%;background:rgba(255,255,255,.06)}
.hero .lbl{font-size:12.5px;opacity:.85;display:flex;align-items:center;gap:6px}
.hero .big{font-size:34px;font-weight:800;letter-spacing:-.02em;margin:4px 0 14px;font-variant-numeric:tabular-nums}
.hero .row2{display:grid;grid-template-columns:1fr 1fr;gap:10px;position:relative;z-index:1}
.hero .row2 div{background:rgba(255,255,255,.14);border-radius:12px;padding:10px 12px}
.hero .row2 span{display:block;font-size:11.5px;opacity:.85}
.hero .row2 b{font-size:16px;font-variant-numeric:tabular-nums}
.hero .prog{margin-top:14px;position:relative;z-index:1}
.hero .prog .bar{height:6px;background:rgba(255,255,255,.25);border-radius:9px;overflow:hidden;margin-top:6px}
.hero .prog .bar i{display:block;height:100%;background:#fff;border-radius:9px}
.tiles{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.tile{background:var(--surface);border-radius:var(--radius);box-shadow:var(--shadow);padding:16px;display:flex;flex-direction:column;gap:8px;min-width:0}
.tile .top{display:flex;align-items:center;justify-content:space-between}
.tile .lbl{font-size:12.5px;color:var(--ink2);font-weight:500}
.tile .val{font-size:21px;font-weight:750;letter-spacing:-.01em;font-variant-numeric:tabular-nums;word-break:break-word}
.tile .foot{font-size:12px;color:var(--ink3);display:flex;align-items:center;gap:4px;flex-wrap:wrap}
.delta{display:inline-flex;align-items:center;gap:2px;font-weight:600}
.delta.good{color:var(--good-t)}.delta.bad{color:var(--crit-t)}
.av{width:var(--s);height:var(--s);border-radius:calc(var(--s) * .32);display:grid;place-items:center;flex:none;color:var(--c);background:color-mix(in srgb,var(--c) 14%,#fff)}

/* status badges: icon + label, never color alone */
.st{display:inline-flex;align-items:center;gap:4px;font-size:11px;font-weight:650;padding:3px 8px 3px 6px;border-radius:999px;white-space:nowrap;vertical-align:middle}
.st-good{background:#e4f6e7;color:var(--good-t)}.st-crit{background:#fdeaea;color:var(--crit-t)}
.st-warn{background:#fff3d4;color:#7a5200}.st-info{background:#e3effd;color:#1757ac}.st-neutral{background:#f0f1f4;color:#555}

/* lists */
.list{display:flex;flex-direction:column}
.li{display:flex;align-items:center;gap:12px;padding:11px 0;border-top:1px solid var(--line2)}
.li:first-child{border-top:0;padding-top:2px}
.li .bd{flex:1;min-width:0}
.li .t{font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.li .s{font-size:12.5px;color:var(--ink3);display:flex;gap:6px;align-items:center;flex-wrap:wrap}
.li .r{text-align:right;display:flex;flex-direction:column;align-items:flex-end;gap:4px}
.li .amt{font-weight:700;font-variant-numeric:tabular-nums;white-space:nowrap}
.amt.inc{color:var(--good-t)}
.daygrp{font-size:12px;font-weight:650;color:var(--ink3);text-transform:uppercase;letter-spacing:.05em;margin:16px 0 4px}
.daygrp:first-child{margin-top:0}

/* buttons */
.btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;padding:9px 14px;font-size:13.5px;font-weight:600;border:0;border-radius:10px;background:var(--brand);color:#fff;cursor:pointer;white-space:nowrap}
.btn:hover{background:var(--brand-d)}
.btn.sm{padding:6px 11px;font-size:12.5px;border-radius:8px}
.btn.ghost{background:var(--brand-xl);color:var(--brand)}
.btn.ghost:hover{background:#ddeafc}
.btn.light{background:#f1f3f6;color:var(--ink2)}
.btn.danger{background:var(--crit)}
.xbtn{background:none;border:0;color:var(--ink3);cursor:pointer;padding:6px;border-radius:8px;display:grid;place-items:center}
.xbtn:hover{background:#fdeaea;color:var(--crit)}
.xbtn.e:hover{background:var(--brand-xl);color:var(--brand)}
.inline{display:inline}

/* charts */
.donut{position:relative;width:170px;height:170px;flex:none;margin:0 auto}
.donut svg{width:100%;height:100%;display:block}
.donut svg circle[data-tip]{cursor:pointer;transition:stroke-width .15s}
.donut svg circle[data-tip]:hover{stroke-width:16}
.donut-c{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;pointer-events:none}
.donut-c b{font-size:19px;font-weight:800;font-variant-numeric:tabular-nums;letter-spacing:-.01em}
.donut-c span{font-size:11.5px;color:var(--ink3)}
.split{display:flex;gap:18px;align-items:center;flex-wrap:wrap}
.split>.legend{flex:1;min-width:180px}
.legend{display:flex;flex-wrap:wrap;gap:6px 16px;font-size:12.5px;color:var(--ink2)}
.legend span{display:flex;align-items:center;gap:7px}
.legend i{width:10px;height:10px;border-radius:3px;flex:none}
.legend.col{flex-direction:column;gap:9px}
.legend.col span{width:100%}
.legend b{margin-left:auto;color:var(--ink);font-weight:600;font-variant-numeric:tabular-nums}
.legend em{font-style:normal;color:var(--ink3);width:36px;text-align:right}
.cchart{margin-top:14px;padding-left:46px}
.cplot{position:relative;height:210px}
.gl{position:absolute;left:0;right:0;border-top:1px solid #e7e7e7}
.gl.base{border-top-color:#c2c2c2}
.gl span{position:absolute;left:-46px;top:-8px;width:40px;text-align:right;font-size:11px;color:var(--ink2);font-variant-numeric:tabular-nums}
.cols{position:absolute;inset:0;display:flex}
.col{flex:1;display:flex;align-items:flex-end;justify-content:center;border-radius:8px;cursor:pointer}
.col:hover,.col.cur{background:linear-gradient(to top,rgba(37,125,224,.07),rgba(37,125,224,0))}
.bars{display:flex;align-items:flex-end;gap:2px;height:100%;width:min(46px,64%)}
.bars i{flex:1;border-radius:4px 4px 0 0;min-height:0}
.bars i.z{height:0}
.xl{display:flex;margin-top:6px}
.xl span{flex:1;text-align:center;font-size:11.5px;color:var(--ink2)}
.xl span.cur{color:var(--ink);font-weight:700}
.tbl{margin-top:10px;font-size:12.5px}
.tbl summary{cursor:pointer;color:var(--ink3)}
.tbl table{width:100%;border-collapse:collapse;margin-top:8px;font-variant-numeric:tabular-nums}
.tbl th,.tbl td{padding:6px 4px;border-bottom:1px solid var(--line2);text-align:right}
.tbl th:first-child,.tbl td:first-child{text-align:left}
.seg{display:flex;gap:2px;height:12px;margin:6px 0 14px}
.seg i{border-radius:0;min-width:3px}
.seg i:first-child{border-radius:6px 0 0 6px}.seg i:last-child{border-radius:0 6px 6px 0}.seg i:only-child{border-radius:6px}
.meter{height:7px;background:var(--brand-l);border-radius:9px;overflow:hidden}
.meter i{display:block;height:100%;background:var(--brand);border-radius:9px}
.meter.done i{background:var(--good)}
.who-chip{display:inline-flex;align-items:center;gap:3px;font-size:11px;font-weight:600;padding:1px 7px;border-radius:99px;background:#f1eefc;color:#5a3fd0;margin-right:6px;vertical-align:1px;white-space:nowrap}
.who-chip.me{background:var(--brand-xl);color:var(--brand-d)}
.locked{flex:1;display:flex;align-items:center;gap:6px;font-size:12.5px;color:var(--ink3)}
.xgap{width:34px;flex:none}
.people{display:flex;flex-wrap:wrap;gap:6px 14px;margin-top:8px;font-size:13px;opacity:.92}
.people span{display:inline-flex;align-items:center;gap:5px}
.people b{font-variant-numeric:tabular-nums}
.row3.row4{grid-template-columns:repeat(4,minmax(0,1fr));max-width:700px}
.savbal{display:flex;flex-direction:column;gap:2px;margin-bottom:12px}
.savbal .lblx{font-size:12.5px;color:var(--ink3)}
.savrow{display:flex;flex-wrap:wrap;gap:6px 18px;font-size:13px;color:var(--ink2)}
.savrow span{display:inline-flex;align-items:center;gap:5px}.savrow b{color:var(--ink);font-variant-numeric:tabular-nums}
.savbal b{font-size:28px;font-variant-numeric:tabular-nums;color:var(--ink)}
.terms{display:grid;gap:0 28px;grid-template-columns:repeat(auto-fill,minmax(min(100%,340px),1fr))}
.terms .goal{border-top:0!important;padding-top:12px!important;border-bottom:1px solid var(--line2)}
.savhero{background:linear-gradient(135deg,#008a6a,#00b894)}
.savhero .row3{max-width:none;margin-top:14px}
.savhero .row3 div{background:rgba(255,255,255,.14);border-radius:12px;padding:10px 12px;min-width:0}
.savhero{align-self:start}.savhero .after span{display:inline-flex;align-items:center;gap:5px}
.fhead.save{background:linear-gradient(135deg,#008a6a,#00b894)}
.saveform .pill input:checked+span{background:#e3f8f1;border-color:#00b894;color:#006b52}
@media(max-width:700px){.row3.row4{grid-template-columns:repeat(2,minmax(0,1fr))}.hero .hacts a{flex:1 1 40%}}
.goal{padding:12px 0;border-top:1px solid var(--line2)}
.goal:first-child{border-top:0;padding-top:0}
.goal .top{display:flex;align-items:center;gap:10px;margin-bottom:9px}
.goal .top .bd{flex:1;min-width:0}
.goal .t{font-weight:600}
.goal .s{font-size:12px;color:var(--ink3)}
.goal .pct{font-weight:700;font-size:13px;font-variant-numeric:tabular-nums}

/* tooltip */
#tip{position:fixed;z-index:100;pointer-events:none;background:#191919;color:#fff;font-size:12px;line-height:1.5;padding:8px 10px;border-radius:8px;white-space:pre-line;box-shadow:0 6px 20px rgba(0,0,0,.2);max-width:240px;font-variant-numeric:tabular-nums}

/* alerts / toast / empty */
.banner{background:#fff7ed;border:1px solid #fed7aa;color:#7c2d12;border-radius:14px;padding:11px 14px;margin-bottom:14px;font-size:13.5px}
.banner summary{display:flex;gap:10px;align-items:flex-start;cursor:pointer;list-style:none}
.banner summary::-webkit-details-marker{display:none}
.banner summary u{color:#9a3412;font-size:12.5px;white-space:nowrap}
.banner[open] summary u{display:none}
.banner .i{color:#ea580c;margin-top:1px}
.banner ul{margin:8px 0 0 30px;padding-left:16px}
.banner a{color:#9a3412;font-weight:600}
.toast{position:fixed;top:14px;left:50%;transform:translateX(-50%);z-index:90;display:flex;align-items:center;gap:8px;padding:11px 16px;border-radius:12px;font-weight:600;font-size:13.5px;box-shadow:0 10px 30px rgba(0,0,0,.15);animation:toast 4.5s forwards;max-width:calc(100vw - 28px)}
.toast.ok{background:#191919;color:#fff}.toast.ok .i{color:#53c556}
.toast.err{background:#fdeaea;color:#7f1d1d;border:1px solid #f8c4c4;animation:none}
@keyframes toast{0%{opacity:0;transform:translate(-50%,-10px)}6%,85%{opacity:1;transform:translate(-50%,0)}100%{opacity:0;transform:translate(-50%,-10px);visibility:hidden}}
.empty{text-align:center;padding:22px 10px;color:var(--ink3);font-size:13.5px}
.empty .av{margin:0 auto 10px}
.empty b{display:block;color:var(--ink);font-size:14.5px;margin-bottom:2px}
.empty .btn{margin-top:12px}

/* debt cards */
.dcard{background:var(--surface);border-radius:var(--radius);box-shadow:var(--shadow);padding:16px;display:flex;flex-direction:column;gap:12px}
.dcard .head{display:flex;gap:12px;align-items:center}
.dcard .head .bd{flex:1;min-width:0}
.dcard .t{font-weight:700;font-size:15px}
.dcard .s{font-size:12.5px;color:var(--ink3)}
.dcard .amt{font-weight:800;font-size:17px;font-variant-numeric:tabular-nums;text-align:right}
.dcard .nums{display:flex;justify-content:space-between;font-size:12.5px;color:var(--ink2);margin-top:6px}
.dcard .nums b{color:var(--ink);font-variant-numeric:tabular-nums}
.dcard.overdue{box-shadow:var(--shadow),inset 3px 0 0 var(--crit)}
.pays{list-style:none;margin:0;padding:0;font-size:12.5px}
.pays li{display:flex;align-items:center;gap:8px;padding:6px 0;border-top:1px dashed var(--line)}
.pays li .i{color:var(--good)}
.pays li span{flex:1}
.dfoot{display:flex;gap:8px;align-items:center}
.dfoot .btn{flex:1}
.cards3{display:grid;gap:14px;grid-template-columns:repeat(auto-fill,minmax(min(100%,330px),1fr))}
.sech{display:flex;align-items:center;justify-content:space-between;margin:22px 2px 12px;gap:10px}
.sech:first-child{margin-top:0}
.sech h2{font-size:16px}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px}
.chip{display:inline-flex;align-items:center;gap:6px;padding:7px 12px;border-radius:999px;background:#fff;border:1px solid var(--line);font-size:12.5px;font-weight:600;color:var(--ink2);white-space:nowrap}
.chip b{font-variant-numeric:tabular-nums;color:var(--ink)}

/* ---------- forms (add / edit / pay) ---------- */
.formwrap{max-width:560px;margin:0 auto}
.fcard{background:#fff;border-radius:22px;box-shadow:var(--shadow);overflow:hidden}
.fhead{color:#fff;padding:16px 18px 22px;background:linear-gradient(150deg,#16b25d,#0e8a47)}
.fhead.debt{background:linear-gradient(150deg,#2f8cf0,#1b64be)}
.fhead .bar{display:flex;align-items:center;gap:12px}
.fhead .bar a{color:#fff;display:grid;place-items:center;width:34px;height:34px;border-radius:10px;background:rgba(255,255,255,.15)}
.fhead .bar h1{font-size:18px;flex:1}
.seg-tabs{display:flex;background:rgba(0,0,0,.14);border-radius:12px;padding:3px;margin:16px 0 16px}
.seg-tabs a{flex:1;text-align:center;padding:8px;border-radius:9px;color:#fff;font-weight:600;font-size:13.5px;opacity:.8}
.seg-tabs a.on{background:#fff;color:var(--ink);opacity:1}
.fhead label{font-size:12.5px;opacity:.9}
.bigamt{display:flex;align-items:center;gap:6px;font-size:34px;font-weight:800}
.bigamt input{background:transparent;border:0;color:#fff;font:inherit;width:100%;padding:0;outline:none;font-variant-numeric:tabular-nums}
.bigamt input::placeholder{color:rgba(255,255,255,.6)}
.fbody{padding:6px 18px 18px}
.frow{display:flex;gap:14px;align-items:flex-start;padding:14px 0;border-bottom:1px solid var(--line2)}
.frow>.i{color:var(--ink3);margin-top:9px}
.frow .fx{flex:1;min-width:0}
.frow .fl{font-size:12px;color:var(--ink3);margin-bottom:6px;display:block}
.frow input[type=text],.frow input[type=number],.frow input[type=date],.frow input[type=month],.frow input:not([type]),.field{width:100%;border:1px solid #dfe3e8;border-radius:10px;padding:10px 12px;font:inherit;font-size:16px;color:var(--ink);background:#fff;outline:none}
.frow input:focus,.field:focus{border-color:var(--brand);box-shadow:0 0 0 3px rgba(37,125,224,.15)}
.two{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.pills{display:flex;flex-wrap:wrap;gap:8px}
.pill input{position:absolute;opacity:0;pointer-events:none}
.pill span{display:inline-flex;align-items:center;gap:6px;padding:7px 13px;border-radius:999px;border:1.5px solid #dfe3e8;font-size:13px;font-weight:600;color:var(--ink2);cursor:pointer;user-select:none}
.pill input:checked+span{border-color:var(--brand);background:var(--brand-xl);color:var(--brand)}
.pill input:focus-visible+span{box-shadow:0 0 0 3px rgba(37,125,224,.25)}
.dchips{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:8px}
.dchip{padding:7px 13px;border-radius:999px;background:#f1f3f6;border:0;font-size:13px;font-weight:600;color:var(--ink2);cursor:pointer}
.dchip.on{background:var(--income);color:#fff}
.debtform .dchip.on,dialog .dchip.on{background:var(--brand)}
.fsubmit{display:flex;justify-content:center;padding:6px 0 0}
.fsubmit button{width:62px;height:62px;border-radius:50%;border:0;background:var(--income);color:#fff;display:grid;place-items:center;cursor:pointer;box-shadow:0 8px 20px rgba(18,161,80,.35)}
.debtform .fsubmit button{background:var(--brand);box-shadow:0 8px 20px rgba(37,125,224,.35)}
.fhint{font-size:12px;color:var(--ink3);margin-top:6px}
.dangerzone{margin-top:16px;background:#fff;border-radius:16px;box-shadow:var(--shadow);padding:16px}
.dangerzone summary{cursor:pointer;font-weight:600;color:var(--crit-t)}
.dangerzone p{font-size:13px;color:var(--ink2)}
body.focus .hdr,body.focus .bnav{display:none}
.term-fixed{display:none}
form:has(input[name=duration][value=fixed]:checked) .term-fixed{display:block}
.fhead.spend{background:linear-gradient(150deg,#f7883f,#d4541a)}
.spendform .dchip.on{background:#e0621c}
.spendform .pill input:checked+span{border-color:#e0621c;background:#fff1e8;color:#b8460f}
.spendform .btn{background:#e86a22}.spendform .btn:hover{background:#cf5815}
.spendform .fsubmit button{background:#e86a22;box-shadow:0 8px 20px rgba(224,98,28,.35)}
.hero.c12{padding:22px}
.hero-top{display:flex;flex-wrap:wrap;gap:16px 28px;align-items:flex-end;justify-content:space-between;position:relative;z-index:1}
.hero .hint{font-size:12.5px;opacity:.8;margin-top:-8px}
.row3{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px;flex:1;max-width:560px;min-width:min(100%,290px)}
.row3 a{background:rgba(255,255,255,.14);border-radius:12px;padding:10px 12px;color:#fff;min-width:0}
.row3 a:hover{background:rgba(255,255,255,.22)}
.row3 span{display:flex;align-items:center;gap:5px;font-size:11.5px;opacity:.85}
.row3 b{display:block;margin-top:3px;font-size:16px;font-variant-numeric:tabular-nums;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.after{position:relative;z-index:1;margin-top:16px;padding-top:14px;border-top:1px solid rgba(255,255,255,.22);display:flex;flex-wrap:wrap;align-items:center;gap:6px 8px;font-size:13.5px}
.hacts{position:relative;z-index:1;display:flex;gap:8px;margin-top:14px;flex-wrap:wrap}
.hacts a{display:inline-flex;align-items:center;gap:6px;background:#fff;color:var(--brand-d);font-weight:650;padding:9px 14px;border-radius:10px;font-size:13.5px}
.hacts a:hover{background:#eef5fe}
.part{display:flex;flex-direction:column;gap:5px;margin-top:6px;font-size:12px;color:var(--ink2)}
.part .meter{width:100%;max-width:220px;height:6px}
.amtrow{display:flex;align-items:center;gap:10px;margin-top:10px;font-size:12px;line-height:1.35;opacity:.95}
.achip{flex:none;background:#fff;color:var(--brand-d);border:0;border-radius:999px;padding:6px 12px;font-weight:700;font-size:12.5px;cursor:pointer}
.acct{display:grid;gap:14px}
.acct .who{display:flex;align-items:center;gap:14px}
.acct .who .nm{font-weight:700;font-size:17px}
.acct .stack{display:grid;gap:12px}
.acct .fl{display:block;font-size:12.5px;color:var(--ink2);margin-bottom:5px}
.acct .btn{width:100%}
.side .me .mea{display:flex;align-items:center;gap:10px;flex:1;min-width:0;color:inherit;border-radius:10px}
.side .me .mea:hover .nm{color:var(--brand)}
.nw{white-space:nowrap}
.nw .i{display:inline-block;vertical-align:-1px}
.billtotal{display:flex;justify-content:space-between;border-top:1px solid var(--line);margin-top:6px;padding-top:12px;font-size:13.5px;color:var(--ink2)}
.billtotal b{color:var(--ink);font-variant-numeric:tabular-nums}
.qamt{display:flex;align-items:center;gap:6px;font-size:30px;font-weight:800;border-bottom:2px solid var(--line);padding:2px 0 8px;margin-bottom:14px}
.qamt:focus-within{border-color:#e0621c}
.qamt input{border:0;outline:none;font:inherit;width:100%;background:transparent;color:var(--ink);font-variant-numeric:tabular-nums}
@media(max-width:600px){.row3 b{font-size:14px}.row3 a{padding:9px 10px}.hacts a{flex:1;justify-content:center;padding:9px 8px}.hero .big{font-size:30px}}
body.focus .content{margin-top:0;padding-top:14px;padding-bottom:30px}
@media(max-width:959px){body.focus .content{padding:0}body.focus .fcard{border-radius:0;min-height:100vh;box-shadow:none}body.focus .dangerzone{margin:0;border-radius:0;border-top:8px solid var(--bg)}}

dialog{border:0;padding:0;border-radius:22px;width:min(440px,calc(100vw - 24px));box-shadow:0 30px 80px rgba(0,0,0,.25)}
dialog::backdrop{background:rgba(15,23,42,.45);backdrop-filter:blur(2px)}
@media(max-width:600px){dialog{margin:auto 0 0;width:100vw;max-width:100vw;border-radius:22px 22px 0 0}}
dialog .fhead{padding:18px 18px 20px}
dialog .dbody{padding:10px 18px 18px}
dialog .dbtns{display:flex;gap:10px;margin-top:16px}
dialog .dbtns .btn{flex:1;padding:12px}
.grab{width:40px;height:4px;border-radius:9px;background:rgba(255,255,255,.5);margin:-6px auto 12px}

/* login */
.login{min-height:100vh;display:grid;place-items:center;padding:20px;background:radial-gradient(1200px 600px at 10% -10%,#d6e8fd 0,transparent 60%),radial-gradient(900px 500px at 110% 110%,#d9f5e6 0,transparent 60%),var(--bg)}
.login .box{width:100%;max-width:380px;background:#fff;border-radius:22px;box-shadow:0 20px 60px rgba(16,24,40,.1);padding:28px}
.login .logo{width:48px;height:48px;border-radius:14px;background:linear-gradient(140deg,#2a86ea,#1b64be);color:#fff;display:grid;place-items:center;margin-bottom:16px}
.login h1{font-size:22px}
.login form{display:grid;gap:14px;margin-top:20px}
.login label{font-size:12.5px;color:var(--ink2);font-weight:500;display:block;margin-bottom:5px}
.login .btn{padding:12px;font-size:15px}
`;

const SCRIPT = `
(function(){
var tip=document.getElementById('tip');
function place(t,x,y){tip.textContent=t.getAttribute('data-tip');tip.hidden=false;var r=tip.getBoundingClientRect(),L=x+14,T=y+14;
 if(L+r.width>innerWidth-8)L=x-r.width-14;if(T+r.height>innerHeight-8)T=y-r.height-14;tip.style.left=Math.max(8,L)+'px';tip.style.top=Math.max(8,T)+'px';}
document.addEventListener('pointermove',function(e){var t=e.target.closest&&e.target.closest('[data-tip]');if(t&&e.pointerType==='mouse')place(t,e.clientX,e.clientY);else if(e.pointerType==='mouse')tip.hidden=true;});
document.addEventListener('pointerdown',function(e){var t=e.target.closest&&e.target.closest('[data-tip]');if(t&&e.pointerType!=='mouse'){place(t,e.clientX,e.clientY);}else if(e.pointerType!=='mouse')tip.hidden=true;});
var dlg=document.getElementById('payDlg');
document.addEventListener('click',function(e){
 var b=e.target.closest('[data-pay]');
 if(b&&dlg){e.preventDefault();var d=JSON.parse(b.getAttribute('data-pay')),f=dlg.querySelector('form'),el=f.elements;
  el.debtId.value=d.id;el.m.value=d.m;el.amount.value=d.amount;el.paidDate.value=d.date;var fc=dlg.querySelector('[data-f=full]');fc.textContent='Full '+d.full;fc.onclick=function(){el.amount.value=d.amount;el.amount.focus()};
  dlg.querySelector('[data-f=title]').textContent=d.name;dlg.querySelector('[data-f=sub]').textContent=d.sub;
  dlg.querySelector('[data-chip=due]').setAttribute('data-setdate',d.due);
  syncChips(f);dlg.showModal();setTimeout(function(){el.amount.select()},50);return;}
 var c=e.target.closest('[data-setdate]');
 if(c){e.preventDefault();var f2=c.closest('form');f2.querySelector('input[type=date]').value=c.getAttribute('data-setdate');syncChips(f2);}
 if(dlg&&e.target===dlg)dlg.close();
 var mp=e.target.closest('.msw-label');if(mp){var inp=mp.querySelector('input');try{inp.showPicker()}catch(_){inp.focus()}}
});
function syncChips(f){var v=f.querySelector('input[type=date]');if(!v)return;f.querySelectorAll('[data-setdate]').forEach(function(x){x.classList.toggle('on',x.getAttribute('data-setdate')===v.value)});}
document.querySelectorAll('form').forEach(syncChips);
function endHint(f){var h=f.querySelector('[data-endhint]');if(!h||!f.elements.startMonth)return;var s=f.elements.startMonth.value,n=parseInt(f.elements.months.value,10);
 if(!s||!(n>0)){h.textContent='';return;}var y=+s.slice(0,4),mo=+s.slice(5)-1+n-1;y+=Math.floor(mo/12);mo=mo%12;
 h.textContent='Last payment: '+new Date(y,mo,1).toLocaleString('en-US',{month:'long',year:'numeric'})+' ('+n+' payment'+(n>1?'s':'')+')';}
document.querySelectorAll('form').forEach(endHint);
document.addEventListener('input',function(e){if(e.target.form)endHint(e.target.form);});
document.addEventListener('change',function(e){if(e.target.type==='date'&&e.target.form)syncChips(e.target.form);});
document.addEventListener('click',function(e){var b=e.target.closest('[data-import]');if(!b)return;
 var inp=document.createElement('input');inp.type='file';inp.accept='.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
 inp.onchange=function(){var f=inp.files[0];if(!f)return;
  if(!confirm('Replace ALL budget data with "'+f.name+'"?\\n\\nTip: download the current data first as a backup.'))return;
  fetch('/import',{method:'POST',headers:{'Content-Type':'application/octet-stream'},body:f}).then(function(r){return r.json()})
  .then(function(j){location.href='/?'+(j.ok?'msg=':'err=')+encodeURIComponent(j.message)})
  .catch(function(){alert('Upload failed. Please try again.')});};
 inp.click();});
document.addEventListener('submit',function(e){var m=e.target.getAttribute('data-confirm');if(m&&!confirm(m))e.preventDefault();});
})();`;

const NAV = [
  { key: 'overview', path: '/', icon: 'grid', label: 'Home' },
  { key: 'debts', path: '/debts', icon: 'card', label: 'Bills' },
  { key: 'spending', path: '/spending', icon: 'cart', label: 'Spending' },
  { key: 'income', path: '/income', icon: 'trend', label: 'Income' },
  { key: 'savings', path: '/savings', icon: 'piggy', label: 'Savings' },
];
// Phone bottom bar: 2 links, the + button, 2 links (Income is reached from Home).
const BNAV = ['overview', 'debts', 'spending', 'savings'].map((k) => NAV.find((n) => n.key === k));

function toast(q) {
  if (q.err) return `<div class="toast err" role="alert">${ico('alert', 18)}${esc(q.err)}</div>`;
  if (q.msg) return `<div class="toast ok" role="status">${ico('checkCircle', 18)}${esc(q.msg)}</div>`;
  return '';
}

function doc(title, inner, bodyClass = '') {
  return `<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="theme-color" content="#2177d8">
<title>${esc(title)}</title><style>${CSS}</style></head><body class="${bodyClass}">${inner}
<div id="tip" hidden></div><script>${SCRIPT}</script></body></html>`;
}

function payDialog(user) {
  const me = USERS[user].name;
  const today = todayStr();
  return `<dialog id="payDlg"><form method="post" action="/payments">
<div class="fhead debt"><div class="grab"></div>
  <div class="bar"><h1 data-f="title">Pay</h1></div>
  <div class="small" style="opacity:.85;margin:2px 0 14px" data-f="sub"></div>
  <label>Amount paid now</label><div class="bigamt">₱<input name="amount" inputmode="decimal" required autocomplete="off"></div>
  <div class="amtrow"><button type="button" class="achip" data-f="full">Full amount</button><span>Paying in parts? Enter what you're paying now. Pay the rest later and it adds up.</span></div>
</div>
<div class="dbody debtform">
  <input type="hidden" name="debtId"><input type="hidden" name="m"><input type="hidden" name="ret" value="">
  <div class="frow">${ico('calendar')}<div class="fx"><span class="fl">Date paid</span>
    <div class="dchips"><button type="button" class="dchip" data-setdate="${today}">Today</button><button type="button" class="dchip" data-chip="due" data-setdate="">On due date</button></div>
    <input type="date" name="paidDate" required></div></div>
  <div class="frow" style="border:0">${ico('user')}<div class="fx"><span class="fl">Paid by</span><b>${esc(me)}</b></div></div>
  <div class="dbtns"><button type="button" class="btn light" onclick="this.closest('dialog').close()">Cancel</button><button class="btn">${ico('check', 18)}Save payment</button></div>
</div></form></dialog>
<script>document.querySelector('#payDlg [name=ret]').value=location.pathname;</script>`;
}

function shell({ user, page, m, title, body, q = {}, focus = false, noMonth = false }) {
  const cur = NAV.find((n) => n.key === page) || NAV[0];
  const db = shell.db;
  const s = db ? monthSummary(db, m) : null;
  const paidCount = s ? s.debts.filter((x) => x.status === 'paid').length : 0;
  const tipText = s && s.debts.length
    ? `You've paid <b>${paidCount} of ${s.debts.length}</b> bills for ${esc(shortMonth(m))}.${s.overdueCount ? ` <b style="color:var(--crit-t)">${s.overdueCount} overdue.</b>` : ''}`
    : 'Add your monthly bills to start tracking them.';
  const monthSw = `<div class="msw">${
    m > START_MONTH ? `<a href="${cur.path}?m=${addMonths(m, -1)}" aria-label="Previous month">${ico('chevL')}</a>` : '<span class="msw-gap"></span>'
  }
<button type="button" class="msw-label">${ico('calendar', 16)}<span>${esc(monthLabel(m))}</span>
<input type="month" value="${m}" min="${START_MONTH}" tabindex="-1" aria-label="Pick month" onchange="if(this.value)location='${cur.path}?m='+this.value"></button>
<a href="${cur.path}?m=${addMonths(m, 1)}" aria-label="Next month">${ico('chevR')}</a></div>`;
  const addHref = `/add?type=${{ debts: 'debt', income: 'income', savings: 'saving' }[page] || 'spending'}&m=${m}&ret=${cur.path}`;

  return doc(
    `${title} · Our Budget`,
    `${toast(q)}<div class="app">
<aside class="side">
  <div class="brand"><span class="logo">${ico('wallet', 19)}</span>Our Budget</div>
  <a class="addbtn" href="${addHref}">${ico('plus', 18)}Add new</a>
  <nav>${NAV.map((n) => `<a href="${n.path}?m=${m}" class="${n.key === page ? 'on' : ''}">${ico(n.icon)}${n.label}</a>`).join('')}</nav>
  <div class="foot">
    <div class="tipbox">${tipText}</div>
    <div class="datalinks"><a href="/export">${ico('download', 16)}Download Excel</a><button type="button" data-import>${ico('upload', 16)}Restore from Excel</button></div>
    <div class="me"><a class="mea" href="/account?m=${m}" title="Account &amp; password">${avatar('user', SERIES[0], 34)}<span class="nm">${esc(USERS[user].name)}</span></a>
      <form method="post" action="/logout"><button title="Log out" aria-label="Log out">${ico('logout', 18)}</button></form></div>
  </div>
</aside>
<div class="main">
  <header class="hdr">
    <div class="hdr-row"><div><h1>${esc(title)}</h1><div class="sub">Today is ${esc(longDate())}</div></div>
      <div class="acts"><a class="iconbtn" href="/account?m=${m}" aria-label="Account, password and backups">${ico('user', 19)}</a></div></div>
    ${focus || noMonth ? '' : monthSw}
    <a class="dl" href="/export">${ico('download', 16)}Excel</a>
  </header>
  <div class="content">${body}</div>
</div>
</div>
<nav class="bnav">
  ${BNAV.slice(0, 2).map((n) => `<a href="${n.path}?m=${m}" class="${n.key === page ? 'on' : ''}">${ico(n.icon, 22)}${n.label}</a>`).join('')}
  <a class="fab" href="${addHref}" aria-label="Add">${ico('plus', 26)}</a>
  ${BNAV.slice(2).map((n) => `<a href="${n.path}?m=${m}" class="${n.key === page ? 'on' : ''}">${ico(n.icon, 22)}${n.label}</a>`).join('')}
</nav>
${page === 'overview' || page === 'debts' ? payDialog(user) : ''}`,
    focus ? 'focus' : ''
  );
}

// ---- Shared fragments ---------------------------------------------------------
function payData(x, m) {
  const today = todayStr();
  return esc(
    JSON.stringify({
      id: x.debt.id,
      m,
      name: x.debt.name,
      sub:
        x.paidNow > EPS
          ? `${shortMonth(m)} · ${fmt(x.paidNow)} of ${fmt(x.due)} paid · ${fmt(x.unpaid)} left`
          : `${shortMonth(m)} · ${fmt(x.due)} due ${dateLabel(x.dueDate)}`,
      amount: x.unpaid.toFixed(2),
      full: fmt(x.unpaid),
      due: x.dueDate,
      date: today.slice(0, 7) === m ? today : x.dueDate,
    })
  );
}

function pastBanner(db) {
  const past = pastOverdue(db);
  if (!past.length) return '';
  return `<details class="banner"><summary>${ico('alert')}<span><b>${past.length} unpaid bill${past.length > 1 ? 's' : ''} from earlier months · ${fmt(
    sum(past, (x) => x.unpaid)
  )}</b> <u>Show</u></span></summary><ul>${past
    .slice(0, 6)
    .map((x) => `<li><a href="/debts?m=${x.month}">${esc(shortMonth(x.month))}</a> — ${esc(x.debt.name)}: ${fmt(x.unpaid)}</li>`)
    .join('')}${past.length > 6 ? `<li>…and ${past.length - 6} more</li>` : ''}</ul></details>`;
}

function emptyState(icon, title, text, href, cta) {
  return `<div class="empty">${avatar(icon, SERIES[0], 48)}<b>${esc(title)}</b>${esc(text)}${
    href ? `<div><a class="btn sm" href="${href}">${ico('plus', 16)}${esc(cta)}</a></div>` : ''
  }</div>`;
}

function deltaTag(cur, prev, upIsGood, prevM) {
  if (!(prev > 0)) return `<span>vs ${esc(shortMonth(prevM).split(' ')[0])}: —</span>`;
  const d = (cur - prev) / prev;
  if (Math.abs(d) < 0.005) return `<span>Same as ${esc(shortMonth(prevM).split(' ')[0])}</span>`;
  const good = d > 0 === upIsGood;
  return `<span class="delta ${good ? 'good' : 'bad'}">${ico(d > 0 ? 'arrowUp' : 'arrowDown', 13)}${Math.abs(Math.round(d * 100))}%</span><span>vs ${esc(
    shortMonth(prevM).split(' ')[0]
  )}</span>`;
}

function incomeByType(income) {
  return INCOME_TYPE_META.map((t) => {
    const it = incomeType(t.name);
    return { label: t.name, color: it.color, value: sum(income.filter((r) => incomeType(r.type).name === t.name)) };
  });
}

// ---- Pages --------------------------------------------------------------------
const monthsBetween = (a, b) => {
  const [y1, m1] = a.split('-').map(Number);
  const [y2, m2] = b.split('-').map(Number);
  return (y2 - y1) * 12 + (m2 - m1);
};
/** "Payment 3 of 12" for bills with a fixed number of months. */
function termText(d, m) {
  if (!d.endMonth || !isMonth(d.startMonth)) return '';
  return `Payment ${monthsBetween(d.startMonth, m) + 1} of ${monthsBetween(d.startMonth, d.endMonth) + 1}`;
}
function durationText(d) {
  if (!d.endMonth) return `Every month from ${shortMonth(d.startMonth)}`;
  const n = monthsBetween(d.startMonth, d.endMonth) + 1;
  return `${n} month${n === 1 ? '' : 's'} · ${shortMonth(d.startMonth)} → ${shortMonth(d.endMonth)}`;
}
// Whole pesos without ".00" where space is tight.
const pesoWhole = new Intl.NumberFormat('en-PH', { style: 'currency', currency: 'PHP', maximumFractionDigits: 0 });
const fmtS = (n) => (Math.abs(Math.round(n * 100) % 100) === 0 ? pesoWhole.format(Math.round(n)) : fmt(n));

function spendByCat(expenses) {
  return EXPENSE_CATS.map((c) => {
    const ec = expenseCat(c.name);
    return { label: c.name, color: ec.color, value: sum(expenses.filter((e) => expenseCat(e.category).name === c.name)) };
  });
}

function ownerChip(owner, user) {
  return `<span class="who-chip${owner === user ? ' me' : ''}">${ico('user', 11)}${esc(owner === user ? 'You' : ownerName(owner))}</span>`;
}
const lockedNote = (owner) => `<span class="locked">${ico('lock', 13)}Only ${esc(ownerName(owner))} can change this</span>`;

function billRow(x, m, user) {
  const cat = debtCat(x.debt.name);
  const term = termText(x.debt, m);
  const paid = x.status === 'paid';
  const mine = x.debt.owner === user;
  return `<div class="li">${avatar(cat.icon, cat.color)}<div class="bd"><div class="t">${esc(x.debt.name)}</div>
<div class="s">${statusBadge(x.status)}${ownerChip(x.debt.owner, user)}<span>${paid ? '' : `<span class="nw">${esc(whenText(x))}</span> · `}<span class="nw">${dateLabel(x.dueDate)}</span>${term ? ` · <span class="nw">${term}</span>` : ''}</span></div>${
    !paid && x.paidNow > EPS
      ? `<div class="part"><span>${fmt(x.paidNow)} of ${fmt(x.due)} paid</span><div class="meter"><i style="width:${((x.paidNow / x.due) * 100).toFixed(1)}%"></i></div></div>`
      : ''
  }</div>
<div class="r"><span class="amt">${fmt(paid ? x.due : x.unpaid)}</span>${!paid && x.paidNow > EPS ? '<span class="small muted">left</span>' : ''}${
    x.unpaid > EPS && mine ? `<button class="btn sm" data-pay="${payData(x, m)}">Pay</button>` : ''
  }</div></div>`;
}

function expenseRow(e, m, ret, withDelete, user) {
  const c = expenseCat(e.category);
  return `<div class="li">${avatar(c.icon, c.color)}<div class="bd"><div class="t">${esc(e.note || c.name)}</div>
<div class="s">${esc(c.name)} · ${dateLabel(e.date)} · ${esc(ownerName(e.owner))}</div></div>
<div class="r"><span class="amt">−${fmt(e.amount)}</span></div>${
    withDelete && e.owner === user
      ? `<form method="post" action="/expenses/${esc(e.id)}/delete" data-confirm="Delete “${esc(e.note || c.name)}” (${fmt(e.amount)})?">
<input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="${ret}"><button class="xbtn" aria-label="Delete">${ico('trash', 17)}</button></form>`
      : withDelete
      ? '<span class="xgap"></span>'
      : ''
  }</div>`;
}

function catLegend(parts, total) {
  return `<div class="legend col">${parts
    .filter((t) => t.value > 0)
    .sort((a, b) => b.value - a.value)
    .map((t) => `<span><i style="background:${t.color}"></i>${esc(t.label)}<b>${fmt(t.value)}</b><em>${Math.round((t.value / total) * 100)}%</em></span>`)
    .join('')}</div>`;
}

function pageOverview(db, m, user, q) {
  const s = monthSummary(db, m);
  const toPay = s.debts.filter((x) => x.unpaid > EPS);
  const people = Object.keys(USERS).map((u) => ({ u, s: monthSummary(personDb(db, u), m) }));
  const sav = savingsBalance(db, m);

  const hero = `<div class="hero c12">
  <div class="hero-top">
    <div><div class="lbl">${ico('wallet', 15)}Money on hand · ${esc(monthLabel(m))}</div>
      <div class="big">${fmt(s.cashOnHand)}</div>
      <div class="people">${people
        .map((p) => `<span>${ico('user', 13)}${esc(p.u === user ? 'You' : ownerName(p.u))} <b>${fmt(p.s.cashOnHand)}</b></span>`)
        .join('')}</div></div>
    <div class="row3 row4">
      <a href="/income?m=${m}"><span>${ico('trend', 13)}Income</span><b>${fmtS(s.totalIncome)}</b></a>
      <a href="/debts?m=${m}"><span>${ico('card', 13)}Bills paid</span><b>${fmtS(s.paid)}</b></a>
      <a href="/spending?m=${m}"><span>${ico('cart', 13)}Spent</span><b>${fmtS(s.spent)}</b></a>
      <a href="/savings?m=${m}"><span>${ico('piggy', 13)}To savings</span><b>${fmtS(s.saved)}</b></a>
    </div>
  </div>
  <div class="after">${
    toPay.length
      ? `${ico('clock', 15)}<span>${toPay.length} bill${toPay.length === 1 ? '' : 's'} still to pay: <b>${fmt(s.unpaid)}</b></span><span class="sep">·</span><span>After paying them: <b>${fmt(s.leftAfterDebts)}</b></span>`
      : s.debts.length
      ? `${ico('checkCircle', 15)}<span>All ${s.debts.length} bills for ${esc(monthLabel(m))} are paid</span>`
      : `${ico('calendar', 15)}<span>No bills set up for ${esc(monthLabel(m))} yet</span>`
  }</div>
  <div class="hacts"><a href="/add?type=income&m=${m}&ret=/">${ico('plus', 16)}Income</a><a href="/add?type=spending&m=${m}&ret=/">${ico('plus', 16)}Spending</a><a href="/add?type=debt&m=${m}&ret=/">${ico('plus', 16)}Bill</a><a href="/add?type=saving&m=${m}&ret=/">${ico('plus', 16)}Savings</a></div>
</div>`;

  const billsCard = `<div class="panel c7"><div class="panel-h"><h2>Bills for ${esc(monthLabel(m))}</h2><a class="more" href="/debts?m=${m}">Manage${ico('chevR', 15)}</a></div>
${
  s.debts.length
    ? `<div class="list">${s.debts.map((x) => billRow(x, m, user)).join('')}</div>
<div class="billtotal"><span>Total bills this month</span><b>${fmt(s.debtsDue)}</b></div>`
    : emptyState('card', 'No bills yet', `Add your monthly bills: rent, loans, utilities, subscriptions.`, `/add?type=debt&m=${m}&ret=/`, 'Add a bill')
}</div>`;

  const byCat = spendByCat(s.expenses);
  const spendCard = `<div class="panel c5"><div class="panel-h"><h2>Spending</h2><a class="more" href="/spending?m=${m}">All spending${ico('chevR', 15)}</a></div>
${
  s.spent > 0
    ? `<div class="split">${donut(byCat, compact(s.spent), 'spent')}${catLegend(byCat, s.spent)}</div>
<div class="small muted" style="margin:16px 0 2px">Latest</div><div class="list">${s.expenses.slice(0, 4).map((e) => expenseRow(e, m, '/', false, user)).join('')}</div>`
    : emptyState('cart', 'No spending yet', 'Track small things like load, food and transport.', `/add?type=spending&m=${m}&ret=/`, 'Add spending')
}</div>`;

  const incomeCard = `<div class="panel c7"><div class="panel-h"><h2>Income this month</h2><a class="more" href="/income?m=${m}">All income${ico('chevR', 15)}</a></div>
${
  s.income.length
    ? `<div class="list">${s.income
        .slice(0, 5)
        .map((r) => {
          const t = incomeType(r.type);
          return `<div class="li">${avatar(t.icon, t.color)}<div class="bd"><div class="t">${esc(r.source)}</div><div class="s">${ownerChip(r.owner, user)}${esc(t.name)} · ${dateLabel(r.date)}</div></div><div class="r"><span class="amt inc">+${fmt(r.amount)}</span></div></div>`;
        })
        .join('')}</div><div class="billtotal"><span>Total income</span><b>${fmt(s.totalIncome)}</b></div>`
    : emptyState('trend', 'No income yet', 'Add your salary when you receive it. Nothing is deducted until you pay a bill.', `/add?type=income&m=${m}&ret=/`, 'Add income')
}</div>`;

  const savCard = `<div class="panel c5"><div class="panel-h"><h2>Joint savings</h2><a class="more" href="/savings?m=${m}">Details${ico('chevR', 15)}</a></div>
<div class="savbal"><span class="lblx">Balance at end of ${esc(monthLabel(m))}</span><b>${fmt(sav.balance)}</b></div>
<div class="savrow"><span>${ico('arrowUp', 13)}Added in ${esc(shortMonth(m))} <b>${fmt(s.savedIn)}</b></span><span>${ico('arrowDown', 13)}Taken out <b>${fmt(s.savedOut)}</b></span></div>
<div class="legend col" style="margin-top:14px">${Object.keys(USERS)
    .map((u) => `<span>${ico('user', 13)}${esc(u === user ? 'You' : ownerName(u))} put in<b>${fmt(sav.byPerson[u] || 0)}</b></span>`)
    .join('')}</div>
<a class="btn ghost" style="width:100%;margin-top:14px" href="/add?type=saving&m=${m}&ret=/">${ico('piggy', 17)}Add to savings</a></div>`;

  const terms = db.Debts.filter((d) => d.endMonth && isMonth(d.startMonth) && d.startMonth <= m && d.endMonth >= m)
    .map((d) => {
      const total = monthsBetween(d.startMonth, d.endMonth) + 1;
      const n = monthsBetween(d.startMonth, m) + 1;
      return { d, total, n, left: total - n };
    })
    .sort((a, b) => a.left - b.left);
  const termCard = terms.length
    ? `<div class="panel c12"><div class="panel-h"><h2>When the bills end</h2>${ico('flag', 18)}</div><div class="terms">${terms
        .map((t) => {
          const cat = debtCat(t.d.name);
          return `<div class="goal"><div class="top">${avatar(cat.icon, cat.color, 34)}<div class="bd"><div class="t">${esc(t.d.name)} ${ownerChip(t.d.owner, user)}</div>
<div class="s">Payment ${t.n} of ${t.total} · last payment ${esc(shortMonth(t.d.endMonth))}</div></div>
<span class="pct">${t.left === 0 ? 'Last one!' : `${t.left} month${t.left === 1 ? '' : 's'} left`}</span></div>
<div class="meter${t.left === 0 ? ' done' : ''}"><i style="width:${((t.n / t.total) * 100).toFixed(1)}%"></i></div></div>`;
        })
        .join('')}</div></div>`
    : '';

  const body = `${pastBanner(db)}<div class="grid">${hero}${billsCard}${spendCard}${incomeCard}${savCard}${termCard}</div>`;
  return shell({ user, page: 'overview', m, title: 'Home', body, q });
}

function pageIncome(db, m, user, q) {
  const s = monthSummary(db, m);
  const byType = incomeByType(s.income);
  const groups = {};
  for (const r of s.income) (groups[r.date] = groups[r.date] || []).push(r);
  const today = todayStr();
  const yest = dayStr(-1);
  const dayTitle = (d) => (d === today ? 'Today' : d === yest ? 'Yesterday' : new Date(d + 'T00:00').toLocaleDateString('en-US', { weekday: 'long', month: 'short', day: 'numeric' }));

  const listHtml = s.income.length
    ? Object.entries(groups)
        .map(
          ([d, rows]) => `<div class="daygrp">${esc(dayTitle(d))}</div><div class="list">${rows
            .map((r) => {
              const t = incomeType(r.type);
              return `<div class="li">${avatar(t.icon, t.color)}<div class="bd"><div class="t">${esc(r.source)}</div>
<div class="s">${ownerChip(r.owner, user)}${esc(r.type || 'Other')}</div></div>
<div class="r"><span class="amt inc">+${fmt(r.amount)}</span></div>${
                r.owner === user
                  ? `<form method="post" action="/income/${esc(r.id)}/delete" data-confirm="Delete income “${esc(r.source)}” (${fmt(r.amount)})?">
<input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="/income"><button class="xbtn" aria-label="Delete">${ico('trash', 17)}</button></form>`
                  : '<span class="xgap"></span>'
              }</div>`;
            })
            .join('')}</div>`
        )
        .join('')
    : emptyState('trend', 'No income recorded', `Add salaries, side income and other money received in ${monthLabel(m)}.`, `/add?type=income&m=${m}&ret=/income`, 'Add income');

  const pm = addMonths(m, -1);
  const prevIncome = monthSummary(db, pm).totalIncome;
  const body = `<div class="grid">
  <div class="panel c4"><div class="panel-h"><h2>Total income</h2><span class="small muted">${s.income.length} entr${s.income.length === 1 ? 'y' : 'ies'}</span></div>
    ${donut(byType, compact(s.totalIncome), shortMonth(m))}
    <div class="tile" style="box-shadow:none;padding:14px 0 0"><div class="foot" style="justify-content:center">${deltaTag(s.totalIncome, prevIncome, true, pm)}</div></div>
    <div class="small muted" style="margin:16px 0 6px">By person</div><div class="legend col">${USER_KEYS.map(
      (u) => `<span>${ico('user', 13)}${esc(u === user ? 'You' : ownerName(u))}<b>${fmt(sum(s.income.filter((r) => r.owner === u)))}</b></span>`
    ).join('')}</div>
    <div class="small muted" style="margin:16px 0 6px">By type</div><div class="legend col">${byType
      .filter((t) => t.value > 0)
      .map((t) => `<span><i style="background:${t.color}"></i>${esc(t.label)}<b>${fmt(t.value)}</b><em>${Math.round((t.value / s.totalIncome) * 100)}%</em></span>`)
      .join('') || '<span class="muted">No income yet</span>'}</div>
  </div>
  <div class="panel c8"><div class="panel-h"><h2>Transactions</h2><a class="btn sm" href="/add?type=income&m=${m}&ret=/income">${ico('plus', 16)}Add income</a></div>${listHtml}</div>
</div>`;
  return shell({ user, page: 'income', m, title: 'Income', body, q });
}

function debtCard(x, m, user) {
  const d = x.debt;
  const cat = debtCat(d.name);
  const mine = d.owner === user;
  const pct = x.due > 0 ? Math.min(1, x.paidNow / x.due) : 1;
  return `<div class="dcard ${x.status}"><div class="head">${avatar(cat.icon, cat.color, 44)}<div class="bd"><div class="t">${esc(d.name)}</div>
<div class="s"><span class="nw">${esc(whenText(x))}</span> · <span class="nw">${dateLabel(x.dueDate)}</span>${termText(d, m) ? ` · <span class="nw">${termText(d, m)}</span>` : ''}</div></div><div><div class="amt">${fmt(x.due)}</div><div style="text-align:right;margin-top:4px">${statusBadge(x.status)}</div></div></div>
<div><div class="meter${x.status === 'paid' ? ' done' : ''}"><i style="width:${(pct * 100).toFixed(1)}%"></i></div>
<div class="nums"><span>Paid <b>${fmt(x.paidNow)}</b></span><span>Left <b>${fmt(x.unpaid)}</b></span></div>
${x.balanceLeft != null ? `<div class="nums"><span>Loan balance</span><span><b>${fmt(x.balanceLeft)}</b> of ${fmt(d.totalBalance)}</span></div>` : ''}</div>
${
  x.payments.length
    ? `<ul class="pays">${x.payments
        .map(
          (pp) => `<li>${ico('checkCircle', 15)}<span>${fmt(pp.amount)} · ${dateLabel(pp.paidDate)}</span>${
            mine
              ? `<form method="post" action="/payments/${esc(pp.id)}/delete" data-confirm="Undo the ${fmt(pp.amount)} payment on ${esc(d.name)}?"><input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="/debts">
<button class="btn sm light">${ico('undo', 14)}Undo</button></form>`
              : ''
          }</li>`
        )
        .join('')}</ul>`
    : ''
}
<div class="dfoot">${
    !mine
      ? lockedNote(d.owner)
      : x.unpaid > EPS
      ? `<button class="btn" data-pay="${payData(x, m)}">${ico('check', 17)}${x.paidNow > EPS ? 'Pay remaining' : 'Mark as paid'}</button><a class="xbtn e" href="/debts/${esc(d.id)}/edit?m=${m}" aria-label="Edit ${esc(d.name)}">${ico('edit', 17)}</a>`
      : `<span class="small" style="flex:1;color:var(--good-t);display:flex;gap:6px;align-items:center">${ico('checkCircle', 16)}Settled for ${esc(shortMonth(m))}</span><a class="xbtn e" href="/debts/${esc(d.id)}/edit?m=${m}" aria-label="Edit ${esc(d.name)}">${ico('edit', 17)}</a>`
  }</div></div>`;
}

function pageDebts(db, m, user, q) {
  const s = monthSummary(db, m);
  const curM = todayStr().slice(0, 7);
  const owners = [user, ...Object.keys(USERS).filter((u) => u !== user)];
  const sections = owners
    .map((u) => {
      const list = s.debts.filter((x) => x.debt.owner === u);
      const title = u === user ? 'Your bills' : `${ownerName(u)}'s bills`;
      const head = `<div class="sech"><h2>${esc(title)}</h2><span class="small muted">${
        list.length ? `${fmt(sum(list, (x) => x.due))} due · ${fmt(sum(list, (x) => x.unpaid))} left` : ''
      }</span></div>`;
      if (!list.length) {
        return u === user
          ? `${head}<div class="panel">${emptyState('card', `No bills of yours in ${monthLabel(m)}`, 'Add your loans, rent, utilities and other monthly bills.', `/add?type=debt&m=${m}&ret=/debts`, 'Add a bill')}</div>`
          : `${head}<div class="panel"><div class="empty">${esc(ownerName(u))} has no bills in ${esc(monthLabel(m))}.</div></div>`;
      }
      return `${head}<div class="cards3">${list.map((x) => debtCard(x, m, user)).join('')}</div>`;
    })
    .join('');

  const all = [...db.Debts].sort((a, b) => (a.owner === user ? 0 : 1) - (b.owner === user ? 0 : 1) || a.name.localeCompare(b.name));
  const allHtml = all.length
    ? `<div class="panel"><div class="list">${all
        .map((d) => {
          const cat = debtCat(d.name);
          const paid = sum(db.Payments.filter((pp) => pp.debtId === d.id));
          const done = (d.endMonth && d.endMonth < curM) || (d.totalBalance > 0 && paid >= d.totalBalance - EPS);
          return `<div class="li">${avatar(cat.icon, cat.color)}<div class="bd"><div class="t">${esc(d.name)} ${done ? statusBadge('paid').replace('Paid', 'Done') : ''}</div>
<div class="s">${ownerChip(d.owner, user)}<span class="nw">${ico('repeat', 12)} Due every ${ordinal(d.dueDay)}</span>${durationText(d).split(' · ').map((p) => ` · <span class="nw">${esc(p)}</span>`).join('')}${
            d.totalBalance > 0 ? ` · ${fmt(Math.max(0, d.totalBalance - paid))} of ${fmt(d.totalBalance)} left` : ''
          }${d.notes ? ` · ${esc(d.notes)}` : ''}</div></div>
<div class="r"><span class="amt">${fmt(d.monthly)}</span><span class="small muted">per month</span></div>
${d.owner === user ? `<a class="xbtn e" href="/debts/${esc(d.id)}/edit?m=${m}" aria-label="Edit">${ico('edit', 17)}</a>` : `<span class="xbtn" title="Only ${esc(ownerName(d.owner))} can change this">${ico('lock', 16)}</span>`}</div>`;
        })
        .join('')}</div></div>`
    : '';

  const body = `${pastBanner(db)}
<div class="chips"><span class="chip">Due <b>${fmt(s.debtsDue)}</b></span><span class="chip">${ico('checkCircle', 14)}Paid <b>${fmt(s.paid)}</b></span>
<span class="chip">${ico('clock', 14)}Unpaid <b>${fmt(s.unpaid)}</b></span>${s.overdueCount ? `<span class="chip" style="border-color:#f8c4c4;color:var(--crit-t)">${ico('alert', 14)}${s.overdueCount} overdue</span>` : ''}
<a class="btn sm" style="margin-left:auto" href="/add?type=debt&m=${m}&ret=/debts">${ico('plus', 16)}Add my bill</a></div>
${sections}
${all.length ? `<div class="sech"><h2>All bills</h2><span class="small muted">${all.length} total</span></div>${allHtml}` : ''}`;
  return shell({ user, page: 'debts', m, title: 'Bills', body, q });
}

function pageSpending(db, m, user, q) {
  const s = monthSummary(db, m);
  const byCat = spendByCat(s.expenses);
  const today = todayStr();
  const quick = `<form class="panel c5 quick spendform" method="post" action="/expenses">
<div class="panel-h"><h2>Add spending</h2></div>
<input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="/spending">
<div class="qamt">₱<input name="amount" inputmode="decimal" placeholder="0.00" required autocomplete="off" aria-label="Amount"></div>
<div class="pills">${EXPENSE_CATS.map(
    (c, i) => `<label class="pill"><input type="radio" name="category" value="${c.name}"${i === 0 ? ' checked' : ''}><span>${ico(c.icon, 14)}${c.name}</span></label>`
  ).join('')}</div>
<input class="field" name="note" maxlength="80" placeholder="What for? (optional) e.g. Smart load 100" style="margin-top:12px">
<div style="margin-top:12px">${dateChips('date', today.slice(0, 7) === m ? today : `${m}-01`, m)}</div>
<button class="btn" style="width:100%;margin-top:14px;padding:12px">${ico('check', 17)}Add spending</button>
</form>`;

  const people = USER_KEYS.map((u) => ({ name: u === user ? 'You' : ownerName(u), value: sum(s.expenses.filter((e) => e.owner === u)) })).filter((p) => p.value > 0);
  const summary = `<div class="panel c7"><div class="panel-h"><h2>Spent in ${esc(monthLabel(m))}</h2><span class="small muted">${s.expenses.length} item${s.expenses.length === 1 ? '' : 's'}</span></div>
${
  s.spent > 0
    ? `<div class="split">${donut(byCat, compact(s.spent), 'spent')}${catLegend(byCat, s.spent)}</div>
${people.length ? `<div class="small muted" style="margin:16px 0 6px">By person</div><div class="legend col">${people.map((p) => `<span>${ico('user', 13)}${esc(p.name)}<b>${fmt(p.value)}</b></span>`).join('')}</div>` : ''}`
    : `<div class="empty">${avatar('cart', SERIES[1], 48)}<b>Nothing spent yet</b>Add small expenses like load, food, fare and groceries as they happen.</div>`
}</div>`;

  const groups = {};
  for (const e of s.expenses) (groups[e.date] = groups[e.date] || []).push(e);
  const yest = dayStr(-1);
  const dayTitle = (d) => (d === today ? 'Today' : d === yest ? 'Yesterday' : new Date(d + 'T00:00').toLocaleDateString('en-US', { weekday: 'long', month: 'short', day: 'numeric' }));
  const list = s.expenses.length
    ? `<div class="panel c12"><div class="panel-h"><h2>All spending</h2><b class="num">−${fmt(s.spent)}</b></div>${Object.entries(groups)
        .map(([d, rows]) => `<div class="daygrp">${esc(dayTitle(d))} <span class="muted">· ${fmt(sum(rows))}</span></div><div class="list">${rows.map((e) => expenseRow(e, m, '/spending', true, user)).join('')}</div>`)
        .join('')}</div>`
    : '';

  const body = `<div class="grid">${quick}${summary}${list}</div>`;
  return shell({ user, page: 'spending', m, title: 'Spending', body, q });
}

function pageSavings(db, m, user, q) {
  const sav = savingsBalance(db, m);
  const rows = db.Savings.filter((r) => r.date.slice(0, 7) === m).sort((a, b) => b.date.localeCompare(a.date) || b.createdAt.localeCompare(a.createdAt));
  const inM = sum(rows.filter((r) => r.kind === 'in'));
  const outM = sum(rows.filter((r) => r.kind === 'out'));
  const today = todayStr();

  const hero = `<div class="hero savhero c7">
  <div class="lbl">${ico('piggy', 15)}Joint savings · end of ${esc(monthLabel(m))}</div>
  <div class="big">${fmt(sav.balance)}</div>
  <div class="row3"><div><span>${ico('arrowUp', 13)}Added this month</span><b>${fmtS(inM)}</b></div><div><span>${ico('arrowDown', 13)}Taken out</span><b>${fmtS(outM)}</b></div>
  <div><span>${ico('users', 13)}Moves</span><b>${rows.length}</b></div></div>
  <div class="after">${Object.keys(USERS)
    .map((u) => `<span>${ico('user', 14)}${esc(u === user ? 'You' : ownerName(u))} put in <b>${fmt(sav.byPerson[u] || 0)}</b></span>`)
    .join('<span class="sep">·</span>')}</div>
</div>`;

  const quick = `<form class="panel c5 quick saveform" method="post" action="/savings">
<div class="panel-h"><h2>Move money</h2></div>
<input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="/savings">
<div class="pills" style="margin-bottom:12px"><label class="pill"><input type="radio" name="kind" value="in" checked><span>${ico('arrowUp', 14)}Put in</span></label><label class="pill"><input type="radio" name="kind" value="out"><span>${ico('arrowDown', 14)}Take out</span></label></div>
<div class="qamt">₱<input name="amount" inputmode="decimal" placeholder="0.00" required autocomplete="off" aria-label="Amount"></div>
<input class="field" name="note" maxlength="80" placeholder="Note (optional) e.g. Emergency fund">
<div style="margin-top:12px">${dateChips('date', today.slice(0, 7) === m ? today : `${m}-01`, m)}</div>
<button class="btn" style="width:100%;margin-top:14px;padding:12px">${ico('check', 17)}Save</button>
<div class="fhint">Money you put in comes out of your money on hand. Taking out adds it back.</div>
</form>`;

  const groups = {};
  for (const r of rows) (groups[r.date] = groups[r.date] || []).push(r);
  const list = rows.length
    ? `<div class="panel c12"><div class="panel-h"><h2>Savings moves in ${esc(monthLabel(m))}</h2></div>${Object.entries(groups)
        .map(
          ([d, rs]) => `<div class="daygrp">${esc(new Date(d + 'T00:00').toLocaleDateString('en-US', { weekday: 'long', month: 'short', day: 'numeric' }))}</div><div class="list">${rs
            .map((r) => {
              const isIn = r.kind === 'in';
              return `<div class="li">${avatar(isIn ? 'arrowUp' : 'arrowDown', isIn ? SERIES[2] : SERIES[1])}<div class="bd"><div class="t">${esc(r.note || (isIn ? 'Put in savings' : 'Taken out of savings'))}</div>
<div class="s">${ownerChip(r.owner, user)}${dateLabel(r.date)}</div></div>
<div class="r"><span class="amt${isIn ? ' inc' : ''}">${isIn ? '+' : '−'}${fmt(r.amount)}</span></div>${
                r.owner === user
                  ? `<form method="post" action="/savings/${esc(r.id)}/delete" data-confirm="Delete this savings entry (${fmt(r.amount)})?"><input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="/savings"><button class="xbtn" aria-label="Delete">${ico('trash', 17)}</button></form>`
                  : '<span class="xgap"></span>'
              }</div>`;
            })
            .join('')}</div>`
        )
        .join('')}</div>`
    : `<div class="panel c12"><div class="empty">${avatar('piggy', SERIES[2], 48)}<b>No savings moves in ${esc(monthLabel(m))}</b>Put money aside together. Both of you can add to it.</div></div>`;

  return shell({ user, page: 'savings', m, title: 'Savings', body: `<div class="grid">${hero}${quick}${list}</div>`, q });
}

function ordinal(n) {
  const s = ['th', 'st', 'nd', 'rd'];
  const v = n % 100;
  return n + (s[(v - 20) % 10] || s[v] || s[0]);
}

function dateChips(name, value, m) {
  const today = todayStr();
  const yest = dayStr(-1);
  return `<div class="dchips"><button type="button" class="dchip" data-setdate="${today}">Today</button><button type="button" class="dchip" data-setdate="${yest}">Yesterday</button>${
    m !== today.slice(0, 7) ? `<button type="button" class="dchip" data-setdate="${m}-01">1st of ${esc(shortMonth(m).split(' ')[0])}</button>` : ''
  }</div><input type="date" class="field" name="${name}" required min="${START_MONTH}-01" value="${value}">`;
}

function pageAdd(type, m, ret, user, q) {
  const today = todayStr();
  const defDate = today.slice(0, 7) === m ? today : `${m}-01`;
  const tab = (t, label) => `<a href="/add?type=${t}&m=${m}&ret=${ret}" class="${type === t ? 'on' : ''}">${label}</a>`;
  const tabs = `<div class="seg-tabs">${tab('spending', 'Spending')}${tab('income', 'Income')}${tab('debt', 'Bill')}${tab('saving', 'Savings')}</div>`;
  const cls = { spending: ' spend', income: '', debt: ' debt', saving: ' save' }[type];
  const head = (title) => `<div class="fhead${cls}"><div class="bar"><a href="${ret}?m=${m}" aria-label="Back">${ico('back', 18)}</a><h1>${title}</h1></div>${tabs}`;
  const hidden = `<input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="${ret}">`;
  const by = (label) => `<div class="frow" style="border:0">${ico('user')}<div class="fx"><span class="fl">${label}</span><b>${esc(USERS[user].name)}</b></div></div>`;
  let form;
  if (type === 'spending') {
    form = `<form class="fcard spendform" method="post" action="/expenses">${head('New spending')}
<label>Amount spent</label><div class="bigamt">₱<input name="amount" inputmode="decimal" placeholder="0.00" required autofocus autocomplete="off"></div></div>
<div class="fbody">${hidden}
<div class="frow">${ico('tag')}<div class="fx"><span class="fl">Category</span><div class="pills">${EXPENSE_CATS.map(
      (c, i) => `<label class="pill"><input type="radio" name="category" value="${c.name}"${i === 0 ? ' checked' : ''}><span>${ico(c.icon, 14)}${c.name}</span></label>`
    ).join('')}</div></div></div>
<div class="frow">${ico('note')}<div class="fx"><span class="fl">What for? (optional)</span><input name="note" maxlength="80" placeholder="e.g. Lunch, Smart load 100, Grab to work"></div></div>
<div class="frow">${ico('calendar')}<div class="fx"><span class="fl">Date</span>${dateChips('date', defDate, m)}</div></div>
${by('Spent by')}
<div class="fsubmit"><button aria-label="Save spending">${ico('check', 28)}</button></div></div></form>`;
  } else if (type === 'income') {
    form = `<form class="fcard" method="post" action="/income">${head('New income')}
<label>Income amount</label><div class="bigamt">₱<input name="amount" inputmode="decimal" placeholder="0.00" required autofocus autocomplete="off"></div></div>
<div class="fbody">${hidden}
<div class="frow">${ico('calendar')}<div class="fx"><span class="fl">Date received</span>${dateChips('date', defDate, m)}</div></div>
<div class="frow">${ico('note')}<div class="fx"><span class="fl">Source</span><input name="source" required maxlength="80" placeholder="e.g. Salary, Client project"></div></div>
<div class="frow">${ico('tag')}<div class="fx"><span class="fl">Type</span><div class="pills">${INCOME_TYPE_META.map(
      (t, i) => `<label class="pill"><input type="radio" name="type" value="${t.name}"${i === 0 ? ' checked' : ''}><span>${ico(t.icon, 14)}${t.name}</span></label>`
    ).join('')}</div></div></div>
${by('Added by')}
<div class="fhint" style="text-align:center;margin:4px 0 10px">Nothing is deducted automatically. Bills come off only when you tap Pay.</div>
<div class="fsubmit"><button aria-label="Save income">${ico('check', 28)}</button></div></div></form>`;
  } else if (type === 'saving') {
    const bal = savingsBalance(shell.db || emptyDb()).balance;
    form = `<form class="fcard saveform" method="post" action="/savings">${head('Joint savings')}
<label>Amount</label><div class="bigamt">₱<input name="amount" inputmode="decimal" placeholder="0.00" required autofocus autocomplete="off"></div></div>
<div class="fbody">${hidden}
<div class="frow">${ico('piggy')}<div class="fx"><span class="fl">Put in or take out?</span><div class="pills"><label class="pill"><input type="radio" name="kind" value="in" checked><span>${ico('arrowUp', 14)}Put in</span></label><label class="pill"><input type="radio" name="kind" value="out"><span>${ico('arrowDown', 14)}Take out</span></label></div>
<div class="fhint">Savings now: <b>${fmt(bal)}</b>. Both of you share this fund.</div></div></div>
<div class="frow">${ico('note')}<div class="fx"><span class="fl">Note (optional)</span><input name="note" maxlength="80" placeholder="e.g. Emergency fund, Christmas"></div></div>
<div class="frow">${ico('calendar')}<div class="fx"><span class="fl">Date</span>${dateChips('date', defDate, m)}</div></div>
${by('By')}
<div class="fsubmit"><button aria-label="Save">${ico('check', 28)}</button></div></div></form>`;
  } else {
    form = `<form class="fcard debtform" method="post" action="/debts">${head('New bill')}
<label>Amount per month</label><div class="bigamt">₱<input name="monthly" inputmode="decimal" placeholder="0.00" required autofocus autocomplete="off"></div></div>
<div class="fbody">${hidden}${debtFields({}, m)}
${by('Your bill')}<div class="fhint" style="text-align:center;margin:0 0 10px">Only you can pay, edit or delete it. ${esc(USER_KEYS.filter((u) => u !== user).map(ownerName).join(', ') || 'Your partner')} can see it.</div>
<div class="fsubmit"><button aria-label="Save bill">${ico('check', 28)}</button></div></div></form>`;
  }
  const titles = { spending: 'Add spending', income: 'Add income', debt: 'Add bill', saving: 'Savings' };
  return shell({ user, page: ret === '/' ? 'overview' : ret.slice(1), m, title: titles[type], body: `<div class="formwrap">${form}</div>`, q, focus: true });
}

function debtFields(d, defaultStart) {
  const fixed = !!d.endMonth;
  const months = fixed ? monthsBetween(d.startMonth, d.endMonth) + 1 : '';
  return `<div class="frow">${ico('note')}<div class="fx"><span class="fl">Bill name</span><input name="name" required maxlength="80" placeholder="e.g. Rent, Car loan, Meralco, Credit card" value="${esc(d.name)}"></div></div>
<div class="frow">${ico('calendar')}<div class="fx"><span class="fl">Due every month on day</span><input name="dueDay" type="number" min="1" max="31" required placeholder="15" value="${d.dueDay || ''}"></div></div>
<div class="frow">${ico('repeat')}<div class="fx"><span class="fl">How long?</span>
<div class="pills"><label class="pill"><input type="radio" name="duration" value="ongoing"${fixed ? '' : ' checked'}><span>Every month, no end</span></label>
<label class="pill"><input type="radio" name="duration" value="fixed"${fixed ? ' checked' : ''}><span>For a number of months</span></label></div>
<div class="two" style="margin-top:12px"><div><span class="fl">Starting</span><input name="startMonth" type="month" required value="${esc(d.startMonth || defaultStart)}"></div>
<div class="term-fixed"><span class="fl">Number of months</span><input name="months" type="number" min="1" max="600" placeholder="12" value="${months}"></div></div>
<div class="fhint term-fixed" data-endhint></div></div></div>
<div class="frow" style="border:0">${ico('tag')}<div class="fx"><span class="fl">Notes (optional)</span><input name="notes" maxlength="200" placeholder="Reminders, where to pay…" value="${esc(d.notes)}"></div></div>
<input type="hidden" name="totalBalance" value="${d.totalBalance || ''}">`;
}

function pageEditDebt(d, m, user, q) {
  const form = `<form class="fcard debtform" method="post" action="/debts/${esc(d.id)}">
<div class="fhead debt"><div class="bar"><a href="/debts?m=${m}" aria-label="Back">${ico('back', 18)}</a><h1>Edit bill</h1></div>
<div style="height:14px"></div><label>Amount per month</label><div class="bigamt">₱<input name="monthly" inputmode="decimal" required value="${d.monthly}" autocomplete="off"></div></div>
<div class="fbody"><input type="hidden" name="m" value="${m}">${debtFields(d, m)}
<div class="fsubmit"><button aria-label="Save changes">${ico('check', 28)}</button></div></div></form>
<details class="dangerzone"><summary>Delete this bill</summary>
<p>To stop a bill but keep its history, change <b>How long?</b> to a number of months instead. Deleting also removes every payment recorded for it.</p>
<form method="post" action="/debts/${esc(d.id)}/delete" data-confirm="Delete “${esc(d.name)}” and all its payments? This cannot be undone.">
<input type="hidden" name="m" value="${m}"><input type="hidden" name="ret" value="/debts"><button class="btn danger">${ico('trash', 16)}Delete bill and its payments</button></form></details>`;
  return shell({ user, page: 'debts', m, title: 'Edit bill', body: `<div class="formwrap">${form}</div>`, q, focus: true });
}

function pageAccount(user, m, q) {
  const u = USERS[user];
  const pw = (name, label, auto) =>
    `<div><label class="fl" for="${name}">${label}</label><input class="field" type="password" id="${name}" name="${name}" autocomplete="${auto}" required${
      name === 'current' ? '' : ' minlength="8"'
    }></div>`;
  const body = `<div class="formwrap acct">
<div class="panel"><div class="who">${avatar('user', SERIES[0], 52)}<div><div class="nm">${esc(u.name)}</div><div class="small muted">Logged in as <b>${esc(user)}</b></div></div></div></div>

<form class="panel" method="post" action="/account/password">
  <div class="panel-h"><h2>Change password</h2>${ico('shield', 18)}</div>
  <input type="hidden" name="m" value="${m}">
  <div class="stack">${pw('current', 'Current password', 'current-password')}${pw('next', 'New password', 'new-password')}${pw('confirm', 'New password again', 'new-password')}</div>
  <div class="fhint">At least 8 characters. Changing it logs you out on your other phones and browsers.</div>
  <button class="btn" style="width:100%;margin-top:14px;padding:12px">${ico('check', 17)}Change password</button>
</form>

<div class="panel"><div class="panel-h"><h2>Your data</h2></div>
  <div class="stack"><a class="btn ghost" href="/export">${ico('download', 17)}Download Excel backup</a>
  <button type="button" class="btn light" data-import>${ico('upload', 17)}Restore from Excel</button></div>
  <div class="fhint">Download a backup once a month. Restoring replaces all current data.</div>
</div>

<form class="panel" method="post" action="/logout"><button class="btn light" style="width:100%;color:var(--crit-t)">${ico('logout', 17)}Log out</button></form>
</div>`;
  return shell({ user, page: 'account', m, title: 'Account', body, q, noMonth: true });
}

function pageLogin(q) {
  return doc(
    'Log in · Our Budget',
    `${toast(q)}<div class="login"><div class="box"><div class="logo">${ico('wallet', 24)}</div><h1>Our Budget</h1>
<div class="muted">Income, bills and payments — together.</div>
<form method="post" action="/login">
<div><label>Username</label><input class="field" name="username" autocomplete="username" autocapitalize="none" required autofocus></div>
<div><label>Password</label><input class="field" name="password" type="password" autocomplete="current-password" required></div>
<button class="btn">Log in</button></form></div></div>`
  );
}

// ---- App ----------------------------------------------------------------------
const app = express();
app.disable('x-powered-by');
app.use(express.urlencoded({ extended: false, limit: '20kb' }));
app.use((req, res, next) => {
  res.setHeader('X-Frame-Options', 'DENY');
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Cache-Control', 'no-store');
  next();
});

// If the online deployment is missing its settings, explain what to do instead of failing.
app.use((req, res, next) => {
  const missing = [];
  if (!store) missing.push('<li><b>Database:</b> in your Vercel project open <b>Storage</b> → <b>Create Database</b> → <b>Upstash for Redis</b> (free) and connect it to this project.</li>');
  if (!Object.keys(USERS).length)
    missing.push('<li><b>Logins:</b> in <b>Settings → Environment Variables</b> add <code>APP_USERS</code> with a value like <code>owen:YourPassword:Owen,angie:HerPassword:Angie</code>.</li>');
  if (!missing.length) return next();
  res.status(503).send(
    doc('Setup needed · Our Budget', `<div class="login"><div class="box setup"><div class="logo">${ico('wallet', 24)}</div><h1>Almost there</h1>
<p class="muted">This budget app needs a couple of settings in Vercel:</p><ol>${missing.join('')}</ol>
<p class="muted">Then go to <b>Deployments</b> and <b>Redeploy</b> the latest deployment.</p></div></div>`)
  );
});

const RETURN_PATHS = ['/', '/income', '/debts', '/spending', '/savings'];
const retOf = (v, fallback = '/') => (RETURN_PATHS.includes(v) ? v : fallback);
const monthOf = (v) => {
  const m = isMonth(v) ? v : todayStr().slice(0, 7);
  return m < START_MONTH ? START_MONTH : m;
};
function back(req, res, key, text, { m, ret } = {}) {
  const b = req.body || {};
  const to = retOf(ret || b.ret);
  res.redirect(`${to}?m=${monthOf(m || b.m)}&${key}=${encodeURIComponent(text)}`);
}

app.get('/login', (req, res) => res.send(pageLogin(req.query)));

app.post('/login', async (req, res) => {
  const username = clean(req.body.username, 40).toLowerCase();
  const st = await checkPassword(username, req.body.password ?? '');
  if (!st) {
    await new Promise((r) => setTimeout(r, 600));
    return res.redirect('/login?err=' + encodeURIComponent('Wrong username or password.'));
  }
  setCookie(res, makeSession(username, st.stamp), SESSION_DAYS * 86400);
  res.redirect('/');
});

app.post('/logout', (req, res) => {
  setCookie(res, '', 0);
  res.redirect('/login');
});

// Everything below requires login
app.use(async (req, res, next) => {
  const user = await readSession(parseCookies(req.headers.cookie)[COOKIE]);
  if (!user) return req.method === 'GET' ? res.redirect('/login') : res.status(401).send('Please log in again.');
  req.user = user;
  req.userName = USERS[user].name;
  next();
});

const PAGES = { '/': pageOverview, '/debts': pageDebts, '/spending': pageSpending, '/income': pageIncome, '/savings': pageSavings };
for (const [p, render] of Object.entries(PAGES)) {
  app.get(p, async (req, res) => {
    const db = await loadDb();
    shell.db = db;
    res.send(render(db, monthOf(req.query.m), req.user, req.query));
  });
}

app.get('/account', async (req, res) => {
  shell.db = await loadDb();
  res.send(pageAccount(req.user, monthOf(req.query.m), req.query));
});

app.post('/account/password', async (req, res) => {
  const b = req.body;
  const m = monthOf(b.m);
  const fail = (msg) => res.redirect(`/account?m=${m}&err=${encodeURIComponent(msg)}`);
  const current = String(b.current ?? '');
  const next = String(b.next ?? '');
  if (!(await checkPassword(req.user, current))) {
    await new Promise((r) => setTimeout(r, 600));
    return fail('Your current password is not correct.');
  }
  if (next.length < 8) return fail('The new password needs at least 8 characters.');
  if (next.length > 200) return fail('The new password is too long.');
  if (next !== String(b.confirm ?? '')) return fail('The two new passwords do not match.');
  if (next === current) return fail('The new password is the same as the current one.');
  const st = await setPassword(req.user, next);
  setCookie(res, makeSession(req.user, st.stamp), SESSION_DAYS * 86400); // stay logged in here; other devices are logged out
  res.redirect(`/account?m=${m}&msg=${encodeURIComponent('Password changed. Other phones and browsers were logged out.')}`);
});

// Old link from an earlier version.
app.get('/history', (req, res) => res.redirect(`/debts?m=${monthOf(req.query.m)}`));

app.get('/add', async (req, res) => {
  shell.db = await loadDb();
  const type = ['income', 'debt', 'spending', 'saving'].includes(req.query.type) ? req.query.type : 'spending';
  const fallback = { income: '/income', debt: '/debts', spending: '/spending', saving: '/savings' }[type];
  res.send(pageAdd(type, monthOf(req.query.m), retOf(req.query.ret, fallback), req.user, req.query));
});

app.get('/export', async (req, res) => {
  const wb = dbToWorkbook(await loadDb());
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="budget-${todayStr()}.xlsx"`);
  res.send(Buffer.from(await wb.xlsx.writeBuffer()));
});

app.post('/import', express.raw({ type: 'application/octet-stream', limit: '4mb' }), async (req, res) => {
  try {
    if (!Buffer.isBuffer(req.body) || !req.body.length) throw new UserError('No file received.');
    const wb = new ExcelJS.Workbook();
    try {
      await wb.xlsx.load(req.body);
    } catch {
      throw new UserError('That is not a readable .xlsx file.');
    }
    const imported = workbookToDb(wb, { strict: true });
    await mutate((db) => Object.assign(db, imported));
    res.json({
      ok: true,
      message: `Restored ${imported.Income.length} income, ${imported.Debts.length} bills, ${imported.Payments.length} payments, ${imported.Expenses.length} spending and ${imported.Savings.length} savings entries.`,
    });
  } catch (e) {
    if (!(e instanceof UserError)) console.error(e);
    res.status(400).json({ ok: false, message: e instanceof UserError ? e.message : 'Could not restore that file.' });
  }
});

// Income
app.post('/income', async (req, res) => {
  const b = req.body;
  const amount = parseAmount(b.amount);
  const source = clean(b.source, 80);
  const fail = (msg) => res.redirect(`/add?type=income&m=${monthOf(b.m)}&ret=${retOf(b.ret, '/income')}&err=${encodeURIComponent(msg)}`);
  if (!isDate(b.date)) return fail('Please enter a valid date.');
  if (b.date < `${START_MONTH}-01`) return fail(`Your budget starts in ${monthLabel(START_MONTH)}. If this money is for ${monthLabel(START_MONTH).split(' ')[0]}, date it ${monthLabel(START_MONTH).split(' ')[0]} 1.`);
  if (amount == null) return fail('Please enter an amount greater than zero.');
  if (!source) return fail('Please enter where the income came from.');
  await mutate((db) => {
    db.Income.push({ id: newId(), date: b.date, source, type: incomeType(b.type).name, amount, addedBy: req.userName, createdAt: nowIso(), owner: req.user });
  });
  back(req, res, 'msg', `Added ${fmt(amount)} from ${source}.`, { m: b.date.slice(0, 7), ret: retOf(b.ret, '/income') });
});

app.post('/income/:id/delete', async (req, res) => {
  const found = await mutate((db) => {
    const i = db.Income.findIndex((r) => r.id === req.params.id);
    if (i >= 0 && db.Income[i].owner !== req.user) throw new UserError(`Only ${ownerName(db.Income[i].owner)} can change this.`);
    if (i >= 0) db.Income.splice(i, 1);
    return i >= 0;
  });
  back(req, res, found ? 'msg' : 'err', found ? 'Income entry deleted.' : 'That income entry no longer exists.');
});

// Spending
app.post('/expenses', async (req, res) => {
  const b = req.body;
  const amount = parseAmount(b.amount);
  const fail = (msg) => res.redirect(`/add?type=spending&m=${monthOf(b.m)}&ret=${retOf(b.ret, '/spending')}&err=${encodeURIComponent(msg)}`);
  if (amount == null) return fail('Please enter an amount greater than zero.');
  if (!isDate(b.date)) return fail('Please enter a valid date.');
  if (b.date < `${START_MONTH}-01`) return fail(`Your budget starts in ${monthLabel(START_MONTH)}. If this money is for ${monthLabel(START_MONTH).split(' ')[0]}, date it ${monthLabel(START_MONTH).split(' ')[0]} 1.`);
  const category = expenseCat(b.category).name;
  await mutate((db) => {
    db.Expenses.push({ id: newId(), date: b.date, category, note: clean(b.note, 80), amount, spentBy: req.userName, createdAt: nowIso(), owner: req.user });
  });
  back(req, res, 'msg', `Added ${fmt(amount)} for ${category}.`, { m: b.date.slice(0, 7), ret: retOf(b.ret, '/spending') });
});

app.post('/expenses/:id/delete', async (req, res) => {
  const found = await mutate((db) => {
    const i = db.Expenses.findIndex((r) => r.id === req.params.id);
    if (i >= 0 && db.Expenses[i].owner !== req.user) throw new UserError(`Only ${ownerName(db.Expenses[i].owner)} can change this.`);
    if (i >= 0) db.Expenses.splice(i, 1);
    return i >= 0;
  });
  back(req, res, found ? 'msg' : 'err', found ? 'Spending entry deleted.' : 'That entry no longer exists.');
});

// Joint savings
app.post('/savings', async (req, res) => {
  const b = req.body;
  const amount = parseAmount(b.amount);
  const kind = b.kind === 'out' ? 'out' : 'in';
  const fail = (msg) => res.redirect(`/add?type=saving&m=${monthOf(b.m)}&ret=${retOf(b.ret, '/savings')}&err=${encodeURIComponent(msg)}`);
  if (amount == null) return fail('Please enter an amount greater than zero.');
  if (!isDate(b.date)) return fail('Please enter a valid date.');
  if (b.date < `${START_MONTH}-01`) return fail(`Your budget starts in ${monthLabel(START_MONTH)}.`);
  await mutate((db) => {
    if (kind === 'out') {
      const bal = savingsBalance(db).balance;
      if (amount > bal + EPS) throw new UserError(`You can only take out up to ${fmt(Math.max(0, bal))}. That's all that is in savings.`);
    }
    db.Savings.push({ id: newId(), date: b.date, kind, amount, note: clean(b.note, 80), owner: req.user, createdAt: nowIso() });
  });
  back(req, res, 'msg', kind === 'in' ? `Put ${fmt(amount)} into savings.` : `Took ${fmt(amount)} out of savings.`, { m: b.date.slice(0, 7), ret: retOf(b.ret, '/savings') });
});

app.post('/savings/:id/delete', async (req, res) => {
  const found = await mutate((db) => {
    const i = db.Savings.findIndex((r) => r.id === req.params.id);
    if (i < 0) return false;
    if (db.Savings[i].owner !== req.user) throw new UserError(`Only ${ownerName(db.Savings[i].owner)} can change this.`);
    const r = db.Savings[i];
    if (r.kind === 'in' && savingsBalance(db).balance - r.amount < -EPS)
      throw new UserError('Deleting this would make savings go below zero. Delete the take-out first.');
    db.Savings.splice(i, 1);
    return true;
  });
  back(req, res, found ? 'msg' : 'err', found ? 'Savings entry deleted.' : 'That entry no longer exists.', { ret: '/savings' });
});

// Bills
function readDebtForm(b) {
  const name = clean(b.name, 80);
  const monthly = parseAmount(b.monthly);
  const dueDay = parseInt(b.dueDay, 10);
  const totalBalance = b.totalBalance && String(b.totalBalance).trim() ? parseAmount(b.totalBalance) : 0;
  const startMonth = String(b.startMonth || '');
  let endMonth = '';
  if (!name) return { error: 'Please enter a name for the bill.' };
  if (monthly == null) return { error: 'Please enter a monthly amount greater than zero.' };
  if (!(dueDay >= 1 && dueDay <= 31)) return { error: 'Due day must be between 1 and 31.' };
  if (totalBalance == null) return { error: 'Total balance must be a positive number (or left blank).' };
  if (!isMonth(startMonth)) return { error: 'Please choose a start month.' };
  if (b.duration === 'fixed') {
    const n = parseInt(b.months, 10);
    if (!(n >= 1 && n <= 600)) return { error: 'Enter how many months this bill lasts (1–600).' };
    endMonth = addMonths(startMonth, n - 1);
  }
  return { value: { name, monthly, dueDay, totalBalance, startMonth, endMonth, notes: clean(b.notes, 200) } };
}

app.post('/debts', async (req, res) => {
  const b = req.body;
  const { error, value } = readDebtForm(b);
  if (error) return res.redirect(`/add?type=debt&m=${monthOf(b.m)}&ret=${retOf(b.ret, '/debts')}&err=${encodeURIComponent(error)}`);
  await mutate((db) => {
    db.Debts.push({ id: newId(), ...value, createdAt: nowIso(), owner: req.user });
  });
  back(req, res, 'msg', `Added “${value.name}”.`, { ret: retOf(b.ret, '/debts') });
});

app.get('/debts/:id/edit', async (req, res) => {
  const db = await loadDb();
  shell.db = db;
  const d = db.Debts.find((x) => x.id === req.params.id);
  const m = monthOf(req.query.m);
  if (!d) return back(req, res, 'err', 'That bill no longer exists.', { m, ret: '/debts' });
  if (d.owner !== req.user) return back(req, res, 'err', `Only ${ownerName(d.owner)} can edit “${d.name}”.`, { m, ret: '/debts' });
  res.send(pageEditDebt(d, m, req.user, req.query));
});

app.post('/debts/:id', async (req, res) => {
  const m = monthOf(req.body.m);
  const { error, value } = readDebtForm(req.body);
  if (error) return res.redirect(`/debts/${encodeURIComponent(req.params.id)}/edit?m=${m}&err=${encodeURIComponent(error)}`);
  const found = await mutate((db) => {
    const d = db.Debts.find((x) => x.id === req.params.id);
    if (!d) return false;
    if (d.owner !== req.user) throw new UserError(`Only ${ownerName(d.owner)} can change this.`);
    Object.assign(d, value);
    for (const p of db.Payments) if (p.debtId === d.id) p.debtName = d.name;
    return true;
  });
  back(req, res, found ? 'msg' : 'err', found ? `Saved “${value.name}”.` : 'That bill no longer exists.', { m, ret: '/debts' });
});

app.post('/debts/:id/delete', async (req, res) => {
  const name = await mutate((db) => {
    const i = db.Debts.findIndex((x) => x.id === req.params.id);
    if (i < 0) return null;
    if (db.Debts[i].owner !== req.user) throw new UserError(`Only ${ownerName(db.Debts[i].owner)} can change this.`);
    const [d] = db.Debts.splice(i, 1);
    db.Payments = db.Payments.filter((p) => p.debtId !== d.id);
    return d.name;
  });
  back(req, res, name ? 'msg' : 'err', name ? `Deleted “${name}” and its payments.` : 'That bill no longer exists.', { ret: '/debts' });
});

// Payments
app.post('/payments', async (req, res) => {
  const b = req.body;
  const m = monthOf(b.m);
  const amount = parseAmount(b.amount);
  if (amount == null) return back(req, res, 'err', 'Please enter a payment amount greater than zero.');
  if (!isDate(b.paidDate)) return back(req, res, 'err', 'Please enter a valid payment date.');
  const paidBy = req.userName;
  const r = await mutate((db) => {
    const d = db.Debts.find((x) => x.id === b.debtId);
    if (!d) return null;
    if (d.owner !== req.user) throw new UserError(`“${d.name}” is ${ownerName(d.owner)}'s bill. Only ${ownerName(d.owner)} can pay it here.`);
    db.Payments.push({ id: newId(), debtId: d.id, debtName: d.name, month: m, amount, paidDate: b.paidDate, paidBy, createdAt: nowIso() });
    const after = debtsForMonth(db, m).find((x) => x.debt.id === d.id);
    return { name: d.name, left: after ? after.unpaid : 0, over: after ? after.paidNow - after.due : 0 };
  });
  if (!r) return back(req, res, 'err', 'That bill no longer exists.');
  const mon = monthLabel(m).split(' ')[0];
  const text =
    r.left > EPS
      ? `Paid ${fmt(amount)} on “${r.name}”. ${fmt(r.left)} left for ${mon}.`
      : r.over > EPS
      ? `“${r.name}” is fully paid for ${mon} (${fmt(r.over)} more than due).`
      : `“${r.name}” is fully paid for ${mon}.`;
  back(req, res, 'msg', text, { m });
});

app.post('/payments/:id/delete', async (req, res) => {
  const p = await mutate((db) => {
    const i = db.Payments.findIndex((x) => x.id === req.params.id);
    if (i < 0) return null;
    const d = db.Debts.find((x) => x.id === db.Payments[i].debtId);
    if (d && d.owner !== req.user) throw new UserError(`Only ${ownerName(d.owner)} can change this.`);
    return db.Payments.splice(i, 1)[0];
  });
  if (!p) return back(req, res, 'err', 'That payment was already removed.');
  back(req, res, 'msg', `Undid ${fmt(p.amount)} payment on “${p.debtName}”.`);
});

// Errors
app.use((err, req, res, _next) => {
  const text = err instanceof UserError ? err.message : 'Something went wrong while saving. Please try again.';
  if (!(err instanceof UserError)) console.error(err);
  if (req.method === 'POST' && req.user) return back(req, res, 'err', text);
  res.status(500).send(doc('Error', `<div class="login"><div class="box"><h1>Something went wrong</h1><p class="muted">${esc(text)}</p><a class="btn" href="/">Back to overview</a></div></div>`));
});

module.exports = app;

if (require.main === module) {
  if (store && store.kind === 'excel' && !fs.existsSync(DATA_FILE)) {
    excelStore.save(emptyDb()).then(() => console.log(`Created ${DATA_FILE}`));
  }
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Budget app running at http://localhost:${PORT}  (storage: ${store ? store.kind : 'NOT CONFIGURED'})`);
    const nets = require('os').networkInterfaces();
    for (const list of Object.values(nets))
      for (const n of list || [])
        if (n.family === 'IPv4' && !n.internal) console.log(`  on your Wi-Fi: http://${n.address}:${PORT}`);
  });
}
