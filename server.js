'use strict';
// PrevCBGS - serveur Node.js sans dépendance externe.
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { promisify } = require('node:util');
const { buildWorkbook, day } = require('./xlsx');
const scrypt = promisify(crypto.scrypt);

const PORT = Number(process.env.PORT || 3000);
const DATA_DIR = path.resolve(process.env.DATA_DIR || path.join(__dirname, 'data'));
const PHOTO_DIR = path.join(DATA_DIR, 'photos');
const DB_FILE = path.join(DATA_DIR, 'app-data.json');
const PUBLIC_DIR = path.join(__dirname, 'public');
const LEGACY_INDEX = path.join(__dirname, 'siyana.html');
const COOKIE = 'prevcbgs_session';
const SESSION_MS = Number(process.env.SESSION_HOURS || 12) * 3600e3;
const USERS = ['aitmoulid', 'omar', 'abdessamad', 'taib', 'hicham'];
const LINES = ['RGB2', 'PET'];
const TYPES = ['Électrique', 'Mécanique'];
const MAX_JSON = 64 * 1024;
const MAX_PHOTO_JSON = 4 * 1024 * 1024;
const MAX_PHOTO = 2 * 1024 * 1024;
const UUID = '[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}';
const TASK_RE = new RegExp(`^/api/tasks/(${UUID})(?:/(start|finish))?$`);
const PHOTO_RE = new RegExp(`^/api/photos/(${UUID})/(start|end)$`);

// ---------- Stockage (fichier JSON + dossier de photos) ----------
fs.mkdirSync(PHOTO_DIR, { recursive: true });
let db = { users: [], tasks: [], history: [], sessions: [] };
try {
  db = { ...db, ...JSON.parse(fs.readFileSync(DB_FILE, 'utf8')) };
} catch (e) {
  if (e.code !== 'ENOENT') throw new Error(`Impossible de lire ${DB_FILE} : ${e.message}`);
}
function save() {
  const tmp = `${DB_FILE}.${process.pid}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(db), { mode: 0o600 });
  fs.renameSync(tmp, DB_FILE);
}

// ---------- Utilitaires ----------
const httpError = (status, message) => Object.assign(new Error(message), { status });
const digest = v => crypto.createHash('sha256').update(v).digest('hex');
const str = (v, max) => (typeof v === 'string' ? v.trim().slice(0, max) : '');
const validDate = v => (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v) && !Number.isNaN(Date.parse(`${v}T00:00:00Z`)) ? v : '');

async function hashPw(pw, salt = crypto.randomBytes(16).toString('hex')) {
  return { salt, passwordHash: (await scrypt(pw, salt, 64)).toString('hex') };
}
async function checkPw(user, pw) {
  const cand = await scrypt(String(pw ?? ''), user ? user.salt : 'x'.repeat(32), 64);
  const ref = Buffer.from(user ? user.passwordHash : '0'.repeat(128), 'hex');
  return Boolean(user) && crypto.timingSafeEqual(cand, ref);
}

function send(res, status, data, extra = {}) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...extra });
  res.end(JSON.stringify(data));
}
async function readJson(req, limit) {
  if (!/^application\/json\b/i.test(req.headers['content-type'] || '')) throw httpError(415, 'Content-Type JSON requis.');
  const chunks = [];
  let size = 0;
  await new Promise((resolve, reject) => {
    req.on('data', c => { size += c.length; if (size <= limit) chunks.push(c); });
    req.on('end', resolve);
    req.on('error', reject);
  });
  if (size > limit) throw httpError(413, 'Requête trop volumineuse.');
  try { return size ? JSON.parse(Buffer.concat(chunks).toString('utf8')) : {}; }
  catch { throw httpError(400, 'JSON invalide.'); }
}

// ---------- Sessions ----------
const isHttps = req => req.headers['x-forwarded-proto'] === 'https' || process.env.NODE_ENV === 'production';
const cookie = (req, value, seconds) => `${COOKIE}=${value}; HttpOnly; SameSite=Strict; Path=/; Max-Age=${Math.floor(seconds)}${isHttps(req) ? '; Secure' : ''}`;
function auth(req) {
  const raw = (req.headers.cookie || '').split(';').map(s => s.trim()).find(s => s.startsWith(`${COOKIE}=`));
  if (!raw) return null;
  const hash = digest(raw.slice(COOKIE.length + 1));
  const session = db.sessions.find(s => s.tokenHash === hash && s.expiresAt > Date.now());
  const user = session && db.users.find(u => u.id === session.userId);
  return user ? { user, session } : null;
}
const attempts = new Map();
const clientIp = req => String(req.headers['x-forwarded-for'] || '').split(',')[0].trim() || req.socket.remoteAddress || 'inconnu';
const limited = ip => { const a = attempts.get(ip); return Boolean(a) && a.until > Date.now() && a.count >= 10; };
function failed(ip) {
  const a = attempts.get(ip);
  if (!a || a.until <= Date.now()) attempts.set(ip, { count: 1, until: Date.now() + 15 * 60e3 });
  else a.count += 1;
}

// ---------- Validation ----------
function parseTask(b) {
  const t = {
    owner: str(b.owner, 40).toLowerCase(), title: str(b.title, 120), description: str(b.description, 1000),
    line: b.line, type: b.type, equipment: str(b.equipment, 120), tools: str(b.tools, 300),
    location: str(b.location, 160), dueDate: validDate(b.dueDate),
  };
  if (!USERS.includes(t.owner)) return { error: 'Utilisateur invalide.' };
  if (!t.title) return { error: 'Le titre est obligatoire.' };
  if (!LINES.includes(t.line)) return { error: 'Ligne invalide.' };
  if (!TYPES.includes(t.type)) return { error: 'Type invalide.' };
  if (!t.equipment || !t.tools || !t.location) return { error: 'Équipement, outils et emplacement sont obligatoires.' };
  if (!t.dueDate) return { error: 'La date planifiée est obligatoire.' };
  return { t };
}
function savePhoto(id, kind, dataUrl) {
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+/=]+)$/.exec(typeof dataUrl === 'string' ? dataUrl : '');
  if (!m) return false;
  const buf = Buffer.from(m[1], 'base64');
  if (buf.length < 4 || buf.length > MAX_PHOTO || buf[0] !== 0xff || buf[1] !== 0xd8 || buf[2] !== 0xff) return false;
  fs.writeFileSync(path.join(PHOTO_DIR, `${id}-${kind}.jpg`), buf, { mode: 0o600 });
  return true;
}

// ---------- API ----------
async function api(req, res, url) {
  const p = url.pathname, m = req.method;

  if (m === 'POST' && p === '/api/login') {
    const ip = clientIp(req);
    if (limited(ip)) return send(res, 429, { error: 'Trop de tentatives. Réessayez dans 15 minutes.' });
    const b = await readJson(req, MAX_JSON);
    const u = db.users.find(x => x.id === str(b.identifier, 60).toLowerCase());
    if (!(await checkPw(u, b.password))) { failed(ip); return send(res, 401, { error: 'Identifiant ou mot de passe incorrect.' }); }
    attempts.delete(ip);
    const token = crypto.randomBytes(32).toString('base64url');
    db.sessions = db.sessions.filter(s => s.expiresAt > Date.now());
    db.sessions.push({ tokenHash: digest(token), userId: u.id, expiresAt: Date.now() + SESSION_MS });
    save();
    return send(res, 200, { user: { id: u.id, role: u.role }, now: Date.now() }, { 'Set-Cookie': cookie(req, token, SESSION_MS / 1000) });
  }

  const a = auth(req);
  if (m === 'POST' && p === '/api/logout') {
    if (a) { db.sessions = db.sessions.filter(s => s !== a.session); save(); }
    return send(res, 200, { ok: true }, { 'Set-Cookie': cookie(req, '', 0) });
  }
  if (!a) return send(res, 401, { error: 'Veuillez vous connecter.' });
  const user = a.user, admin = user.role === 'admin';

  if (m === 'GET' && p === '/api/me') return send(res, 200, { user: { id: user.id, role: user.role }, now: Date.now() });

  if (m === 'POST' && p === '/api/password') {
    const b = await readJson(req, MAX_JSON);
    const next = typeof b.next === 'string' ? b.next : '';
    if (!(await checkPw(user, b.current))) return send(res, 400, { error: 'Mot de passe actuel incorrect.' });
    if (next.length < 12 || next.length > 200) return send(res, 400, { error: 'Le nouveau mot de passe doit contenir au moins 12 caractères.' });
    Object.assign(user, await hashPw(next));
    db.sessions = db.sessions.filter(s => s.userId !== user.id || s === a.session);
    save();
    return send(res, 200, { ok: true });
  }

  if (m === 'GET' && p === '/api/tasks') return send(res, 200, { tasks: admin ? db.tasks : db.tasks.filter(t => t.owner === user.id) });
  if (m === 'GET' && p === '/api/history') return send(res, 200, { history: admin ? db.history : db.history.filter(h => h.owner === user.id) });

  if (m === 'POST' && p === '/api/tasks') {
    if (!admin) return send(res, 403, { error: 'Accès refusé.' });
    const r = parseTask(await readJson(req, MAX_JSON));
    if (r.error) return send(res, 400, { error: r.error });
    const task = { id: crypto.randomUUID(), ...r.t, status: 'planned', createdAt: Date.now() };
    db.tasks.push(task);
    save();
    return send(res, 201, { task });
  }

  if (m === 'GET' && p === '/api/export.xlsx') {
    if (!admin) return send(res, 403, { error: 'Accès refusé.' });
    res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition': `attachment; filename="prevcbgs-${day(Date.now())}.xlsx"`, 'Cache-Control': 'no-store' });
    return res.end(buildWorkbook(db));
  }

  let mt = p.match(PHOTO_RE);
  if (m === 'GET' && mt) {
    const [, id, kind] = mt;
    const rec = db.tasks.find(t => t.id === id) || db.history.find(h => h.id === id);
    if (!rec) return send(res, 404, { error: 'Introuvable.' });
    if (!admin && rec.owner !== user.id) return send(res, 403, { error: 'Accès refusé.' });
    if (!(kind === 'start' ? rec.hasStart : rec.hasEnd)) return send(res, 404, { error: 'Photo introuvable.' });
    res.writeHead(200, { 'Content-Type': 'image/jpeg', 'Cache-Control': 'private, max-age=3600', 'X-Content-Type-Options': 'nosniff' });
    return fs.createReadStream(path.join(PHOTO_DIR, `${id}-${kind}.jpg`)).on('error', () => res.end()).pipe(res);
  }

  mt = p.match(TASK_RE);
  if (mt) {
    const [, id, action] = mt;
    const task = db.tasks.find(t => t.id === id);
    if (!task) return send(res, 404, { error: 'Tâche introuvable.' });

    if (!action && m === 'PATCH') {
      if (!admin) return send(res, 403, { error: 'Accès refusé.' });
      const r = parseTask(await readJson(req, MAX_JSON));
      if (r.error) return send(res, 400, { error: r.error });
      Object.assign(task, r.t);
      save();
      return send(res, 200, { task });
    }
    if (!action && m === 'DELETE') {
      if (!admin) return send(res, 403, { error: 'Accès refusé.' });
      db.tasks = db.tasks.filter(t => t !== task);
      fs.rmSync(path.join(PHOTO_DIR, `${id}-start.jpg`), { force: true });
      save();
      return send(res, 200, { ok: true });
    }
    if (action && m === 'POST') {
      if (admin || task.owner !== user.id) return send(res, 403, { error: 'Accès refusé.' });
      const b = await readJson(req, MAX_PHOTO_JSON);
      if (action === 'start') {
        if (task.status !== 'planned') return send(res, 409, { error: 'Tâche déjà prise en charge.' });
        if (!savePhoto(id, 'start', b.photo)) return send(res, 400, { error: 'Photo invalide (JPEG, 2 Mo maximum).' });
        Object.assign(task, { status: 'taken', startedAt: Date.now(), hasStart: true });
        save();
        return send(res, 200, { task });
      }
      if (task.status !== 'taken') return send(res, 409, { error: "La tâche n'est pas prise en charge." });
      if (!savePhoto(id, 'end', b.photo)) return send(res, 400, { error: 'Photo invalide (JPEG, 2 Mo maximum).' });
      const { status, createdAt, ...rest } = task;
      db.history.push({ ...rest, endedAt: Date.now(), hasEnd: true });
      db.tasks = db.tasks.filter(t => t !== task);
      save();
      return send(res, 200, { ok: true });
    }
  }
  return send(res, 404, { error: 'Route introuvable.' });
}

// ---------- Fichiers statiques ----------
const MIME = { '.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.svg': 'image/svg+xml', '.ico': 'image/x-icon', '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.webp': 'image/webp' };
function serveStatic(req, res, url) {
  if (req.method !== 'GET' && req.method !== 'HEAD') return send(res, 405, { error: 'Méthode non autorisée.' });
  let rel;
  try { rel = decodeURIComponent(url.pathname); } catch { return send(res, 400, { error: 'Requête invalide.' }); }
  if (rel === '/') rel = '/index.html';
  const file = path.resolve(PUBLIC_DIR, `.${rel}`);
  if (!file.startsWith(PUBLIC_DIR + path.sep)) return send(res, 404, { error: 'Introuvable.' });

  const sendFile = (selected) => {
    fs.readFile(selected, (err, buf) => {
      if (err) return send(res, 404, { error: 'Introuvable.' });
      const headers = {
        'Content-Type': MIME[path.extname(selected)] || 'application/octet-stream', 'Cache-Control': 'no-cache',
        'X-Content-Type-Options': 'nosniff', 'Referrer-Policy': 'same-origin',
        'Content-Security-Policy': "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob: https://fonts.gstatic.com; connect-src 'self'; font-src 'self' https://fonts.gstatic.com https://fonts.googleapis.com; object-src 'none'; base-uri 'self'; frame-ancestors 'none'",
      };
      if (isHttps(req)) headers['Strict-Transport-Security'] = 'max-age=15552000';
      res.writeHead(200, headers);
      res.end(req.method === 'HEAD' ? undefined : buf);
    });
  };

  fs.readFile(file, (err, buf) => {
    if (!err) {
      const headers = {
        'Content-Type': MIME[path.extname(file)] || 'application/octet-stream', 'Cache-Control': 'no-cache',
        'X-Content-Type-Options': 'nosniff', 'Referrer-Policy': 'same-origin',
        'Content-Security-Policy': "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob: https://fonts.gstatic.com; connect-src 'self'; font-src 'self' https://fonts.gstatic.com https://fonts.googleapis.com; object-src 'none'; base-uri 'self'; frame-ancestors 'none'",
      };
      if (isHttps(req)) headers['Strict-Transport-Security'] = 'max-age=15552000';
      res.writeHead(200, headers);
      res.end(req.method === 'HEAD' ? undefined : buf);
      return;
    }

    // Compatibility fallback for repositories that keep the former frontend as siyana.html.
    if (rel === '/index.html' && fs.existsSync(LEGACY_INDEX)) return sendFile(LEGACY_INDEX);
    if (rel === '/siyana.html') {
      const legacy = LEGACY_INDEX;
      if (fs.existsSync(legacy)) return sendFile(legacy);
    }
    return send(res, 404, { error: 'Introuvable.' });
  });
}

const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, 'http://localhost');
    return url.pathname.startsWith('/api/') ? await api(req, res, url) : serveStatic(req, res, url);
  } catch (e) {
    if (!res.headersSent) send(res, e.status || 500, { error: e.status ? e.message : 'Erreur serveur.' });
    if (!e.status) console.error(e);
  }
});

// ---------- Démarrage : création des comptes au premier lancement ----------
async function initUsers() {
  const wanted = { admin: process.env.ADMIN_PASSWORD };
  for (const pair of (process.env.USER_PASSWORDS || '').split(',')) {
    const i = pair.indexOf(':');
    if (i > 0) wanted[pair.slice(0, i).trim().toLowerCase()] = pair.slice(i + 1).trim();
  }
  let changed = false;
  for (const [id, pw] of Object.entries(wanted)) {
    if (db.users.some(u => u.id === id)) continue;
    if (id !== 'admin' && !USERS.includes(id)) { console.warn(`Utilisateur inconnu ignoré : ${id}`); continue; }
    if (!pw || pw.length < 12) { console.warn(`Compte ${id} non créé : mot de passe absent ou de moins de 12 caractères.`); continue; }
    db.users.push({ id, role: id === 'admin' ? 'admin' : 'user', ...(await hashPw(pw)), createdAt: new Date().toISOString() });
    console.log(`Compte créé : ${id}`);
    changed = true;
  }
  if (!db.users.some(u => u.id === 'admin')) throw new Error('Aucun compte admin. Définissez ADMIN_PASSWORD (12 caractères minimum) puis relancez.');
  if (changed) save();
}

initUsers().then(() => {
  setInterval(() => { db.sessions = db.sessions.filter(s => s.expiresAt > Date.now()); }, 3600e3).unref();
  server.listen(PORT, '0.0.0.0', () => console.log(`PrevCBGS démarré sur le port ${PORT} (données : ${DATA_DIR})`));
}).catch(e => { console.error(e.message); process.exit(1); });
process.on('SIGTERM', () => server.close(() => process.exit(0)));
