'use strict';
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
const SESSION_MS = Math.max(1, Number(process.env.SESSION_HOURS || 24)) * 3600e3;
const LINES = ['RGB2', 'PET'];
const TYPES = ['Électrique', 'Mécanique'];
const MAX_JSON = 64 * 1024;
const MAX_PHOTO_JSON = 4 * 1024 * 1024;
const MAX_PHOTO = 2 * 1024 * 1024;
const UUID = '[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}';
const TASK_RE = new RegExp(`^/api/tasks/(${UUID})(?:/(start|finish))?$`);
const PHOTO_RE = new RegExp(`^/api/photos/(${UUID})/(start|end)$`);

fs.mkdirSync(PHOTO_DIR, { recursive: true });
let db = { users: [], tasks: [], history: [], sessions: [] };
try { db = { ...db, ...JSON.parse(fs.readFileSync(DB_FILE, 'utf8')) }; }
catch (e) { if (e.code !== 'ENOENT') throw new Error(`Impossible de lire ${DB_FILE} : ${e.message}`); }
function save() {
  const tmp = `${DB_FILE}.${process.pid}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(db), { mode: 0o600 });
  fs.renameSync(tmp, DB_FILE);
}
const httpError = (status, message) => Object.assign(new Error(message), { status });
const digest = value => crypto.createHash('sha256').update(value).digest('hex');
const str = (v, max) => typeof v === 'string' ? v.trim().slice(0, max) : '';
const validDate = v => typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v) && !Number.isNaN(Date.parse(`${v}T00:00:00Z`)) ? v : '';
async function hashPw(pw, salt = crypto.randomBytes(16).toString('hex')) {
  return { salt, passwordHash: (await scrypt(pw, salt, 64)).toString('hex') };
}
async function checkPw(user, pw) {
  const candidate = await scrypt(String(pw ?? ''), user ? user.salt : 'x'.repeat(32), 64);
  const expected = Buffer.from(user ? user.passwordHash : '0'.repeat(128), 'hex');
  return Boolean(user) && expected.length === candidate.length && crypto.timingSafeEqual(candidate, expected);
}
function send(res, status, data, extra = {}) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...extra });
  res.end(JSON.stringify(data));
}
async function readJson(req, limit) {
  if (!/^application\/json\b/i.test(req.headers['content-type'] || '')) throw httpError(415, 'Content-Type JSON requis.');
  const chunks = []; let size = 0;
  await new Promise((resolve, reject) => {
    req.on('data', chunk => { size += chunk.length; if (size <= limit) chunks.push(chunk); });
    req.on('end', resolve); req.on('error', reject);
  });
  if (size > limit) throw httpError(413, 'Requête trop volumineuse.');
  try { return size ? JSON.parse(Buffer.concat(chunks).toString('utf8')) : {}; }
  catch { throw httpError(400, 'JSON invalide.'); }
}
const isHttps = req => req.headers['x-forwarded-proto'] === 'https' || process.env.NODE_ENV === 'production';
const cookie = (req, token, seconds) => `${COOKIE}=${token}; HttpOnly; SameSite=Strict; Path=/; Max-Age=${Math.floor(seconds)}${isHttps(req) ? '; Secure' : ''}`;
function auth(req) {
  const raw = (req.headers.cookie || '').split(';').map(s => s.trim()).find(s => s.startsWith(`${COOKIE}=`));
  if (!raw) return null;
  const tokenHash = digest(raw.slice(COOKIE.length + 1));
  const session = db.sessions.find(s => s.tokenHash === tokenHash && s.expiresAt > Date.now());
  const user = session && db.users.find(u => u.id === session.userId);
  return user ? { user, session } : null;
}
const attempts = new Map();
const clientIp = req => String(req.headers['x-forwarded-for'] || '').split(',')[0].trim() || req.socket.remoteAddress || 'unknown';
function parseUsersFromEnv() {
  const wanted = new Map();
  const adminPassword = String(process.env.ADMIN_PASSWORD || '').trim();
  if (adminPassword.length < 12) throw new Error('ADMIN_PASSWORD must be at least 12 characters.');
  wanted.set('admin', adminPassword);
  const raw = String(process.env.USER_PASSWORDS || '').trim();
  for (const entry of (raw ? raw.split(',') : [])) {
    const colon = entry.indexOf(':');
    if (colon < 1) throw new Error('USER_PASSWORDS format: username:password,username:password');
    const id = entry.slice(0, colon).trim().toLowerCase();
    const password = entry.slice(colon + 1).trim();
    if (!/^[a-z0-9_-]{2,40}$/.test(id) || id === 'admin') throw new Error(`Invalid account name in USER_PASSWORDS: ${id || '(empty)'}`);
    if (password.length < 12) throw new Error(`Password for ${id} must be at least 12 characters.`);
    if (wanted.has(id)) throw new Error(`Duplicate account in Railway variables: ${id}`);
    wanted.set(id, password);
  }
  return wanted;
}
async function syncUsersFromEnv() {
  const wanted = parseUsersFromEnv();
  let changed = false;
  for (const [id, password] of wanted) {
    const old = db.users.find(u => u.id === id);
    if (old && await checkPw(old, password) && old.role === (id === 'admin' ? 'admin' : 'user')) continue;
    const credentials = await hashPw(password);
    if (old) Object.assign(old, credentials, { role: id === 'admin' ? 'admin' : 'user' });
    else db.users.push({ id, role: id === 'admin' ? 'admin' : 'user', ...credentials, createdAt: new Date().toISOString() });
    changed = true;
  }
  const keep = new Set(wanted.keys());
  const before = db.users.length;
  db.users = db.users.filter(u => keep.has(u.id));
  if (db.users.length !== before) changed = true;
  const validIds = new Set(db.users.map(u => u.id));
  const sessionsBefore = db.sessions.length;
  db.sessions = db.sessions.filter(s => validIds.has(s.userId) && s.expiresAt > Date.now());
  if (db.sessions.length !== sessionsBefore) changed = true;
  if (changed) save();
}
function parseTask(body) {
  const task = {
    owner: str(body.owner, 40).toLowerCase(), title: str(body.title, 120), description: str(body.description, 1000),
    line: body.line, type: body.type, equipment: str(body.equipment, 120), tools: str(body.tools, 300),
    location: str(body.location, 160), dueDate: validDate(body.dueDate),
  };
  if (!db.users.some(u => u.id === task.owner && u.role === 'user')) return { error: 'Utilisateur invalide.' };
  if (!task.title) return { error: 'Le titre est obligatoire.' };
  if (!LINES.includes(task.line)) return { error: 'Ligne invalide.' };
  if (!TYPES.includes(task.type)) return { error: 'Type invalide.' };
  if (!task.equipment || !task.tools || !task.location) return { error: 'Équipement, outils et emplacement sont obligatoires.' };
  if (!task.dueDate) return { error: 'La date planifiée est obligatoire.' };
  return { task };
}
function savePhoto(id, kind, dataUrl) {
  const match = /^data:image\/jpeg;base64,([A-Za-z0-9+/=]+)$/.exec(typeof dataUrl === 'string' ? dataUrl : '');
  if (!match) return false;
  const data = Buffer.from(match[1], 'base64');
  if (data.length < 4 || data.length > MAX_PHOTO || data[0] !== 0xff || data[1] !== 0xd8 || data[2] !== 0xff) return false;
  fs.writeFileSync(path.join(PHOTO_DIR, `${id}-${kind}.jpg`), data, { mode: 0o600 });
  return true;
}
async function api(req, res, url) {
  const p = url.pathname, method = req.method;
  if (method === 'POST' && p === '/api/login') {
    const ip = clientIp(req), state = attempts.get(ip);
    if (state && state.until > Date.now() && state.count >= 10) return send(res, 429, { error: 'Too many attempts. Try again in 15 minutes.' });
    const body = await readJson(req, MAX_JSON);
    const user = db.users.find(u => u.id === str(body.identifier, 60).toLowerCase());
    if (!(await checkPw(user, body.password))) {
      if (!state || state.until <= Date.now()) attempts.set(ip, { count: 1, until: Date.now() + 15 * 60e3 }); else state.count++;
      return send(res, 401, { error: 'Invalid username or password.' });
    }
    attempts.delete(ip);
    const token = crypto.randomBytes(32).toString('base64url');
    db.sessions = db.sessions.filter(s => s.expiresAt > Date.now());
    db.sessions.push({ tokenHash: digest(token), userId: user.id, expiresAt: Date.now() + SESSION_MS });
    save();
    return send(res, 200, { user: { id: user.id, role: user.role }, now: Date.now() }, { 'Set-Cookie': cookie(req, token, SESSION_MS / 1000) });
  }
  const session = auth(req);
  if (method === 'POST' && p === '/api/logout') {
    if (session) { db.sessions = db.sessions.filter(s => s !== session.session); save(); }
    return send(res, 200, { ok: true }, { 'Set-Cookie': cookie(req, '', 0) });
  }
  if (!session) return send(res, 401, { error: 'Please sign in.' });
  const { user } = session, admin = user.role === 'admin';
  if (method === 'GET' && p === '/api/me') return send(res, 200, { user: { id: user.id, role: user.role }, now: Date.now() });
  if (method === 'GET' && p === '/api/users') {
    if (!admin) return send(res, 403, { error: 'Access denied.' });
    return send(res, 200, { users: db.users.filter(u => u.role === 'user').map(u => ({ id: u.id })) });
  }
  if (method === 'GET' && p === '/api/tasks') return send(res, 200, { tasks: admin ? db.tasks : db.tasks.filter(t => t.owner === user.id) });
  if (method === 'GET' && p === '/api/history') return send(res, 200, { history: admin ? db.history : db.history.filter(h => h.owner === user.id) });
  if (method === 'POST' && p === '/api/tasks') {
    if (!admin) return send(res, 403, { error: 'Access denied.' });
    const parsed = parseTask(await readJson(req, MAX_JSON));
    if (parsed.error) return send(res, 400, { error: parsed.error });
    const task = { id: crypto.randomUUID(), ...parsed.task, status: 'planned', createdAt: Date.now() };
    db.tasks.push(task); save(); return send(res, 201, { task });
  }
  if (method === 'GET' && p === '/api/export.xlsx') {
    if (!admin) return send(res, 403, { error: 'Access denied.' });
    res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition': `attachment; filename="prevcbgs-${day(Date.now())}.xlsx"`, 'Cache-Control': 'no-store' });
    return res.end(buildWorkbook(db));
  }
  let match = p.match(PHOTO_RE);
  if (method === 'GET' && match) {
    const [, id, kind] = match, record = db.tasks.find(t => t.id === id) || db.history.find(h => h.id === id);
    if (!record) return send(res, 404, { error: 'Not found.' });
    if (!admin && record.owner !== user.id) return send(res, 403, { error: 'Access denied.' });
    if (!(kind === 'start' ? record.hasStart : record.hasEnd)) return send(res, 404, { error: 'Photo not found.' });
    res.writeHead(200, { 'Content-Type': 'image/jpeg', 'Cache-Control': 'private, max-age=3600', 'X-Content-Type-Options': 'nosniff' });
    return fs.createReadStream(path.join(PHOTO_DIR, `${id}-${kind}.jpg`)).on('error', () => res.end()).pipe(res);
  }
  match = p.match(TASK_RE);
  if (match) {
    const [, id, action] = match, task = db.tasks.find(t => t.id === id);
    if (!task) return send(res, 404, { error: 'Task not found.' });
    if (!action && method === 'PATCH') {
      if (!admin) return send(res, 403, { error: 'Access denied.' });
      const parsed = parseTask(await readJson(req, MAX_JSON)); if (parsed.error) return send(res, 400, { error: parsed.error });
      Object.assign(task, parsed.task); save(); return send(res, 200, { task });
    }
    if (!action && method === 'DELETE') {
      if (!admin) return send(res, 403, { error: 'Access denied.' });
      db.tasks = db.tasks.filter(t => t !== task);
      fs.rmSync(path.join(PHOTO_DIR, `${id}-start.jpg`), { force: true });
      fs.rmSync(path.join(PHOTO_DIR, `${id}-end.jpg`), { force: true });
      save(); return send(res, 200, { ok: true });
    }
    if (action && method === 'POST') {
      if (admin || task.owner !== user.id) return send(res, 403, { error: 'Access denied.' });
      const body = await readJson(req, MAX_PHOTO_JSON);
      if (action === 'start') {
        if (task.status !== 'planned') return send(res, 409, { error: 'Task already started.' });
        if (!savePhoto(id, 'start', body.photo)) return send(res, 400, { error: 'Invalid JPEG photo (2 MB maximum).' });
        Object.assign(task, { status: 'taken', startedAt: Date.now(), hasStart: true, startComment: str(body.comment, 500) });
        save(); return send(res, 200, { task });
      }
      if (task.status !== 'taken') return send(res, 409, { error: 'Task has not been started.' });
      if (!savePhoto(id, 'end', body.photo)) return send(res, 400, { error: 'Invalid JPEG photo (2 MB maximum).' });
      const { status, createdAt, ...rest } = task;
      db.history.push({ ...rest, endedAt: Date.now(), hasEnd: true });
      db.tasks = db.tasks.filter(t => t !== task); save(); return send(res, 200, { ok: true });
    }
  }
  return send(res, 404, { error: 'Route not found.' });
}
const MIME = { '.html':'text/html; charset=utf-8', '.css':'text/css; charset=utf-8', '.js':'text/javascript; charset=utf-8', '.svg':'image/svg+xml', '.ico':'image/x-icon', '.png':'image/png', '.jpg':'image/jpeg', '.jpeg':'image/jpeg', '.webp':'image/webp' };
function serveStatic(req, res, url) {
  if (req.method !== 'GET' && req.method !== 'HEAD') return send(res, 405, { error: 'Method not allowed.' });
  let rel; try { rel = decodeURIComponent(url.pathname); } catch { return send(res, 400, { error: 'Invalid request.' }); }
  if (rel === '/') rel = '/index.html';
  const file = path.resolve(PUBLIC_DIR, `.${rel}`);
  if (!file.startsWith(PUBLIC_DIR + path.sep)) return send(res, 404, { error: 'Not found.' });
  const serveFile = selected => fs.readFile(selected, (error, contents) => {
    if (error) return send(res, 404, { error: 'Not found.' });
    const headers = { 'Content-Type': MIME[path.extname(selected)] || 'application/octet-stream', 'Cache-Control':'no-cache', 'X-Content-Type-Options':'nosniff', 'Referrer-Policy':'same-origin', 'Content-Security-Policy':"default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; connect-src 'self'; object-src 'none'; base-uri 'self'; frame-ancestors 'none'" };
    if (isHttps(req)) headers['Strict-Transport-Security'] = 'max-age=15552000';
    res.writeHead(200, headers); res.end(req.method === 'HEAD' ? undefined : contents);
  });
  fs.access(file, fs.constants.R_OK, error => {
    if (!error) return serveFile(file);
    if (rel === '/index.html' && fs.existsSync(LEGACY_INDEX)) return serveFile(LEGACY_INDEX);
    return send(res, 404, { error: 'Not found.' });
  });
}
const server = http.createServer(async (req, res) => {
  try { const url = new URL(req.url, 'http://localhost'); return url.pathname.startsWith('/api/') ? await api(req, res, url) : serveStatic(req, res, url); }
  catch (error) { if (!res.headersSent) send(res, error.status || 500, { error: error.status ? error.message : 'Server error.' }); if (!error.status) console.error(error); }
});
syncUsersFromEnv().then(() => {
  setInterval(() => { const before = db.sessions.length; db.sessions = db.sessions.filter(s => s.expiresAt > Date.now()); if (db.sessions.length !== before) save(); }, 3600e3).unref();
  server.listen(PORT, '0.0.0.0', () => console.log(`PrevCBGS started on port ${PORT} (data: ${DATA_DIR})`));
}).catch(error => { console.error(error.message); process.exit(1); });
process.on('SIGTERM', () => server.close(() => process.exit(0)));
