import express from 'express';
import helmet from 'helmet';
import rateLimit from 'express-rate-limit';
import initSqlJs from 'sql.js';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.PORT || 3001);
const DATA_DIR = path.join(__dirname, 'data');
const DB_FILE = path.join(DATA_DIR, 'xiomarita.sqlite');
const SECRET_FILE = path.join(DATA_DIR, '.session-secret');
const BACKUP_DIR = path.join(DATA_DIR, 'backups');
fs.mkdirSync(DATA_DIR, { recursive: true });
fs.mkdirSync(BACKUP_DIR, { recursive: true });

let sessionSecret;
if (process.env.XIOMARITA_SESSION_SECRET) sessionSecret = process.env.XIOMARITA_SESSION_SECRET;
else if (fs.existsSync(SECRET_FILE)) sessionSecret = fs.readFileSync(SECRET_FILE, 'utf8');
else {
  sessionSecret = crypto.randomBytes(48).toString('hex');
  fs.writeFileSync(SECRET_FILE, sessionSecret, { mode: 0o600 });
}

const SQL = await initSqlJs({ locateFile: file => path.join(__dirname, 'node_modules', 'sql.js', 'dist', file) });
const database = fs.existsSync(DB_FILE) ? new SQL.Database(new Uint8Array(fs.readFileSync(DB_FILE))) : new SQL.Database();
database.run(`CREATE TABLE IF NOT EXISTS owners (id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE NOT NULL, salt TEXT NOT NULL, password_hash TEXT NOT NULL, created_at TEXT NOT NULL)`);
database.run(`CREATE TABLE IF NOT EXISTS app_state (id INTEGER PRIMARY KEY CHECK(id=1), payload TEXT NOT NULL, updated_at TEXT NOT NULL)`);

// Tabla para invalidar sesiones al cerrar sesión
database.run(`
  CREATE TABLE IF NOT EXISTS revoked_sessions (
    token_hash TEXT PRIMARY KEY,
    expires_at INTEGER NOT NULL
  )
`);

persistDb();

function backupFiles(){
  return fs.readdirSync(BACKUP_DIR)
    .filter(name=>/^xiomarita-\d{4}-\d{2}-\d{2}_\d{6}_(auto|manual)\.sqlite$/.test(name))
    .map(name=>({name,path:path.join(BACKUP_DIR,name),mtime:fs.statSync(path.join(BACKUP_DIR,name)).mtimeMs}))
    .sort((a,b)=>b.mtime-a.mtime);
}
function pruneBackups(keep=30){
  const files=backupFiles();
  for(const item of files.slice(keep))try{fs.unlinkSync(item.path);}catch{}
}
function createSqliteBackup(reason='manual'){
  if(!fs.existsSync(DB_FILE))throw new Error('La base SQLite todavía no existe.');
  const now=new Date();
  const stamp=now.toISOString().replace(/[-:]/g,'').replace('T','_').slice(0,15);
  const date=now.toISOString().slice(0,10);
  const filename=`xiomarita-${date}_${stamp.slice(9,15)}_${reason==='auto'?'auto':'manual'}.sqlite`;
  const destination=path.join(BACKUP_DIR,filename);
  fs.copyFileSync(DB_FILE,destination);
  try{fs.chmodSync(destination,0o600);}catch{}
  pruneBackups(30);
  return {file:filename,createdAt:now.toISOString(),sizeBytes:fs.statSync(destination).size,reason};
}
function ensureDailyBackup(){
  if(!fs.existsSync(DB_FILE))return null;
  const today=new Date().toISOString().slice(0,10);
  if(backupFiles().some(x=>x.name.startsWith(`xiomarita-${today}_`)))return null;
  return createSqliteBackup('auto');
}
function persistDb() {
  // Conserva una copia diaria del archivo anterior antes de modificarlo.
  ensureDailyBackup();
  const temporary=`${DB_FILE}.tmp`;
  fs.writeFileSync(temporary, Buffer.from(database.export()));
  try{
    fs.renameSync(temporary,DB_FILE);
  }catch(error){
    // Compatibilidad con instalaciones Windows que mantengan bloqueado el destino.
    fs.copyFileSync(temporary,DB_FILE);
    fs.unlinkSync(temporary);
  }
}
function queryOne(sql, params = []) {
  const stmt = database.prepare(sql);
  stmt.bind(params);
  const row = stmt.step() ? stmt.getAsObject() : null;
  stmt.free();
  return row;
}
function ownerCount() {
  return Number(queryOne('SELECT COUNT(*) AS total FROM owners')?.total || 0);
}
function safeEqual(a, b) {
  const aa = Buffer.from(a), bb = Buffer.from(b);
  return aa.length === bb.length && crypto.timingSafeEqual(aa, bb);
}
function hashPassword(password, salt) {
  return crypto.scryptSync(password, salt, 64).toString('hex');
}
function signSession(username) {
  const expires = Date.now() + 12 * 60 * 60 * 1000;
  const payload = Buffer.from(`${username}|${expires}`).toString('base64url');
  const signature = crypto.createHmac('sha256', sessionSecret).update(payload).digest('base64url');
  return `${payload}.${signature}`;
}
function verifySession(req) {
  const cookie = req.headers.cookie || '';
  const token = cookie.split(';').map(x => x.trim()).find(x => x.startsWith('xm_owner='));
  if (!token) return null;
  let value;
  try { value = decodeURIComponent(token.slice('xm_owner='.length)); } catch { return null; }
  const [payload, signature] = value.split('.');
  if (!payload || !signature) return null;
  const expected = crypto.createHmac('sha256', sessionSecret).update(payload).digest('base64url');
  if (!safeEqual(signature, expected)) return null;

// Comprobar si la sesión fue invalidada
const tokenHash = crypto
  .createHash('sha256')
  .update(value)
  .digest('hex');

const revoked = queryOne(
  'SELECT token_hash FROM revoked_sessions WHERE token_hash = ?',
  [tokenHash]
);

if (revoked) return null;

try {
  const [username, expiresRaw] = Buffer.from(payload, 'base64url').toString().split('|');

  if (!username || Number(expiresRaw) < Date.now()) return null;

  return username;
} catch {
  return null;
}
}
function setSession(res, username) {
  const secure = process.env.NODE_ENV === 'production' ? '; Secure' : '';
  res.setHeader('Set-Cookie', `xm_owner=${encodeURIComponent(signSession(username))}; HttpOnly; SameSite=Strict; Path=/; Max-Age=43200${secure}`);
}
function clearSession(res) {
  res.setHeader('Set-Cookie', 'xm_owner=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0');
}
function requireOwner(req, res, next) {
  const username = verifySession(req);
  if (!username) return res.status(401).json({ error: 'Sesión no válida. Inicia sesión nuevamente.' });
  req.owner = username;
  next();
}

const app = express();
app.disable('x-powered-by');
app.use(helmet({ contentSecurityPolicy: false, crossOriginEmbedderPolicy: false }));
app.use(express.json({ limit: '70mb' }));
app.use('/api', (_req, res, next) => { res.setHeader('Cache-Control', 'no-store'); next(); });

const loginLimiter = rateLimit({ windowMs: 15 * 60 * 1000, limit: 8, standardHeaders: 'draft-7', legacyHeaders: false, message: { error: 'Demasiados intentos. Espera 15 minutos.' } });
app.get('/api/health', (_req, res) => res.json({ ok: true, service: 'Xiomarita Central DB' }));

app.get('/api/auth/me', (req, res) => {
  const username = verifySession(req);
  res.json({ authenticated: Boolean(username), username: username || null, setupRequired: ownerCount() === 0 });
});
app.post('/api/auth/setup', loginLimiter, (req, res) => {
  if (ownerCount() > 0) return res.status(403).json({ error: 'La cuenta de propietario ya fue creada.' });
  const username = String(req.body?.username || '').trim();
  const password = String(req.body?.password || '');
  if (!/^[a-zA-Z0-9_-]{3,24}$/.test(username)) return res.status(400).json({ error: 'El usuario debe tener 3–24 caracteres: letras, números, guion o guion bajo.' });
  if (password.length < 10) return res.status(400).json({ error: 'La contraseña debe tener al menos 10 caracteres.' });
  const salt = crypto.randomBytes(16).toString('hex');
  database.run('INSERT INTO owners(username,salt,password_hash,created_at) VALUES(?,?,?,?)', [username, salt, hashPassword(password, salt), new Date().toISOString()]);
  persistDb();
  setSession(res, username);
  res.json({ ok: true, username });
});
app.post('/api/auth/login', loginLimiter, (req, res) => {
  const username = String(req.body?.username || '').trim();
  const password = String(req.body?.password || '');
  const owner = queryOne('SELECT username,salt,password_hash FROM owners WHERE username=?', [username]);
  if (!owner || !safeEqual(hashPassword(password, owner.salt), owner.password_hash)) return res.status(401).json({ error: 'Usuario o contraseña incorrectos.' });
  setSession(res, owner.username);
  res.json({ ok: true, username: owner.username });
});
app.post('/api/auth/logout', (req, res) => {
  try {
    const username = verifySession(req);

    if (username) {
      const cookie = req.headers.cookie || '';

      const tokenCookie = cookie
        .split(';')
        .map(x => x.trim())
        .find(x => x.startsWith('xm_owner='));

      if (tokenCookie) {
        const token = decodeURIComponent(
          tokenCookie.slice('xm_owner='.length)
        );

        const payload = token.split('.')[0];

        const expires = Number(
          Buffer.from(payload, 'base64url')
            .toString()
            .split('|')[1]
        );

        const tokenHash = crypto
          .createHash('sha256')
          .update(token)
          .digest('hex');

        if (Number.isSafeInteger(expires) && expires > Date.now()) {
          database.run(
            `INSERT OR IGNORE INTO revoked_sessions
             (token_hash, expires_at)
             VALUES (?, ?)`,
            [tokenHash, expires]
          );
        }

        database.run(
          'DELETE FROM revoked_sessions WHERE expires_at <= ?',
          [Date.now()]
        );

        persistDb();
      }
    }

    clearSession(res);
    res.json({ ok: true });

  } catch (error) {
    console.error('Error al cerrar sesión:', error);

    res.status(500).json({
      error: 'No se pudo invalidar la sesión.'
    });
  }
});

app.get('/api/backup/status', requireOwner, (_req,res)=>{
  const files=backupFiles();
  res.json({count:files.length,latest:files[0]?{file:files[0].name,createdAt:new Date(files[0].mtime).toISOString(),sizeBytes:fs.statSync(files[0].path).size}:null});
});
app.post('/api/backup/create', requireOwner, (_req,res)=>{
  try{res.json({ok:true,...createSqliteBackup('manual')});}
  catch(error){console.error('Error creando respaldo SQLite:',error);res.status(500).json({error:'No se pudo crear la copia segura de SQLite.'});}
});

app.get('/api/data', requireOwner, (_req, res) => {
  const row = queryOne('SELECT payload,updated_at FROM app_state WHERE id=1');
  res.json({ data: row ? JSON.parse(row.payload) : null, updatedAt: row?.updated_at || null });
});
app.put('/api/data', requireOwner, (req, res) => {
  const data = req.body?.data;
  if (!data || typeof data !== 'object' || Array.isArray(data)) return res.status(400).json({ error: 'Formato de datos no válido.' });
 // Validar las secciones obligatorias.
const requiredSections = [
  'products',
  'clients',
  'sales',
  'payments'
];

for (const key of requiredSections) {
  if (!Array.isArray(data[key])) {
    return res.status(400).json({
      error: `La sección ${key} debe ser una lista.`
    });
  }
}

// Validar las secciones adicionales cuando existan.
const optionalSections = [
  'suppliers',
  'purchases',
  'stockMovements',
  'expenses',
  'cashClosings',
  'returns',
  'voids'
];

for (const key of optionalSections) {
  if (data[key] !== undefined && !Array.isArray(data[key])) {
    return res.status(400).json({
      error: `La sección ${key} debe ser una lista.`
    });
  }
}

// Evitar registros nulos o con formatos incorrectos.
for (const key of [...requiredSections, ...optionalSections]) {
  if (!Array.isArray(data[key])) continue;

  const invalidRecord = data[key].some(
    item => item === null ||
            typeof item !== 'object' ||
            Array.isArray(item)
  );

  if (invalidRecord) {
    return res.status(400).json({
      error: `La sección ${key} contiene registros no válidos.`
    });
  }
}
  const payload = JSON.stringify(data);
  if (Buffer.byteLength(payload, 'utf8') > 65 * 1024 * 1024) return res.status(413).json({ error: 'El respaldo supera el límite de 65 MB.' });
  database.run(`INSERT INTO app_state(id,payload,updated_at) VALUES(1,?,?) ON CONFLICT(id) DO UPDATE SET payload=excluded.payload,updated_at=excluded.updated_at`, [payload, new Date().toISOString()]);
  persistDb();
  res.json({ ok: true, updatedAt: new Date().toISOString() });
});

if (process.env.NODE_ENV === 'production') {
  app.use(express.static(path.join(__dirname, 'dist')));
  app.get(/.*/, (_req, res) => res.sendFile(path.join(__dirname, 'dist', 'index.html')));
}
app.listen(PORT, '127.0.0.1', () => {
  console.log(`Xiomarita API lista en http://localhost:${PORT}`);
  console.log(`Base SQLite: ${DB_FILE}`);
});