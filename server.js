const express = require('express');
const cookieSession = require('cookie-session');
const ExcelJS = require('exceljs');
const { Pool } = require('pg');
const path = require('path');

const PORT = process.env.PORT || 3000;
const ADMIN_USER = process.env.ADMIN_USER || 'admin';
const ADMIN_PASS = process.env.ADMIN_PASS || 'admin';
const TZ = process.env.APP_TZ || 'America/Lima'; // Quito y Lima: UTC-5, sin horario de verano
const DATABASE_URL = process.env.DATABASE_URL;

if (!DATABASE_URL) {
  console.error('Falta la variable de entorno DATABASE_URL (cadena de conexión de Neon).');
  process.exit(1);
}

// ---- Base de datos (Neon / PostgreSQL) ----
const isLocal = /localhost|127\.0\.0\.1/.test(DATABASE_URL);
const pool = new Pool({
  connectionString: DATABASE_URL,
  ssl: isLocal ? false : { rejectUnauthorized: false },
  max: 5,
});

async function initDb() {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS asistencia (
      id        SERIAL PRIMARY KEY,
      email     TEXT NOT NULL,
      fecha     TEXT NOT NULL,          -- DD-MM-YYYY HH:MM:SS (hora de Quito/Lima)
      dia       TEXT NOT NULL,          -- DD-MM-YYYY, para limitar un registro por día
      timestamp TIMESTAMPTZ NOT NULL DEFAULT now(),
      UNIQUE (email, dia)
    )`);
}

// ---- Formato DD-MM-YYYY HH:MM:SS en la zona horaria configurada ----
const dtf = new Intl.DateTimeFormat('en-GB', {
  timeZone: TZ, hourCycle: 'h23',
  year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit',
});
function fmtDateTime(date) {
  const p = Object.fromEntries(dtf.formatToParts(date).map(x => [x.type, x.value]));
  return `${p.day}-${p.month}-${p.year} ${p.hour}:${p.minute}:${p.second}`;
}
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

// ---- App ----
const app = express();
app.set('trust proxy', 1); // Render está detrás de un proxy
app.use(express.json());
app.use(cookieSession({
  name: 'sesion',
  secret: process.env.SESSION_SECRET || 'cambia-esto-en-produccion',
  httpOnly: true,
  sameSite: 'lax',
  maxAge: 8 * 60 * 60 * 1000,
}));

const requireAuth = (req, res, next) =>
  req.session && req.session.admin ? next() : res.status(401).json({ error: 'No autorizado' });

const wrap = (fn) => (req, res) => fn(req, res).catch((err) => {
  console.error(err);
  res.status(500).json({ error: 'Error del servidor, intenta de nuevo' });
});

// ---- Alumno: marcar asistencia ----
app.post('/api/asistencia', wrap(async (req, res) => {
  const email = String(req.body.email || '').trim().toLowerCase();
  if (!EMAIL_RE.test(email)) return res.status(400).json({ error: 'Correo electrónico no válido' });

  const now = new Date();
  const fecha = fmtDateTime(now);
  const { rowCount } = await pool.query(
    `INSERT INTO asistencia (email, fecha, dia, timestamp) VALUES ($1, $2, $3, $4)
     ON CONFLICT (email, dia) DO NOTHING`,
    [email, fecha, fecha.slice(0, 10), now]
  );
  if (rowCount === 0) return res.status(409).json({ error: 'Ya registraste tu asistencia hoy' });
  res.json({ ok: true, fecha });
}));

// ---- Profesor: login ----
app.post('/api/login', (req, res) => {
  const { usuario, clave } = req.body || {};
  if (usuario === ADMIN_USER && clave === ADMIN_PASS) {
    req.session.admin = true;
    return res.json({ ok: true });
  }
  res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
});
app.post('/api/logout', (req, res) => { req.session = null; res.json({ ok: true }); });
app.get('/api/session', (req, res) => res.json({ admin: !!(req.session && req.session.admin) }));

// ---- Profesor: lista y Excel ----
app.get('/api/lista', requireAuth, wrap(async (req, res) => {
  const { rows } = await pool.query('SELECT email, fecha FROM asistencia ORDER BY timestamp DESC');
  res.json(rows);
}));

app.get('/api/excel', requireAuth, wrap(async (req, res) => {
  const { rows } = await pool.query('SELECT email, fecha FROM asistencia ORDER BY timestamp ASC');
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Asistencia');
  ws.columns = [
    { header: 'N°', key: 'n', width: 6 },
    { header: 'Correo electrónico', key: 'email', width: 36 },
    { header: 'Fecha y hora (Quito/Lima)', key: 'fecha', width: 26 },
  ];
  ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7E57C2' } };
  rows.forEach((r, i) => ws.addRow({ n: i + 1, email: r.email, fecha: r.fecha }));

  const stamp = fmtDateTime(new Date()).slice(0, 10);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="asistencia_${stamp}.xlsx"`);
  await wb.xlsx.write(res);
  res.end();
}));

// ---- Páginas ----
app.use(express.static(path.join(__dirname, 'public')));
app.get('/', (req, res) => res.redirect('/alumno'));
app.get('/alumno', (req, res) => res.sendFile(path.join(__dirname, 'public', 'alumno.html')));
app.get('/profesor', (req, res) => res.sendFile(path.join(__dirname, 'public', 'profesor.html')));
app.get('/healthz', (req, res) => res.send('ok'));

initDb()
  .then(() => app.listen(PORT, () => {
    console.log(`Servidor en http://localhost:${PORT}  (zona horaria: ${TZ})`);
    console.log(`  Alumnos:  /alumno   Profesor: /profesor`);
  }))
  .catch((err) => { console.error('No se pudo conectar a la base de datos:', err.message); process.exit(1); });
