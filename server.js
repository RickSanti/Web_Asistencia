const express = require('express');
const session = require('express-session');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

const PORT = process.env.PORT || 3000;
const ADMIN_USER = process.env.ADMIN_USER || 'admin';
const ADMIN_PASS = process.env.ADMIN_PASS || 'admin';
const TZ = process.env.APP_TZ || Intl.DateTimeFormat().resolvedOptions().timeZone;
const DATA_FILE = path.join(__dirname, 'data', 'asistencia.json');

// ---- Almacenamiento simple en JSON ----
function load() {
  try { return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8')); } catch { return []; }
}
function save(rows) {
  fs.mkdirSync(path.dirname(DATA_FILE), { recursive: true });
  fs.writeFileSync(DATA_FILE, JSON.stringify(rows, null, 2));
}
const fmtDate = (iso) => new Date(iso).toLocaleDateString('es', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' });
const fmtTime = (iso) => new Date(iso).toLocaleTimeString('es', { timeZone: TZ, hour12: false, hour: '2-digit', minute: '2-digit', second: '2-digit' });
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

const app = express();
app.use(express.json());
app.use(session({
  secret: process.env.SESSION_SECRET || 'cambia-esto-en-produccion',
  resave: false,
  saveUninitialized: false,
  cookie: { httpOnly: true, sameSite: 'lax', maxAge: 8 * 60 * 60 * 1000 },
}));

const requireAuth = (req, res, next) =>
  req.session.admin ? next() : res.status(401).json({ error: 'No autorizado' });

// ---- Alumno: marcar asistencia ----
app.post('/api/asistencia', (req, res) => {
  const email = String(req.body.email || '').trim().toLowerCase();
  if (!EMAIL_RE.test(email)) return res.status(400).json({ error: 'Correo electrónico no válido' });

  const now = new Date().toISOString();
  const rows = load();
  const today = fmtDate(now);
  if (rows.some(r => r.email === email && fmtDate(r.fecha) === today)) {
    return res.status(409).json({ error: 'Ya registraste tu asistencia hoy' });
  }
  rows.push({ email, fecha: now });
  save(rows);
  res.json({ ok: true, hora: fmtTime(now) });
});

// ---- Profesor: login ----
app.post('/api/login', (req, res) => {
  const { usuario, clave } = req.body || {};
  if (usuario === ADMIN_USER && clave === ADMIN_PASS) {
    req.session.admin = true;
    return res.json({ ok: true });
  }
  res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
});
app.post('/api/logout', (req, res) => req.session.destroy(() => res.json({ ok: true })));
app.get('/api/session', (req, res) => res.json({ admin: !!req.session.admin }));

// ---- Profesor: lista y Excel ----
app.get('/api/lista', requireAuth, (req, res) => {
  const rows = load()
    .sort((a, b) => b.fecha.localeCompare(a.fecha))
    .map(r => ({ email: r.email, fecha: fmtDate(r.fecha), hora: fmtTime(r.fecha) }));
  res.json(rows);
});

app.get('/api/excel', requireAuth, async (req, res) => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Asistencia');
  ws.columns = [
    { header: 'N°', key: 'n', width: 6 },
    { header: 'Correo electrónico', key: 'email', width: 36 },
    { header: 'Fecha', key: 'fecha', width: 14 },
    { header: 'Hora', key: 'hora', width: 12 },
  ];
  ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7E57C2' } };
  load()
    .sort((a, b) => a.fecha.localeCompare(b.fecha))
    .forEach((r, i) => ws.addRow({ n: i + 1, email: r.email, fecha: fmtDate(r.fecha), hora: fmtTime(r.fecha) }));

  const stamp = new Date().toISOString().slice(0, 10);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="asistencia_${stamp}.xlsx"`);
  await wb.xlsx.write(res);
  res.end();
});

// ---- Páginas ----
app.use(express.static(path.join(__dirname, 'public')));
app.get('/', (req, res) => res.redirect('/alumno'));
app.get('/alumno', (req, res) => res.sendFile(path.join(__dirname, 'public', 'alumno.html')));
app.get('/profesor', (req, res) => res.sendFile(path.join(__dirname, 'public', 'profesor.html')));

app.listen(PORT, () => {
  console.log(`Servidor en http://localhost:${PORT}`);
  console.log(`  Alumnos:  http://localhost:${PORT}/alumno`);
  console.log(`  Profesor: http://localhost:${PORT}/profesor  (zona horaria: ${TZ})`);
});
