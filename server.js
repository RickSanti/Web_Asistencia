const express = require('express');
const session = require('express-session');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

const PORT = process.env.PORT || 3000;
const ADMIN_USER = process.env.ADMIN_USER || 'admin';
const ADMIN_PASS = process.env.ADMIN_PASS || 'admin';
const TZ = process.env.APP_TZ || 'America/Lima'; // Quito y Lima: UTC-5, sin horario de verano
const DATA_FILE = path.join(__dirname, 'data', 'asistencia.json');

// ---- Almacenamiento simple en JSON ----
function load() {
  let rows;
  try { rows = JSON.parse(fs.readFileSync(DATA_FILE, 'utf8')); } catch { return []; }
  // Compatibilidad con registros antiguos que guardaban "fecha" en ISO
  return rows.map(r => r.timestamp ? r : { email: r.email, fecha: fmtDateTime(r.fecha), timestamp: r.fecha });
}
function save(rows) {
  fs.mkdirSync(path.dirname(DATA_FILE), { recursive: true });
  fs.writeFileSync(DATA_FILE, JSON.stringify(rows, null, 2));
}
// Formato DD-MM-YYYY HH:MM:SS en la zona horaria configurada
const dtf = new Intl.DateTimeFormat('en-GB', {
  timeZone: TZ, hourCycle: 'h23',
  year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit',
});
function fmtDateTime(iso) {
  const p = Object.fromEntries(dtf.formatToParts(new Date(iso)).map(x => [x.type, x.value]));
  return `${p.day}-${p.month}-${p.year} ${p.hour}:${p.minute}:${p.second}`;
}
const fmtDate = (iso) => fmtDateTime(iso).slice(0, 10);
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
  if (rows.some(r => r.email === email && fmtDate(r.timestamp) === today)) {
    return res.status(409).json({ error: 'Ya registraste tu asistencia hoy' });
  }
  const fecha = fmtDateTime(now);
  rows.push({ email, fecha, timestamp: now });
  save(rows);
  res.json({ ok: true, fecha });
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
    .sort((a, b) => b.timestamp.localeCompare(a.timestamp))
    .map(r => ({ email: r.email, fecha: r.fecha }));
  res.json(rows);
});

app.get('/api/excel', requireAuth, async (req, res) => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Asistencia');
  ws.columns = [
    { header: 'N°', key: 'n', width: 6 },
    { header: 'Correo electrónico', key: 'email', width: 36 },
    { header: 'Fecha y hora (Quito/Lima)', key: 'fecha', width: 26 },
  ];
  ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7E57C2' } };
  load()
    .sort((a, b) => a.timestamp.localeCompare(b.timestamp))
    .forEach((r, i) => ws.addRow({ n: i + 1, email: r.email, fecha: r.fecha }));

  const stamp = fmtDate(new Date().toISOString());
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
