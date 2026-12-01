# Web Asistencia

Formulario de asistencia simple (Node.js + Express + PostgreSQL/Neon).

- **Alumnos:** `/alumno` — registran su correo; se guarda fecha y hora (DD-MM-YYYY HH:MM:SS, hora de Quito/Lima).
- **Profesor:** `/profesor` — login, lista de asistencia y descarga en Excel.

## Despliegue: Neon + Render

1. **Neon** (https://neon.tech): crea un proyecto → copia la *connection string*
   (`postgresql://usuario:clave@ep-xxx.neon.tech/neondb?sslmode=require`).
   La tabla se crea sola al arrancar la app.
2. **Render** (https://render.com): *New → Blueprint* → conecta este repositorio (rama con `render.yaml`).
   Render pedirá:
   - `DATABASE_URL`: la cadena de Neon.
   - `ADMIN_PASS`: contraseña del profesor.
3. Al terminar, Render te da la URL: `https://<nombre>.onrender.com/alumno` y `/profesor`.

> El plan gratis de Render duerme el servidor tras ~15 min sin uso; el primer acceso tarda ~50 s.
> Abre `/alumno` un minuto antes de clase.

## Uso local
```bash
npm install
DATABASE_URL=postgresql://... npm start     # http://localhost:3000
```

## Variables de entorno
| Variable | Por defecto |
|---|---|
| `DATABASE_URL` | **obligatoria** |
| `PORT` | 3000 |
| `ADMIN_USER` / `ADMIN_PASS` | admin / admin |
| `APP_TZ` | `America/Lima` (UTC-5, igual que Quito) |
| `SESSION_SECRET` | valor de desarrollo — Render lo genera solo |
