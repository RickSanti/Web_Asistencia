# Web Asistencia

Formulario de asistencia simple (Node.js + Express).

- **Alumnos:** `/alumno` — registran su correo; se guarda fecha y hora.
- **Profesor:** `/profesor` — login (admin / admin), lista con hora y descarga en Excel.

## Uso
```bash
npm install
npm start          # http://localhost:3000
```

## Persistencia
Los registros se guardan en `data/asistencia.json` y sobreviven reinicios del servidor.
Si se despliega en un hosting con disco efímero, montar un disco persistente en `data/`.

## Variables de entorno (opcionales)
| Variable | Por defecto |
|---|---|
| `PORT` | 3000 |
| `ADMIN_USER` / `ADMIN_PASS` | admin / admin |
| `APP_TZ` | zona horaria del servidor (ej. `America/Lima`) |
| `SESSION_SECRET` | valor de desarrollo — cambiar en producción |
