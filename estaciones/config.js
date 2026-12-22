// Dirección del script de la planilla de Google (termina en /exec).
const SERVIDOR = '';

async function api(accion, datos) {
  if (!SERVIDOR) throw new Error('La planilla todavía no está conectada.');
  // Sin encabezados propios: Google no acepta la consulta previa que hace el navegador si los hay.
  const r = await fetch(SERVIDOR, { method: 'POST', body: JSON.stringify({ accion, ...datos }) });
  const t = await r.text();
  let d;
  try { d = JSON.parse(t); } catch { throw new Error('El servidor no pudo responder. Probá de nuevo en un rato.'); }
  if (d.falla) throw new Error(d.error);
  return d;
}
