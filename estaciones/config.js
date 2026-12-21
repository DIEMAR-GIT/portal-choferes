// Dirección y clave PÚBLICA (publishable) de la base. Nunca poner acá la clave secreta.
const CONFIG = { url: '', clave: '' };

async function api(funcion, datos) {
  if (!CONFIG.url) throw new Error('La base de datos todavía no está conectada.');
  const r = await fetch(`${CONFIG.url}/rest/v1/rpc/${funcion}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', apikey: CONFIG.clave },
    body: JSON.stringify(datos),
  });
  if (!r.ok) throw new Error('El servidor no pudo responder. Probá de nuevo en un rato.');
  return r.status === 204 ? null : r.json();
}
