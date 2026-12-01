/**
 * Puente entre la planilla (Monitor_Mercado.gs, Google Apps Script) y la API pública de BYMA.
 *
 * BYMA descarta las conexiones que salen de los servidores de Google, pero acepta las de Vercel.
 * Esta función hace el pedido a BYMA y devuelve la respuesta tal cual. Solo expone lo que usa la
 * planilla: los paneles public-bonds y lebacs y la ficha técnica de un ticker.
 *
 *   GET /api/byma?panel=public-bonds&token=...
 *   GET /api/byma?panel=lebacs&token=...
 *   GET /api/byma?ficha=S16O6&token=...
 */
const BASE = 'https://open.bymadata.com.ar/vanoms-be-core/rest/api/bymadata/free/';
const PANELES = new Set(['public-bonds', 'lebacs']);
const USER_AGENT = 'estrategia-mercado/1.0 (+https://github.com/LautaroToscano/Dashboard-Estrategia)';

module.exports = async (req, res) => {
  const { panel, ficha, token } = req.query;

  // Token opcional: si está definida la variable TOKEN en Vercel, se exige.
  if (process.env.TOKEN && token !== process.env.TOKEN) {
    return res.status(401).json({ error: 'Token inválido' });
  }

  let endpoint, body, cache;
  if (panel && PANELES.has(panel)) {
    endpoint = panel; body = { page_size: 5000 };
    cache = 'public, s-maxage=60';                 // la planilla consulta cada 15 min
  } else if (ficha && /^[A-Z0-9]{2,10}$/.test(ficha)) {
    endpoint = 'bnown/fichatecnica/especies/general'; body = { symbol: ficha };
    cache = 'public, s-maxage=21600';              // la ficha no cambia
  } else {
    return res.status(400).json({ error: 'Usar ?panel=public-bonds|lebacs o ?ficha=TICKER' });
  }

  try {
    const r = await fetch(BASE + endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'User-Agent': USER_AGENT },
      body: JSON.stringify(body),
      signal: AbortSignal.timeout(15000),
    });
    if (!r.ok) return res.status(502).json({ error: 'BYMA respondió ' + r.status });
    res.setHeader('Cache-Control', cache);
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    return res.status(200).send(await r.text());
  } catch (e) {
    return res.status(502).json({ error: 'BYMA no responde: ' + e.message });
  }
};
