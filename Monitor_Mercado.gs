/******************************************************************************
 * MONITOR DE MERCADO — Inicio · Soberanos USD · Riesgo País · Carry trade
 *
 * Fuentes:
 *   - BYMA  (open.bymadata.com.ar)  → precios (public-bonds, lebacs)
 *   - A3    (api.marketdata.mae.com.ar) → flujos USD, dólar mayorista, caución y REPO
 *   - BCRA  (api.bcra.gob.ar v4.0)   → dólar minorista, bandas cambiarias, TAMAR
 *   - FRED  (DGS10 csv)              → UST 10 años
 *   - ArgentinaDatos                  → riesgo país (si falla, se carga a mano en Config)
 *
 * Estructura (pensada para portar a la web):
 *   1) FETCH       → traer*_()        : solo llaman APIs y devuelven datos crudos
 *   2) CÁLCULO     → funciones puras  : tir_, pv_, retornoHorizonte_, calcLecaps_, ...
 *   3) ESCRITURA   → hoja*_()         : lo único que toca SpreadsheetApp
 *
 * Uso:
 *   1. configurarInicial()   → crea Config, Feriados, Lecaps_VF y Flujos (una sola vez)
 *   2. actualizar()          → trae precios y arma Inicio, Soberanos, Riesgo País y Carry
 *   3. instalarTrigger()     → actualiza cada 15 min en horario de mercado
 ******************************************************************************/

const TZ = 'America/Argentina/Buenos_Aires';
const BYMA_URL = 'https://open.bymadata.com.ar/vanoms-be-core/rest/api/bymadata/free/';
const A3_URL = 'https://api.marketdata.mae.com.ar/api/';
const BCRA_URL = 'https://api.bcra.gob.ar/estadisticas/v4.0/Monetarias/';
// Puente a BYMA por Vercel (api/byma.js del repo). Vacío = se le pide a BYMA directo desde Google.
const PROXY_BYMA_URL = 'https://dashboard-estrategia.vercel.app/api/byma';
let FUENTE_PRECIOS = 'BYMA';   // 'BYMA' o 'data912' (respaldo); lo fija actualizar() en cada corrida
const CIERRE_FOREX = 1500;   // hora (HHmm) del cierre de la rueda FOREX de A3: desde ahí el pase usa VWAP

const C = {
  header: '#0B2A5B', headerTxt: '#FFFFFF', sub: '#1F3F77',
  red: '#E67C73', white: '#FFFFFF', green: '#57BB8A', yellow: '#FFE599',
  stale: '#999999', verdeFuerte: '#2E9D52', rojoFuerte: '#E0443A'
};

/* =============================================================================
 * TÉRMINOS DE BONOS USD (reestructuración 2020). GD (ley NY) y AL/AE (ley AR)
 * comparten cronograma. Cupón 30/360 semestral (9/1 y 9/7) sobre valor residual.
 * Se usan solo si A3 no trae los flujos del bono. VALIDAR contra la hoja Flujos.
 * ========================================================================== */
const TERMINOS_USD = {
  '29': { amort: amortIguales_('2025-01-09', 10),
          cupon: [['2020-09-04', 1.0]] },
  '30': { amort: [['2024-07-09', 4]].concat(amortIguales_('2025-01-09', 12, 8)),
          cupon: [['2020-09-04', 0.125], ['2021-07-09', 0.5], ['2023-07-09', 0.75], ['2027-07-09', 1.75]] },
  '35': { amort: amortIguales_('2031-01-09', 10),
          cupon: [['2020-09-04', 0.125], ['2021-07-09', 1.125], ['2022-07-09', 1.5], ['2023-07-09', 3.625],
                  ['2024-07-09', 4.125], ['2027-07-09', 4.75], ['2028-07-09', 5.0]] },
  '38': { amort: amortIguales_('2027-07-09', 22),
          cupon: [['2020-09-04', 0.125], ['2021-07-09', 2.0], ['2022-07-09', 3.875], ['2023-07-09', 4.25],
                  ['2024-07-09', 5.0]] },
  '41': { amort: amortIguales_('2028-01-09', 28),
          cupon: [['2020-09-04', 0.125], ['2021-07-09', 2.5], ['2022-07-09', 3.5], ['2029-07-09', 4.875]] }
};
/* Bullets con cupón fijo, según ficha técnica BYMA. Fechas de pago = vencimiento hacia atrás.
 * AO28/AO29: 6% anual, pago mensual (fin de mes). AN29: 6,5% semestral 30/5 y 30/11.
 * TY30P (ARS): 29,5% semestral 30/5 y 30/11. */
const BULLETS = [
  { ticker: 'AO28', venc: '2028-10-31', tasa: 6.0, meses: 1 },
  { ticker: 'AO29', venc: '2029-10-31', tasa: 6.0, meses: 1 },
  { ticker: 'AN29', venc: '2029-11-30', tasa: 6.5, meses: 6 },
  { ticker: 'TY30P', venc: '2030-05-30', tasa: 29.5, meses: 6 }
];

const TICKER_A_TERMINO = {
  GD29: '29', AL29: '29', GD30: '30', AL30: '30', GD35: '35', AL35: '35',
  GD38: '38', AE38: '38', GD41: '41', AL41: '41'
};

/* =============================================================================
 * 0. SETUP
 * ========================================================================== */
function configurarInicial() {
  const ss = SpreadsheetApp.getActive();

  if (!ss.getSheetByName('Config')) {
    const sh = ss.insertSheet('Config');
    const rows = [
      ['Parámetro', 'Valor', 'Nota'],
      ['UST 10y (%)', '', 'Automático (FRED DGS10). Si falla, queda el último valor.'],
      ['Riesgo país (pbs)', '', 'Automático (ArgentinaDatos). Si falla, cargalo a mano.'],
      ['Escenarios RP (pbs)', '300; 350; 400; 450; 700', 'Separados por ";". El riesgo país actual se agrega solo.'],
      ['Horizonte 1', '', 'Ya no se usa: Riesgo País toma sola los próximos dos cierres de semestre'],
      ['Horizonte 2', '', 'Ya no se usa: la hoja Soberanos toma sola los próximos dos cierres de semestre'],
      ['Grilla TIR salida (%)', '5; 6; 7; 7,5; 8; 9; 10; 12; 14; 16; 20', 'Separados por ";"'],
      ['Tickers GD', 'GD29; GD30; GD35; GD38; GD41', ''],
      ['Tickers AL', 'AL29; AL30; AL35; AE38; AL41', ''],
      ['Tickers matriz', 'AO28; AL29; GD29; AO29; AN29; AL30; GD30; AL35; GD35; AE38; GD38; AL41; GD41', 'Se valúan con precio D (USD MEP)'],
      ['Liquidación bonos USD', '24hs', 'CI o 24hs'],
      ['Base TNA', 365, '365 (mercado) o 360 (Finanzas)'],
      ['Grilla dólar', '1450; 1500; 1520; 1530; 1540; 1550; 1560; 1570; 1580; 1600; 1650; 1700', 'Montos redondos, separados por ";" (el script los ordena)'],
      ['Dólar MEP', '', 'Calculado: AL30 / AL30D (24hs)'],
      ['Última actualización', '', '']
    ];
    sh.getRange(1, 1, rows.length, 3).setValues(rows);
    sh.getRange('B5:B6').setNumberFormat('dd/mm/yyyy');
    estiloHeader_(sh.getRange(1, 1, 1, 3));
    sh.setColumnWidth(1, 190); sh.setColumnWidth(2, 420); sh.setColumnWidth(3, 380);
  }

  if (!ss.getSheetByName('Feriados')) {
    const sh = ss.insertSheet('Feriados');
    const fer = [
      ['2026-10-12', 'Diversidad Cultural'], ['2026-11-09', 'Feriado (agregado)'], ['2026-11-23', 'Soberanía Nacional (trasladado)'],
      ['2026-12-08', 'Inmaculada Concepción'], ['2026-12-25', 'Navidad'],
      ['2027-01-01', 'Año Nuevo'], ['2027-02-08', 'Carnaval'], ['2027-02-09', 'Carnaval'],
      ['2027-03-24', 'Memoria'], ['2027-03-25', 'Jueves Santo'], ['2027-03-26', 'Viernes Santo'],
      ['2027-04-02', 'Malvinas'], ['2027-05-25', 'Revolución de Mayo'], ['2027-06-21', 'Güemes (trasladado)'],
      ['2027-07-09', 'Independencia'], ['2027-08-16', 'San Martín (trasladado)'],
      ['2027-10-11', 'Diversidad Cultural (trasladado)'], ['2027-12-08', 'Inmaculada Concepción']
    ].map(r => [fecha_(r[0]), r[1]]);
    sh.getRange(1, 1, 1, 2).setValues([['Fecha', 'Feriado (VERIFICAR con calendario oficial / BYMA)']]);
    sh.getRange(2, 1, fer.length, 2).setValues(fer);
    sh.getRange(2, 1, fer.length, 1).setNumberFormat('dd/mm/yyyy');
    estiloHeader_(sh.getRange(1, 1, 1, 2));
    sh.setColumnWidth(2, 380);
  }

  if (!ss.getSheetByName('Lecaps_VF')) {
    const sh = ss.insertSheet('Lecaps_VF');
    // VF = 100 × (1 + TEM)^n, n = meses enteros desde emisión + días restantes/30 (ficha técnica BYMA).
    // Si hay Emisión y TEM, el script calcula el VF solo; si no, usa el VF cargado a mano.
    // [ticker, vencimiento, VF manual, tipo, nota, emisión, TEM %]
    const lec = [
      ['S16O6', '2026-10-16', '', 'LECAP', 'Ficha BYMA', '2026-07-31', 2.05],
      ['S30O6', '2026-10-30', '', 'LECAP', 'Ficha BYMA', '2025-10-31', 2.55],
      ['S13N6', '2026-11-13', 109.65, 'LECAP', 'Ficha sin TEM: VF aproximado (TEM implícita ~2,08%)', '2026-06-30', ''],
      ['S30N6', '2026-11-30', '', 'LECAP', 'Ficha BYMA', '2025-12-15', 2.30],
      ['T15E7', '2027-01-15', '', 'BONCAP', 'Ficha BYMA', '2025-01-31', 2.05],
      ['S29E7', '2027-01-29', 111.69, 'LECAP', 'Ficha sin TEM: VF aproximado (TEM implícita ~2,25%)', '2026-08-31', ''],
      ['T30A7', '2027-04-30', '', 'BONCAP', 'Ficha BYMA', '2025-10-31', 2.55],
      ['T31Y7', '2027-05-31', '', 'BONCAP', 'Ficha BYMA', '2025-12-15', 2.40],
      ['T30J7', '2027-06-30', '', 'BONCAP', 'Ficha BYMA', '2026-01-16', 2.58],
      ['TY30P', '2030-05-30', '', 'CUPON', 'Usa hoja Flujos', '', '']
    ].map(r => {
      const vf = (r[5] && r[6]) ? round_(vfLecap_(r[5], r[1], r[6]), 4) : r[2];
      return [r[0], fecha_(r[1]), vf, r[3], r[4], r[5] ? fecha_(r[5]) : '', r[6]];
    });
    sh.getRange(1, 1, 1, 7).setValues([['Ticker', 'Vencimiento', 'VF (por 100 VN)', 'Tipo', 'Nota', 'Emisión', 'TEM (%)']]);
    sh.getRange(2, 1, lec.length, 7).setValues(lec);
    sh.getRange(2, 2, lec.length, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 6, lec.length, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 3, lec.length, 1).setNumberFormat('#,##0.0000');
    estiloHeader_(sh.getRange(1, 1, 1, 7));
    sh.setColumnWidth(5, 340);
  }

  if (!ss.getSheetByName('Flujos')) regenerarFlujos();
  SpreadsheetApp.getActive().toast('Setup listo. Revisá Lecaps_VF y Flujos, después corré actualizar().');
}

/** Rearma la hoja Flujos: A3 cuando trae el bono, términos propios si no. Pisa la hoja. */
function regenerarFlujos() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Flujos') || ss.insertSheet('Flujos');
  const hoy = hoyISO_();
  const a3 = traerFlujosA3_();                         // {TICKER: [{fecha, renta, amort, total}]}
  const out = [['Ticker', 'Fecha', 'Renta', 'Amortización', 'Total', 'Fuente', 'Dif. vs términos']];

  Object.keys(TICKER_A_TERMINO).forEach(tk => {
    const gen = flujosDesdeTerminos_(TERMINOS_USD[TICKER_A_TERMINO[tk]]).filter(f => f.fecha > hoy);
    const genMap = {}; gen.forEach(f => genMap[f.fecha] = f.total);
    const src = a3[tk] && a3[tk].length ? a3[tk] : null;
    (src || gen).forEach(f => {
      const dif = src ? (genMap[f.fecha] === undefined ? 'fecha no está en términos' : round_(f.total - genMap[f.fecha], 4)) : '';
      out.push([tk, fecha_(f.fecha), f.renta, f.amort, f.total, src ? 'A3' : 'Términos', dif]);
    });
  });

  // Bullets con cupón fijo (condiciones de la ficha técnica BYMA). Cupón = tasa × meses/12 (30/360).
  BULLETS.forEach(b => {
    flujosBullet_(b.venc, b.tasa, b.meses).filter(f => f.fecha > hoy).forEach(f => {
      out.push([b.ticker, fecha_(f.fecha), f.renta, f.amort, f.total, 'Ficha BYMA', '']);
    });
  });

  sh.clear();
  sh.getRange(1, 1, out.length, out[0].length).setValues(out);
  sh.getRange(2, 2, out.length - 1, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, 3, out.length - 1, 3).setNumberFormat('#,##0.0000');
  estiloHeader_(sh.getRange(1, 1, 1, out[0].length));
  sh.setFrozenRows(1);
}

/** Manual: busca LECAPs/BONCAPs nuevas en BYMA y las agrega a Lecaps_VF. (También corre dentro de actualizar.) */
function detectarNuevasLetras() {
  const n = detectarNuevasLetras_(traerPreciosByma_(), hoyISO_());
  if (n.length) SpreadsheetApp.getActive().toast('Agregadas: ' + n.join(', '));
}

/**
 * Compara las letras tasa fija que cotizan en BYMA (S16O6, T30J7…) contra Lecaps_VF.
 * Para cada nueva baja la ficha técnica, confirma que capitaliza tasa fija, saca emisión,
 * vencimiento y TEM, y agrega la fila. Si la ficha no trae TEM, la marca en amarillo.
 */
function detectarNuevasLetras_(precios, hoy) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Lecaps_VF');
  if (!sh) return [];
  const existentes = new Set(sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : []);
  const patron = /^[ST]\d{2}[A-Z]\d$/;                         // S16O6, T30J7 (excluye TX26, TZX26, TTM26, TY30P)
  const candidatos = Object.keys(precios).map(k => k.split('|')[0])
    .filter((s, i, arr) => patron.test(s) && arr.indexOf(s) === i && !existentes.has(s));

  const cache = CacheService.getScriptCache();             // descartes recientes: no re-consultar su ficha por 6 h (máximo de CacheService)
  const nuevas = [];
  candidatos.filter(tk => !cache.get('descartada_' + tk)).forEach(tk => {
    const descartar = () => cache.put('descartada_' + tk, '1', 21600);
    let f;
    try { f = (JSON.parse(fetchByma_('bnown/fichatecnica/especies/general', { symbol: tk })).data || [])[0]; }
    catch (e) { return; }
    Utilities.sleep(300);
    if (!f) { descartar(); return; }
    const venc = String(f.fechaVencimiento || '').slice(0, 10), emision = String(f.fechaEmision || '').slice(0, 10);
    if (!venc || venc <= hoy) { descartar(); return; }
    const texto = String(f.interes || f.intereses || '');
    const soloTasa = /^\s*\d+[.,]\d+\s*%\s*$/.test(texto);
    if (!/capitaliz/i.test(texto) && !soloTasa) { descartar(); return; }   // no es tasa fija capitalizable (CER, dual, etc.)
    const m = texto.match(/efectiva mensual[^0-9]*(\d+[.,]\d+)/i) || (soloTasa ? texto.match(/(\d+[.,]\d+)/) : null);
    const tem = m ? num_(m[1]) : '';
    const tipo = tk[0] === 'S' ? 'LECAP' : 'BONCAP';
    const vf = (tem && emision) ? round_(vfLecap_(emision, venc, tem), 4) : '';
    const nota = tem ? 'Alta automática (ficha BYMA) ' + fmt_(hoy) : 'FALTA TEM: cargala del resultado de la licitación';
    const row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 7).setValues([[tk, fecha_(venc), vf, tipo, nota, emision ? fecha_(emision) : '', tem]]);
    sh.getRange(row, 2).setNumberFormat('dd/mm/yyyy');
    sh.getRange(row, 6).setNumberFormat('dd/mm/yyyy');
    sh.getRange(row, 3).setNumberFormat('#,##0.0000');
    if (!tem) sh.getRange(row, 1, 1, 7).setBackground('#FFF2CC');
    nuevas.push(tk);
  });
  return nuevas;
}

/**
 * Alta de letras cuando los precios vienen de data912 (sin ficha técnica de BYMA). El vencimiento
 * sale del ticker (S16O6 = 16/10/2026; meses E F M A Y J L G S O N D). Emisión y TEM no están en
 * data912: la fila se agrega en amarillo y la letra entra en Carry cuando se cargan esos dos datos
 * (o el VF directo) del resultado de la licitación.
 */
function detectarNuevasLetrasSinFicha_(precios, hoy) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Lecaps_VF');
  if (!sh) return [];
  const existentes = new Set(sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : []);
  const MESES = 'EFMAYJLGSOND';
  const nuevas = [];
  Object.keys(precios).map(k => k.split('|')[0])
    .filter((s, i, arr) => /^[ST]\d{2}[EFMAYJLGSOND]\d$/.test(s) && arr.indexOf(s) === i && !existentes.has(s))
    .forEach(tk => {
      const dia = Number(tk.slice(1, 3)), mes = MESES.indexOf(tk[3]) + 1, anio = 2020 + Number(tk[4]);
      const venc = anio + '-' + ('0' + mes).slice(-2) + '-' + ('0' + dia).slice(-2);
      if (dia < 1 || dia > 31 || venc <= hoy) return;
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 7).setValues([[tk, fecha_(venc), '', tk[0] === 'S' ? 'LECAP' : 'BONCAP',
        'Alta automática (data912) ' + fmt_(hoy) + ': FALTA emisión y TEM de la licitación', '', '']]);
      sh.getRange(row, 2).setNumberFormat('dd/mm/yyyy');
      sh.getRange(row, 6).setNumberFormat('dd/mm/yyyy');
      sh.getRange(row, 3).setNumberFormat('#,##0.0000');
      sh.getRange(row, 1, 1, 7).setBackground('#FFF2CC');
      nuevas.push(tk);
    });
  return nuevas;
}

/** Compara nuestra TIR (flujos de la hoja Flujos, al precio de A3) contra la TIR que publica A3. */
function validarTIR() {
  const r = UrlFetchApp.fetch(A3_URL + 'emisiones/flujofondoscotiz/H', { muteHttpExceptions: true });
  const flujos = leerFlujos_();
  const hoy = hoyISO_(), liq24 = proximoHabil_(hoy, leerFeriados_());
  const out = [['Ticker', 'Precio A3 (x100)', 'TIR A3', 'TIR propia (CI)', 'TIR propia (24hs)', 'Dif. vs A3 (pbs, mejor caso)']];
  JSON.parse(r.getContentText()).forEach(b => {
    const tk = String(b.especie).trim(), px = Number(b.precio) * 100, fl = flujos[tk];
    const tA3 = Number(b.tir) / 100;
    const t0 = fl ? tir_(fl, hoy, px) : null, t1 = fl ? tir_(fl, liq24, px) : null;
    const dif = (t0 === null) ? '' : Math.round(Math.min(Math.abs(t0 - tA3), Math.abs(t1 - tA3)) * 10000);
    out.push([tk, px, tA3, nz_(t0), nz_(t1), dif]);
  });
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Validación') || ss.insertSheet('Validación');
  sh.clear();
  sh.getRange(1, 1, out.length, out[0].length).setValues(out);
  sh.getRange(2, 3, out.length - 1, 3).setNumberFormat('0.00%');
  estiloHeader_(sh.getRange(1, 1, 1, out[0].length));
}

/** Bono bullet con cupón fijo: fechas hacia atrás desde el vencimiento cada `meses`. */
function flujosBullet_(venc, tasa, meses) {
  const out = [];
  for (let k = 0; ; k++) {
    const d = sumarMeses_(venc, -meses * k);
    if (d < '2025-01-01') break;
    const renta = round_(tasa * meses / 12, 6);
    out.unshift({ fecha: d, renta: renta, amort: k === 0 ? 100 : 0, total: round_(renta + (k === 0 ? 100 : 0), 6) });
  }
  return out;
}

/** Vuelca la ficha técnica de BYMA de los tickers que falten, para cargar flujos/VF a mano. */
function volcarFichas() {
  const tks = ['AO28', 'AO29', 'AN29', 'TY30P', 'S16O6', 'S30O6', 'S13N6', 'S30N6', 'S29E7', 'T15E7', 'T30A7', 'T31Y7', 'T30J7'];
  const out = [['Ticker', 'Emisión', 'Vencimiento', 'Moneda', 'Amortización', 'Intereses']];
  tks.forEach(tk => {
    try {
      const j = JSON.parse(fetchByma_('bnown/fichatecnica/especies/general', { symbol: tk }));
      const f = (j.data || [])[0] || {};
      out.push([tk, f.fechaEmision || '', f.fechaVencimiento || '', f.moneda || '', f.formaAmortizacion || '', f.interes || f.intereses || JSON.stringify(f).slice(0, 500)]);
    } catch (e) { out.push([tk, '', '', '', 'ERROR', String(e)]); }
    Utilities.sleep(300);
  });
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Fichas') || ss.insertSheet('Fichas');
  sh.clear();
  sh.getRange(1, 1, out.length, out[0].length).setValues(out).setWrap(true);
  estiloHeader_(sh.getRange(1, 1, 1, out[0].length));
  sh.setColumnWidths(5, 2, 450);
}

/* =============================================================================
 * 1. MAIN
 * ========================================================================== */
function actualizar() {
  const ss = SpreadsheetApp.getActive();
  const cfg = leerConfig_();
  const feriados = leerFeriados_();
  const hoy = hoyISO_();
  const liq = { '1': hoy, '2': proximoHabil_(hoy, feriados) };  // 1 = CI, 2 = 24hs

  // --- Fetch
  // Si BYMA no responde, no se corta todo: se actualiza igual la hoja Inicio con A3, BCRA,
  // FRED y riesgo país, y las hojas que dependen de precios de BYMA quedan como estaban.
  // Precios: BYMA; si no responde, data912 (solo 24hs). Si fallan los dos, se actualiza solo Inicio.
  let precios = {}, bymaCaido = false;
  FUENTE_PRECIOS = 'BYMA';
  // BYMA descarta en silencio las conexiones de los servidores de Google: cada intento tarda ~50 s
  // en fallar y gasta cuota diaria de ejecución. Tras un fallo no se reintenta por 3 horas; si BYMA
  // vuelve a aceptar a Google, el script vuelve solo a usarlo.
  const cache = CacheService.getScriptCache();
  try {
    if (cache.get(marcaBymaCaido_())) throw new Error('Address unavailable (BYMA sin respuesta hace poco)');
    precios = traerPreciosByma_();
  }
  catch (e) {
    if (!esErrorTransitorio_(e)) throw e;
    cache.put(marcaBymaCaido_(), '1', proxyByma_() ? 900 : 10800);   // por el puente, el reintento es rápido
    console.warn('BYMA no responde, se prueba data912. ' + e);
    try { precios = traerPreciosData912_(); FUENTE_PRECIOS = 'data912'; }
    catch (e2) { bymaCaido = true; console.warn('data912 tampoco responde: se actualiza solo Inicio. ' + e2); }
  }
  if (!bymaCaido) {   // con BYMA, alta completa desde la ficha técnica; con data912, alta desde el ticker
    try { FUENTE_PRECIOS === 'BYMA' ? detectarNuevasLetras_(precios, hoy) : detectarNuevasLetrasSinFicha_(precios, hoy); }
    catch (e) { Logger.log('Alta automática de letras: ' + e); }
  }
  const ust = traerUST10y_();
  const rp = traerRiesgoPais_();
  if (ust !== null) setConfig_('UST 10y (%)', ust);
  if (rp !== null) setConfig_('Riesgo país (pbs)', rp);
  const cfg2 = leerConfig_();

  const p = (sym, st) => precios[sym + '|' + st] || null;
  const al30 = p('AL30', '2') || p('AL30', '1'), al30d = p('AL30D', '2') || p('AL30D', '1');
  const dow = Number(Utilities.formatDate(new Date(), TZ, 'u'));
  if (bymaCaido && dow <= 5 && !feriados.has(hoy)) {
    const ctxIni = { cfg: cfg2, hoy: hoy, liq: liq, p: p,
      ust: Number(cfg2['UST 10y (%)']), rp: Number(cfg2['Riesgo país (pbs)']) };
    hojaInicio_(ss, ctxIni, conservarUltimos_(traerDatosInicio_(ctxIni), hoy));
    configurarRecalculo_(ss);
    setConfig_('Última actualización', Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'));
    SpreadsheetApp.flush();
    return;
  }
  if (!al30 || !al30d) {
    // Fuera de la rueda (fines de semana, feriados, antes de la apertura) BYMA puede no devolver
    // precios. No es un error: se dejan las hojas como estaban, con los datos del último cierre.
    console.warn('BYMA sin precios (mercado cerrado): se mantienen los datos anteriores.');
    return;
  }
  const mep = al30.precio / al30d.precio;
  setConfig_('Dólar MEP', mep);

  const ctx = {
    cfg: cfg2, hoy: hoy, liq: liq, precios: precios, p: p, mep: mep,
    ust: Number(cfg2['UST 10y (%)']), rp: Number(cfg2['Riesgo país (pbs)']),
    flujos: leerFlujos_(), lecaps: leerLecapsVF_(), base: Number(cfg2['Base TNA']) || 365
  };

  // --- Escritura
  const viejaLecaps = ss.getSheetByName('Lecaps');
  if (viejaLecaps) ss.deleteSheet(viejaLecaps);                 // la hoja Lecaps ya no se usa
  hojaInicio_(ss, ctx, conservarUltimos_(traerDatosInicio_(ctx), ctx.hoy));
  hojaRiesgoPais_(ss, ctx);
  hojaSoberanos_(ss, ctx);
  hojaCarry_(ss, ctx);
  hojaPrecios_(ss, ctx);

  configurarRecalculo_(ss);
  setConfig_('Última actualización', Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'));
  SpreadsheetApp.flush();   // escribe todo acá adentro: si Google falla al guardar, el error lo atrapa actualizarProgramado
}

function actualizarProgramado() {
  const now = new Date();
  const dow = Number(Utilities.formatDate(now, TZ, 'u'));     // 1 = lunes … 7 = domingo
  const hhmm = Number(Utilities.formatDate(now, TZ, 'HHmm'));
  if (dow > 5 || hhmm < 1100 || hhmm > 1800) return;     // 11:00–18:00
  if (leerFeriados_().has(hoyISO_())) return;
  try {
    actualizar();
  } catch (e) {
    // Corte momentáneo (BYMA o Google): la planilla queda con los datos anteriores y la próxima
    // corrida, en 15 min, la actualiza. Solo se registra; no dispara el mail de error.
    if (esErrorTransitorio_(e)) { console.warn('Corrida salteada por error transitorio: ' + e); return; }
    throw e;
  }
}

function instalarTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'actualizarProgramado')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('actualizarProgramado').timeBased().everyMinutes(15).create();
  SpreadsheetApp.getActive().toast('Trigger instalado: cada 15 min, días hábiles 11:00–18:00.');
}

/* =============================================================================
 * 2. FETCH
 * ========================================================================== */
/** POST a BYMA con hasta 3 intentos (espera 3 s y 8 s) ante cortes de red o errores 5xx. */
function fetchByma_(endpoint, body) {
  const proxy = proxyByma_();
  if (proxy) return fetchBymaProxy_(proxy, endpoint, body);
  const esperas = [3000, 8000];
  for (let i = 0; ; i++) {
    try {
      const r = UrlFetchApp.fetch(BYMA_URL + endpoint, {
        method: 'post', contentType: 'application/json', payload: JSON.stringify(body),
        muteHttpExceptions: true, validateHttpsCertificates: false
      });
      const code = r.getResponseCode();
      if (code === 200) return r.getContentText();
      if (code < 500 || i >= esperas.length) throw new Error('BYMA ' + endpoint + ' HTTP ' + code);
    } catch (e) {
      // Solo se reintenta un error 5xx de BYMA. Si no conecta ("Dirección no disponible") no se
      // reintenta: cada intento tarda ~50 s y, si es un bloqueo por exceso de pedidos, lo renueva.
      if (i >= esperas.length || !/HTTP 5\d\d/.test(String(e))) throw e;
    }
    Utilities.sleep(esperas[i]);
  }
}

/**
 * Puente a BYMA por Vercel (api/byma.js de este mismo repo). BYMA no acepta conexiones desde los
 * servidores de Google, pero sí desde Vercel. Se activa con la constante PROXY_BYMA_URL de arriba
 * (o la propiedad del script del mismo nombre). PROXY_BYMA_TOKEN, opcional, en Propiedades del
 * script si se define la variable TOKEN en Vercel.
 */
/** Marca de falla reciente: una para el puente y otra para BYMA directo, así no se pisan. */
function marcaBymaCaido_() { return proxyByma_() ? 'puente_caido' : 'byma_caido'; }

function proxyByma_() {
  const props = PropertiesService.getScriptProperties();
  const url = String(PROXY_BYMA_URL || props.getProperty('PROXY_BYMA_URL') || '').trim();
  return url ? { url: url, token: String(props.getProperty('PROXY_BYMA_TOKEN') || '').trim() } : null;
}

/** Manual: prueba el puente a BYMA y borra la marca de falla, para que la próxima corrida lo use. */
function probarPuenteByma() {
  CacheService.getScriptCache().removeAll(['byma_caido', 'puente_caido']);
  if (!proxyByma_()) { console.log('Falta completar PROXY_BYMA_URL al principio del script.'); return; }
  ['public-bonds', 'lebacs'].forEach(ep => {
    try {
      const j = JSON.parse(fetchByma_(ep, { page_size: 5000 }));
      const n = (Array.isArray(j) ? j : (j.data || [])).length;
      console.log(ep + ': OK, ' + n + ' especies');
    } catch (e) { console.log(ep + ': ' + e); }
  });
}

function fetchBymaProxy_(proxy, endpoint, body) {
  const q = endpoint === 'bnown/fichatecnica/especies/general'
    ? 'ficha=' + encodeURIComponent(body.symbol) : 'panel=' + encodeURIComponent(endpoint);
  const r = UrlFetchApp.fetch(proxy.url + '?' + q + (proxy.token ? '&token=' + encodeURIComponent(proxy.token) : ''),
    { muteHttpExceptions: true });
  const code = r.getResponseCode();
  if (code === 200) return r.getContentText();
  // Cualquier falla del puente (BYMA caído, token mal cargado) se trata como "no disponible":
  // la planilla sigue con data912 y el motivo queda en el registro de ejecución.
  throw new Error('Puente BYMA ' + endpoint + ' HTTP ' + code + ' (no disponible): ' + r.getContentText().slice(0, 200));
}

/**
 * Respaldo de precios cuando BYMA no responde: data912 (bonos y letras, liquidación 24hs).
 * Devuelve el mismo formato que traerPreciosByma_ con settlementType '2'. Precio = último (c),
 * variación = pct_change / 100.
 */
function traerPreciosData912_() {
  const out = {};
  ['arg_bonds', 'arg_notes'].forEach(ep => {
    const r = UrlFetchApp.fetch('https://data912.com/live/' + ep, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('data912 ' + ep + ' HTTP ' + r.getResponseCode());
    JSON.parse(r.getContentText()).forEach(x => {
      const c = Number(x.c) || 0;
      if (!x.symbol || !(c > 0)) return;
      out[String(x.symbol).trim() + '|2'] = { precio: c, var: (Number(x.pct_change) || 0) / 100, stale: false };
    });
  });
  if (!out['AL30|2'] || !out['AL30D|2']) throw new Error('data912 sin AL30/AL30D');
  return out;
}

/** Errores de red o de servidor que se resuelven solos en la corrida siguiente. */
function esErrorTransitorio_(e) {
  // Incluye los mensajes en inglés (corridas del activador) y en español (corridas a mano,
  // que salen en el idioma de la cuenta).
  return /Address unavailable|Dirección no disponible|unavailable|no disponible|server error|error (del|de|en el) servidor|timed out|Timeout|tiempo de espera|DNS|HTTP 5\d\d|Service invoked too many times|demasiadas veces/i.test(String(e));
}

/** Devuelve {'SIMBOLO|settlementType': {precio, var, stale}} de public-bonds + lebacs. */
function traerPreciosByma_() {
  const out = {};
  ['public-bonds', 'lebacs'].forEach(ep => {
    const j = JSON.parse(fetchByma_(ep, { page_size: 5000 }));
    const items = Array.isArray(j) ? j : (j.data || []);
    items.forEach(x => {
      if (!x.symbol) return;
      const key = x.symbol + '|' + x.settlementType;
      const trade = Number(x.trade) || 0, close = Number(x.closingPrice) || 0, prev = Number(x.previousClosingPrice) || 0;
      const precio = trade > 0 ? trade : (close > 0 ? close : prev);
      if (!(precio > 0)) return;
      const stale = !(trade > 0 || close > 0);
      const vr = stale ? 0 : (prev > 0 ? precio / prev - 1 : (Number(x.imbalance) || 0));
      if (out[key] && !out[key].stale) return;              // priorizar el que tiene operación hoy
      out[key] = { precio: precio, var: vr, stale: stale };
    });
    Utilities.sleep(300);
  });
  return out;
}

/**
 * Datos de la hoja Inicio. Cada fuente va en su propio try: si una falla, ese dato queda vacío
 * y el resto se muestra igual.
 */
function traerDatosInicio_(ctx) {
  const d = {};
  const p = ctx.p, st = ['2', '1'];
  const px = sym => p(sym, st[0]) || p(sym, st[1]);

  // MEP con el AL30 (pesos / dólar MEP). CCL con el GD30 (pesos / dólar cable): el AL30C opera
  // poco en cable y su último precio puede quedar viejo, lo que distorsiona el canje.
  const ars = px('AL30'), mep = px('AL30D');
  const gdArs = px('GD30'), gdCcl = px('GD30C');
  if (ars && mep) { d.mep = ars.precio / mep.precio; d.mepVar = (1 + ars.var) / (1 + mep.var) - 1; }
  if (gdArs && gdCcl) { d.ccl = gdArs.precio / gdCcl.precio; d.cclVar = (1 + gdArs.var) / (1 + gdCcl.var) - 1; }

  // Mayorista: A3 FOREX, dólar transferencia (UST$T). Se toma la rueda con más monto.
  try {
    const r = UrlFetchApp.fetch(A3_URL + 'mercado/datos/FOR', { muteHttpExceptions: true });
    if (r.getResponseCode() === 200) {
      const usd = JSON.parse(r.getContentText())
        .filter(x => /^UST\$T/.test(String(x.ticker).trim()) && Number(x.ultimo) > 0);
      // A3 informa el plazo en días corridos hasta la liquidación: contado = 0; "24hs" = días hasta
      // el próximo hábil (1 de lunes a jueves, 3 un viernes, 4 un viernes antes de un lunes feriado).
      // Si hay más de un registro por plazo, se prioriza el segmento Mayorista y después el de más monto.
      const diasLiq = diaNum_(ctx.liq['2']) - diaNum_(ctx.hoy);
      const orden = (a, b) => (esMayorista_(b) - esMayorista_(a)) || ((Number(b.monto) || 0) - (Number(a.monto) || 0));
      const pickCI = () => usd.filter(x => plazoNum_(x) === 0).sort(orden)[0];
      const pick24 = () => {
        const exacto = usd.filter(x => plazoNum_(x) === diasLiq).sort(orden)[0];
        if (exacto) return exacto;
        const pos = usd.filter(x => plazoNum_(x) > 0);
        const min = Math.min.apply(null, pos.map(plazoNum_));
        return pos.filter(x => plazoNum_(x) === min).sort(orden)[0];
      };
      // Variación = precio actual / último cierre del mismo plazo − 1. A3 no completa "variacion":
      // el cierre sale de cierreAnterior o, si viene vacío, del histórico de FOREX.
      const precio = x => {
        if (!x) return null;
        const ult = Number(x.ultimo);
        const cierre = Number(x.cierreAnterior) > 0 ? Number(x.cierreAnterior)
          : cierreForexA3_(String(x.ticker).trim(), plazoNum_(x) === 0, ctx.hoy);
        // VWAP del día hasta ahora = monto en pesos / volumen en dólares. Se descarta si da algo
        // lejos del último operado (más de 3%), por si A3 cambia unidades.
        const mto = Number(x.monto) || 0, cant = Number(x.volumen) || Number(x.cantidad) || 0;
        const vwap = (mto > 0 && cant > 0 && Math.abs(mto / cant / ult - 1) < 0.03) ? mto / cant : null;
        return { precio: ult, var: cierre > 0 ? ult / cierre - 1 : null, vwap: vwap };
      };
      d.mayCI = precio(pickCI());
      d.may24 = precio(pick24());
      // Referencia para brecha y distancia al techo: contado; si no operó, 24hs.
      d.mayorista = (d.mayCI || d.may24 || {}).precio || null;

      // Pase a 1 día implícito: comprar dólar mayorista CI y venderlo a 24hs.
      // Tasa directa = 24hs / CI − 1, por los días entre ambas liquidaciones (1, o 3 un viernes, o
      // más con feriados). TNA = directa × 365 / días.
      //  - Durante la rueda FOREX: con el último operado de cada punta.
      //  - Después del cierre (CIERRE_FOREX): con el VWAP del día de cada punta, porque los últimos
      //    operados pueden ser de horarios distintos y dar un pase sin sentido (hasta negativo).
      //    El VWAP sale del panel del día o, si A3 ya lo vació, del histórico de FOREX de hoy.
      const dias = diaNum_(ctx.liq['2']) - diaNum_(ctx.hoy);
      const hhmm = Number(Utilities.formatDate(new Date(), TZ, 'HHmm'));
      if (dias > 0 && hhmm < CIERRE_FOREX) {
        if (d.mayCI && d.may24) {
          const directa = d.may24.precio / d.mayCI.precio - 1;
          d.pase = { directa: directa, dias: dias, tna: directa * 365 / dias, metodo: 'último operado' };
        }
      } else if (dias > 0) {
        let vCI = d.mayCI && d.mayCI.vwap, v24 = d.may24 && d.may24.vwap;
        if (!vCI || !v24) {
          const h = vwapForexHoyA3_(ctx.hoy);
          vCI = vCI || h.ci; v24 = v24 || h.h24;
        }
        if (vCI && v24) {
          const directa = v24 / vCI - 1;
          d.pase = { directa: directa, dias: dias, tna: directa * 365 / dias, metodo: 'VWAP del día' };
        }
      }
    }
  } catch (e) { Logger.log('A3 FOREX: ' + e); }

  // BCRA: minorista (4), banda inferior (1187), banda superior (1188), TAMAR privados TNA (44).
  const bcra = id => {
    try {
      const desde = Utilities.formatDate(new Date(Date.now() - 20 * 864e5), TZ, 'yyyy-MM-dd');
      const r = UrlFetchApp.fetch(BCRA_URL + id + '?Desde=' + desde + '&Hasta=' + ctx.hoy,
        { muteHttpExceptions: true, validateHttpsCertificates: false });
      if (r.getResponseCode() !== 200) return null;
      const det = ((JSON.parse(r.getContentText()).results || [])[0] || {}).detalle || [];
      const ok = det.filter(x => String(x.fecha).slice(0, 10) <= ctx.hoy && Number(x.valor) > 0)
        .sort((a, b) => a.fecha < b.fecha ? 1 : -1)[0];
      return ok ? { valor: Number(ok.valor), fecha: String(ok.fecha).slice(0, 10) } : null;
    } catch (e) { Logger.log('BCRA ' + id + ': ' + e); return null; }
  };
  d.minorista = bcra(4);
  d.bandaPiso = bcra(1187);
  d.bandaTecho = bcra(1188);
  d.tamar = bcra(44);

  // Caución en pesos a 1 día (A3, CAARS): tasa promedio ponderada por monto del día (VWAP), del
  // histórico de A3. Se toma el día más reciente publicado (hoy si ya está, si no el anterior).
  try {
    const desde = Utilities.formatDate(new Date(Date.now() - 10 * 864e5), TZ, 'yyyy-MM-dd');
    const q = encodeURIComponent(JSON.stringify({ fechaDesde: desde, fechaHasta: ctx.hoy }));
    const r = UrlFetchApp.fetch(A3_URL + 'mercado/titulo/historicocauciones?oTitulo=' + q, { muteHttpExceptions: true });
    if (r.getResponseCode() === 200) {
      const dias = JSON.parse(r.getContentText()).filter(x => (x.details || []).length)
        .sort((a, b) => a.fecha < b.fecha ? 1 : -1);
      for (const dia of dias) {
        // Caución a 1 día hábil = el plazo más corto del día (001, o 003/004 un viernes o antes de un feriado).
        const c = plazoMasCorto_(dia.details.filter(x => /^CAARS/.test(String(x.ticker).trim()) &&
          (Number(x.tasaPP) > 0 || Number(x.ultimaTasa) > 0)));
        if (c) {
          d.caucion = { pp: Number(c.tasaPP) > 0 ? Number(c.tasaPP) / 100 : null,
                        ultima: Number(c.ultimaTasa) > 0 ? Number(c.ultimaTasa) / 100 : null,
                        fecha: String(dia.fecha).slice(0, 10) };
          break;
        }
      }
    }
  } catch (e) { Logger.log('A3 cauciones: ' + e); }

  // REPO a 1 día (A3, rueda REPO en pesos). A3 lo publica en su histórico: se toma el día más
  // reciente disponible (el de hoy si ya está, si no el cierre anterior).
  try {
    const desde = Utilities.formatDate(new Date(Date.now() - 10 * 864e5), TZ, 'yyyy-MM-dd');
    const q = encodeURIComponent(JSON.stringify({ fechaDesde: desde, fechaHasta: ctx.hoy }));
    const r = UrlFetchApp.fetch(A3_URL + 'mercado/titulo/historicorepo?oTitulo=' + q, { muteHttpExceptions: true });
    if (r.getResponseCode() === 200) {
      const dias = JSON.parse(r.getContentText()).filter(x => (x.details || []).length)
        .sort((a, b) => a.fecha < b.fecha ? 1 : -1);
      for (const dia of dias) {
        const rp = plazoMasCorto_(dia.details.filter(x => String(x.rueda).trim() === 'REPO' && String(x.moneda).trim() === '$' &&
          (Number(x.ultimaTasa) > 0 || Number(x.tasaPP) > 0)));
        if (rp) {
          d.repo = { pp: Number(rp.tasaPP) > 0 ? Number(rp.tasaPP) / 100 : null,
                     ultima: Number(rp.ultimaTasa) > 0 ? Number(rp.ultimaTasa) / 100 : null,
                     fecha: String(dia.fecha).slice(0, 10) };
          break;
        }
      }
    }
  } catch (e) { Logger.log('A3 REPO: ' + e); }

  return d;
}

/**
 * Al cierre A3 vacía sus paneles: el dólar a 24hs o el contado pueden venir sin precio, y el
 * histórico de caución/REPO puede devolver el día anterior. Para no pisar un dato bueno con uno
 * vacío o más viejo, se guarda el último valor válido de cada dato y se reusa:
 *   - dólar contado, 24hs y pase: si hoy ya se tuvo un valor y ahora viene vacío.
 *   - caución y REPO: si el guardado es de una fecha más reciente que el que llegó.
 */
function conservarUltimos_(d, hoy) {
  const props = PropertiesService.getScriptProperties();
  let prev = {};
  try { prev = JSON.parse(props.getProperty('inicio_ultimos') || '{}'); } catch (e) { prev = {}; }
  ['mayCI', 'may24', 'pase'].forEach(k => {
    if (d[k]) d[k].dia = hoy;
    else if (prev[k] && prev[k].dia === hoy) d[k] = prev[k];
  });
  ['caucion', 'repo'].forEach(k => {
    if (prev[k] && (!d[k] || prev[k].fecha > d[k].fecha)) d[k] = prev[k];
  });
  // MEP y CCL (BYMA): si no llegan (BYMA caído), se muestra el último valor conocido con su fecha.
  [['mep', 'mepVar'], ['ccl', 'cclVar']].forEach(([k, kv]) => {
    if (d[k]) d[k + 'Guardado'] = { v: d[k], var: d[kv], fecha: hoy };
    else if (prev[k + 'Guardado']) { d[k] = prev[k + 'Guardado'].v; d[kv] = null; d[k + 'Viejo'] = prev[k + 'Guardado'].fecha; d[k + 'Guardado'] = prev[k + 'Guardado']; }
  });
  d.mayorista = (d.mayCI || d.may24 || {}).precio || d.mayorista || null;
  try {
    props.setProperty('inicio_ultimos', JSON.stringify({ mayCI: d.mayCI, may24: d.may24, pase: d.pase, caucion: d.caucion, repo: d.repo,
      mepGuardado: d.mepGuardado, cclGuardado: d.cclGuardado }));
  } catch (e) { Logger.log('Guardar últimos: ' + e); }
  return d;
}

/** Plazo de un registro de A3 en días corridos ('000' → 0, '001' → 1, '4' → 4). */
function plazoNum_(x) { const n = Number(String(x.plazo).trim()); return isNaN(n) ? -1 : n; }

function esMayorista_(x) { return /mayorista/i.test(String(x.segmento || '')) ? 1 : 0; }

/** De una lista de registros de A3, el de plazo positivo más corto (1 día hábil). */
function plazoMasCorto_(lista) {
  return lista.filter(x => plazoNum_(x) > 0)
    .sort((a, b) => (plazoNum_(a) - plazoNum_(b)) || ((Number(b.monto) || 0) - (Number(a.monto) || 0)))[0] || null;
}

/** VWAP de hoy del UST$T desde el histórico de FOREX de A3 (monto / volumen): {ci, h24}. */
function vwapForexHoyA3_(hoy) {
  const out = {};
  try {
    const q = encodeURIComponent(JSON.stringify({ fechaDesde: hoy, fechaHasta: hoy }));
    const r = UrlFetchApp.fetch(A3_URL + 'mercado/titulo/historicoforex?oTitulo=' + q, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return out;
    JSON.parse(r.getContentText()).filter(x => String(x.fecha).slice(0, 10) === hoy).forEach(dia => {
      const usd = (dia.details || []).filter(y => /^UST\$T/.test(String(y.ticker).trim()));
      const vw = y => {
        if (!y) return null;
        const mto = Number(y.monto) || 0, vol = Number(y.volumen) || 0;
        const ult = Number(y.ultimo) || Number(y.precioCierre) || 0;
        return (mto > 0 && vol > 0 && (!ult || Math.abs(mto / vol / ult - 1) < 0.03)) ? mto / vol : null;
      };
      const ci = usd.filter(y => plazoNum_(y) === 0)
        .sort((a, b) => (esMayorista_(b) - esMayorista_(a)) || ((Number(b.monto) || 0) - (Number(a.monto) || 0)))[0];
      out.ci = vw(ci);
      out.h24 = vw(plazoMasCorto_(usd));
    });
  } catch (e) { Logger.log('A3 VWAP FOREX: ' + e); }
  return out;
}

/** Último cierre de un ticker FOREX de A3 de un día anterior a hoy: contado, o el plazo 24hs de ese día. */
function cierreForexA3_(ticker, contado, hoy) {
  try {
    const desde = Utilities.formatDate(new Date(Date.now() - 10 * 864e5), TZ, 'yyyy-MM-dd');
    const q = encodeURIComponent(JSON.stringify({ fechaDesde: desde, fechaHasta: hoy }));
    const r = UrlFetchApp.fetch(A3_URL + 'mercado/titulo/historicoforex?oTitulo=' + q, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    const dias = JSON.parse(r.getContentText()).filter(x => String(x.fecha).slice(0, 10) < hoy)
      .sort((a, b) => a.fecha < b.fecha ? 1 : -1);
    for (const dia of dias) {
      const del = (dia.details || []).filter(y => String(y.ticker).trim() === ticker);
      const x = contado ? del.filter(y => plazoNum_(y) === 0)
        .sort((a, b) => (esMayorista_(b) - esMayorista_(a)) || ((Number(b.monto) || 0) - (Number(a.monto) || 0)))[0]
        : plazoMasCorto_(del);
      const c = x ? (Number(x.precioCierre) || Number(x.ultimo) || 0) : 0;
      if (c > 0) return c;
    }
  } catch (e) { Logger.log('A3 cierre FOREX: ' + e); }
  return null;
}

/** {TICKER: [{fecha, renta, amort, total}]} desde A3 (letra H = hard dollar). */
function traerFlujosA3_() {
  const out = {};
  try {
    const r = UrlFetchApp.fetch(A3_URL + 'emisiones/flujofondoscotiz/H', { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return out;
    JSON.parse(r.getContentText()).forEach(b => {
      const tk = String(b.especie).trim();
      out[tk] = (b.detalle || []).map(d => ({
        fecha: String(d.fechaPago).slice(0, 10),
        renta: Number(d.renta) || 0, amort: Number(d.amortizacion) || 0,
        total: Number(d.cashFlow) || ((Number(d.renta) || 0) + (Number(d.amortizacion) || 0))
      }));
    });
  } catch (e) { Logger.log('A3 flujos: ' + e); }
  return out;
}

function traerUST10y_() {
  try {
    const desde = Utilities.formatDate(new Date(Date.now() - 30 * 864e5), TZ, 'yyyy-MM-dd');
    const r = UrlFetchApp.fetch('https://fred.stlouisfed.org/graph/fredgraph.csv?id=DGS10&cosd=' + desde, { muteHttpExceptions: true });
    const vals = r.getContentText().trim().split('\n').slice(1)
      .map(l => l.split(',')[1]).filter(v => v && v !== '.' && !isNaN(Number(v)));
    return vals.length ? Number(vals[vals.length - 1]) : null;
  } catch (e) { return null; }
}

function traerRiesgoPais_() {
  try {
    const r = UrlFetchApp.fetch('https://api.argentinadatos.com/v1/finanzas/indices/riesgo-pais/ultimo', { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    const v = Number(JSON.parse(r.getContentText()).valor);
    return v > 0 ? v : null;
  } catch (e) { return null; }
}

/* =============================================================================
 * 3. CÁLCULO (funciones puras → se portan tal cual a JS en el backend)
 * ========================================================================== */
function amortIguales_(desde, n, pct) {
  const p = pct || 100 / n, out = [];
  for (let i = 0; i < n; i++) out.push([sumarMeses_(desde, 6 * i), p]);
  return out;
}

/** Genera flujos por 100 VN original a partir de cronograma de amortización y step-up. */
function flujosDesdeTerminos_(t) {
  const ultimo = t.amort[t.amort.length - 1][0];
  const out = [];
  let prev = '2020-09-04', d = '2021-01-09', residual = 100;
  while (d <= ultimo) {
    const tasa = t.cupon.filter(s => s[0] <= prev).slice(-1)[0][1];
    const renta = residual * tasa / 100 / 2;
    const am = t.amort.filter(a => a[0] === d).reduce((s, a) => s + a[1], 0);
    out.push({ fecha: d, renta: round_(renta, 6), amort: am, total: round_(renta + am, 6) });
    residual -= am; prev = d; d = sumarMeses_(d, 6);
  }
  return out;
}

function yf_(a, b) { return (diaNum_(b) - diaNum_(a)) / 365; }

/** Valor presente (efectiva anual, ACT/365) de los flujos posteriores a `desde`. */
function pv_(flujos, desde, y) {
  return flujos.filter(f => f.fecha > desde)
    .reduce((s, f) => s + f.total / Math.pow(1 + y, yf_(desde, f.fecha)), 0);
}

/** TIR efectiva anual por bisección. Precio sucio (así cotiza BYMA). */
function tir_(flujos, liq, precio) {
  const fut = flujos.filter(f => f.fecha > liq);
  if (!fut.length || !(precio > 0)) return null;
  let lo = -0.5, hi = 5;
  for (let i = 0; i < 200; i++) {
    const mid = (lo + hi) / 2;
    if (pv_(fut, liq, mid) > precio) lo = mid; else hi = mid;
  }
  return (lo + hi) / 2;
}

/** Retorno de comprar hoy y vender en H a TIR y (incluye flujos cobrados hasta H, sin reinversión). */
function retornoHorizonte_(flujos, liq, precio, H, y) {
  if (H <= liq || !(precio > 0)) return null;
  const cobrado = flujos.filter(f => f.fecha > liq && f.fecha <= H).reduce((s, f) => s + f.total, 0);
  return (pv_(flujos, H, y) + cobrado) / precio - 1;
}

/** Filas de LECAPs/BONCAPs para una liquidación ('1' CI, '2' 24hs). */
function calcLecaps_(ctx, st) {
  const liq = ctx.liq[st], rows = [];
  ctx.lecaps.forEach(l => {
    const px = ctx.p(l.ticker, st);
    if (!px) return;
    const dias = diaNum_(l.venc) - diaNum_(liq);
    if (dias <= 0) return;
    const r = { ticker: l.ticker, tipo: l.tipo, precio: px.precio, var: px.var, stale: px.stale, venc: l.venc, dias: dias };
    if (l.tipo === 'CUPON') {
      const fl = ctx.flujos[l.ticker];
      const t = fl ? tir_(fl, liq, px.precio) : null;
      r.rend = t; r.tna = null; r.tem = t === null ? null : Math.pow(1 + t, 30 / 365) - 1; r.fxbe = null;
    } else {
      if (!(l.vf > 0)) return;
      r.rend = l.vf / px.precio - 1;
      r.tna = r.rend * ctx.base / dias;
      r.tem = Math.pow(1 + r.rend, 30 / dias) - 1;
      r.fxbe = ctx.mep * (1 + r.rend);
    }
    rows.push(r);
  });
  return rows.sort((a, b) => a.venc < b.venc ? -1 : 1);
}

function escenariosRP_(ctx) {
  const list = lista_(ctx.cfg['Escenarios RP (pbs)']).map(Number).filter(n => !isNaN(n));
  const out = list.filter((n, i) => list.indexOf(n) === i).map(n => ({ pbs: n, label: n + ' pbs', actual: n === ctx.rp }));
  if (ctx.rp > 0 && list.indexOf(ctx.rp) < 0) out.push({ pbs: ctx.rp, label: Math.round(ctx.rp) + ' pbs', actual: true });
  out.forEach(e => { if (e.actual) e.label += ' (actual)'; });
  return out.sort((a, b) => a.pbs - b.pbs);
}

/* =============================================================================
 * 4. ESCRITURA
 * ========================================================================== */
/** Hoja "Inicio": resumen de dólar, banda cambiaria, tasas en pesos y riesgo. */
function hojaInicio_(ss, ctx, d) {
  let sh = ss.getSheetByName('Inicio');
  if (!sh) { sh = ss.insertSheet('Inicio', 0); }
  sh.getRange(1, 1, 60, 8).breakApart().clear(); sh.clearConditionalFormatRules();

  const v = x => (x === undefined || x === null || isNaN(x)) ? '' : x;
  const val = o => o ? o.valor : null;
  const fBCRA = o => o ? 'BCRA · ' + fmt_(o.fecha) : 'BCRA';
  const brecha = d.mep && d.mayorista ? d.mep / d.mayorista - 1 : null;
  const canje = d.ccl && d.mep ? d.ccl / d.mep - 1 : null;
  const aTecho = d.mayorista && d.bandaTecho ? d.mayorista / d.bandaTecho.valor - 1 : null;
  const faltaPase = !d.mayCI && !d.may24 ? 'A3 · sin operaciones hoy' : (!d.mayCI ? 'A3 · sin contado hoy' : 'A3 · sin 24hs hoy');

  // [concepto, valor, var. día, fuente, formato]
  const bloques = [
    ['DÓLAR', [
      ['Oficial mayorista · contado (CI)', d.mayCI ? d.mayCI.precio : null, d.mayCI ? d.mayCI.var : null, d.mayCI ? 'A3 · UST/ART' : 'A3 · sin contado hoy', '$ #,##0.00'],
      ['Oficial mayorista · 24hs', d.may24 ? d.may24.precio : null, d.may24 ? d.may24.var : null, d.may24 ? 'A3 · UST/ART' : 'A3 · sin 24hs hoy', '$ #,##0.00'],
      ['Oficial minorista', val(d.minorista), null, fBCRA(d.minorista), '$ #,##0.00'],
      ['Dólar MEP', d.mep, d.mepVar, d.mepViejo ? 'Último dato · ' + fmt_(d.mepViejo) : FUENTE_PRECIOS + ' · AL30', '$ #,##0.00'],
      ['Dólar CCL', d.ccl, d.cclVar, d.cclViejo ? 'Último dato · ' + fmt_(d.cclViejo) : FUENTE_PRECIOS + ' · GD30', '$ #,##0.00'],
      ['Brecha MEP vs. oficial', brecha, null, d.mepViejo ? 'Calculado · MEP del ' + fmt_(d.mepViejo) : 'Calculado' + (d.mayCI ? ' (contado)' : ' (24hs)'), '0.00%'],
      ['Canje CCL vs. MEP', canje, null, d.mepViejo || d.cclViejo ? 'Calculado · dato del ' + fmt_(d.mepViejo || d.cclViejo) : 'Calculado', '0.00%']
    ]],
    ['BANDA CAMBIARIA', [
      ['Piso', val(d.bandaPiso), null, fBCRA(d.bandaPiso), '$ #,##0.00'],
      ['Techo', val(d.bandaTecho), null, fBCRA(d.bandaTecho), '$ #,##0.00'],
      ['Oficial vs. techo', aTecho, null, 'Calculado' + (d.mayCI ? ' (contado)' : ' (24hs)'), '0.00%']
    ]],
    ['TASAS EN PESOS', [
      ['Caución 1 día · última tasa (TNA)', d.caucion ? d.caucion.ultima : null, null, d.caucion ? 'A3 · ' + fmt_(d.caucion.fecha) : 'A3', '0.00%'],
      ['Caución 1 día · promedio ponderado (TNA)', d.caucion ? d.caucion.pp : null, null, d.caucion ? 'A3 · ' + fmt_(d.caucion.fecha) : 'A3', '0.00%'],
      ['Pase mayorista CI a 24hs' + (d.pase ? ' (' + d.pase.dias + (d.pase.dias === 1 ? ' día' : ' días') + ')' : '') + ' · directa', d.pase ? d.pase.directa : null, null, d.pase ? 'A3 · ' + (d.pase.metodo || 'calculado') : faltaPase, '0.000%'],
      ['Pase mayorista CI a 24hs (TNA)', d.pase ? d.pase.tna : null, null, d.pase ? 'A3 · ' + (d.pase.metodo || 'calculado') : faltaPase, '0.00%'],
      ['REPO 1 día · última tasa (TNA)', d.repo ? d.repo.ultima : null, null, d.repo ? 'A3 · ' + fmt_(d.repo.fecha) : 'A3', '0.00%'],
      ['REPO 1 día · promedio ponderado (TNA)', d.repo ? d.repo.pp : null, null, d.repo ? 'A3 · ' + fmt_(d.repo.fecha) : 'A3', '0.00%'],
      ['TAMAR bancos privados (TNA)', d.tamar ? d.tamar.valor / 100 : null, null, fBCRA(d.tamar), '0.00%']
    ]],
    ['RIESGO', [
      ['Riesgo país', ctx.rp > 0 ? ctx.rp : null, null, 'ArgentinaDatos', '0 "pbs"'],
      ['Tasa 10 años EE.UU.', ctx.ust > 0 ? ctx.ust / 100 : null, null, 'FRED', '0.00%']
    ]]
  ];

  let r = 1;
  bloques.forEach(b => {
    sh.getRange(r, 1, 1, 4).merge().setValue(b[0]);
    estiloHeader_(sh.getRange(r, 1, 1, 4));
    sh.getRange(r + 1, 1, 1, 4).setValues([['Concepto', 'Valor', 'Var. día', 'Fuente']]);
    estiloHeader_(sh.getRange(r + 1, 1, 1, 4), C.sub);
    b[1].forEach((f, i) => {
      const row = r + 2 + i;
      sh.getRange(row, 1, 1, 4).setValues([[f[0], v(f[1]), f[2] === null || f[2] === undefined ? '' : f[2], f[3]]]);
      sh.getRange(row, 2).setNumberFormat(f[4]).setFontWeight('bold');
      sh.getRange(row, 3).setNumberFormat('+0.00%;-0.00%;0.00%');
    });
    const n = b[1].length;
    sh.getRange(r + 2, 2, n, 3).setHorizontalAlignment('center');
    const varRg = sh.getRange(r + 2, 3, n, 1);
    sh.setConditionalFormatRules(sh.getConditionalFormatRules().concat([
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor('#1E8E3E').setRanges([varRg]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor('#D93025').setRanges([varRg]).build()
    ]));
    bordes_(sh.getRange(r, 1, n + 2, 4));
    r += n + 3;
  });

  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 120); sh.setColumnWidth(3, 90); sh.setColumnWidth(4, 150);
  sh.setColumnWidth(6, 110);
  bloqueEstado_(sh, 1, 6);
}

/**
 * Hoja "Riesgo País": tablas GD (ley NY) y AL (ley AR) con escenarios de riesgo país,
 * a los próximos dos cierres de semestre (30/06 y 31/12). Un bloque por fecha, uno debajo del otro.
 *
 * Criterio: cada escenario desplaza la TIR de CADA bono en la misma magnitud que cambia el
 * riesgo país:  TIR salida = TIR actual del bono + (RP escenario − RP actual).
 * Así la columna "actual" es puro devengamiento y se respeta la pendiente de la curva
 * y el spread de ley (cada bono parte de su propia TIR).
 */
function hojaRiesgoPais_(ss, ctx) {
  const sh = hoja_(ss, 'Riesgo País');
  sh.getDataRange().breakApart(); sh.clear(); sh.clearConditionalFormatRules();
  const rules = [];
  const st = stBonos_(ctx), liq = ctx.liq[st];
  if (!(ctx.rp > 0)) {
    sh.getRange(1, 1).setValue('Falta el riesgo país actual: cargalo en Config ("Riesgo país (pbs)").');
    return;
  }
  const esc = escenariosRP_(ctx);
  const deltas = esc.map(e => (e.pbs - ctx.rp) / 10000);
  const W = esc.length + 2;                                   // Ticker + TIR actual + escenarios
  let r0 = 1;

  proximosSemestres_(liq, 2).forEach(H => {
    let alto = 0;
    [['Tickers GD', 'Ley NY'], ['Tickers AL', 'Ley AR']].forEach((t, k) => {
      const c0 = 1 + k * (W + 1);
      const tks = lista_(ctx.cfg[t[0]]);
      sh.getRange(r0, c0, 1, W).merge().setValue('RETORNO AL ' + fmt_(H) + ' — ' + t[1]);
      estiloHeader_(sh.getRange(r0, c0, 1, W));
      const filas = [['Riesgo País', 'TIR actual'].concat(esc.map(e => e.label))];
      tks.forEach(tk => {
        const px = ctx.p(tk + 'D', st), fl = ctx.flujos[tk];
        if (!fl || !px) { filas.push([tk, fl ? 'sin precio' : 'sin flujos'].concat(esc.map(() => ''))); return; }
        const t0 = tir_(fl, liq, px.precio);
        filas.push([tk, nz_(t0)].concat(deltas.map(d => t0 === null ? '' : nz_(retornoHorizonte_(fl, liq, px.precio, H, t0 + d)))));
      });
      sh.getRange(r0 + 1, c0, filas.length, W).setValues(filas).setHorizontalAlignment('center');
      estiloHeader_(sh.getRange(r0 + 1, c0, 1, W), C.sub);
      sh.getRange(r0 + 2, c0 + 1, tks.length, 1).setNumberFormat('0.00%').setFontWeight('bold');
      sh.getRange(r0 + 2, c0 + 2, tks.length, esc.length).setNumberFormat('0.00%');
      pintar_(sh.getRange(r0 + 2, c0 + 2, tks.length, esc.length));
      bordes_(sh.getRange(r0, c0, filas.length + 1, W));
      alto = Math.max(alto, filas.length + 1);
    });
    r0 += alto + 2;
  });
  sh.getRange(r0 - 1, 1).setValue('Rendimientos en USD.')
    .setFontStyle('italic');

  const cRef = 2 * (W + 1) + 1;
  sh.getRange(2, cRef, 3, 2).setValues([
    ['Tasa 10y USA', ctx.ust / 100], ['Riesgo País', ctx.rp],
    ['Liquidación', st === '1' ? 'CI' : '24hs']
  ]);
  sh.getRange(2, cRef + 1).setNumberFormat('0.00%');
  sh.getRange(3, cRef + 1).setNumberFormat('0 "pbs"');
  estiloHeader_(sh.getRange(2, cRef, 3, 1), C.sub);
  sh.getRange(2, cRef + 1, 3, 1).setHorizontalAlignment('center');
  bordes_(sh.getRange(2, cRef, 3, 2));

  sh.setConditionalFormatRules(rules);
  sh.setColumnWidths(1, cRef + 1, 90);
  const iAct = esc.findIndex(e => e.actual);                 // columna del riesgo país actual, más ancha
  if (iAct >= 0) [0, 1].forEach(k => sh.setColumnWidth(1 + k * (W + 1) + 2 + iAct, 130));
  sh.setColumnWidth(cRef, 110);
  bloqueEstado_(sh, 5, cRef);
}

/** Hoja "Soberanos": matriz de TIR de salida a los próximos dos cierres de semestre (30/06 y 31/12). */
function hojaSoberanos_(ss, ctx) {
  const sh = hoja_(ss, 'Soberanos');
  sh.getDataRange().breakApart().clearNote(); sh.clear(); sh.clearConditionalFormatRules();
  const rules = [];
  let r = 1;
  proximosSemestres_(ctx.liq[stBonos_(ctx)], 2).forEach(H => {
    r = matrizTirSalida_(sh, ctx, r, H, rules) + 2;
  });
  sh.getRange(r - 1, 1).setValue('Rendimientos en USD, incluyen cupones y amortizaciones cobrados (sin reinversión).')
    .setFontStyle('italic');
  sh.setConditionalFormatRules(rules);
  const nG = lista_(ctx.cfg['Grilla TIR salida (%)']).length;
  sh.setColumnWidths(1, 3 + nG, 90);
  sh.setColumnWidth(3 + nG + 2, 110);
  bloqueEstado_(sh, 1, 3 + nG + 2);
}

/** Escribe una matriz desde la fila r0 y devuelve la última fila usada. */
function matrizTirSalida_(sh, ctx, r0, H, rules) {
  const st = stBonos_(ctx), liq = ctx.liq[st];
  const grid = lista_(ctx.cfg['Grilla TIR salida (%)']).map(num_).map(v => v / 100);
  const tks = lista_(ctx.cfg['Tickers matriz']);
  const W2 = 3 + grid.length;
  sh.getRange(r0, 4, 1, grid.length).merge().setValue('TIR AL ' + fmt_(H));
  estiloHeader_(sh.getRange(r0, 4, 1, grid.length));
  const filas = [['Ticker', 'Vencimiento', 'TIR Actual'].concat(grid)];
  const stale = [];
  tks.forEach(tk => {
    const px = ctx.p(tk + 'D', st), fl = ctx.flujos[tk];
    if (!fl) { filas.push([tk, '', 'sin flujos'].concat(grid.map(() => ''))); return; }
    const venc = fecha_(fl[fl.length - 1].fecha);
    if (!px) { filas.push([tk + 'D', venc, 'sin precio'].concat(grid.map(() => ''))); return; }
    if (px.stale) stale.push(filas.length);
    filas.push([tk + 'D', venc, nz_(tir_(fl, liq, px.precio))]
      .concat(grid.map(y => nz_(retornoHorizonte_(fl, liq, px.precio, H, y)))));
  });
  sh.getRange(r0 + 1, 1, filas.length, W2).setValues(filas).setHorizontalAlignment('center');
  estiloHeader_(sh.getRange(r0 + 1, 1, 1, W2), C.sub);
  sh.getRange(r0 + 1, 4, 1, grid.length).setNumberFormat('0.00%');
  sh.getRange(r0 + 2, 2, tks.length, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(r0 + 2, 3, tks.length, 1).setNumberFormat('0.00%').setFontWeight('bold');
  sh.getRange(r0 + 2, 4, tks.length, grid.length).setNumberFormat('0.00%');
  pintar_(sh.getRange(r0 + 2, 4, tks.length, grid.length));
  bordes_(sh.getRange(r0, 4, 1, grid.length));
  bordes_(sh.getRange(r0 + 1, 1, tks.length + 1, W2));
  return r0 + 1 + tks.length;
}

function stBonos_(ctx) { return String(ctx.cfg['Liquidación bonos USD']).toUpperCase() === 'CI' ? '1' : '2'; }

/** Próximos n cierres de semestre (30/06 y 31/12) posteriores a la fecha dada (la de liquidación). */
function proximosSemestres_(hoy, n) {
  const y = Number(hoy.slice(0, 4)), out = [];
  for (let k = 0; out.length < n; k++) {
    [(y + k) + '-06-30', (y + k) + '-12-31'].forEach(d => { if (d > hoy && out.length < n) out.push(d); });
  }
  return out;
}

function hojaCarry_(ss, ctx) {
  const sh = hoja_(ss, 'Carry');
  sh.getRange(1, 1, 60, 26).breakApart().clear(); sh.clearConditionalFormatRules();
  const grid = lista_(ctx.cfg['Grilla dólar']).map(num_).filter((v, i, a) => !isNaN(v) && a.indexOf(v) === i).sort((a, b) => a - b);
  const rows = calcLecaps_(ctx, '2').filter(x => x.tipo !== 'CUPON');

  sh.getRange(1, 1, 1, 2).setValues([['Dólar MEP', ctx.mep]]);
  estiloHeader_(sh.getRange(1, 1));
  sh.getRange(1, 2).setNumberFormat('$ #,##0.00').setFontWeight('bold');

  const head = ['Vencimiento', 'Ticker', 'Rend. al vto (24hs)'].concat(grid).concat(['Fx BE']);
  sh.getRange(3, 1, 1, head.length).setValues([head]);
  estiloHeader_(sh.getRange(3, 1, 1, head.length));
  sh.getRange(3, 4, 1, grid.length).setNumberFormat('$ #,##0');

  if (rows.length) {
    const vals = rows.map(x => [fecha_(x.venc), x.ticker, x.rend]
      .concat(grid.map(fx => (1 + x.rend) * ctx.mep / fx - 1)).concat([x.fxbe]));
    sh.getRange(4, 1, vals.length, head.length).setValues(vals).setHorizontalAlignment('center');
    sh.getRange(4, 1, vals.length, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(4, 3, vals.length, 1 + grid.length).setNumberFormat('0.00%');
    sh.getRange(4, 3, vals.length, 1).setFontWeight('bold');
    sh.getRange(4, head.length, vals.length, 1).setNumberFormat('$ #,##0.00').setFontWeight('bold');
    pintar_(sh.getRange(4, 4, vals.length, grid.length));
  }
  bordes_(sh.getRange(1, 1, 1, 2));
  bordes_(sh.getRange(3, 1, rows.length + 1, head.length));
  sh.setColumnWidth(head.length + 2, 110);
  bloqueEstado_(sh, 1, head.length + 2);

  sh.getCharts().forEach(c => sh.removeChart(c));          // el gráfico de carry ya no se usa
}

function hojaPrecios_(ss, ctx) {
  const sh = hoja_(ss, 'Precios');
  const tks = []
    .concat(lista_(ctx.cfg['Tickers GD']), lista_(ctx.cfg['Tickers AL']), lista_(ctx.cfg['Tickers matriz'])).map(t => t + 'D')
    .concat(['AL30', 'AL30D', 'AL30C', 'GD30', 'GD30C'], ctx.lecaps.map(l => l.ticker));
  const uniq = tks.filter((t, i) => tks.indexOf(t) === i);
  const out = [['Símbolo', 'Liquidación', 'Precio', 'Variación', 'Estado']];
  uniq.forEach(t => ['1', '2'].forEach(st => {
    const px = ctx.p(t, st);
    out.push([t, st === '1' ? 'CI' : '24hs', px ? px.precio : '', px ? px.var : '', px ? 'ok' : 'sin dato']);
  }));
  sh.clear();
  sh.getRange(1, 1, out.length, 5).setValues(out);
  sh.getRange(2, 4, out.length - 1, 1).setNumberFormat('0.00%');
  estiloHeader_(sh.getRange(1, 1, 1, 5));
  sh.setFrozenRows(1);
}

/* =============================================================================
 * 5. LECTURA DE HOJAS DE SOPORTE
 * ========================================================================== */
function leerConfig_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Config');
  if (!sh) throw new Error('Falta la hoja Config: corré configurarInicial().');
  const out = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) out[r[0]] = r[1]; });
  return out;
}

function setConfig_(key, val) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Config');
  const keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]);
  const i = keys.indexOf(key);
  if (i >= 0) sh.getRange(i + 1, 2).setValue(val);
}

function leerFeriados_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Feriados');
  const s = new Set();
  if (!sh || sh.getLastRow() < 2) return s;
  sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(r => { if (r[0]) s.add(iso_(r[0])); });
  return s;
}

function leerFlujos_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Flujos');
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(r => {
    if (!r[0] || !r[1]) return;
    const tk = String(r[0]).trim();
    (out[tk] = out[tk] || []).push({ fecha: iso_(r[1]), renta: Number(r[2]) || 0, amort: Number(r[3]) || 0, total: Number(r[4]) || 0 });
  });
  Object.keys(out).forEach(k => out[k].sort((a, b) => a.fecha < b.fecha ? -1 : 1));
  return out;
}

function leerLecapsVF_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Lecaps_VF');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues()
    .filter(r => r[0] && r[1])
    .map(r => {
      const venc = iso_(r[1]), tem = Number(r[6]) || 0;
      const vf = (r[5] && tem > 0) ? vfLecap_(iso_(r[5]), venc, tem) : (Number(r[2]) || 0);
      return { ticker: String(r[0]).trim(), venc: venc, vf: vf, tipo: String(r[3] || 'LECAP').trim().toUpperCase() };
    });
}

/** VF de LECAP/BONCAP por 100 VN: 100 × (1+TEM)^n, n = meses enteros desde emisión + días restantes/30. */
function vfLecap_(emision, venc, temPct) {
  let k = 0;
  while (sumarMeses_(emision, k + 1) <= venc) k++;
  const n = k + (diaNum_(venc) - diaNum_(sumarMeses_(emision, k))) / 30;
  return 100 * Math.pow(1 + temPct / 100, n);
}

/* =============================================================================
 * 6. UTILIDADES
 * ========================================================================== */
function hoja_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }

function estiloHeader_(rg, bg) {
  rg.setBackground(bg || C.header).setFontColor(C.headerTxt).setFontWeight('bold').setHorizontalAlignment('center');
}

/**
 * Zona horaria argentina (para NOW()) y recálculo cada minuto (para que "Mercado abierto/cerrado"
 * cambie a horario). Va por la API de Sheets; si falla, no corta la actualización.
 */
function configurarRecalculo_(ss) {
  try {
    if (ss.getSpreadsheetTimeZone() !== TZ) ss.setSpreadsheetTimeZone(TZ);
    Sheets.Spreadsheets.batchUpdate({ requests: [{ updateSpreadsheetProperties: {
      properties: { autoRecalc: 'MINUTE' }, fields: 'autoRecalc' } }] }, ss.getId());
  } catch (e) { Logger.log('Recálculo por minuto: ' + e); }
}

/**
 * Bloque de 2×2: Fuente (BYMA · demora 20 min) y estado del mercado. El estado es una fórmula
 * con NOW(), así cambia sola aunque el script no corra (rueda BYMA 11:00–17:00, días hábiles
 * sin feriados de la hoja Feriados).
 */
function bloqueEstado_(sh, row, col) {
  sh.getRange(row, col, 2, 2).setValues([['Fuente', FUENTE_PRECIOS === 'BYMA' ? 'BYMA · demora 20 min' : 'data912'], ['Mercado', '']]);
  const cel = sh.getRange(row + 1, col + 1);
  cel.setFormula('=IF(AND(WEEKDAY(NOW(),2)<=5,SUMPRODUCT(--(INT(Feriados!A2:A300)=INT(NOW())))=0,' +
    'MOD(NOW(),1)>=TIME(11,0,0),MOD(NOW(),1)<TIME(17,0,0)),"Mercado abierto","Mercado cerrado")');
  estiloHeader_(sh.getRange(row, col, 2, 1), C.sub);
  sh.getRange(row, col + 1, 2, 1).setHorizontalAlignment('center').setFontWeight('bold');
  bordes_(sh.getRange(row, col, 2, 2));
  sh.setColumnWidth(col + 1, 175);
  sh.setConditionalFormatRules(sh.getConditionalFormatRules().concat([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Mercado abierto').setFontColor('#1E8E3E').setRanges([cel]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Mercado cerrado').setFontColor('#D93025').setRanges([cel]).build()
  ]));
}

/** Todos los bordes (finos, negros) a cada celda del rango. */
function bordes_(rg) {
  rg.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
}

/**
 * Colorea por valor: verde si > 0, rojo si < 0, más intenso cuanto más grande en relación al
 * máximo/mínimo del rango. Escala con raíz cuadrada y piso del 30% para que hasta un valor chico
 * se note de qué lado está.
 */
function pintar_(rg) {
  const vals = rg.getValues();
  let maxP = 0, minN = 0;
  vals.forEach(r => r.forEach(v => { if (typeof v === 'number') { maxP = Math.max(maxP, v); minN = Math.min(minN, v); } }));
  rg.setBackgrounds(vals.map(r => r.map(v => {
    if (typeof v !== 'number' || v === 0) return '#FFFFFF';
    const t = v > 0 ? Math.sqrt(v / maxP) : Math.sqrt(v / minN);
    return mezcla_('#FFFFFF', v > 0 ? C.verdeFuerte : C.rojoFuerte, 0.30 + 0.70 * t);
  })));
}

function mezcla_(c1, c2, k) {
  const h = c => [1, 3, 5].map(i => parseInt(c.substr(i, 2), 16));
  const a = h(c1), b = h(c2);
  return '#' + a.map((v, i) => ('0' + Math.round(v + (b[i] - v) * k).toString(16)).slice(-2)).join('');
}

function gradiente_(rg, cMin, cMid, cMax) {
  return SpreadsheetApp.newConditionalFormatRule()
    .setGradientMinpoint(cMin)
    .setGradientMidpointWithValue(cMid, SpreadsheetApp.InterpolationType.NUMBER, '0')
    .setGradientMaxpoint(cMax)
    .setRanges([rg]).build();
}

function lista_(v) { return String(v || '').split(';').map(s => s.trim()).filter(Boolean); }
function num_(s) { return parseFloat(String(s).replace(',', '.')); }
function nz_(v) { return v === null || v === undefined || isNaN(v) ? '' : v; }
function round_(v, d) { const k = Math.pow(10, d); return Math.round(v * k) / k; }

function hoyISO_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

/** Date o string → 'yyyy-MM-dd'. */
function iso_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s.slice(0, 10);
}

/** 'yyyy-MM-dd' → Date al mediodía (evita corrimientos de zona horaria al escribir). */
function fecha_(isoStr) { const p = isoStr.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2], 12); }
function fmt_(isoStr) { const p = isoStr.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function diaNum_(isoStr) { const p = isoStr.split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]) / 864e5; }

function sumarMeses_(isoStr, n) {
  const p = isoStr.split('-').map(Number);
  const t = p[0] * 12 + (p[1] - 1) + n;
  const y = Math.floor(t / 12), m = t % 12 + 1;
  const ult = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + Math.min(p[2], ult)).slice(-2);
}

function proximoHabil_(isoStr, feriados) {
  let n = diaNum_(isoStr);
  for (;;) {
    n += 1;
    const d = new Date(n * 864e5);
    const s = d.toISOString().slice(0, 10);
    const dow = d.getUTCDay();
    if (dow !== 0 && dow !== 6 && !feriados.has(s)) return s;
  }
}
