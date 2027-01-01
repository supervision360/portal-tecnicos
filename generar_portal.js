// Portal de Tecnicos Tigo: cada tecnico entra con su ID (ultimos 6 caracteres de su
// RUT, K -> 0) y ve SOLO sus propios indicadores: Repetido Reparado, Averias de
// Infancia, Productividad y NPS. Igual al portal de VTR desde el 14-10-2026 (ver el
// bloque "Desde el 14-10-2026" mas abajo): la pagina publicada no trae los datos;
// cada tecnico pide los suyos a Supabase con su ID.
//
// El RUT se usa UNICAMENTE en este script, en este computador, para cruzar los
// reportes y calcular el ID. El RUT nunca se guarda en ninguna pagina ni archivo.
//
// Lee los mismos CSV que el proyecto "Supervisor" desde ..\bbdd\ (no duplica datos).


const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const carpeta = __dirname;
const carpetaBbdd = path.join(carpeta, '..', 'bbdd');
const carpetaBaremos = path.join(carpeta, '..', 'baremosTigo');
const METAS = require('../metas_calidad');
const META_REINCIDENCIA = METAS.REP;
const META_INFANCIA = METAS.INF;
const META_PRODUCTIVIDAD = 5; // productos por dia trabajado (mas alto es mejor)

// Tecnicos desvinculados: no se les asigna login (no pueden entrar al
// Portal), pero su trabajo pasado se sigue contando en los promedios y
// rankings del equipo -- se excluyen recien al armar el login, no antes.
// Agregar el nombre completo exacto tal como aparece en los reportes (la
// comparacion es insensible a mayusculas/acentos).
const DESVINCULADOS = [
  'JOAN JOEL HERNANDEZ AMAYA',
  'LUCAS RENATO SERON VELASQUEZ',
];

function encontrarCsv(prefijoRegex) {
  if (!fs.existsSync(carpetaBbdd)) {
    throw new Error('No existe la carpeta bbdd en ' + path.join(carpeta, '..'));
  }
  const candidatos = fs
    .readdirSync(carpetaBbdd)
    .filter((f) => prefijoRegex.test(f))
    .map((f) => ({ nombre: f, mtime: fs.statSync(path.join(carpetaBbdd, f)).mtimeMs }))
    .sort((a, b) => b.mtime - a.mtime);
  if (candidatos.length === 0) {
    throw new Error('No se encontro ningun CSV que coincida con ' + prefijoRegex + ' en ' + carpetaBbdd);
  }
  return path.join(carpetaBbdd, candidatos[0].nombre);
}

function parseCsvLine(line) {
  const result = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (inQuotes) {
      if (c === '"') {
        if (line[i + 1] === '"') { cur += '"'; i++; }
        else inQuotes = false;
      } else cur += c;
    } else {
      if (c === '"') inQuotes = true;
      else if (c === ';') { result.push(cur); cur = ''; }
      else cur += c;
    }
  }
  result.push(cur);
  return result;
}

function leerCsv(csvPath) {
  const raw = fs.readFileSync(csvPath, 'utf8');
  const lines = raw.split(/\r?\n/).filter((l) => l.length > 0);
  const headers = parseCsvLine(lines[0]);
  return lines.slice(1).map((l) => {
    const vals = parseCsvLine(l);
    const obj = {};
    headers.forEach((h, i) => (obj[h] = vals[i] !== undefined ? vals[i] : ''));
    return obj;
  });
}

const NOMBRES_MES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
function nombreMes(slug) {
  const [y, m] = slug.split('-');
  return NOMBRES_MES[parseInt(m, 10) - 1] + ' ' + y;
}

// El "mes" del informe se toma de partition_date del CSV (la fecha del snapshot
// de datos), no de la fecha del sistema, igual que en Supervisor.
function obtenerSlugDesdeCsv(rows) {
  const pd = (rows[0] && rows[0]['partition_date']) || '';
  if (/^\d{4}-\d{2}/.test(pd)) return pd.slice(0, 7);
  const d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
}

function listarMesesExistentes(carpeta) {
  const re = /^index_(\d{4}-\d{2})\.html$/;
  return fs.readdirSync(carpeta)
    .map((f) => f.match(re))
    .filter(Boolean)
    .map((m) => m[1]);
}

// Solo se usa para calcular la clave de 4 digitos; el resultado (soloDigitos)
// nunca identifica por si solo a una persona. Si el digito verificador es
// "K" se reemplaza por "0" para que la clave sea siempre numerica (el campo
// de clave del portal usa teclado numerico en el celular, que no tiene K).
function ultimos4DigitosRut(r) {
  const limpio = (r || '').toString().trim().toUpperCase().replace(/\./g, '').replace(/-/g, '');
  return limpio.slice(-4).replace(/K$/, '0');
}

function normalizarTexto(s) {
  return (s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
}

// Nombre chileno tipico: Nombre1 [Nombre2] Apellido1 [Apellido2]
function primerNombreApellido(nombreCompleto) {
  const partes = (nombreCompleto || '').trim().split(/\s+/).filter(Boolean);
  const nombre = partes[0] || '';
  const apellido = partes.length >= 3 ? partes[2] : (partes[1] || '');
  return { nombre, apellido };
}

function loginKey(nombreCompleto) {
  const { nombre, apellido } = primerNombreApellido(nombreCompleto);
  return normalizarTexto(nombre + ' ' + apellido);
}

// Clave interna de agrupacion (solo en memoria, nunca se publica): el RUT
// completo normalizado. Se usa para que dos filas de la MISMA persona nunca
// se separen, y para poder detectar cuando dos personas DISTINTAS compartirian
// el mismo login (mismo nombre corto).
function rutInterno(r) {
  return (r || '').toString().trim().toUpperCase().replace(/\./g, '').replace(/-/g, '');
}

// Lee el DATA embebido de un mes ya archivado (index.html o index_YYYY-MM.html)
// para poder comparar el mes actual contra el anterior. Si el archivo no
// existe (primer mes del historial) o no se puede parsear, retorna null y la
// comparacion simplemente no se muestra -- no rompe la generacion normal.
function cargarDatosDeArchivo(nombreArchivo) {
  const p = path.join(carpeta, nombreArchivo);
  if (!fs.existsSync(p)) return null;
  try {
    const html = fs.readFileSync(p, 'utf8');
    const m = html.match(/const DATA = (\{[\s\S]*?\});\r?\n\r?\nfunction normalizarTexto/);
    if (!m) return null;
    return JSON.parse(m[1]);
  } catch (err) {
    console.log('AVISO: no se pudo leer el mes anterior desde ' + nombreArchivo + ' (' + err.message + ').');
    return null;
  }
}

// Lee el NPS por tecnico que exporta el informe NPS (repo/proyecto aparte,
// ver actualizar_informe.ps1). Esa BBDD no trae RUT, asi que el cruce con
// cada persona se hace mas abajo por nombre corto (mismo criterio del login).
function cargarNpsTecnicos() {
  const npsPath = path.join(carpetaBbdd, 'nps-tecnicos.json');
  if (!fs.existsSync(npsPath)) {
    console.log('AVISO: no se encontro nps-tecnicos.json en bbdd -- el portal se genera sin datos de NPS.');
    return null;
  }
  try {
    return JSON.parse(fs.readFileSync(npsPath, 'utf8'));
  } catch (err) {
    console.log('AVISO: no se pudo leer nps-tecnicos.json (' + err.message + ') -- el portal se genera sin datos de NPS.');
    return null;
  }
}

// Lee la productividad de cada tecnico desde el INF del mes mas reciente
// (INF-09 = Septiembre, INF-10 = Octubre...; produccion de Punta Arenas +
// Coyhaique) que copiamos a ../baremosTigo con copiar_baremos.bat.
// Cruce por RUT. Suma productos de Instala y de Repara por separado y cuenta
// los dias distintos trabajados. Devuelve { mapa por RUT normalizado, periodo }.
async function cargarProductividad() {
  // Desde diciembre de 2026: calculada desde TOA (SQL), igual que el Portal Supervisor. Interruptor: lib/produccion_sql.json.
  try {
    const PS = require('C:/Bases_Tigo/portal-supervisor/lib/produccion_sql.js');
    const datos = (MODO === 'prueba' || PS.CFG.publicar === true) ? PS.cargar() : null;
    if (datos) {
      const mes = datos.hasta.slice(0, 7), mapa = {};
      for (const x of datos.filas) {
        if (!x.f.startsWith(mes)) continue;
        const m = (mapa[rutInterno(x.rut)] = mapa[rutInterno(x.rut)] || { instala: 0, repara: 0, total: 0, dias: new Set() });
        m[x.tipo === 'Instala' ? 'instala' : 'repara'] += x.p; m.total += x.p; m.dias.add(x.d);
      }
      for (const m of Object.values(mapa)) { m.dias = m.dias.size; m.prodDia = +(m.total / m.dias).toFixed(2); }
      const nombres = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
      console.log('Productividad cargada desde TOA (SQL), hasta el', datos.hasta, '(' + Object.keys(mapa).length + ' tecnicos)');
      return { mapa, periodo: nombres[Number(mes.slice(5)) - 1] + ' ' + mes.slice(0, 4) };
    }
  } catch (err) { console.log('AVISO: produccion SQL no disponible (' + err.message + '); se usa el INF.'); }
  // Fuente nueva (19-11-2026): el INF de MSA de toda COBRA (hoja BASE_MES_ PAIS), el mismo que usa la pagina Produccion del Portal Supervisor.
  // Asi los tecnicos del norte tambien tienen productividad. Si no esta, se usa el INF de Punta Arenas de baremosTigo como antes.
  const DIR_MSA = path.join(process.env.USERPROFILE || 'C:/Users/jvodn', 'OneDrive - COBRA CHILE SERVICIOS S.A', 'Archivos de Francisco Flores Villegas - JVK');
  if (!fs.existsSync(carpetaBaremos) && !fs.existsSync(DIR_MSA)) {
    console.log('AVISO: no existe la carpeta baremosTigo -- el portal se genera sin productividad.');
    return null;
  }
  const MESES_INF = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const claveInf = (f) => {
    const m = f.match(/(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\s+(\d{4})/i);
    return m ? Number(m[2]) * 100 + MESES_INF.indexOf(m[1].toLowerCase()) + 1 : 0;
  };
  const buscarInf = (dir, re) => (fs.existsSync(dir) ? fs.readdirSync(dir) : [])
    .filter((f) => re.test(f) && !f.startsWith('~$'))
    .map((f) => ({ f, dir, k: claveInf(f), m: fs.statSync(path.join(dir, f)).mtimeMs }))
    .sort((a, b) => b.k - a.k || b.m - a.m)[0];
  const candMsa = buscarInf(DIR_MSA, /^INF-\d+.*MSA.*\.xlsx$/i);
  const candPa = buscarInf(carpetaBaremos, /^INF-\d+.*\.xlsx$/i);
  const cand = candMsa && (!candPa || candMsa.k >= candPa.k) ? candMsa : candPa;
  if (!cand) {
    console.log('AVISO: no se encontro ningun INF-*.xlsx en baremosTigo -- el portal se genera sin productividad.');
    return null;
  }
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(path.join(cand.dir, cand.f));
    const ws = cand === candMsa ? wb.worksheets.find((w) => /^BASE_MES/i.test(w.name)) : wb.getWorksheet('BASE_MES_ PUNTA_ARENAS');
    if (!ws) throw new Error('no se encontro la hoja de base del mes en ' + cand.f);

    // Columnas: 1 Folio | 5 Nro Productos | 6 RUT | 10 Dia | 14 Tipo (Instala/Repara)
    const porRut = {};
    for (let i = 2; i <= ws.rowCount; i++) {
      const row = ws.getRow(i);
      if (!row.getCell(1).value) continue;
      const rut = rutInterno(row.getCell(6).value);
      if (!rut) continue;
      const prod = Number(row.getCell(5).value) || 0;
      const tipo = (row.getCell(14).value || '').toString().trim();
      const dia = Number(row.getCell(10).value);
      if (!porRut[rut]) porRut[rut] = { instala: 0, repara: 0, dias: new Set() };
      if (tipo === 'Instala') porRut[rut].instala += prod;
      else if (tipo === 'Repara') porRut[rut].repara += prod;
      if (Number.isFinite(dia)) porRut[rut].dias.add(dia);
    }

    const mapa = {};
    Object.entries(porRut).forEach(([rut, x]) => {
      const total = +(x.instala + x.repara).toFixed(2);
      const dias = x.dias.size;
      mapa[rut] = {
        instala: +x.instala.toFixed(2),
        repara: +x.repara.toFixed(2),
        total,
        dias,
        prodDia: dias ? +(total / dias).toFixed(2) : null,
      };
    });

    // Periodo: se saca del nombre del archivo ("... Septiembre 2026.xlsx").
    const m = cand.f.match(/(Enero|Febrero|Marzo|Abril|Mayo|Junio|Julio|Agosto|Septiembre|Octubre|Noviembre|Diciembre)\s+(\d{4})/i);
    const periodo = m ? (m[1] + ' ' + m[2]) : null;
    console.log('Productividad cargada desde', cand.f, '(' + Object.keys(mapa).length + ' tecnicos)');
    return { mapa, periodo };
  } catch (err) {
    console.log('AVISO: no se pudo leer la productividad (' + err.message + ') -- el portal se genera sin productividad.');
    return null;
  }
}

// Cruza el NPS (agregado por tecnico+zona) con cada persona (identificada por
// RUT) usando el mismo nombre corto del login. Si el tecnico trabajo en mas
// de una zona ese mes (aparece en mas de un grupo tecnico+zona), se combinan
// todas sus encuestas en un solo NPS en vez de elegir una sola zona.
function asignarNps(personas, npsData) {
  if (!npsData || !Array.isArray(npsData.tecnicos)) return;
  const porLogin = {};
  npsData.tecnicos.forEach((t) => {
    const key = loginKey(t.tecnico);
    if (!porLogin[key]) porLogin[key] = [];
    porLogin[key].push(t);
  });

  personas.forEach((p) => {
    const candidatos = porLogin[loginKey(p.nombre)];
    if (!candidatos || candidatos.length === 0) { p.nps = null; return; }
    const total = candidatos.reduce((a, c) => a + c.total, 0);
    const promotores = candidatos.reduce((a, c) => a + c.P, 0);
    const neutros = candidatos.reduce((a, c) => a + c.N, 0);
    const detractores = candidatos.reduce((a, c) => a + c.D, 0);
    const zonas = [...new Set(candidatos.map((c) => c.zona))];
    p.nps = {
      nps: total ? +(((promotores - detractores) / total) * 100).toFixed(1) : null,
      total, promotores, neutros, detractores,
      zona: zonas.join(' y '),
    };
  });
}

function mediana(arr) {
  if (arr.length === 0) return null;
  const s = [...arr].sort((a, b) => a - b);
  const mid = Math.floor(s.length / 2);
  return s.length % 2 === 0 ? (s[mid - 1] + s[mid]) / 2 : s[mid];
}
function promedio(arr) {
  if (arr.length === 0) return null;
  return arr.reduce((a, b) => a + b, 0) / arr.length;
}

// ---------------- Repetido Reparado ----------------
function analizarReincidencias(csvPath) {
  // Mismos criterios que Supervisor: agencia SUR, tecnologia FO, empresa
  // COBRA, sin tecnicos "PTA", y sin ciertas claves de cierre no validas
  // (derivadas de rdy_prd_cat_nivel_2_sol).
  const AGENCIAS_VALIDAS = ['ARICA', 'IQUIQUE', 'ANTOFAGASTA', 'CALAMA', 'COPIAPO', 'LA SERENA', 'OVALLE', 'LOS ANDES', 'QUILLOTA', 'QUILPUE', 'VINA DEL MAR', 'VIÑA DEL MAR', 'VALPARAISO', 'SAN ANTONIO'];   // zona norte (07-12-2026)
  const CLAVES_CIERRE_EXCLUIDAS = ['913', 'F20', 'F23', '561', 'A12', 'B01', 'B36', 'I50'];
  function tecnologiaFila(r) {
    return (r['toa_piv_tecnologia'] === 'FO' || r['toa_piv_descripcion'] === 'FO') ? 'FO' : r['toa_piv_tecnologia'];
  }
  function claveCierreFila(r) {
    return (r['rdy_prd_cat_nivel_2_sol'] || '').split('_')[0];
  }
  const rows = leerCsv(csvPath).filter((r) =>
    AGENCIAS_VALIDAS.includes((r['toa_piv_agencia'] || '').trim()) &&
    !CLAVES_CIERRE_EXCLUIDAS.includes(claveCierreFila(r)) &&
    !(r['toa_piv_nombre_tecnico'] || '').includes('PTA') &&
    tecnologiaFila(r) === 'FO' &&
    (r['toa_piv_empresa'] || '').trim() === 'COBRA'
  );
  const reit = rows.filter((r) => (r['rdy_prd_tiene_reitero_30d'] || '').trim() === '1');
  const reitFolios = new Set(reit.map((r) => r['toa_piv_folio_toa']));

  const porRut = {};
  rows.forEach((r) => {
    const nombre = (r['toa_piv_nombre_tecnico'] || '').trim();
    const rut = rutInterno(r['toa_piv_rut_tecnico']);
    if (!nombre || !rut) return;
    if (!porRut[rut]) {
      porRut[rut] = {
        rut, nombre, agencia: (r['toa_piv_agencia'] || '').trim(), clave: ultimos4DigitosRut(r['toa_piv_rut_tecnico']),
        total: 0, reincidencias: 0, dias: [], causas: {}, casos: [],
      };
    }
    porRut[rut].total += 1;
    if (reitFolios.has(r['toa_piv_folio_toa'])) {
      porRut[rut].reincidencias += 1;
      const dias = Number(r['rdy_prd_q_dias_reitero']);
      if (!Number.isNaN(dias)) porRut[rut].dias.push(dias);
      const causa = (r['toa_piv_causa'] || '').trim() || '(sin dato)';
      porRut[rut].causas[causa] = (porRut[rut].causas[causa] || 0) + 1;
      // Las dos peticiones (pedido del usuario 14-10-2026): la reparacion del tecnico y la
      // reclamacion que vino despues. Solo folio/fecha/causa/dias -- SIN direccion ni
      // telefono del cliente (existen en el CSV pero no se publican, es info de terceros).
      porRut[rut].casos.push({
        folio: (r['toa_piv_folio_toa'] || '').trim(),
        fecha: (r['toa_piv_fecha_ingreso'] || '').trim().slice(0, 10),
        causa,
        folio2: (r['rdy_prd_reiterado'] || '').trim(),
        fecha2: (r['rdy_prd_fecha_ingreso'] || '').trim().slice(0, 10),
        causa2: (r['rdy_prd_sintoma'] || '').split(' - ')[0].trim(),
        dias: !Number.isNaN(dias) ? dias : null,
      });
    }
  });

  const byFolio = {};
  rows.forEach((r) => { byFolio[r['toa_piv_folio_toa']] = r; });
  let mismoTotal = {}, mismoSi = {};
  reit.forEach((r) => {
    const rut = rutInterno(r['toa_piv_rut_tecnico']);
    if (!rut || !porRut[rut]) return;
    const r2 = byFolio[r['rdy_prd_reiterado']];
    if (!r2) return;
    mismoTotal[rut] = (mismoTotal[rut] || 0) + 1;
    if (r2['toa_piv_nombre_tecnico'] === r['toa_piv_nombre_tecnico']) mismoSi[rut] = (mismoSi[rut] || 0) + 1;
  });
  Object.keys(porRut).forEach((k) => {
    porRut[k].mismoTotal = mismoTotal[k] || 0;
    porRut[k].mismoSi = mismoSi[k] || 0;
  });

  return terminarAnalisis(porRut);
}

// ---------------- Averias de Infancia ----------------
function analizarInfancia(csvPath) {
  // Mismos criterios que Supervisor: solo agencias de la zona SUR, solo filas
  // de la empresa COBRA, y se descartan tecnicos "PTA" (placeholders que han
  // aparecido sueltos en el archivo origen).
  const AGENCIAS_VALIDAS = ['ARICA', 'IQUIQUE', 'ANTOFAGASTA', 'CALAMA', 'COPIAPO', 'LA SERENA', 'OVALLE', 'LOS ANDES', 'QUILLOTA', 'QUILPUE', 'VINA DEL MAR', 'VIÑA DEL MAR', 'VALPARAISO', 'SAN ANTONIO'];   // zona norte (07-12-2026)
  const rows = leerCsv(csvPath).filter((r) =>
    AGENCIAS_VALIDAS.includes((r['toa_xa_original_agency'] || '').trim()) &&
    (r['toa_xr_company_name'] || '').trim().toUpperCase() === 'COBRA' &&
    !(r['toa_provider_name'] || '').includes('PTA')
  );
  // Instalaciones (Alta), traslados (T) y tipo B; se excluyen ademas ciertas
  // claves de cierre de la reparacion de infancia que no representan un caso valido.
  const CLAVES_CIERRE_EXCLUIDAS = ['F20', 'F23', '913', '561', 'A12', 'B01', 'B36', 'I50'];
  const instalaciones = rows.filter((r) =>
    ['A', 'T', 'B'].includes((r['vpi_tipo_trabajo_producto'] || '').trim()) &&
    !CLAVES_CIERRE_EXCLUIDAS.includes((r['rmdy_clave_cierre'] || '').trim())
  );

  const porRut = {};
  instalaciones.forEach((r) => {
    const nombre = (r['toa_provider_name'] || '').trim();
    const rut = rutInterno(r['toa_provider_external_id']);
    if (!nombre || !rut) return;
    if (!porRut[rut]) {
      porRut[rut] = {
        rut, nombre, agencia: (r['toa_xa_original_agency'] || '').trim(), clave: ultimos4DigitosRut(r['toa_provider_external_id']),
        total: 0, reincidencias: 0, dias: [], causas: {}, casos: [], mismoTotal: 0, mismoSi: 0,
      };
    }
    porRut[rut].total += 1;
    if ((r['infancia'] || '').trim() === '1') {
      porRut[rut].reincidencias += 1;
      const dias = Number(r['q_dias_infancia']);
      if (!Number.isNaN(dias)) porRut[rut].dias.push(dias);
      const causa = (r['rmdy_causa'] || '').trim() || '(sin dato)';
      porRut[rut].causas[causa] = (porRut[rut].causas[causa] || 0) + 1;
      // Las dos peticiones (pedido del usuario 14-10-2026): la instalacion del tecnico y la
      // reparacion que vino despues. Solo folio/fecha/causa/dias -- SIN direccion ni
      // telefono del cliente (existen en el CSV pero no se publican, es info de terceros).
      porRut[rut].casos.push({
        folio: (r['toa_appt_number'] || '').trim(),
        fecha: (r['fin_actividad'] || r['toa_eta'] || '').trim().slice(0, 10),
        causa,
        folio2: (r['rmdy_folio_repara'] || '').trim(),
        fecha2: (r['rmdy_fecha_creacion_repara'] || '').trim().slice(0, 10),
        causa2: causa.split(' - ')[0].trim(),
        dias: !Number.isNaN(dias) ? dias : null,
      });
      porRut[rut].mismoTotal += 1;
      if (r['rmdy_nombre_tecnico'] === r['toa_provider_name']) porRut[rut].mismoSi += 1;
    }
  });

  return terminarAnalisis(porRut);
}

function terminarAnalisis(porRut) {
  const lista = Object.values(porRut).map((t) => {
    const tasa = t.total ? t.reincidencias / t.total : 0;
    const causaFrecuente = Object.entries(t.causas).sort((a, b) => b[1] - a[1])[0];
    return {
      rut: t.rut, nombre: t.nombre, agencia: t.agencia, clave: t.clave,
      total: t.total, reincidencias: t.reincidencias, tasa,
      diasPromedio: t.dias.length ? +promedio(t.dias).toFixed(1) : null,
      diasMediana: t.dias.length ? mediana(t.dias) : null,
      causaFrecuente: causaFrecuente ? causaFrecuente[0] : null,
      causaFrecuenteCasos: causaFrecuente ? causaFrecuente[1] : 0,
      casos: (t.casos || []).slice().sort((a, b) => (b.fecha || '').localeCompare(a.fecha || '')),
      mismoTotal: t.mismoTotal, mismoSi: t.mismoSi,
      mismoPct: t.mismoTotal ? +((t.mismoSi / t.mismoTotal) * 100).toFixed(1) : null,
    };
  });

  const elegibles = lista.filter((t) => t.total >= 10).sort((a, b) => a.tasa - b.tasa);
  elegibles.forEach((t, i) => { t.ranking = i + 1; t.rankingTotal = elegibles.length; });

  const promedioEquipo = elegibles.length ? promedio(elegibles.map((t) => t.tasa)) : null;

  const mapa = {};
  lista.forEach((t) => { mapa[t.rut] = t; });
  return { mapa, promedioEquipo, totalTecnicos: lista.length };
}


// =====================================================================
// Desde el 14-10-2026 el portal es igual al de VTR (pedido del usuario; ver
// C:\Bases_Vtr\portal-tecnicos):
// - Cada tecnico entra solo con su ID: ultimos 6 caracteres del RUT (K -> 0).
// - index.html (publico) NO trae los datos: cada tecnico pide los suyos a Supabase
//   con su ID (rpc datos_tecnico, proyecto del Portal Supervisor). La copia completa
//   queda en privado/index.html (no se sube a GitHub): la lee el Portal Supervisor
//   y la carga a Supabase subir_datos_tecnicos.js.
// - El historial mes a mes vive en privado/meses/AAAA-MM.json. Ya no se publican
//   las paginas index_AAAA-MM.html ni meses.json (traian los datos de todos).
//
//   node generar_portal.js          -> index.html + privado/ (lo publica la tarea de las 11:00)
//   node generar_portal.js prueba   -> todo en prueba/ (no se publica ni guarda historial)
// =====================================================================
const MODO = process.argv[2] === 'prueba' ? 'prueba' : 'publicar';
const SALIDA = MODO === 'prueba' ? path.join(carpeta, 'prueba') : carpeta;
const PRIVADO = path.join(SALIDA, 'privado');
const HISTORIAL = path.join(carpeta, 'privado', 'meses');
const DIR_SUPERVISOR = 'C:\\Bases_Tigo\\portal-supervisor';
const ASSETS = ['logo-cobra.png', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'manifest.json', 'sw.js', 'fondo-tecnicos.jpg', 'logo-tigo.png'];

// ID del tecnico: ultimos 6 caracteres del RUT, con K -> 0 (igual que VTR).
function idDesdeRut(r) {
  let s = rutInterno(r).slice(-6);
  if (s.endsWith('K')) s = s.slice(0, -1) + '0';
  return s;
}

// Direccion y llave PUBLICA de Supabase (proyecto del Portal Supervisor).
function leerEnvSupervisor() {
  const env = {};
  const p = path.join(DIR_SUPERVISOR, '.env.local');
  if (!fs.existsSync(p)) return env;
  for (const linea of fs.readFileSync(p, 'utf8').split(/\r?\n/)) {
    const m = linea.match(/^\s*([A-Z0-9_]+)\s*=\s*(.*?)\s*$/);
    if (m) env[m[1]] = m[2].replace(/^["']|["']$/g, '');
  }
  return env;
}

// Supervisor de cada tecnico (Maestros\Certificacion Cobra.xlsx, hoja NEW_BBDD), con
// las mismas funciones del Portal Supervisor. Si falla, el portal sale sin supervisor.
async function cargarSupervisores() {
  try {
    const comun = require(path.join(DIR_SUPERVISOR, 'lib', 'comun.js'));
    const sups = await comun.leerSupervisores();
    return (nombre) => comun.buscar(sups, nombre) || null;
  } catch (err) {
    console.log('AVISO: no se pudieron leer los supervisores (' + err.message + ') -- el portal sale sin supervisor.');
    return () => null;
  }
}

// ---------------- Historial mes a mes (privado) ----------------
function leerHistorial() {
  const hist = {};
  if (!fs.existsSync(HISTORIAL)) return hist;
  for (const f of fs.readdirSync(HISTORIAL)) {
    const m = f.match(/^(\d{4}-\d{2})\.json$/);
    if (!m) continue;
    try { hist[m[1]] = JSON.parse(fs.readFileSync(path.join(HISTORIAL, f), 'utf8')); } catch (e) { /* archivo danado: se ignora */ }
  }
  return hist;
}
function guardarFoto(foto) {
  fs.mkdirSync(HISTORIAL, { recursive: true });
  fs.writeFileSync(path.join(HISTORIAL, foto.slug + '.json'), JSON.stringify(foto), 'utf8');
}
// Las paginas publicas de meses anteriores (index_AAAA-MM.html) traian los datos por
// nombre corto. Se pasan una sola vez al historial privado, por ID.
function migrarMesesAntiguos(idPorLogin, hist) {
  const origenes = [carpeta, path.join(carpeta, 'privado', 'antiguos')];
  for (const dir of origenes) {
    if (!fs.existsSync(dir)) continue;
    for (const f of fs.readdirSync(dir)) {
      const m = f.match(/^index_(\d{4}-\d{2})\.html$/);
      if (!m || hist[m[1]]) continue;
      const p = path.join(dir, f);
      let d = null;
      try {
        const html = fs.readFileSync(p, 'utf8');
        const x = html.match(/const DATA = (\{[\s\S]*?\});\r?\n\r?\nfunction normalizarTexto/);
        d = x ? JSON.parse(x[1]) : null;
      } catch (e) { d = null; }
      if (!d || !d.tecnicos) continue;
      const foto = { slug: m[1], label: nombreMes(m[1]), promedioRep: d.promedioEquipoReincidencias, promedioInf: d.promedioEquipoInfancia, tecnicos: {} };
      for (const [login, t] of Object.entries(d.tecnicos)) {
        const id = idPorLogin[normalizarTexto(login)];
        if (!id) continue;
        foto.tecnicos[id] = {
          rep: t.reincidencias && t.reincidencias.total ? t.reincidencias.tasa : null,
          inf: t.infancia && t.infancia.total ? t.infancia.tasa : null,
        };
      }
      hist[m[1]] = foto;
      guardarFoto(foto);
      console.log('Historial: ' + f + ' pasado a privado/meses/' + m[1] + '.json (' + Object.keys(foto.tecnicos).length + ' tecnicos)');
    }
  }
}

// Posicion de cada tecnico en el equipo por indicador (igual que VTR):
// t.ranking.rep = { puesto, de, promedio }. Empates comparten puesto.
// Repetido e Infancia: solo quienes tienen al menos 10 casos (como el promedio del equipo).
function agregarRanking(lista) {
  const IND = {
    rep: { valor: (t) => (t.reincidencias && t.reincidencias.total >= 10 ? t.reincidencias.tasa : null), menor: true, dec: 10 },
    inf: { valor: (t) => (t.infancia && t.infancia.total >= 10 ? t.infancia.tasa : null), menor: true, dec: 10 },
    prod: { valor: (t) => (t.productividad && t.productividad.prodDia != null ? t.productividad.prodDia : null), menor: false, dec: 100 },
    nps: { valor: (t) => (t.nps && t.nps.nps != null ? t.nps.nps : null), menor: false, dec: 10 },
  };
  for (const t of lista) t.ranking = {};
  for (const [clave, ind] of Object.entries(IND)) {
    const valores = lista.map(ind.valor).filter((v) => v != null);
    if (!valores.length) continue;
    const promedio = Math.round((valores.reduce((a, b) => a + b, 0) / valores.length) * ind.dec) / ind.dec;
    for (const t of lista) {
      const v = ind.valor(t);
      if (v == null) continue;
      const mejores = valores.filter((x) => (ind.menor ? x < v : x > v)).length;
      t.ranking[clave] = { puesto: mejores + 1, de: valores.length, promedio };
    }
  }
}

function avisoVisible(texto) {
  try { require('child_process').execSync('msg "%USERNAME%" "' + texto.replace(/"/g, "'") + '"', { shell: 'cmd.exe', stdio: 'ignore' }); } catch (e) { /* sin msg */ }
}

async function main() {
  const csvReincidencias = encontrarCsv(/^p75-Averias-Primer-reitero.*COBRA.*\.csv$/i);
  const csvInfancia = encontrarCsv(/^p22-Averias-infancia.*COBRA.*\.csv$/i);
  console.log('Modo:', MODO);
  console.log('CSV Repetido Reparado:', csvReincidencias);
  console.log('CSV Averias de Infancia:', csvInfancia);

  const periodoSlug = obtenerSlugDesdeCsv(leerCsv(csvReincidencias));
  const reincidencias = analizarReincidencias(csvReincidencias);
  const infancia = analizarInfancia(csvInfancia);

  // Fusion por RUT interno (nunca por nombre): dos personas distintas jamas se mezclan.
  const rutsTodos = new Set([...Object.keys(reincidencias.mapa), ...Object.keys(infancia.mapa)]);
  console.log('Tecnicos con datos:', rutsTodos.size);
  const prodData = await cargarProductividad();
  const prodMapa = prodData ? prodData.mapa : {};

  const personas = [...rutsTodos].map((rut) => {
    const r = reincidencias.mapa[rut];
    const i = infancia.mapa[rut];
    return {
      rut,
      nombre: (r && r.nombre) || (i && i.nombre) || '',
      agencia: (r && r.agencia) || (i && i.agencia) || '',
      reincidencias: r ? {
        total: r.total, reincidencias: r.reincidencias, tasa: +(r.tasa * 100).toFixed(1),
        diasPromedio: r.diasPromedio, causaFrecuente: r.causaFrecuente, causaFrecuenteCasos: r.causaFrecuenteCasos,
        mismoPct: r.mismoPct, casos: r.casos || [], tasaAnterior: null,
      } : null,
      infancia: i ? {
        total: i.total, reincidencias: i.reincidencias, tasa: +(i.tasa * 100).toFixed(1),
        diasPromedio: i.diasPromedio, causaFrecuente: i.causaFrecuente, causaFrecuenteCasos: i.causaFrecuenteCasos,
        mismoPct: i.mismoPct, casos: i.casos || [], tasaAnterior: null,
      } : null,
      productividad: prodMapa[rut] || null,
    };
  });
  const npsData = cargarNpsTecnicos();
  asignarNps(personas, npsData);
  // Repetido del mes (indicador nuevo): visitas del mes del tecnico y las que volvieron a fallar dentro del mismo mes. Sin datos del cliente.
  let repMes = {}, accesosMes = {};
  try {
    const cfgZonas = JSON.parse(fs.readFileSync(path.join(DIR_SUPERVISOR, 'agencias_norte.json'), 'utf8'));
    const { repetidoMes } = require(path.join(DIR_SUPERVISOR, 'lib', 'repetido_mes.js'));
    const hoyRm = new Date();
    const rm = repetidoMes(cfgZonas, hoyRm, 4);
    // 01-12-2026: al empezar el mes casi nadie tiene visitas y se perdia el acceso de 23 tecnicos. El acceso considera tambien
    // el mes anterior; el indicador muestra el mes anterior solo mientras el mes nuevo no tenga ninguna visita.
    const rmAnt = repetidoMes(cfgZonas, new Date(hoyRm.getFullYear(), hoyRm.getMonth(), 0, 12), 4);
    if (rm) repMes = rm.visitasMes ? rm.porRut : (rmAnt ? rmAnt.porRut : {});
    accesosMes = { ...(rmAnt ? rmAnt.porRut : {}), ...(rm ? rm.porRut : {}) };
  } catch (e) { console.log('Repetido del mes: sin datos (' + e.message + ')'); }
  // Tecnico Cobra con visitas este mes que aun no esta en los informes de Repetido/Infancia (por ejemplo, uno recien contratado): tambien recibe su ID.
  const nuevos = Object.entries(accesosMes).filter(([rut]) => !personas.some((p) => p.rut === rut))
    .map(([rut, x]) => ({ rut, nombre: x.nombre, agencia: x.agencia, zona: x.zona, reincidencias: null, infancia: null, productividad: prodMapa[rut] || null, nuevoPorVisitas: true }));
  if (nuevos.length) { asignarNps(nuevos, npsData); personas.push(...nuevos); console.log('Tecnicos con acceso por visitas (sin reclamos aun): ' + nuevos.length); }
  personas.forEach((p) => { const x = accesosMes[p.rut]; if (x && x.zona) p.zona = x.zona; });
  personas.forEach((p) => { const x = repMes[p.rut]; p.repMes = x ? { total: x.total, reincidencias: x.reincidencias, tasa: x.tasa, diasPromedio: x.diasPromedio, causaFrecuente: x.causaFrecuente, causaFrecuenteCasos: x.causaFrecuenteCasos, casos: x.casos } : null; });
  console.log('Repetido del mes: ' + personas.filter((p) => p.repMes).length + ' tecnicos con visitas este mes');

  // Desvinculados: no entran al portal (su trabajo pasado sigue contando en los promedios).
  const vigentes = personas.filter((p) => !DESVINCULADOS.includes(normalizarTexto(p.nombre)));
  const fuera = personas.length - vigentes.length;
  if (fuera) console.log('Tecnicos desvinculados excluidos del portal:', fuera);

  // ID de cada tecnico. Si dos personas DISTINTAS quedan con el mismo ID, ninguna de
  // las dos queda habilitada (nadie debe ver los datos de otro) y se avisa.
  const porId = {};
  vigentes.forEach((p) => { p.id = idDesdeRut(p.rut); (porId[p.id] = porId[p.id] || []).push(p); });
  const colisiones = Object.values(porId).filter((g) => g.length > 1);
  if (colisiones.length) {
    const nombres = colisiones.map((g) => g.map((p) => p.nombre).join(' / ')).join('; ');
    console.log('\n==============================================================');
    console.log('  ALERTA: tecnicos DISTINTOS con el mismo ID (ultimos 6 del RUT).');
    console.log('  No quedan habilitados hasta asignarles un ID distinto: ' + nombres);
    console.log('==============================================================\n');
    avisoVisible('Portal Tecnicos: dos tecnicos quedaron con el mismo ID y no pueden entrar: ' + nombres + '. Revisa log_reportes.txt');
  }
  const habilitados = vigentes.filter((p) => porId[p.id].length === 1);

  // Historial: meses anteriores (privado/meses) + paso unico de las paginas antiguas.
  const idPorLogin = {};
  habilitados.forEach((p) => { idPorLogin[loginKey(p.nombre)] = p.id; });
  const hist = leerHistorial();
  migrarMesesAntiguos(idPorLogin, hist);
  const mesesPrevios = Object.keys(hist).filter((s) => s < periodoSlug).sort().slice(-11);
  const mesAnterior = mesesPrevios.length ? mesesPrevios[mesesPrevios.length - 1] : null;
  const labelMesAnterior = mesAnterior ? nombreMes(mesAnterior) : null;
  const meses = [...mesesPrevios, periodoSlug];
  const promRep = reincidencias.promedioEquipo != null ? +(reincidencias.promedioEquipo * 100).toFixed(1) : null;
  const promInf = infancia.promedioEquipo != null ? +(infancia.promedioEquipo * 100).toFixed(1) : null;

  const supervisorDe0 = await cargarSupervisores();
  // Si el tecnico no esta en la planilla de certificacion (por ejemplo, uno nuevo), se usa el supervisor de su agencia (agencias_norte.json).
  let supAgencia = {};
  try { supAgencia = JSON.parse(fs.readFileSync(path.join(DIR_SUPERVISOR, 'agencias_norte.json'), 'utf8')).supervisores || {}; } catch (e) { /* sin config */ }
  const norm0 = (x) => String(x || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().trim();
  const supervisorPorAg = (ag) => { const k = Object.keys(supAgencia).find((a) => norm0(a) === norm0(ag)); return k ? supAgencia[k] : ''; };
  const supervisorDe = (nombre, agencia) => supervisorDe0(nombre) || supervisorPorAg(agencia);
  agregarRanking(habilitados);

  const tecnicos = {};
  for (const p of habilitados) {
    const previo = mesAnterior && hist[mesAnterior].tecnicos[p.id];
    if (previo && p.reincidencias) p.reincidencias.tasaAnterior = previo.rep;
    if (previo && p.infancia) p.infancia.tasaAnterior = previo.inf;
    const enMes = (s, k) => (hist[s] && hist[s].tecnicos[p.id] ? hist[s].tecnicos[p.id][k] : null);
    p.evolutivo = {
      meses,
      rep: meses.map((s) => (s === periodoSlug ? (p.reincidencias && p.reincidencias.total ? p.reincidencias.tasa : null) : enMes(s, 'rep'))),
      inf: meses.map((s) => (s === periodoSlug ? (p.infancia && p.infancia.total ? p.infancia.tasa : null) : enMes(s, 'inf'))),
      equipo_rep: meses.map((s) => (s === periodoSlug ? promRep : (hist[s].promedioRep != null ? hist[s].promedioRep : null))),
      equipo_inf: meses.map((s) => (s === periodoSlug ? promInf : (hist[s].promedioInf != null ? hist[s].promedioInf : null))),
    };
    // IMPORTANTE: el RUT y la clave antigua de 4 digitos nunca salen de este script.
    const { rut, id, clave, ...publicable } = p;
    tecnicos[p.id] = { ...publicable, supervisor: supervisorDe(p.nombre, p.agencia) };
  }
  if (!Object.keys(tecnicos).length) throw new Error('no quedo ningun tecnico habilitado; no se genera el portal');

  const DATA = {
    generadoEl: new Date().toLocaleString('es-CL'),
    periodoSlug,
    periodoLabel: nombreMes(periodoSlug),
    // archivos: lo usa el Portal Supervisor (etiqueta del mes)
    archivos: meses.slice().reverse().map((s) => ({ slug: s, label: nombreMes(s) })),
    metaReincidencias: +(META_REINCIDENCIA * 100).toFixed(2),
    metaInfancia: +(META_INFANCIA * 100).toFixed(1),
    metaRepMes: METAS.repm,
    promedioEquipoReincidencias: promRep,
    promedioEquipoInfancia: promInf,
    metaNps: npsData ? npsData.meta : null,
    periodoNps: npsData ? npsData.periodo : null,
    metaProductividad: META_PRODUCTIVIDAD,
    periodoProductividad: prodData ? prodData.periodo : null,
    labelMesAnterior,
    totalTecnicos: Object.keys(tecnicos).length,
    tecnicos,
  };

  const env = leerEnvSupervisor();
  if (!env.SUPABASE_URL || !env.SUPABASE_ANON_KEY) throw new Error('falta SUPABASE_URL / SUPABASE_ANON_KEY en ' + path.join(DIR_SUPERVISOR, '.env.local'));
  const plantilla = fs.readFileSync(path.join(carpeta, 'template.html'), 'utf8');
  const estilo = fs.readFileSync(path.join(DIR_SUPERVISOR, 'plantillas', 'estilo-academia.css'), 'utf8');
  const aviso = MODO === 'prueba'
    ? '<div style="background:#fdf1d8;border-left:3px solid #f0a500;color:#5c4300;font:13px/1.4 Helvetica,Arial,sans-serif;padding:10px 16px;margin:0 0 22px;"><b>Versi&oacute;n de prueba.</b> No est&aacute; publicada.</div>'
    : '';
  const armar = (data) => plantilla
    .replace('/*__ESTILO_ACADEMIA__*/', () => estilo)
    .replace('__DATA_JSON__', () => JSON.stringify(data).replace(/</g, '\\u003c'))
    .replace('__SUPABASE_URL__', () => env.SUPABASE_URL.replace(/\/+$/, ''))
    .replace('__SUPABASE_KEY__', () => env.SUPABASE_ANON_KEY)
    .replace('<!--__AVISO_PRUEBA__-->', () => aviso);

  // Pagina publica SIN datos de tecnicos; copia completa en privado/.
  const publica = armar({ ...DATA, tecnicos: {} });
  if (Object.values(tecnicos).some((t) => publica.includes(JSON.stringify(t.nombre)))) throw new Error('la pagina publica quedo con nombres de tecnicos; no se escribe nada');
  fs.mkdirSync(PRIVADO, { recursive: true });
  fs.writeFileSync(path.join(PRIVADO, 'index.html'), armar(DATA), 'utf8');
  fs.writeFileSync(path.join(SALIDA, 'index.html'), publica, 'utf8');
  console.log('Portal generado:', path.join(SALIDA, 'index.html'), '(publico, sin datos) y', path.join(PRIVADO, 'index.html'), '(' + DATA.totalTecnicos + ' tecnicos)');

  if (MODO === 'prueba') {
    for (const a of ASSETS) fs.copyFileSync(path.join(carpeta, a), path.join(SALIDA, a));
  } else {
    // Mes actual al historial privado.
    const tecFoto = {};
    for (const [id, t] of Object.entries(tecnicos)) {
      tecFoto[id] = { rep: t.reincidencias && t.reincidencias.total ? t.reincidencias.tasa : null, inf: t.infancia && t.infancia.total ? t.infancia.tasa : null };
    }
    guardarFoto({ slug: periodoSlug, label: nombreMes(periodoSlug), promedioRep: promRep, promedioInf: promInf, tecnicos: tecFoto });
    // Las paginas publicas antiguas (con los datos de todos) se retiran de la carpeta publicada.
    const antiguos = path.join(carpeta, 'privado', 'antiguos');
    for (const f of fs.readdirSync(carpeta)) {
      if (!/^index_\d{4}-\d{2}\.html$/.test(f) && f !== 'meses.json') continue;
      fs.mkdirSync(antiguos, { recursive: true });
      fs.renameSync(path.join(carpeta, f), path.join(antiguos, f));
      console.log('Retirado de la carpeta publicada:', f, '-> privado/antiguos/');
    }
  }

  // El Excel es solo de apoyo: si esta abierto no se puede reescribir, y eso no debe frenar el portal.
  try {
    await generarExcelCredenciales(tecnicos, path.join(SALIDA, 'Credenciales_Tecnicos_NO_SUBIR.xlsx'), DATA);
  } catch (err) {
    console.log('AVISO: no se actualizo el Excel de accesos (' + err.code + '; ¿esta abierto?). El portal se genero igual.');
  }
  // Respaldo acumulado de accesos (nombre + ID de cada tecnico, nunca se borra a nadie): MaestrosRespaldo_Accesos_Tecnicos_NO_SUBIR.xlsx.
  try {
    await respaldarAccesos(tecnicos, MODO === 'prueba' ? path.join(SALIDA, 'Respaldo_Accesos_Tecnicos_NO_SUBIR.xlsx') : 'C:/Bases_Tigo/Maestros/Respaldo_Accesos_Tecnicos_NO_SUBIR.xlsx');
  } catch (err) {
    console.log('AVISO: no se actualizo el respaldo de accesos (' + (err.code || err.message) + '; ¿esta abierto?). El portal se genero igual.');
  }
}

// Excel SOLO local (no se sube a GitHub) con el ID de cada tecnico, para repartirlo.
// Respaldo acumulado: cada tecnico que alguna vez tuvo acceso queda con su nombre e ID, con la fecha de alta.
// Si un tecnico nuevo aparece en la base, se agrega solo (fila resaltada durante 14 dias). Los que ya no estan quedan como "No vigente".
async function respaldarAccesos(tecnicos, outPath) {
  const hoy = new Date(); const p2 = (n) => String(n).padStart(2, '0');
  const hoyTxt = p2(hoy.getDate()) + '-' + p2(hoy.getMonth() + 1) + '-' + hoy.getFullYear();
  const previos = new Map();
  if (fs.existsSync(outPath)) {
    const wb0 = new ExcelJS.Workbook(); await wb0.xlsx.readFile(outPath);
    const ws0 = wb0.getWorksheet('Accesos');
    if (ws0) ws0.eachRow((row, n) => { if (n === 1) return; const id = String(row.getCell(5).value || '').trim(); if (id) previos.set(id, { nombre: row.getCell(1).value, zona: row.getCell(2).value, agencia: row.getCell(3).value, supervisor: row.getCell(4).value, alta: String(row.getCell(6).value || ''), entregado: String(row.getCell(8).value || '') }); });
  }
  const filas = new Map(); const nuevos = [];
  previos.forEach((x, id) => filas.set(id, { ...x, vigente: false }));
  Object.entries(tecnicos).forEach(([id, t]) => {
    const ant = previos.get(id);
    if (!ant) nuevos.push(t.nombre);
    filas.set(id, { nombre: t.nombre, zona: t.zona || (ant && ant.zona) || '', agencia: t.agencia, supervisor: t.supervisor || (ant && ant.supervisor) || '', alta: ant ? ant.alta : (previos.size ? hoyTxt : hoyTxt + ' (inicial)'), entregado: ant ? ant.entregado : '', vigente: true });
  });
  const wb = new ExcelJS.Workbook(); wb.creator = 'Portal de Tecnicos';
  const ws = wb.addWorksheet('Accesos', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = [{ header: 'Nombre completo', width: 36 }, { header: 'Zona', width: 10 }, { header: 'Agencia', width: 16 }, { header: 'Supervisor', width: 30 }, { header: 'ID (clave de acceso)', width: 20 }, { header: 'Alta', width: 22 }, { header: 'Estado', width: 12 }, { header: 'Entregado (marca SI cuando se lo compartas)', width: 24 }];
  const lista = [...filas.entries()].sort((a, b) => String(a[1].nombre).localeCompare(String(b[1].nombre)));
  const hace14 = new Date(hoy.getTime() - 14 * 86400000);
  lista.forEach(([id, x]) => {
    const row = ws.addRow([x.nombre, x.zona, x.agencia, x.supervisor, id, x.alta, x.vigente ? 'Vigente' : 'No vigente', x.entregado || '']);
    row.eachCell((c) => { c.font = { name: 'Arial', size: 10.5 }; });
    row.getCell(5).font = { name: 'Arial', size: 11, bold: true }; row.getCell(5).numFmt = '@';
    const m = /^(d{2})-(d{2})-(d{4})$/.exec(x.alta);
    if (m && new Date(+m[3], +m[2] - 1, +m[1]) >= hace14) row.eachCell((c) => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDF1D8' } }; });
    if (!x.vigente) row.eachCell((c) => { c.font = { name: 'Arial', size: 10.5, color: { argb: 'FF8A93A3' } }; });
  });
  ws.getRow(1).eachCell((c) => { c.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF003575' } }; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });
  ws.getRow(1).height = 26; ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: lista.length + 1, column: 8 } };
  const nt = wb.addWorksheet('Notas'); nt.columns = [{ width: 100 }];
  ['RESPALDO DE ACCESOS DEL PORTAL DE TECNICOS', '', 'Solo uso local: no se sube a GitHub ni se publica.', 'Cada tecnico entra con su ID (ultimos 6 caracteres de su RUT, con digito verificador y sin guion; si termina en K, se usa 0).',
    'Este respaldo es acumulado: cuando aparece un tecnico nuevo en la base se agrega solo, con su fecha de alta (fila resaltada 14 dias). Nadie se borra: los que ya no estan figuran como No vigente.',
    'La columna Entregado es para ti: escribe SI cuando le compartas el ID a ese tecnico; el dato se conserva en cada actualizacion.',
    'Se actualiza cada dia con la publicacion de las 11:00.'].forEach((t, i) => { const r = nt.addRow([t]); r.getCell(1).font = i === 0 ? { name: 'Arial', bold: true, size: 12 } : { name: 'Arial', size: 10 }; });
  await wb.xlsx.writeFile(outPath);
  console.log('Respaldo de accesos: ' + lista.length + ' tecnicos en ' + outPath + (previos.size ? (nuevos.length ? ' | NUEVOS: ' + nuevos.join(', ') : ' | sin nuevos') : ' | creado hoy'));
}

async function generarExcelCredenciales(tecnicos, outPath, DATA) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Portal de Tecnicos';
  wb.created = new Date();
  const ws = wb.addWorksheet('Accesos', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = [
    { header: 'Nombre completo', key: 'nombre', width: 34 },
    { header: 'Zona', key: 'zona', width: 10 },
    { header: 'Agencia', key: 'agencia', width: 16 },
    { header: 'Supervisor', key: 'supervisor', width: 30 },
    { header: 'ID (dato de acceso)', key: 'id', width: 20 },
    { header: 'Alta en el portal', key: 'alta', width: 20 },
    { header: 'Visitas del mes', key: 'visitas', width: 11 },
    { header: 'Repetido del mes %', key: 'repm', width: 12 },
    { header: 'Repetido %', key: 'rep', width: 11 },
    { header: 'Infancia %', key: 'inf', width: 11 },
    { header: 'Productos por día', key: 'prod', width: 11 },
    { header: 'NPS', key: 'nps', width: 8 },
  ];
  // Alta: tecnicos que aparecieron despues de armar el registro de tecnicos (portal-supervisor, lib/tecnicos_nuevos.js).
  let reg = null;
  try { reg = JSON.parse(fs.readFileSync('C:/Bases_Tigo/conexion_sql/tecnicos_conocidos.json', 'utf8')); } catch (e) { /* sin registro */ }
  const claveNom = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/s+/g, ' ').trim();
  const alta = (nombre) => { const d = reg && reg.tecnicos && reg.tecnicos[claveNom(nombre)]; return d && d > reg.creado ? 'NUEVO · ' + d.split('-').reverse().join('-') : ''; };
  Object.entries(tecnicos)
    .sort((a, b) => a[1].nombre.localeCompare(b[1].nombre))
    .forEach(([id, t]) => ws.addRow({ nombre: t.nombre, zona: t.zona || '', agencia: t.agencia, supervisor: t.supervisor || '', id, alta: alta(t.nombre),
      visitas: t.repMes ? t.repMes.total : '', repm: t.repMes ? t.repMes.tasa : '', rep: t.reincidencias && t.reincidencias.total ? t.reincidencias.tasa : '', inf: t.infancia && t.infancia.total ? t.infancia.tasa : '',
      prod: t.productividad ? +Number(t.productividad.prodDia).toFixed(2) : '', nps: t.nps && t.nps.nps != null ? +Number(t.nps.nps).toFixed(1) : '' }));
  const headerRow = ws.getRow(1);
  headerRow.eachCell((cell) => {
    cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF003575' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  });
  headerRow.height = 26;
  ws.eachRow({ includeEmpty: false }, (row, n) => {
    if (n === 1) return;
    row.eachCell((cell) => { cell.font = { name: 'Arial', size: 10.5 }; });
    row.getCell('id').font = { name: 'Arial', size: 11, bold: true };
    row.getCell('id').numFmt = '@';
  });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: Object.keys(tecnicos).length + 1, column: 12 } };
  const notas = wb.addWorksheet('Notas');
  notas.columns = [{ width: 100 }];
  [
    'ACCESOS DEL PORTAL DE TECNICOS',
    '',
    'Este archivo es SOLO PARA USO LOCAL. No se sube a GitHub ni se publica en ningun lado.',
    '',
    'Cada tecnico entra en https://supervision360.github.io/portal-tecnicos/ escribiendo solo su ID.',
    'El ID son los ultimos 6 caracteres de su RUT, incluido el digito verificador y sin guion. Si el RUT termina en K, se usa 0.',
    'Desde el 14-10-2026 ya no se usan el nombre ni la clave de 4 digitos.',
    '',
    'Se regenera cada dia con la publicacion de las 11:00.',
  ].forEach((t, i) => {
    const row = notas.addRow([t]);
    row.getCell(1).font = i === 0 ? { name: 'Arial', bold: true, size: 12 } : { name: 'Arial', size: 10 };
    row.getCell(1).alignment = { wrapText: true, vertical: 'top' };
  });
  await wb.xlsx.writeFile(outPath);
  console.log('Excel de accesos generado (local, no se sube):', outPath);
}

main().catch((err) => {
  console.error('ERROR:', err.message);
  process.exitCode = 1;
});
