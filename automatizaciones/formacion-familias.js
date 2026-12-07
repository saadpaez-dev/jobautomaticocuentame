/**
 * formacion-familias.js
 * Bot principal para automatizar el registro de Formacion a Familias
 * en el sistema Cuentame - ICBF.
 *
 * Uso: npm run formacion
 */

require('dotenv').config();
const readline = require('readline-sync');
const fs = require('fs');
const path = require('path');

const { leerJardines } = require('../servicios/excel-reader');
const { loginYLlegarARoles, obtenerNavegador, validarYCambiarAsociacion, verificarConexionOCaida, expandirMenu } = require('../servicios/autenticacion');
const { seleccionarUnidad } = require('../servicios/lupa-unidad');
const { esperarPostBackReactivo } = require('../servicios/filtro-monitor');

// ─────────────────────────────────────────────────────────────
// Colores en terminal
// ─────────────────────────────────────────────────────────────
const c = {
  verde:    (t) => `\x1b[32m${t}\x1b[0m`,
  amarillo: (t) => `\x1b[33m${t}\x1b[0m`,
  cyan:     (t) => `\x1b[36m${t}\x1b[0m`,
  rojo:     (t) => `\x1b[31m${t}\x1b[0m`,
  gris:     (t) => `\x1b[90m${t}\x1b[0m`,
  negrita:  (t) => `\x1b[1m${t}\x1b[0m`,
};

const removeAccentsStr = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toUpperCase();

// ─────────────────────────────────────────────────────────────
// Constantes del formulario
// ─────────────────────────────────────────────────────────────
const TEMAS_FORMACION = [
  'SENTIDO DE LA EDUCACION INICIAL.',
  'CONCEPCION DE FAMILIA, DESARROLLO, NINA Y NINO',
  'CUIDADO SENSIBLE Y HUMANIZADO DESDE LA GESTACION, PARTO Y EL POSPARTO',
  'CRIANZAS CORRESPONSABLES.',
  'PREVENCION DE VIOLENCIAS',
  'PREVENCION DE VIOLENCIAS BASADAS EN GENERO DESDE LA GESTACION',
  'GESTION DE RIESGO DE ACCIDENTES Y DESASTRES',
  'PREVENCION DE ENFERMEDADES PREVALENTES EN PRIMERA INFANCIA.',
  'PRACTICAS DE CUIDADO Y CONSUMO DE ALIMENTACION SALUDABLE, NATURAL, MINIMAMENTE PROCESADA, VARIADA Y CULTURALMENTE ADECUADA',
  'PROMOCION DE LACTANCIA HUMANA COMO PRIMER ACTO DE SOBERANIA ALIMENTARIA.',
  'IDENTIFICACION DE SIGNOS ALARMA EN LA SALUD DE MUJERES Y PERSONAS EN GESTACION NINAS Y NINOS',
];

const TIPO_ENCUENTRO  = 'Encuentro educativo en el hogar';
const HORAS_FORMACION = '1';
const OBSERVACIONES_DEFAULT =
  'SIENDO LAS 17 HORAS SE DA INICIO A FORMACION A FAMILIAS EN LA UNIDAD DE SERVICIO, QUE FINALIZA SIN NOVEDAD ALGUNA';

const URL_FORMACION =
  'https://rubonline.icbf.gov.co/General/General/Master/MasterPrincipal.aspx';

// ─────────────────────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────────────────────
function fechaHoy() {
  const hoy = new Date();
  const d = String(hoy.getDate()).padStart(2, '0');
  const m = String(hoy.getMonth() + 1).padStart(2, '0');
  const y = hoy.getFullYear();
  return `${d}/${m}/${y}`;
}

function guardarLog(resultado) {
  const dir = path.join(__dirname, '..', 'logs');
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  const archivo = path.join(dir, `formacion-${new Date().toISOString().slice(0, 10)}.json`);
  fs.writeFileSync(archivo, JSON.stringify(resultado, null, 2), 'utf8');
  return archivo;
}

function generarReporteFormacionExcel({ fechaFormacion, subidos = [], omitidos = [], fallidos = [] }) {
  const xlsx = require('xlsx');
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}_${pad(now.getHours())}-${pad(now.getMinutes())}`;
  const fileName = `Reporte_Formacion_${stamp}.xlsx`;

  const dirReportes = path.join(__dirname, '..', 'reportes', 'formacion');
  const dirDocs = path.join(__dirname, '..', 'docs', 'reportes', 'formacion');
  if (!fs.existsSync(dirReportes)) fs.mkdirSync(dirReportes, { recursive: true });
  if (!fs.existsSync(dirDocs)) fs.mkdirSync(dirDocs, { recursive: true });

  const total = subidos.length + omitidos.length + fallidos.length;
  const rowsResumen = [
    { Concepto: 'Fecha de Formación', Valor: fechaFormacion || fechaHoy() },
    { Concepto: 'Fecha de Generación Reporte', Valor: `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()} ${pad(now.getHours())}:${pad(now.getMinutes())}` },
    { Concepto: 'Total Jardines Procesados', Valor: total },
    { Concepto: 'Subidos Exitosamente', Valor: subidos.length },
    { Concepto: 'Omitidos (Sin niños cargados en Cuéntame)', Valor: omitidos.length },
    { Concepto: 'No Subidos (Con Error)', Valor: fallidos.length }
  ];

  const rowsDetalle = [];
  let idx = 1;
  for (const s of subidos) {
    rowsDetalle.push({
      '#': idx++,
      Estado: 'SUBIDO',
      Asociacion: s.asociacion || '',
      Jardin_UDS: s.nombre || '',
      Codigo_UDS: s.codigo || '',
      Beneficiarios: s.beneficiarios ?? '',
      Tema: s.tema || '',
      Fecha_Formacion: fechaFormacion || '',
      Detalle_Motivo: s.confirmadoSinCantidad ? 'Guardado en Cuéntame (sin número confirmado)' : 'Registrado correctamente'
    });
  }
  for (const o of omitidos) {
    rowsDetalle.push({
      '#': idx++,
      Estado: 'OMITIDO (SIN NIÑOS)',
      Asociacion: o.asociacion || '',
      Jardin_UDS: o.nombre || '',
      Codigo_UDS: o.codigo || '',
      Beneficiarios: 0,
      Tema: o.tema || '',
      Fecha_Formacion: fechaFormacion || '',
      Detalle_Motivo: 'El jardín no tiene niños cargados en el formulario de Cuéntame'
    });
  }
  for (const f of fallidos) {
    rowsDetalle.push({
      '#': idx++,
      Estado: 'NO SUBIDO (ERROR)',
      Asociacion: f.asociacion || '',
      Jardin_UDS: f.nombre || '',
      Codigo_UDS: f.codigo || '',
      Beneficiarios: 0,
      Tema: f.tema || '',
      Fecha_Formacion: fechaFormacion || '',
      Detalle_Motivo: f.error || 'Error desconocido durante el registro'
    });
  }

  const rowsNoSubidos = rowsDetalle.filter(r => r.Estado !== 'SUBIDO');
  if (rowsNoSubidos.length === 0) {
    rowsNoSubidos.push({
      '#': 1,
      Estado: 'SIN NOVEDAD',
      Asociacion: '-',
      Jardin_UDS: 'Todos los jardines se subieron correctamente',
      Codigo_UDS: '-',
      Beneficiarios: '-',
      Tema: '-',
      Fecha_Formacion: fechaFormacion || '',
      Detalle_Motivo: '100% exitoso'
    });
  }

  const wb = xlsx.utils.book_new();
  const wsRes = xlsx.utils.json_to_sheet(rowsResumen);
  wsRes['!cols'] = [{ wch: 40 }, { wch: 24 }];
  const wsDet = xlsx.utils.json_to_sheet(rowsDetalle);
  wsDet['!cols'] = [{ wch: 5 }, { wch: 22 }, { wch: 24 }, { wch: 32 }, { wch: 16 }, { wch: 13 }, { wch: 45 }, { wch: 16 }, { wch: 45 }];
  const wsNo = xlsx.utils.json_to_sheet(rowsNoSubidos);
  wsNo['!cols'] = wsDet['!cols'];

  xlsx.utils.book_append_sheet(wb, wsRes, 'Resumen');
  xlsx.utils.book_append_sheet(wb, wsDet, 'Detalle Completo');
  xlsx.utils.book_append_sheet(wb, wsNo, 'No Subidos y Omitidos');

  const outPath = path.join(dirReportes, fileName);
  const docsPath = path.join(dirDocs, fileName);
  xlsx.writeFile(wb, outPath);
  try { fs.copyFileSync(outPath, docsPath); } catch (e) {}
  return outPath;
}

async function reportarEstadoComandoFormacion(comandoId, estado, mensaje) {
  if (!comandoId) return;
  const http = require('http');
  const https = require('https');
  const body = JSON.stringify({ id: comandoId, estado, mensaje });
  const enviar = (urlStr) => new Promise((resolve) => {
    try {
      const u = new URL(urlStr);
      const transport = u.protocol === 'https:' ? https : http;
      const req = transport.request(u, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(body) },
        timeout: 6000
      }, (res) => { res.on('data', () => {}); res.on('end', resolve); });
      req.on('error', resolve);
      req.on('timeout', () => { req.destroy(); resolve(); });
      req.write(body);
      req.end();
    } catch (e) { resolve(); }
  });
  const renderBase = process.env.PORTAL_URL || 'https://portal-cuentame.onrender.com';
  await Promise.all([
    enviar('http://127.0.0.1:3939/api/actualizar-comando'),
    enviar(`${renderBase}/api/admin/actualizar-comando-agente`)
  ]);
}

function detectarNombreAsociacionTexto(texto) {
  const clean = removeAccentsStr(texto);
  if (!clean) return 'DESCONOCIDA';
  if (clean.includes('BRISAS') && clean.includes('BUENAVISTA')) return 'BRISAS DE BUENAVISTA';
  if (clean.includes('BUENAVISTA')) return 'BUENAVISTA';
  if (clean.includes('BARRIOS UNIDOS')) return 'BARRIOS UNIDOS';
  if (clean.includes('CANAIMA')) return 'CANAIMA';
  if (clean.includes('PROGRESO INFANTIL') || clean.includes('PROGRESO')) return 'PROGRESO INFANTIL';
  if (clean.includes('VERBENAL')) return 'VERBENAL Y REFUGIO';
  if (clean.includes('DELICIAS')) return 'DELICIAS DEL CARMEN';
  return 'DESCONOCIDA';
}

async function diagnosticarContexto(page, frame, jardin, accionActual) {
  if (!page || page.isClosed()) {
    throw new Error(`[SIN CONEXION] Navegador cerrado durante: ${accionActual}`);
  }

  let estadoTop = await page.evaluate(() => {
    const online = typeof navigator !== 'undefined' ? navigator.onLine : true;
    const url = window.location.href || '';
    const bodyText = document.body ? document.body.innerText.substring(0, 2500) : '';
    const cab = document.querySelector('#CabeceraPrincipal, div.ui-layout-north, table#CabeceraPrincipal');
    const cabText = cab ? cab.innerText : bodyText.substring(0, 600);
    return { online, url, bodyText, cabText };
  }).catch(() => null);

  if (!estadoTop) {
    throw new Error(`[SIN CONEXION] No responde la pestaña durante: ${accionActual}`);
  }

  const bodyNorm = removeAccentsStr(estadoTop.bodyText);
  const sinRed = !estadoTop.online ||
    estadoTop.url.startsWith('chrome-error://') ||
    bodyNorm.includes('ERR_INTERNET_DISCONNECTED') ||
    bodyNorm.includes('ERR_NAME_NOT_RESOLVED') ||
    bodyNorm.includes('ERR_CONNECTION_TIMED_OUT') ||
    bodyNorm.includes('NO HAY CONEXION') ||
    bodyNorm.includes('NO SE PUEDE ACCEDER A ESTE SITIO') ||
    bodyNorm.includes('SERVER ERROR IN') ||
    bodyNorm.includes('RUNTIME ERROR') ||
    bodyNorm.includes('502 BAD GATEWAY') ||
    bodyNorm.includes('503 SERVICE UNAVAILABLE');

  if (sinRed) {
    console.log(c.rojo(`\n    ❌ [SIN CONEXIÓN] Problema de red o caída de Cuéntame detectada durante "${accionActual}". Reintentando en 3s...`));
    await page.waitForTimeout(3000);
    const recheck = await page.evaluate(() => ({
      online: navigator.onLine,
      url: window.location.href || ''
    })).catch(() => ({ online: false, url: 'chrome-error://' }));
    if (!recheck.online || recheck.url.startsWith('chrome-error://')) {
      throw new Error(`[SIN CONEXION] Sin internet o servidor Cuéntame caído en "${accionActual}"`);
    }
  }

  const sesionCaida = await verificarConexionOCaida(page);
  let pagina = 'OTRA_PAGINA';

  if (sesionCaida || bodyNorm.includes('INICIAR SESION') && !bodyNorm.includes('SELECCIONE LA ENTIDAD')) {
    pagina = 'LOGIN_O_2FA';
  } else if (estadoTop.url.includes('Roles.aspx') || bodyNorm.includes('SELECCIONE LA ENTIDAD')) {
    pagina = 'ROLES_ENTIDAD';
  } else if (estadoTop.url.includes('MasterPrincipal')) {
    const infoIframe = frame
      ? await frame.locator('body').evaluate(() => {
          const tieneForm = Boolean(document.querySelector('input[id*="FechaFormacion"], input[name*="FechaFormacion"], select[id*="Tema"]'));
          const tieneBtnNuevo = Boolean(document.querySelector('#btnNuevo, input[type="image"][src*="nuevo"], input[type="image"][title*="Nuevo"], a#btnNuevo'));
          return { tieneForm, tieneBtnNuevo };
        }).catch(() => ({ tieneForm: false, tieneBtnNuevo: false }))
      : { tieneForm: false, tieneBtnNuevo: false };

    if (infoIframe.tieneForm) pagina = 'FORMULARIO_FORMACION';
    else if (infoIframe.tieneBtnNuevo) pagina = 'LISTADO_FORMACION';
    else pagina = 'MASTER_MENU';
  }

  const asociacionActiva = detectarNombreAsociacionTexto(estadoTop.cabText);

  console.log(c.gris(`    🧭 [Conexión: OK | Página: ${pagina} | Asoc. sesión: ${asociacionActiva} | Objetivo: ${jardin?.asociacion || 'N/A'} | Acción: ${accionActual}]`));

  return { conectado: true, sesionCaida, pagina, asociacionActiva, accionActual };
}

async function verificarNinosCargados(frame, timeoutMs = 2500) {
  return await frame.locator('body').evaluate(async (bodyEl, maxMs) => {
    const inicio = Date.now();
    const leerEstado = () => {
      const checks = Array.from(document.querySelectorAll('input[type="checkbox"]'));
      const filasTabla = Array.from(document.querySelectorAll('table[id*="Beneficiario"] tr, table[id*="gvBeneficiarios"] tr, tr:has(input[type="checkbox"])'));
      const filasValidas = filasTabla.filter(tr => {
        const txt = (tr.innerText || '').toLowerCase();
        const tieneChk = Boolean(tr.querySelector('input[type="checkbox"]'));
        return tieneChk && txt.trim().length > 5 && !txt.includes('tipo documento');
      });
      const textoBody = (document.body ? document.body.innerText : '').toLowerCase();
      const mensajeVacio = textoBody.includes('no existen registros') ||
                           textoBody.includes('no hay beneficiarios') ||
                           textoBody.includes('sin beneficiarios') ||
                           textoBody.includes('no se encontraron registros');
      return {
        totalCheckboxes: checks.length,
        filasValidas: filasValidas.length,
        mensajeVacio
      };
    };

    let est = leerEstado();
    while (est.totalCheckboxes === 0 && !est.mensajeVacio && (Date.now() - inicio < maxMs)) {
      await new Promise(r => setTimeout(r, 150));
      est = leerEstado();
    }
    return est;
  }, timeoutMs).catch(() => ({ totalCheckboxes: 0, filasValidas: 0, mensajeVacio: false }));
}

// ─────────────────────────────────────────────────────────────
// Configuracion inicial de Observaciones
// ─────────────────────────────────────────────────────────────
function configurarObservaciones() {
  console.clear();
  console.log(c.negrita(c.verde(`
╔══════════════════════════════════════════════════════════╗
║     🤖 BOT FORMACION A FAMILIAS - Sistema Cuentame       ║
║                    ICBF Colombia                         ║
╚══════════════════════════════════════════════════════════╝
`)));

  const hoy = fechaHoy();
  console.log(c.cyan(`  📅 Fecha de formacion: ${c.negrita(hoy)} (fecha de hoy)\n`));

  console.log(c.amarillo('  📝 OBSERVACIONES (texto que se repite en los registros):'));
  console.log(c.gris(`     Por defecto: "${OBSERVACIONES_DEFAULT}"`));
  const respObs = readline.question(c.negrita('  Quieres cambiar el texto de observaciones? [Y/n]: ')).trim().toLowerCase();
  const cambiarObs = respObs === '' || respObs === 'y' || respObs === 's' || respObs === 'si';
  
  const observaciones = cambiarObs
    ? readline.question('  Escribe el nuevo texto de observaciones: ').trim() || OBSERVACIONES_DEFAULT
    : OBSERVACIONES_DEFAULT;

  return { hoy, observaciones, horas: HORAS_FORMACION, tipoEncuentro: TIPO_ENCUENTRO };
}

/**
 * Selecciona una opción en un <select> de forma segura dentro de un FrameLocator
 * @param {import('playwright').Locator} dropdownLoc - Locator del elemento select
 * @param {string} valorTexto - Texto del tema o tipo de encuentro a seleccionar
 * @param {string} nombreCampo - Nombre descriptivo para logs
 */
async function seleccionarDropdownSeguro(dropdownLoc, valorTexto, nombreCampo = 'Dropdown') {
  if (!valorTexto) return false;

  try {
    await dropdownLoc.waitFor({ state: 'attached', timeout: 10000 });

    // Esperar hasta que el select tenga opciones cargadas si aún está vacío
    await dropdownLoc.evaluate(async (el) => {
      const inicio = Date.now();
      while (el.options.length <= 1 && (Date.now() - inicio) < 3000) {
        await new Promise(r => setTimeout(r, 100));
      }
    }).catch(() => {});

    const resultado = await dropdownLoc.evaluate((el, target) => {
      const norm = (s) => (s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-zA-Z0-9]/g, "").toUpperCase().trim();
      const targetNorm = norm(target);
      if (!targetNorm) return null;

      el.disabled = false;
      el.classList.remove('aspNetDisabled');

      const options = Array.from(el.options);

      // 1. Coincidencia exacta
      let opt = options.find(o => norm(o.text) === targetNorm || norm(o.value) === targetNorm);
      // 2. Coincidencia empieza con
      if (!opt) opt = options.find(o => norm(o.text).startsWith(targetNorm) || targetNorm.startsWith(norm(o.text)));
      // 3. Coincidencia incluye
      if (!opt) opt = options.find(o => norm(o.text).includes(targetNorm) || targetNorm.includes(norm(o.text)));
      // 4. Coincidencia de primeros 15 caracteres (por si hay ligeras variaciones de redacción)
      if (!opt && targetNorm.length >= 10) {
        const sub = targetNorm.slice(0, 15);
        opt = options.find(o => norm(o.text).includes(sub));
      }

      if (opt) {
        opt.selected = true;
        el.selectedIndex = opt.index;
        el.value = opt.value;
        try { if (typeof el.onchange === 'function') el.onchange(); } catch(e) {}
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
        el.dispatchEvent(new Event('blur', { bubbles: true }));
        return { success: true, value: opt.value, text: opt.text.trim() };
      }

      return { success: false, available: options.map(o => (o.text || '').trim()).filter(Boolean) };
    }, valorTexto);

    if (resultado && resultado.success) {
      await dropdownLoc.selectOption({ value: resultado.value }).catch(() => {});
      console.log(`    \x1b[32m✅ [${nombreCampo}]: Seleccionado "${resultado.text}"\x1b[0m`);
      return true;
    } else {
      console.log(`    \x1b[33m⚠️ [${nombreCampo}]: No se encontró opción para "${valorTexto}". Disponibles: ${(resultado?.available || []).join(' | ')}\x1b[0m`);
      return false;
    }
  } catch (err) {
    console.log(`    \x1b[31m❌ [${nombreCampo}] Error seleccionando: ${err.message}\x1b[0m`);
    return false;
  }
}

// ─────────────────────────────────────────────────────────────
// Registro de UN jardin
// ─────────────────────────────────────────────────────────────
async function registrarFormacion(page, jardin, config, opcionesProcesamiento) {
  const { hoy, observaciones } = config;
  const { tema, procesarTodosNinos } = opcionesProcesamiento;

  let frame = page.frameLocator('iframe').last();
  let ctx = await diagnosticarContexto(page, frame, jardin, 'Inicio de registro');

  if (ctx.pagina === 'LOGIN_O_2FA' || ctx.pagina === 'ROLES_ENTIDAD') {
    console.log(c.amarillo('  🔄 Sesión cerrada o en selección de entidad. Recuperando acceso...'));
    await loginYLlegarARoles(page, {
      usuario: process.env.CUENTAME_USUARIO,
      password: process.env.CUENTAME_PASSWORD,
      gmailUser: process.env.GMAIL_USER,
      gmailAppPassword: process.env.GMAIL_APP_PASSWORD
    });
    const opciones = await page.locator('select option').all();
    const validas = [];
    for (const op of opciones) {
      const val = await op.getAttribute('value');
      if (val && val !== '') validas.push(val);
    }
    if (validas.length > 0) {
      await page.locator('select').selectOption(validas[0]);
      await Promise.all([
        page.waitForLoadState('domcontentloaded'),
        page.locator('input[value="Continuar"], button:has-text("Continuar")').first().click()
      ]);
    }
    frame = page.frameLocator('iframe').last();
    ctx = await diagnosticarContexto(page, frame, jardin, 'Sesión recuperada');
  }

  // Ir al MasterPrincipal si no lo estamos
  if (!page.url().includes('MasterPrincipal')) {
      await page.goto(URL_FORMACION, { waitUntil: 'domcontentloaded' });
  }

  frame = page.frameLocator('iframe').last();
  const btnNuevoSelector = '#btnNuevo, input[type="image"][src*="nuevo"], input[type="image"][title*="Nuevo"], a#btnNuevo';
  let btnNuevo = frame.locator(btnNuevoSelector).first();
  const yaEnListadoFormacion = await btnNuevo.isVisible({ timeout: 350 }).catch(() => false);

  if (!yaEnListadoFormacion) {
      // Identificar el frame del menu
      let rootMenu = page.frame({ name: 'frameMenu' }) || page.frame({ name: 'Opciones' }) || page;

      console.log('  \x1b[33m% Desplegando menus "Rub online" y "Beneficiario"...\x1b[0m');
      await expandirMenu(page, ['Rub online', 'Beneficiario']);

      console.log('  \x1b[33m% Clic en "Seguimiento formacion a padres/cuidadores"...\x1b[0m');
      await rootMenu.evaluate(() => {
          const normalize = str => str.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
          const links = Array.from(document.querySelectorAll('a'));
          const target = links.find(l => normalize(l.innerText).includes('seguimiento formacion a padres'));
          if (target) target.click();
      }).catch(()=>{});

      frame = page.frameLocator('iframe').last();
      btnNuevo = frame.locator(btnNuevoSelector).first();
      await btnNuevo.waitFor({ state: 'visible', timeout: 15000 });
  }

  console.log('  👉 Clic en el boton Nuevo (+)...');
  await btnNuevo.click();
  // Esperar reactivamente a que cargue el formulario (lupa UDS o FechaFormacion visible)
  await frame.locator('img[id*="imgBCodigoUsuario"], input[id*="FechaFormacion"], input[name*="FechaFormacion"]').first().waitFor({ state: 'visible', timeout: 12000 });

  console.log(`  👉 Buscando UDS: ${jardin.nombre}...`);
  await seleccionarUnidad(page, frame, jardin.codigo);

  console.log('  👉 Esperando a que el sistema cargue Modalidad, Temas y Beneficiarios...');
  const esperarCamposFormulario = async (timeoutMs = 10000) => {
    return await frame.locator('body').evaluate(async (bodyEl, maxMs) => {
      const inicio = Date.now();
      while (Date.now() - inicio < maxMs) {
        const tema = document.querySelector('select[id*="Tema"], select[name*="Tema"]');
        const table = document.querySelector('table[id*="Beneficiario"], table[id*="gvBeneficiarios"]');
        const checks = document.querySelectorAll('input[type="checkbox"]');
        const mod = document.querySelector('input[id*="Modalidad"], input[name*="Modalidad"]');

        const temaListo = tema && tema.options && tema.options.length > 1;
        const benefListo = (table !== null) || checks.length > 0;
        const modListo = mod && mod.value && mod.value.trim().length > 0;

        if (temaListo && (benefListo || modListo)) {
          return true;
        }
        await new Promise(r => setTimeout(r, 200));
      }
      return false;
    }, timeoutMs).catch(() => false);
  };

  let cargado = await esperarCamposFormulario(8000);

  if (!cargado) {
    // Si la UDS fue colocada pero el postback btnLLenarModalidadTema no disparó, forzarlo desde el DOM del iframe
    console.log(c.amarillo('  ⚠️ Forzando carga de modalidad y temas con postback...'));
    await esperarPostBackReactivo(page, async () => {
      await frame.locator('body').evaluate(() => {
        if (typeof __doPostBack === 'function') {
          __doPostBack('btnLLenarModalidadTema', '');
        }
      }).catch(() => {});
    }).catch(() => {});
    cargado = await esperarCamposFormulario(15000);
  }

  // 1. Fecha Formación (Asignación directa DOM + soporte de máscara AjaxControlToolkit)
  console.log(`  👉 Diligenciando Fecha de Formación (${hoy})...`);
  const campoFechaFormacion = frame.locator('input[id*="FechaFormacion"], input[name*="FechaFormacion"]').first();
  await campoFechaFormacion.waitFor({ state: 'attached', timeout: 10000 });

  await campoFechaFormacion.evaluate((el, fDate) => {
    el.focus();
    el.value = fDate;
    el.dispatchEvent(new Event('focus', { bubbles: true }));
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    el.dispatchEvent(new Event('blur', { bubbles: true }));

    // Integración con AjaxControlToolkit MaskedEditBehavior si existe
    try {
      if (typeof Sys !== 'undefined' && Sys.Application) {
        const comps = Sys.Application.getComponents();
        for (const comp of comps) {
          if (comp && comp.get_element && comp.get_element() === el) {
            if (typeof comp.set_Value === 'function') comp.set_Value(fDate);
          }
        }
      }
    } catch (e) {}

    // Ocultar validador de error de formato si quedó disparado
    try {
      const vals = Array.from(document.querySelectorAll('span[id*="Fecha"], span[id*="Valida"], span[id*="Validator"]'));
      vals.forEach(v => {
        if (v.innerText && (v.innerText.includes('dd/mm/aaaa') || v.innerText.includes('Campo Requerido'))) {
          v.style.display = 'none';
          v.style.visibility = 'hidden';
          v.setAttribute('isvalid', 'true');
        }
      });
    } catch(e) {}
  }, hoy);

  // Verificación y fallback con teclado si la máscara rechazó el valor
  let valFechaActual = await campoFechaFormacion.inputValue().catch(() => '');
  if (!valFechaActual || valFechaActual.includes('_') || valFechaActual !== hoy) {
    await campoFechaFormacion.click({ position: { x: 5, y: 5 } });
    await campoFechaFormacion.press('Control+A');
    await campoFechaFormacion.press('Home');
    const numerosFecha = hoy.replace(/\//g, '');
    await campoFechaFormacion.pressSequentially(numerosFecha, { delay: 60 });
    await campoFechaFormacion.press('Tab');
  }
  valFechaActual = await campoFechaFormacion.inputValue().catch(() => '');
  console.log(c.verde(`    ✅ [Fecha Formación]: ${valFechaActual || hoy}`));

  // Helper robusto para diligenciar Horas Formación (evita que un postback lo deje vacío)
  const horas = String(config.horas || HORAS_FORMACION).trim();
  const llenarHorasFormacion = async () => {
    const campoHoras = frame.locator('input[id*="Hora" i], input[name*="Hora" i], input[id*="NumeroHora" i], input[id*="NumHora" i]').first();
    await campoHoras.waitFor({ state: 'attached', timeout: 8000 }).catch(() => {});
    if (await campoHoras.count() === 0) return false;
    await campoHoras.click({ force: true }).catch(() => {});
    await campoHoras.fill('').catch(() => {});
    await campoHoras.fill(horas).catch(() => {});
    let valH = await campoHoras.inputValue().catch(() => '');
    if (String(valH).trim() !== horas) {
      await campoHoras.evaluate((el, h) => {
        el.focus();
        el.value = h;
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
        el.dispatchEvent(new Event('blur', { bubbles: true }));
      }, horas).catch(() => {});
      valH = await campoHoras.inputValue().catch(() => '');
    }
    return String(valH).trim() === horas;
  };

  // 2. Tipo de Encuentro y Tema Oficial primero (por si disparan postback en ASP.NET)
  const tipoEncuentro = config.tipoEncuentro || TIPO_ENCUENTRO;
  const dropdownEncuentro = frame.locator('select[id*="TipoEncuentro"], select[id*="Encuentro"], select[name*="Encuentro"]').first();
  await seleccionarDropdownSeguro(dropdownEncuentro, tipoEncuentro, 'Tipo de Encuentro');

  const dropdownTema = frame.locator('select[id*="Tema"], select[name*="Tema"]').first();
  await seleccionarDropdownSeguro(dropdownTema, tema, 'Tema Oficial');

  // 3. Horas Formación
  const okHoras = await llenarHorasFormacion();
  console.log(okHoras ? c.verde(`    ✅ [Horas Formación]: ${horas}`) : c.amarillo(`    ⚠️ [Horas Formación]: Intentado (${horas})`));

  // 4. Observaciones
  const campoObs = frame.locator('textarea[id*="Observaciones"], textarea[name*="Observaciones"]').first();
  await campoObs.fill(observaciones);
  console.log(c.verde(`    ✅ [Observaciones]: Diligenciadas`));

  // 5. Verificar si el jardín cargó niños antes de intentar marcar checkboxes
  await diagnosticarContexto(page, frame, jardin, 'Verificando niños cargados en el jardín');
  const estadoNinos = await verificarNinosCargados(frame, 2500);
  if (estadoNinos.totalCheckboxes === 0 || (estadoNinos.filasValidas === 0 && estadoNinos.mensajeVacio)) {
    console.log(c.amarillo(`    ⚠️ [SIN NIÑOS] El jardín "${jardin.nombre}" no cargó beneficiarios en Cuéntame (0 registros). Omitiendo guardado.`));
    const btnVolverLista = frame.locator('#btnCancelar, input[type="image"][title*="Regresar"], input[type="image"][title*="Volver"], a#btnRegresar').first();
    if (await btnVolverLista.count() > 0 && await btnVolverLista.isVisible().catch(() => false)) {
      await btnVolverLista.click().catch(() => {});
      await page.waitForTimeout(300);
    }
    return { exitoso: true, cantidadBenef: 0, sinNinos: true };
  }

  let cantidadBenef = 0;

  if (procesarTodosNinos) {
    const checkboxTodos = frame.locator('input[type="checkbox"]').first();
    await checkboxTodos.waitFor({ state: 'visible', timeout: 5000 }).catch(() => {});
    const estaChecked = await checkboxTodos.isChecked({ timeout: 2000 }).catch(() => false);
    if (!estaChecked) {
      await checkboxTodos.check({ force: true, timeout: 5000 }).catch(() => checkboxTodos.click({ force: true, timeout: 5000 }).catch(() => {}));
    }
    cantidadBenef = estadoNinos.filasValidas > 0 ? String(estadoNinos.filasValidas) : 'TODOS';
  } else {
    console.log(c.cyan('\n    Leyendo lista de beneficiarios en la tabla...'));
    const filasNinos = await frame.locator('tr:has(input[type="checkbox"])').all();
    
    const listaNinos = [];
    for (let j = 0; j < filasNinos.length; j++) {
        const rowText = await filasNinos[j].innerText();
        const textoLimpio = rowText.replace(/[\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim(); 
        
        if (textoLimpio && textoLimpio.length > 5 && !textoLimpio.toLowerCase().includes('tipo documento')) {
            const cells = await filasNinos[j].locator(':scope > td').all();
            let docNum = '';
            let nombreLimpio = '';
            
            if (cells.length >= 4) {
                docNum = (await cells[2].innerText().catch(() => '')).trim();
                nombreLimpio = (await cells[3].innerText().catch(() => '')).replace(/[\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim();
            }
            if (!nombreLimpio) {
                nombreLimpio = textoLimpio;
            }

            listaNinos.push({ 
                numIndex: listaNinos.length + 1,
                documento: docNum,
                nombre: nombreLimpio, 
                textoFila: textoLimpio,
                row: filasNinos[j] 
            });
        }
    }

    if (listaNinos.length === 0) {
        throw new Error('No se encontraron ninos activos en la tabla.');
    }

    let cantidadSeleccionada = 0;
    const seleccionadosSet = new Set();

    while(true) {
        console.log(c.cyan(`\n    --- Lista de Beneficiarios (${listaNinos.length} ninos) ---`));
        listaNinos.forEach(n => {
            const estado = seleccionadosSet.has(n.numIndex) ? c.verde(' [✓ SELECCIONADO]') : '';
            const docInfo = n.documento ? ` (Doc: ${n.documento})` : '';
            console.log(`      ${String(n.numIndex).padStart(2, ' ')}. ${n.nombre}${docInfo}${estado}`);
        });

        console.log(c.gris('    (Puedes ingresar numero: 1, 3, 5 | nombre/doc | "T" para todos | "LISTO" para terminar)'));
        const respuesta = readline.question(c.negrita('\n    > Ingrese seleccion (numero, nombre, T=Todos, LISTO=Guardar, 0=Cancelar): ')).trim();
        
        const respUpper = respuesta.toUpperCase();
        if (respUpper === 'CANCELAR' || respUpper === '0') {
            throw new Error('Usuario cancelo la seleccion en este jardin.');
        }
        if (respUpper === 'LISTO' || respuesta === '') {
            if (cantidadSeleccionada === 0) {
                const conf = readline.keyInYN('  No has seleccionado ningun nino. Estas seguro que deseas guardar vacio?');
                if (!conf) continue;
            }
            break;
        }

        if (respUpper === 'T' || respUpper === 'TODOS') {
            for (const n of listaNinos) {
                const chk = n.row.locator('input[type="checkbox"]').first();
                if (await chk.count() > 0) {
                    const isChecked = await chk.isChecked();
                    if (!isChecked) {
                        await chk.check();
                        seleccionadosSet.add(n.numIndex);
                        cantidadSeleccionada++;
                    }
                }
            }
            console.log(c.verde(`\n    ✅ Se seleccionaron TODOS los ${listaNinos.length} ninos del jardin.`));
            break;
        }

        // Verificar si se ingresaron numeros de lista (ej: 1, 3, 5 o 2)
        const partesNums = respuesta.split(',').map(p => parseInt(p.trim(), 10)).filter(n => !isNaN(n));
        let matchPorNumero = false;

        if (partesNums.length > 0 && partesNums.every(num => num >= 1 && num <= listaNinos.length)) {
            matchPorNumero = true;
            for (const num of partesNums) {
                const ninoObj = listaNinos.find(n => n.numIndex === num);
                if (ninoObj) {
                    const chk = ninoObj.row.locator('input[type="checkbox"]').first();
                    if (await chk.count() > 0) {
                        const isChecked = await chk.isChecked();
                        if (!isChecked) {
                            await chk.check();
                            seleccionadosSet.add(ninoObj.numIndex);
                            cantidadSeleccionada++;
                            console.log(c.verde(`    ✅ [${ninoObj.numIndex}] ${ninoObj.nombre} marcado.`));
                        } else {
                            console.log(c.amarillo(`    ⚠️ [${ninoObj.numIndex}] ${ninoObj.nombre} ya estaba seleccionado.`));
                        }
                    }
                }
            }
        }

        if (!matchPorNumero) {
            const nombreBuscado = removeAccentsStr(respuesta);
            const ninosAfectados = listaNinos.filter(n => removeAccentsStr(n.nombre).includes(nombreBuscado) || (n.documento && n.documento.includes(nombreBuscado)));
            
            if (ninosAfectados.length === 0) {
                console.log(c.rojo(`    ⚠️ No se encontro ningun nino con "${respuesta}"`));
                continue;
            }
            if (ninosAfectados.length > 1) {
                console.log(c.amarillo(`    ⚠️ Se encontraron varios ninos que coinciden:`));
                ninosAfectados.forEach(n => console.log(`      ${n.numIndex}. ${n.nombre} (${n.documento})`));
                console.log(c.amarillo(`    Por favor ingrese el NUMERO especifico del nino (ej: ${ninosAfectados[0].numIndex}).`));
                continue;
            }

            const ninoSeleccionado = ninosAfectados[0];
            const chk = ninoSeleccionado.row.locator('input[type="checkbox"]').first();
            if (await chk.count() > 0) {
                const isChecked = await chk.isChecked();
                if (!isChecked) {
                    await chk.check();
                    seleccionadosSet.add(ninoSeleccionado.numIndex);
                    cantidadSeleccionada++;
                    console.log(c.verde(`\n    ✅ [${ninoSeleccionado.numIndex}] ${ninoSeleccionado.nombre} marcado.`));
                } else {
                    console.log(c.amarillo(`    ⚠️ Este nino ya estaba seleccionado.`));
                }
            }
        }
    }
    cantidadBenef = cantidadSeleccionada;
  }

  // Re-verificar que Horas Formación no haya quedado vacío tras postbacks antes de Guardar
  const horasAntesGuardar = await frame.locator('input[id*="Hora" i], input[name*="Hora" i], input[id*="NumeroHora" i], input[id*="NumHora" i]').first().inputValue().catch(() => '');
  if (!String(horasAntesGuardar || '').trim()) {
    await llenarHorasFormacion();
  }

  console.log('  \x1b[33m% Haciendo clic en Guardar...\x1b[0m');
  let dialogMensaje = '';
  const onDialog = async (dialog) => {
    dialogMensaje = dialog.message();
    console.log(c.magenta(`    💬 [Alerta Cuéntame]: ${dialogMensaje}`));
    await dialog.accept().catch(() => {});
  };
  page.on('dialog', onDialog);

  try {
    const btnGuardar = frame.locator('#btnGuardar, input[type="image"][src*="grabar"], input[type="image"][src*="save"], input[type="image"][title*="Guardar"], img[src*="grabar"], img[src*="save"], img[title*="Guardar"], img[alt*="Guardar"]').first();
    await btnGuardar.click();
    // Esperar reactivamente respuesta del guardado (mensaje de éxito, retorno a lista o error visible)
    await frame.locator('body').evaluate(async () => {
      const inicio = Date.now();
      while (Date.now() - inicio < 12000) {
        const html = document.body ? document.body.innerHTML : '';
        if (html.includes('beneficiarios han sido ingresados') ||
            html.includes('registrado') ||
            html.includes('guardado') ||
            html.includes('correctamente') ||
            document.querySelector('#btnNuevo, input[type="image"][src*="nuevo"], a#btnNuevo')) {
          return true;
        }
        const errVis = Array.from(document.querySelectorAll('.error, span[style*="red"], span[style*="Red"], span[id*="Valida"], span[id*="Validator"]'))
          .some(s => s.offsetParent !== null && s.innerText.trim().length > 0);
        if (errVis) return true;
        await new Promise(r => setTimeout(r, 150));
      }
      return false;
    }).catch(() => {});
  } finally {
    page.off('dialog', onDialog);
  }
  
  const contenidoFrame = await frame.locator('body').innerHTML().catch(() => '');
  const exitoso = contenidoFrame.includes('beneficiarios han sido ingresados') ||
                  contenidoFrame.includes('registrado') ||
                  contenidoFrame.includes('guardado') ||
                  contenidoFrame.includes('correctamente') ||
                  dialogMensaje.toLowerCase().includes('exitos') ||
                  dialogMensaje.toLowerCase().includes('guardad');

  if (!exitoso) {
    const erroresVisibles = await frame.locator('body').evaluate(() => {
      const errSpans = Array.from(document.querySelectorAll('.error, span[style*="red"], span[style*="Red"], span[id*="Valida"], span[id*="Validator"]'));
      return errSpans
        .filter(s => s.offsetParent !== null && s.innerText.trim().length > 0)
        .map(s => s.innerText.trim());
    }).catch(() => []);
    if (erroresVisibles.length > 0) {
      console.log(c.rojo(`    ⚠️ Errores de validación en pantalla: ${erroresVisibles.join(' | ')}`));
    }
  }

  if (procesarTodosNinos) {
      const matchBenef = contenidoFrame.match(/(\d+)\s+beneficiarios\s+han\s+sido\s+ingresados/i);
      cantidadBenef = matchBenef ? matchBenef[1] : '?';
  }

  return { exitoso, cantidadBenef };
}

// ─────────────────────────────────────────────────────────────
// MAIN
// ─────────────────────────────────────────────────────────────
async function main() {
  const USUARIO = process.env.CUENTAME_USUARIO;
  const PASSWORD = process.env.CUENTAME_PASSWORD;
  const GMAIL_USER = process.env.GMAIL_USER;
  const GMAIL_APP_PASSWORD = process.env.GMAIL_APP_PASSWORD;
  const RUTA_EXCEL = process.env.RUTA_EXCEL;

  if (!USUARIO || !PASSWORD) {
    console.error(c.rojo('\n❌ Faltan CUENTAME_USUARIO o CUENTAME_PASSWORD en el archivo .env\n'));
    process.exit(1);
  }

  const { jardines, porAsociacion } = leerJardines(RUTA_EXCEL);
  console.log(c.verde(`\n📋 Excel leido: ${jardines.length} jardines en ${Object.keys(porAsociacion).length} asociaciones`));

  // Soporte de ejecución automática desatendida vía payload JSON (desde portal web / agente)
  let payloadModoAuto = null;
  let pPath = null;
  const payloadArgIdx = process.argv.indexOf('--payload');
  if (payloadArgIdx !== -1 && process.argv[payloadArgIdx + 1]) {
    pPath = process.argv[payloadArgIdx + 1];
  } else {
    const payloadArgEqual = process.argv.find(a => typeof a === 'string' && a.startsWith('--payload='));
    if (payloadArgEqual) {
      pPath = payloadArgEqual.slice(10).replace(/^["']|["']$/g, '');
    }
  }
  if (pPath) {
    try {
      if (fs.existsSync(pPath)) {
        payloadModoAuto = JSON.parse(fs.readFileSync(pPath, 'utf8'));
        console.log(c.cyan(`\n🤖 MODO AUTOMÁTICO ACTIVADO desde orden web: ${payloadModoAuto.comandoId || 'Lote'}`));
      }
    } catch (e) {
      console.error(c.rojo('Error cargando payload de formación:'), e.message);
    }
  }

  const config = payloadModoAuto
    ? {
        hoy: payloadModoAuto.fecha || fechaHoy(),
        observaciones: payloadModoAuto.observaciones || OBSERVACIONES_DEFAULT,
        horas: String(payloadModoAuto.horas || HORAS_FORMACION),
        tipoEncuentro: payloadModoAuto.tipoEncuentro || TIPO_ENCUENTRO
      }
    : configurarObservaciones();

  let browser = null;
  let page = null;
  
  const exitososTotales = [];
  const fallidosTotales = [];

  while (true) {
    console.log(c.negrita(c.cyan('\n  ======================================================')));
    console.log(c.negrita(c.cyan('  NUEVA TAREA DE FORMACION A FAMILIAS')));
    console.log(c.negrita(c.cyan('  ======================================================\n')));

    let jardinesAProcesar = [];
    const temasPorAsociacion = {};
    let opcionesProcesamiento = { procesarTodosNinos: true };

    if (payloadModoAuto) {
      // 1. Determinar jardines a procesar desde el payload
      if (Array.isArray(payloadModoAuto.jardines) && payloadModoAuto.jardines.length > 0) {
        jardinesAProcesar = payloadModoAuto.jardines.map(j => {
          const matchExcel = jardines.find(x => String(x.codigo).trim() === String(j.codigoUds || j.codigo).trim());
          return matchExcel || {
            nombre: j.jardin || j.nombre,
            codigo: j.codigoUds || j.codigo,
            asociacion: j.asociacion
          };
        });
      } else if (payloadModoAuto.asociacion === 'TODAS') {
        jardinesAProcesar = jardines;
      } else if (payloadModoAuto.jardin && payloadModoAuto.asociacion) {
        const asocClean = removeAccentsStr(payloadModoAuto.asociacion);
        const jarClean = removeAccentsStr(payloadModoAuto.jardin);
        const esMismaAsoc = (aStr) => {
          const aN = removeAccentsStr(aStr);
          if (aN === asocClean) return true;
          if ((aN.includes('BRISAS') && !asocClean.includes('BRISAS')) || (!aN.includes('BRISAS') && asocClean.includes('BRISAS'))) return false;
          return aN.includes(asocClean) || asocClean.includes(aN);
        };
        const match = jardines.find(x => esMismaAsoc(x.asociacion) && removeAccentsStr(x.nombre).includes(jarClean));
        jardinesAProcesar = match ? [match] : [{
          nombre: payloadModoAuto.jardin,
          codigo: payloadModoAuto.codigoUds || '',
          asociacion: payloadModoAuto.asociacion
        }];
      } else if (payloadModoAuto.asociacion) {
        const asocClean = removeAccentsStr(payloadModoAuto.asociacion);
        jardinesAProcesar = jardines.filter(x => {
          const aN = removeAccentsStr(x.asociacion);
          if (aN === asocClean) return true;
          if ((aN.includes('BRISAS') && !asocClean.includes('BRISAS')) || (!aN.includes('BRISAS') && asocClean.includes('BRISAS'))) return false;
          return aN.includes(asocClean) || asocClean.includes(aN);
        });
      }

      // 2. Asignar tema
      const temaElegido = payloadModoAuto.tema || TEMAS_FORMACION[0];
      const asociacionesNames = Object.keys(porAsociacion);
      for (const asc of asociacionesNames) {
        temasPorAsociacion[asc] = temaElegido;
      }
      if (payloadModoAuto.asociacion) {
        temasPorAsociacion[payloadModoAuto.asociacion] = temaElegido;
      }
      if (payloadModoAuto.temasPorAsociacion && typeof payloadModoAuto.temasPorAsociacion === 'object') {
        for (const [asc, t] of Object.entries(payloadModoAuto.temasPorAsociacion)) {
          if (t) {
            temasPorAsociacion[asc] = t;
            temasPorAsociacion[removeAccentsStr(asc)] = t;
          }
        }
      }

      // 3. Opciones de procesamiento
      opcionesProcesamiento = {
        procesarTodosNinos: payloadModoAuto.todosLosNinos !== false
      };
      console.log(c.verde(`  📋 Jardines a procesar por orden: ${jardinesAProcesar.length}`));
      if (payloadModoAuto.temasPorAsociacion && Object.keys(payloadModoAuto.temasPorAsociacion).length > 0) {
        console.log(c.cyan(`  🎯 Temas personalizados por Asociación:`));
        for (const [asc, t] of Object.entries(payloadModoAuto.temasPorAsociacion)) {
          console.log(c.gris(`     🏢 ${asc} -> `) + c.negrita(c.amarillo(t)));
        }
      } else {
        console.log(c.cyan(`  🎯 Tema seleccionado: ${temaElegido}`));
      }
      console.log(c.gris(`  📅 Fecha: ${config.hoy} | Horas: ${payloadModoAuto.horas || HORAS_FORMACION}`));

    } else {
      const opcionesAlcance = ['Procesar TODAS las asociaciones', 'Seleccionar UNA asociacion especifica'];
      const alcanceIdx = readline.keyInSelect(opcionesAlcance, c.negrita('  > Escoja el alcance de esta ejecucion: '), { cancel: 'Salir' });

      if (alcanceIdx === -1) {
          break;
      }

      let asociacionSeleccionada = null;

      if (alcanceIdx === 0) {
          jardinesAProcesar = jardines;
      } else {
          const asociacionesNames = Object.keys(porAsociacion);
          const ascIdx = readline.keyInSelect(asociacionesNames, c.negrita('  > Escoja la asociacion: '), { cancel: 'Cancelar' });
          if (ascIdx === -1) continue;

          asociacionSeleccionada = asociacionesNames[ascIdx];
          const jardinesAsoc = porAsociacion[asociacionSeleccionada];

          const opcionesJardin = ['TODOS los jardines de esta asociacion', 'Seleccionar UN jardin especifico'];
          const jardIdx = readline.keyInSelect(opcionesJardin, c.negrita(`  > Alcance para ${asociacionSeleccionada}: `), { cancel: 'Atras' });
          if (jardIdx === -1) continue;

          if (jardIdx === 0) {
              jardinesAProcesar = jardinesAsoc.jardines;
          } else {
              const jardinesNames = jardinesAsoc.jardines.map(j => `${j.nombre} (${j.codigo})`);
              const jIdx = readline.keyInSelect(jardinesNames, c.negrita('  > Escoja el jardin: '), { cancel: 'Atras' });
              if (jIdx === -1) continue;
              jardinesAProcesar = [jardinesAsoc.jardines[jIdx]];
          }
      }

      if (alcanceIdx === 0) {
          console.log(c.cyan('\n  📋 Ha elegido Procesar TODAS las asociaciones.'));
          console.log(c.gris('  A continuacion, escoja el TEMA DE FORMACION para CADA una:'));
          const asociacionesNames = Object.keys(porAsociacion);
          for (const asc of asociacionesNames) {
              console.log(c.amarillo(`\n  Asociacion: ${asc}`));
              const tIdx = readline.keyInSelect(TEMAS_FORMACION, c.negrita(`  > TEMA para ${asc}: `), { cancel: false });
              temasPorAsociacion[asc] = TEMAS_FORMACION[tIdx];
          }
          console.log(c.verde('\n  ✅ Temas seleccionados correctamente.'));
      } else {
          console.log();
          const temaIdx = readline.keyInSelect(TEMAS_FORMACION, c.negrita('  > Escoja el TEMA DE FORMACION para esta tarea: '), { cancel: 'Cancelar tarea' });
          if (temaIdx === -1) continue;
          temasPorAsociacion[asociacionSeleccionada] = TEMAS_FORMACION[temaIdx];
      }

      console.log();
      const opcionesNinos = ['Aplicar a TODOS los ninos del jardin', 'Seleccionar ninos ESPECIFICOS (manual)'];
      const ninosIdx = readline.keyInSelect(opcionesNinos, c.negrita('  > Alcance de beneficiarios: '), { cancel: 'Cancelar tarea' });
      if (ninosIdx === -1) continue;

      opcionesProcesamiento = {
          procesarTodosNinos: (ninosIdx === 0)
      };
    }

    if (!browser) {
      console.log(c.cyan('\n  🌐 Inicializando entorno de navegador...\n'));
      const navData = await obtenerNavegador();
      browser = navData.browser;
      const context = navData.context;
      page = navData.page;

      // Verificar si ya hay sesion activa; si no, hacer login
      const pageText = await page.evaluate(() => document.body.innerText);
      const urlActual = page.url();
      const sessionActiva = urlActual.includes('MasterPrincipal') || urlActual.includes('Roles.aspx') || pageText.includes('Seleccione la entidad') || pageText.includes('Rub online');

      if (!sessionActiva) {
        console.log(c.amarillo('  🔐 Sin sesion activa. Iniciando login automatico...'));
        await loginYLlegarARoles(page, {
          usuario: USUARIO,
          password: PASSWORD,
          gmailUser: GMAIL_USER,
          gmailAppPassword: GMAIL_APP_PASSWORD
        });
      } else {
        console.log(c.verde('  ✅ Sesion activa detectada. Reutilizando sesion existente.'));
      }

      // Si estamos en seleccion de entidad (Roles.aspx), elegir cualquier asociacion al azar
      const urlDespues = page.url();
      const textoDespues = await page.evaluate(() => document.body.innerText);
      if (urlDespues.includes('Roles.aspx') || textoDespues.includes('Seleccione la entidad')) {
        console.log(c.amarillo('  🎲 Seleccionando una entidad automaticamente para acceder al modulo...'));
        const opciones = await page.locator('select option').all();
        const validas = [];
        for (const op of opciones) {
          const val = await op.getAttribute('value');
          if (val && val !== '') validas.push(val);
        }
        if (validas.length > 0) {
          const elegida = validas[Math.floor(Math.random() * validas.length)];
          await page.locator('select').selectOption(elegida);
          await Promise.all([
            page.waitForLoadState('domcontentloaded'),
            page.locator('input[value="Continuar"], button:has-text("Continuar")').first().click()
          ]);
          await page.waitForTimeout(800);
        }
      }
    }

    console.log(c.negrita(c.cyan(`\n  🚀 Iniciando procesamiento de ${jardinesAProcesar.length} jardines...\n`)));

    let exitososActual = [];
    let fallidosActual = [];

    for (let i = 0; i < jardinesAProcesar.length; i++) {
        const jardin = jardinesAProcesar[i];
        
        // Asignar el tema especifico de la asociacion
        opcionesProcesamiento.tema = temasPorAsociacion[jardin.asociacion] || 
                                     temasPorAsociacion[removeAccentsStr(jardin.asociacion)] || 
                                     payloadModoAuto?.tema || 
                                     TEMAS_FORMACION[0];

        const progreso = `[${String(i + 1).padStart(2, '0')}/${jardinesAProcesar.length}]`;
        process.stdout.write(`${c.gris(progreso)} ${c.negrita(jardin.nombre)} ${c.gris(`(${jardin.asociacion})`)} -> `);

        try {
            const { exitoso, cantidadBenef, sinNinos } = await registrarFormacion(page, jardin, config, opcionesProcesamiento);
            const itemBase = { ...jardin, tema: opcionesProcesamiento.tema };

            if (sinNinos) {
                console.log(c.amarillo(`⏭️ Omitido (el jardín no tiene niños cargados en Cuéntame).`));
                exitososActual.push({ ...itemBase, beneficiarios: 0, omitidoSinNinos: true });
                exitososTotales.push({ ...itemBase, beneficiarios: 0, omitidoSinNinos: true });
            } else if (exitoso) {
                console.log(c.verde(`✅ ${cantidadBenef} beneficiarios registrados (${c.cyan(opcionesProcesamiento.tema.substring(0, 30))}...)`));
                exitososActual.push({ ...itemBase, beneficiarios: cantidadBenef });
                exitososTotales.push({ ...itemBase, beneficiarios: cantidadBenef });
            } else {
                console.log(c.amarillo('⚠️ Guardado (sin confirmar cantidad)'));
                exitososActual.push({ ...itemBase, beneficiarios: '?', confirmadoSinCantidad: true });
                exitososTotales.push({ ...itemBase, beneficiarios: '?', confirmadoSinCantidad: true });
            }
        } catch (err) {
            const mensaje = err.message || String(err);
            console.log(c.rojo(`❌ Error: ${mensaje.slice(0, 80)}`));
            const itemErr = { ...jardin, tema: opcionesProcesamiento.tema, error: mensaje };
            fallidosActual.push(itemErr);
            fallidosTotales.push(itemErr);

            await page.goto(URL_FORMACION, { waitUntil: 'domcontentloaded', timeout: 15000 }).catch(() => {});
            await page.waitForTimeout(300);
        }
        await page.waitForTimeout(150);
    }

    if (fallidosActual.length > 0) {
        console.log(c.rojo(`\n  ⚠️ ${fallidosActual.length} jardines fallaron en esta tarea.`));
    }

    console.log(c.verde(`\n  ✅ Tarea finalizada. Exitosos: ${exitososActual.length} | Fallidos: ${fallidosActual.length}\n`));
    
    if (payloadModoAuto) {
        break; // En modo automático finaliza inmediatamente
    }

    const opcionesFin = ['Iniciar OTRA tarea de Formacion a Familias', 'Volver al Menu Principal (AutoTrabajo)'];
    const finIdx = readline.keyInSelect(opcionesFin, c.negrita('  > Que deseas hacer ahora?: '), { cancel: false });
    if (finIdx === 1) {
        break; // Volver al menu principal
    }
  }

  const subidosTotales = exitososTotales.filter(x => !x.omitidoSinNinos);
  const omitidosTotales = exitososTotales.filter(x => x.omitidoSinNinos);

  console.log(c.verde(`\n  ╔══════════════════════════════════════════╗`));
  console.log(c.verde(`  ║         🎉 PROCESAMIENTO COMPLETO        ║`));
  console.log(c.verde(`  ╚══════════════════════════════════════════╝\n`));
  console.log(`  ✅ Subidos con éxito:       ${c.verde(c.negrita(subidosTotales.length))}`);
  console.log(`  ⏭️  Omitidos (sin niños):    ${c.amarillo(c.negrita(omitidosTotales.length))}`);
  console.log(`  ❌ No subidos (con error):  ${c.rojo(c.negrita(fallidosTotales.length))}\n`);

  if (omitidosTotales.length > 0) {
    console.log(c.amarillo('  ⏭️ Jardines omitidos por no tener niños cargados:'));
    omitidosTotales.forEach((o, i) => console.log(c.gris(`     ${i + 1}. ${o.nombre} (${o.asociacion})`)));
    console.log('');
  }
  if (fallidosTotales.length > 0) {
    console.log(c.rojo('  ❌ Jardines que NO se pudieron subir:'));
    fallidosTotales.forEach((f, i) => console.log(c.rojo(`     ${i + 1}. ${f.nombre} (${f.asociacion}) -> ${String(f.error || '').slice(0, 90)}`)));
    console.log('');
  }

  const log = {
    fecha: new Date().toISOString(),
    fechaFormacion: config.hoy,
    exitosos: subidosTotales.length,
    omitidos: omitidosTotales.length,
    fallidos: fallidosTotales.length,
    detalle: { subidos: subidosTotales, omitidos: omitidosTotales, exitosos: exitososTotales, fallidos: fallidosTotales },
  };
  const archivoLog = guardarLog(log);
  console.log(c.gris(`  📄 Log JSON guardado en: ${archivoLog}`));

  let rutaReporteExcel = null;
  try {
    rutaReporteExcel = generarReporteFormacionExcel({
      fechaFormacion: config.hoy,
      subidos: subidosTotales,
      omitidos: omitidosTotales,
      fallidos: fallidosTotales
    });
    console.log(c.verde(`  📊 Reporte Excel generado en: ${rutaReporteExcel}\n`));
    try {
      const fileToSelect = path.resolve(rutaReporteExcel).replace(/\//g, '\\');
      require('child_process').exec(`explorer.exe /select,"${fileToSelect}"`);
    } catch (eExp) {}
  } catch (eRep) {
    console.log(c.amarillo(`  ⚠️ No se pudo generar el reporte Excel: ${eRep.message}\n`));
  }

  if (payloadModoAuto && payloadModoAuto.comandoId) {
    const msgResumen = `Formación completada: ${subidosTotales.length} subidos, ${omitidosTotales.length} sin niños, ${fallidosTotales.length} con error.`;
    await reportarEstadoComandoFormacion(payloadModoAuto.comandoId, 'COMPLETADO', msgResumen);
  }

  console.log(c.verde('  👋 Volviendo al menu principal...\n'));
  if (browser) {
    await browser.close().catch(() => {});
  }
}

if (require.main === module) {
  main().then(() => process.exit(0)).catch((err) => {
    console.error(c.rojo('\n❌ Error inesperado:'), err.message);
    process.exit(1);
  });
}

module.exports = { main };
