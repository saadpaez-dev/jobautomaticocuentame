/**
 * descargar-reportes.js
 * Script base para navegar al modulo de reportes y preparar la automatizacion.
 *
 * Uso: npm run reportes
 */

require('dotenv').config();
const { chromium } = require('playwright');
const path = require('path');
const fs = require('fs');
const { loginYLlegarARoles, seleccionarRolYEntrar, obtenerNavegador, validarYCambiarAsociacion } = require('../servicios/autenticacion');
const { seleccionarSSRSReactivo, seleccionarSSRSMultiReactivo, esperarSSRSAsyncWait } = require('../servicios/filtro-monitor');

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

// ─────────────────────────────────────────────────────────────
// Sincronización Directa de Reportes con el Portal Web
// ─────────────────────────────────────────────────────────────
function distribuirReporteAPortal(opcionReporte, asc, savePath) {
  if (!savePath || !fs.existsSync(savePath)) return;
  
  let tipoCarpeta = 'activos';
  if (opcionReporte === 2) tipoCarpeta = 'nutricion';
  if (opcionReporte === 3) tipoCarpeta = 'ram';
  if (opcionReporte === 4) tipoCarpeta = 'unidades';
  if (opcionReporte === 11) tipoCarpeta = 'formacion';
  if (opcionReporte === 12) tipoCarpeta = 'talento_humano';

  const asocFolder = (asc.nombreCorto || '').replace(/[^a-z0-9]/gi, '_').replace(/_+/g, '_').toUpperCase().trim();
  if (!asocFolder) return;

  const prefijoBase = path.basename(savePath).split('_')[0]; // Beneficiarios, Nutricion, Asistencia, Unidades
  const carpetasDestino = [
    path.join(__dirname, '..', 'docs', 'reportes', tipoCarpeta, asocFolder),
    path.join(__dirname, '..', '..', 'app-cuentame', 'docs', 'reportes', tipoCarpeta, asocFolder)
  ];

  for (const dir of carpetasDestino) {
    try {
      if (fs.existsSync(path.dirname(path.dirname(dir)))) {
        if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });

        // Eliminar versiones previas de este tipo de reporte para no acumular historicos
        try {
          const archivosPrevios = fs.readdirSync(dir).filter(f => f.startsWith(`${prefijoBase}_`) && f.endsWith('.xlsx'));
          archivosPrevios.forEach(p => {
            try { fs.unlinkSync(path.join(dir, p)); } catch(e) {}
          });
        } catch(e) {}

        const destFile = path.join(dir, path.basename(savePath));
        fs.copyFileSync(savePath, destFile);
        console.log(c.verde(`    🚀 Reporte alineado para descarga en Portal: docs/reportes/${tipoCarpeta}/${asocFolder}/${path.basename(savePath)}`));
      }
    } catch (eCopy) {
      console.log(c.amarillo(`    ⚠️ No se pudo copiar a ${dir}: ${eCopy.message}`));
    }
  }
}

async function subirReporteANube(opcionReporte, asc, savePath) {
  if (!savePath || !fs.existsSync(savePath)) return;
  const tipo = opcionReporte === 2 ? 'nutricion' : (opcionReporte === 3 ? 'ram' : (opcionReporte === 1 ? 'beneficiarios' : (opcionReporte === 4 ? 'unidades' : (opcionReporte === 11 ? 'formacion' : (opcionReporte === 12 ? 'talento_humano' : null)))));
  if (!tipo) return;
  try {
    const http = require('http');
    const https = require('https');
    const renderBase = process.env.RENDER_API || 'https://portal-cuentame.onrender.com';
    const targetUrl = `${renderBase}/api/admin/subir-reporte-bd`;
    const u = new URL(targetUrl);
    const transport = u.protocol === 'https:' ? https : http;
    const base64Data = fs.readFileSync(savePath).toString('base64');
    const postData = JSON.stringify({
      nombreArchivo: path.basename(savePath),
      base64Data,
      tipo,
      asociacionForzada: asc.nombreCorto || ''
    });

    await new Promise((resolve) => {
      const req = transport.request({
        hostname: u.hostname,
        port: u.port || (u.protocol === 'https:' ? 443 : 80),
        path: u.pathname,
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(postData)
        },
        timeout: 45000
      }, (res) => {
        res.on('data', () => {});
        res.on('end', () => {
          if (res.statusCode >= 200 && res.statusCode < 300) {
            console.log(c.verde(`    ☁️  Reporte sincronizado al instante con la nube (${tipo.toUpperCase()} - ${asc.nombreCorto})`));
          }
          resolve();
        });
      });
      req.on('error', () => resolve());
      req.on('timeout', () => { req.destroy(); resolve(); });
      req.write(postData);
      req.end();
    });
  } catch (eUp) {
    console.log(c.amarillo(`    ⚠️ No se pudo subir en vivo a la nube: ${eUp.message}`));
  }
}

// ─────────────────────────────────────────────────────────────
// Script Principal
// ─────────────────────────────────────────────────────────────
async function main() {
  const USUARIO = process.env.CUENTAME_USUARIO;
  const PASSWORD = process.env.CUENTAME_PASSWORD;
  const GMAIL_USER = process.env.GMAIL_USER;
  const GMAIL_APP_PASSWORD = process.env.GMAIL_APP_PASSWORD;
  let browser = null;
  let context = null;
  let mainPage = null;
  let loggedIn = false;

  if (!USUARIO || !PASSWORD) {
    console.error(c.rojo('\n❌ Faltan CUENTAME_USUARIO o CUENTAME_PASSWORD en el archivo .env\n'));
    process.exit(1);
  }

  const { leerJardines } = require('../servicios/excel-reader');
  const readline = require('readline-sync');
  
  // Cargar datos del Excel
  const RUTA_EXCEL = process.env.RUTA_EXCEL || 'C:\\GENERAL.xlsx';
  const { porAsociacion } = leerJardines(RUTA_EXCEL);
  
  const esAutoComparar = process.argv.includes('--auto-comparar');
  const argOpcion = process.argv.find(a => a.startsWith('--opcion='));
  const opcionCLI = argOpcion ? parseInt(argOpcion.split('=')[1], 10) : null;
  const argAsoc = process.argv.find(a => a.startsWith('--asociacion='));
  const asocCLI = argAsoc ? argAsoc.split('=')[1] : null;
  const esAutoPush = process.argv.includes('--auto-push');
  const esAutoExit = process.argv.includes('--auto-exit') || (opcionCLI !== null);

  while (true) {
  let asociaciones = Object.values(porAsociacion);
  let asociacionesSeleccionadas = [];
  let reportesAProcesar = [];
  let esActualizarMaster = false;
  let archivosDescargados = [];

  if (opcionCLI !== null) {
      console.log(c.cyan('\n  🚀 MODO AUTOMATICO DESDE PORTAL WEB / CLI:'));
      console.log(c.verde(`     Ejecutando Opción ${opcionCLI} con asociación: ${asocCLI || 'TODAS'}...\n`));
      let opc = opcionCLI;
      if (opc === 5) {
          esActualizarMaster = true;
          reportesAProcesar = [1];
      } else if (opc === 6) {
          esActualizarMaster = true;
          reportesAProcesar = [2];
      } else if (opc === 7) {
          esActualizarMaster = true;
          reportesAProcesar = [3];
      } else if (opc === 8) {
          esActualizarMaster = true;
          reportesAProcesar = [1, 2, 3];
      } else if (opc === 9 || opc === 10) {
          esActualizarMaster = true;
          reportesAProcesar = [];
      } else if (opc === 11) {
          esActualizarMaster = true;
          reportesAProcesar = [11];
      } else {
          reportesAProcesar = [opc];
      }

      if (asocCLI && asocCLI.toUpperCase() !== 'TODAS' && asocCLI.toUpperCase() !== 'ALL') {
          const targetUpper = asocCLI.toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
          const matchAsc = asociaciones.find(a => {
              const nc = (a.nombreCorto || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
              if (nc === targetUpper) return true;
              if ((nc.includes('BRISAS') && !targetUpper.includes('BRISAS')) || (!nc.includes('BRISAS') && targetUpper.includes('BRISAS'))) {
                  return false;
              }
              return nc.includes(targetUpper) || (a.nombre || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').includes(targetUpper);
          });
          asociacionesSeleccionadas = matchAsc ? [matchAsc] : asociaciones;
      } else {
          asociacionesSeleccionadas = asociaciones;
      }
  } else if (esAutoComparar) {
      console.log(c.cyan('\n  🚀 MODO AUTOMATICO PARA COMPARACION:'));
      console.log(c.verde('     Descargando automaticamente Reporte 1 (Beneficiarios Vinculados) y Reporte 2 (Seguimiento Nutricional)...\n'));
      reportesAProcesar = [1, 2];
  } else {
      console.log(c.cyan('\n  📋 Selecciona el Reporte a generar:'));
      console.log(c.amarillo(`  1. Beneficiarios vinculados (Por asociación o todas)`));
      console.log(c.amarillo(`  2. Seguimiento nutricional de niños y niñas (Por asociación o todas)`));
      console.log(c.amarillo(`  3. Informe de registro asistencia mensual RAM (Por asociación o todas)`));
      console.log(c.amarillo(`  4. Unidades de servicio`));
      console.log(c.amarillo(`  11. Formación a padres y/o cuidadores (Por asociación o todas)`));
      console.log(c.amarillo(`  12. Talento humano por servicio (Por asociación o todas)`));
      console.log(c.gris(`  ──────────────────────────────────────────────────────────────────`));
      console.log(c.verde(`  🔥 ACTUALIZACIONES MASIVAS PARA EL PORTAL WEB:`));
      console.log(c.cyan(`  5. 🔄 Actualizar Beneficiarios Activos (Todas las asociaciones)`));
      console.log(c.cyan(`  6. 🍎 Actualizar Seguimiento Nutricional (Todas las asociaciones)`));
      console.log(c.cyan(`  7. 📅 Actualizar Asistencia RAM (Todas las asociaciones)`));
      console.log(c.cyan(`  8. 🚀 Actualizar TODO EL PAQUETE (Beneficiarios + Nutrición + RAM)`));
      console.log(c.rojo(`  0. Volver al panel principal (AutoTrabajo / Start)`));
      
      let opcionReporte = -1;
      const opcionesValidas = [0, 1, 2, 3, 4, 5, 6, 7, 8, 11, 12];
      while (!opcionesValidas.includes(opcionReporte)) {
        const respuesta = readline.question(c.negrita('\n  > Ingresa el numero del reporte (0-8, 11 o 12): '));
        opcionReporte = parseInt(respuesta, 10);
        if (isNaN(opcionReporte)) opcionReporte = -1;
      }
      
      if (opcionReporte === 0) {
          console.log(c.verde('\n  👋 Volviendo al panel principal (AutoTrabajo)...\n'));
          break;
      }

      if (opcionReporte === 5) {
          esActualizarMaster = true;
          reportesAProcesar = [1];
          asociacionesSeleccionadas = asociaciones;
      } else if (opcionReporte === 6) {
          esActualizarMaster = true;
          reportesAProcesar = [2];
          asociacionesSeleccionadas = asociaciones;
      } else if (opcionReporte === 7) {
          esActualizarMaster = true;
          reportesAProcesar = [3];
          asociacionesSeleccionadas = asociaciones;
      } else if (opcionReporte === 8) {
          esActualizarMaster = true;
          reportesAProcesar = [1, 2, 3];
          asociacionesSeleccionadas = asociaciones;
      } else {
          reportesAProcesar = [opcionReporte];
      }
  }

  if (esActualizarMaster && asociacionesSeleccionadas.length === 0) {
      console.log(c.cyan('\n  🔄 MODO ACTUALIZAR PARA PORTAL WEB:'));
      console.log(c.verde(`     Descargando reportes para TODAS las asociaciones (${asociaciones.length} asociaciones)...\n`));
      asociacionesSeleccionadas = asociaciones;
  } else if (esAutoComparar && process.env.ASOCIACION_ACTIVA) {
      try {
          asociacionesSeleccionadas = [JSON.parse(process.env.ASOCIACION_ACTIVA)];
      } catch(e) {}
  }

  if (asociacionesSeleccionadas.length === 0) {
      console.log(c.cyan('\n  📋 Selecciona la Asociacion para procesar:'));
      console.log(c.amarillo(`  0. 🌟 TODAS LAS ASOCIACIONES`));
      asociaciones.forEach((asc, idx) => {
        console.log(`  ${idx + 1}. ${asc.nombreCorto} (Contrato: ${asc.numeroContrato || 'N/A'})`);
      });
      
      while (asociacionesSeleccionadas.length === 0) {
        console.log(c.gris('  (Puedes ingresar varios numeros separados por coma, ej: 1,3,4 o 0 para Todas)'));
        const defaultOpt = process.env.ASOCIACION_ACTIVA ? ` [por defecto ${JSON.parse(process.env.ASOCIACION_ACTIVA).nombreCorto}]` : '';
        const respuesta = readline.question(c.negrita(`\n  > Ingresa el numero de la(s) opcion(es)${defaultOpt}: `)).trim();
        
        if (respuesta === '' && process.env.ASOCIACION_ACTIVA) {
            asociacionesSeleccionadas = [JSON.parse(process.env.ASOCIACION_ACTIVA)];
            break;
        }

        const partes = respuesta.split(',').map(p => parseInt(p.trim(), 10)).filter(n => !isNaN(n));
        
        if (partes.includes(0)) {
            asociacionesSeleccionadas = asociaciones;
        } else {
            const validas = partes.filter(n => n >= 1 && n <= asociaciones.length);
            if (validas.length > 0) {
                asociacionesSeleccionadas = validas.map(n => asociaciones[n - 1]);
            } else {
                console.log(c.rojo('  ❌ Opcion no valida. Intenta nuevamente.'));
            }
        }
      }
  }

  function normalizarMesesToma(input) {
      if (!input || input === '0' || String(input).toUpperCase().includes('ALL') || String(input).toUpperCase().includes('TODO')) {
          return '(Select All)';
      }
      const MAPA = {
          '1': 'Enero', '01': 'Enero', 'ENE': 'Enero', 'ENERO': 'Enero',
          '2': 'Febrero', '02': 'Febrero', 'FEB': 'Febrero', 'FEBRERO': 'Febrero',
          '3': 'Marzo', '03': 'Marzo', 'MAR': 'Marzo', 'MARZO': 'Marzo',
          '4': 'Abril', '04': 'Abril', 'ABR': 'Abril', 'ABRIL': 'Abril',
          '5': 'Mayo', '05': 'Mayo', 'MAY': 'Mayo', 'MAYO': 'Mayo',
          '6': 'Junio', '06': 'Junio', 'JUN': 'Junio', 'JUNIO': 'Junio',
          '7': 'Julio', '07': 'Julio', 'JUL': 'Julio', 'JULIO': 'Julio',
          '8': 'Agosto', '08': 'Agosto', 'AGO': 'Agosto', 'AGOSTO': 'Agosto',
          '9': 'Septiembre', '09': 'Septiembre', 'SEP': 'Septiembre', 'SEPTIEMBRE': 'SEPTIEMBRE',
          '10': 'Octubre', 'OCT': 'Octubre', 'OCTUBRE': 'Octubre',
          '11': 'Noviembre', 'NOV': 'Noviembre', 'NOVIEMBRE': 'Noviembre',
          '12': 'Diciembre', 'DIC': 'Diciembre', 'DICIEMBRE': 'Diciembre'
      };
      const tokens = String(input).split(/[,;.\s/|-]+/).map(t => t.trim()).filter(Boolean);
      const meses = tokens.map(t => {
          const key = t.toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
          return MAPA[key] || t;
      });
      return Array.from(new Set(meses)).join(',');
  }

  const argMesToma = process.argv.find(a => a.startsWith('--mes-toma='));
  const mesTomaAuto = argMesToma ? normalizarMesesToma(argMesToma.split('=')[1]) : null;

  for (const opcionReporte of reportesAProcesar) {
      let seleccionToma = mesTomaAuto || '(Select All)';
      let mesAtencion = '(Select All)';
      
      if (opcionReporte === 2 && !mesTomaAuto) {
        if (opcionCLI !== null) {
            seleccionToma = '(Select All)';
        } else {
            console.log(c.cyan('\n  📋 Selecciona el mes de Toma (o varios meses):'));
            console.log(c.gris('   1. Enero      2. Febrero    3. Marzo       4. Abril'));
            console.log(c.gris('   5. Mayo       6. Junio      7. Julio       8. Agosto'));
            console.log(c.gris('   9. Septiembre 10. Octubre   11. Noviembre 12. Diciembre'));
            console.log(c.gris('   0. Todos los meses (Select All)\n'));
            console.log(c.gris('  (Puedes ingresar numeros como "8,9,10,11" o "8.9.10.11" o nombres de meses)'));

            const respuestaToma = readline.question(c.negrita('\n  > Ingresa la Toma [por defecto 0 (Todos)]: ')).trim();
            seleccionToma = normalizarMesesToma(respuestaToma);
        }

        console.log(c.verde(`  ✅ Toma seleccionada: ${seleccionToma}`));
      } else if ((opcionReporte === 3 || opcionReporte === 11) && !esAutoComparar) {
        const argMesAtencion = process.argv.find(a => a.startsWith('--mes=') || a.startsWith('--mes-atencion='));
        const mesAtencionAuto = argMesAtencion ? argMesAtencion.split('=')[1] : null;
        if (mesAtencionAuto) {
            mesAtencion = mesAtencionAuto;
            console.log(c.verde(`  ✅ Mes seleccionado: ${mesAtencion}`));
        } else if (esActualizarMaster || opcionCLI !== null) {
            const mesesAuto = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
            mesAtencion = mesesAuto[(new Date()).getMonth()];
            console.log(c.verde(`  ✅ Mes automático (Actual): ${mesAtencion}`));
        } else {
        console.log(c.cyan('\n  📋 Selecciona el Mes de Atencion:'));
        const meses = [
          'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
          'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
        ];
        meses.forEach((m, idx) => console.log(`  ${idx + 1}. ${m}`));
        
        let opcionMes = -1;
        while (opcionMes < 1 || opcionMes > meses.length) {
          const respMes = readline.question(c.negrita('\n  > Ingresa el numero del mes (1-12): '));
          opcionMes = parseInt(respMes, 10);
          if (isNaN(opcionMes)) opcionMes = -1;
        }
        mesAtencion = meses[opcionMes - 1];
        }
      }

      let prepararExcel = false;
      if (!esAutoComparar && !esActualizarMaster && opcionCLI === null && (opcionReporte === 1 || opcionReporte === 2)) {
          console.log(c.cyan('\n  📋 Que accion realizar con el reporte descargado?'));
          console.log(c.amarillo(`  1. Dejar por defecto (Original)`));
          console.log(c.amarillo(`  2. Preparar reporte (Elimina col A-F, ordena A-Z y agrega filtro)`));
          
          let opcionPreparar = -1;
          while (opcionPreparar < 1 || opcionPreparar > 2) {
            const respuestaPrep = readline.question(c.negrita('\n  > Ingresa la opcion (1 o 2) [por defecto 1]: '));
            if (respuestaPrep.trim() === '') opcionPreparar = 1;
            else opcionPreparar = parseInt(respuestaPrep, 10);
            if (isNaN(opcionPreparar)) opcionPreparar = -1;
          }
          prepararExcel = (opcionPreparar === 2);
      } else {
      console.log(c.gris('\n  ℹ️ El reporte se descargara en su formato original (sin modificar).'));
  }
  
  if (!browser) {
      console.log(c.cyan('\n  🌐 Inicializando entorno de navegador...\n'));
      const navData = await obtenerNavegador();
      browser = navData.browser;
      context = navData.context;
      mainPage = navData.page;
  }
  
  const fs = require('fs');
  const reportesDir = path.join(__dirname, '..', 'reportes');
  if (!fs.existsSync(reportesDir)) {
      fs.mkdirSync(reportesDir, { recursive: true });
  }

  // Filtrar asociaciones que tengan contrato para procesarlas
  const ascValidas = asociacionesSeleccionadas.filter(a => a.numeroContrato);

  if (ascValidas.length === 0) {
    console.log(c.rojo("  ⚠️ No hay asociaciones validas con contrato seleccionadas."));
    continue;
  }

  console.log(c.amarillo(`\n======================================================`));
  console.log(c.amarillo(`▶ Iniciando sesion y navegacion...`));
  console.log(c.amarillo(`======================================================`));

  let rolesUrl;
  let rolesHtml;
  try {
    rolesUrl = await loginYLlegarARoles(mainPage, {
      usuario: USUARIO,
      password: PASSWORD,
      gmailUser: GMAIL_USER,
      gmailAppPassword: GMAIL_APP_PASSWORD
    });
  } catch (err) {
    console.error(c.rojo(`  ❌ Error en login inicial: ${err.message}`));
    await browser.close();
    return;
  }

  // Iterar por cada asociacion
  for (let i = 0; i < ascValidas.length; i++) {
      const asc = ascValidas[i];

      // Correccion manual de contrato solicitada por el usuario
      if (asc.nombreCorto && asc.nombreCorto.toUpperCase().includes('VERBENAL')) {
          asc.numeroContrato = '11027492024';
      }

      // La pagina principal se queda en la seleccion de roles.
      // Le pedimos a seleccionarRolYEntrar que abra Cuentame en una pestana nueva
      let reportPage;
      try {
          console.log(c.amarillo(`\n======================================================`));
          console.log(c.amarillo(`▶ Procesando Asociacion [${i+1}/${ascValidas.length}]: ${asc.nombreCorto}`));
          console.log(c.amarillo(`======================================================`));
          console.log(`    Contrato: ${asc.numeroContrato} (Vigencia: ${asc.vigenciaContrato})`);
          
          console.log(`  🏢 Validando y seleccionando entidad/asociacion: "${asc.nombreCorto}"...`);
          const mismsAsc = await validarYCambiarAsociacion(mainPage, asc);
          if (!mismsAsc) {
              await loginYLlegarARoles(mainPage, {
                  usuario: USUARIO,
                  password: PASSWORD,
                  gmailUser: GMAIL_USER,
                  gmailAppPassword: GMAIL_APP_PASSWORD
              });
              await seleccionarRolYEntrar(mainPage, asc, false);
          }
          reportPage = mainPage;
          console.log(c.verde(`  ✅ Asociacion "${asc.nombreCorto}" cargada e ingresada limpia en la plataforma.`));
      } catch (e) {
          console.log(c.rojo(`  ❌ Error al cambiar a la asociacion ${asc.nombreCorto}: ${e.message}`));
          continue;
      }

      try {
        // Definimos la variable para que las funciones helper la capturen.
        let reportFrame = reportPage;

        // Funcion helper que busca un select en SSRS a partir de su label (texto) y lo llena
        const seleccionarSSRSByLabel = async (labelText, valueOrText) => {
            return await seleccionarSSRSReactivo(mainPage, reportFrame, labelText, valueOrText);
        };

        const seleccionarSSRS = async (id, valueOrText) => {
            return await seleccionarSSRSReactivo(mainPage, reportFrame, id, valueOrText);
        };

        const seleccionarSSRSMultiByLabel = async (labelText, valueOrText) => {
            return await seleccionarSSRSMultiReactivo(mainPage, reportFrame, labelText, valueOrText);
        };

        const seleccionarSSRSMulti = async (id, valueOrText) => {
            return await seleccionarSSRSMultiReactivo(mainPage, reportFrame, id, valueOrText);
        };

        const obtenerReportFrame = async (targetPage) => {
            let frame = targetPage;
            try {
                await targetPage.waitForTimeout(800);
                const iframeLoc = targetPage.locator('iframe[name="frameContent"], frame[name="frameContent"]').first();
                if (await iframeLoc.count() > 0) {
                    await iframeLoc.waitFor({ state: 'attached', timeout: 15000 }).catch(() => {});
                    await targetPage.waitForTimeout(800);
                    frame = targetPage.frame({ name: 'frameContent' }) || targetPage;
                }
            } catch(e) {}

            try {
                const primerControl = frame.locator('select[id*="ddValue"], div[id*="ddDropDownButton"], td:has-text("Direccion"), select').first();
                await primerControl.waitFor({ state: 'visible', timeout: 35000 }).catch(() => {});
            } catch(e) {}

            return frame;
        };

        const obtenerCentroZonal = (asoc) => {
            if (!asoc) return 'CZ USAQUEN';
            if (asoc.centroZonal) return asoc.centroZonal;
            const name = (asoc.nombreCorto || asoc.nombreLargo || asoc.nombre || '').toUpperCase();
            if (name.includes('USME')) {
                return 'CZ USME';
            }
            return 'CZ USAQUEN';
        };

        if (opcionReporte === 1) {
            console.log('  🚀 Navegando a Reportes -> Beneficiarios vinculados...\n');
            await mainPage.goto('https://rubonline.icbf.gov.co/Page/Reportes/TransversalReportes/List.aspx?oRp=1170', {
              waitUntil: 'domcontentloaded',
              timeout: 120000
            });
            reportFrame = await obtenerReportFrame(mainPage);
            console.log(c.verde('  ✅ Pantalla de reporte alcanzada.\n'));

            console.log(c.amarillo('  ⏳ Llenando filtros dinamicamente por etiqueta (Beneficiarios Vinculados)...'));
            
            // 1. Tipo Unidad: Unidad de Servicio
            await seleccionarSSRSByLabel('Tipo Unidad', 'Unidad de Servicio');
            
            // 2. Dirección *: Dirección de Primera Infancia
            await seleccionarSSRSByLabel('Direccion', 'Direccion de Primera Infancia');
            
            // 3. Vigencia Contrato: 2024 (o asc.vigenciaContrato)
            await seleccionarSSRSByLabel('Vigencia Contrato', asc.vigenciaContrato || '2024');
            
            // 4. Regional *: Bogota D.C.
            await seleccionarSSRSByLabel('Regional', 'Bogota D.C.');
            
            // 5. Centro Zonal de la UDS *: CZ USAQUEN (o el de la asociación)
            await seleccionarSSRSByLabel('Centro Zonal de la UDS', obtenerCentroZonal(asc)) || await seleccionarSSRSByLabel('Centro Zonal', obtenerCentroZonal(asc));
            
            // 6. Municipio: Bogota, D.C.
            await seleccionarSSRSByLabel('Municipio', 'Bogota, D.C.') || await seleccionarSSRSMultiByLabel('Municipio', 'Bogota, D.C.');
            
            // 7. Número Contrato
            await seleccionarSSRSByLabel('Numero Contrato', asc.numeroContrato) || await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl15_ddValue', asc.numeroContrato);
            
            // 8. Código de la UDS: NULL
            console.log('    👉 Marcando casilla NULL en Codigo de la UDS...');
            try {
                const chkLocator = reportFrame.locator('input[id*="ctl17_cbNull"], input[id*="cbNull"]').first();
                if (await chkLocator.count() > 0 && !(await chkLocator.isChecked().catch(() => false))) {
                    await chkLocator.check().catch(() => chkLocator.evaluate(n => n.checked = true));
                    await esperarSSRSAsyncWait(reportFrame, 12000);
                }
            } catch(e) {}

            // 9. Año de atención *: 2026
            await seleccionarSSRSByLabel('Ano de atencion', '2026');

            // 10. Servicio: Se deja en Seleccione / N/A (no se toca)

        } else if (opcionReporte === 2) {
            console.log('  🚀 Navegando a Reportes -> Seguimiento nutricional de ninos y ninas...\n');
            await mainPage.goto('https://rubonline.icbf.gov.co/Page/Reportes/TransversalReportes/List.aspx?oRp=1177', {
              waitUntil: 'domcontentloaded',
              timeout: 120000
            });
            reportFrame = await obtenerReportFrame(mainPage);
            console.log(c.verde('  ✅ Pantalla de reporte alcanzada.\n'));

            console.log(c.amarillo('  ⏳ Aplicando filtros en pantalla de reporte (Seguimiento Nutricional)...'));
            
            // 1. Area Misional: Dirección de Primera Infancia
            await seleccionarSSRSByLabel('Area Misional', 'Dirección de Primera Infancia');
            
            // 2. Regional: Bogota D.C.
            await seleccionarSSRSByLabel('Regional', 'Bogota D.C.') || await seleccionarSSRSByLabel('Regional', 'Bogota');

            // 3. Centro Zonal: CZ USAQUEN (o el de la asociación)
            await seleccionarSSRSByLabel('Centro Zonal', obtenerCentroZonal(asc));

            // 4. Municipio: Bogota, D.C.
            await seleccionarSSRSMultiByLabel('Municipio', 'Bogota, D.C.') || await seleccionarSSRSByLabel('Municipio', 'Bogota, D.C.');
            
            // 5. Año de Toma: 2026
            await seleccionarSSRSByLabel('Ano de Toma', '2026') || await seleccionarSSRSByLabel('Año de Toma', '2026');

            // 6. Servicio: "no se toca se deja lo que aparezca" (Instrucción explícita del usuario)

            // 7. Entidad Contratista: Nombre largo / corto de la asociación
            const entidadNombre = asc.nombreLargo || asc.nombreCorto || asc.nombre;
            await seleccionarSSRSMultiByLabel('Entidad Contratista', entidadNombre)
              || (asc.nombreCorto && asc.nombreCorto !== entidadNombre ? await seleccionarSSRSMultiByLabel('Entidad Contratista', asc.nombreCorto) : false)
              || await seleccionarSSRSByLabel('Entidad Contratista', entidadNombre);
            
            // 8. Periodo Toma: Mensual
            await seleccionarSSRSByLabel('Periodo Toma', 'Mensual') || await seleccionarSSRSByLabel('Periodo Toma', 1);

            // 9. Toma: Noviembre (o la toma seleccionada)
            const tomaFinal = (seleccionToma && seleccionToma !== '(Select All)') ? seleccionToma : 'Noviembre';
            await seleccionarSSRSMultiByLabel('Toma', tomaFinal) || await seleccionarSSRSByLabel('Toma', tomaFinal);
            
            // 10. TODAS LAS TOMAS: NO
            await seleccionarSSRSByLabel('TODAS LAS TOMAS', 'NO') || await seleccionarSSRSByLabel('TODAS LAS TOMAS', 'No');
        } else if (opcionReporte === 3 || opcionReporte === 4 || opcionReporte === 11 || opcionReporte === 12) {
            const reportName = opcionReporte === 3
                ? "Informe de registro asistencia mensual"
                : (opcionReporte === 11 ? "Formación a padres y/o cuidadores" : (opcionReporte === 12 ? "Talento humano por servicio" : "Unidades de servicio"));
            console.log(`  🚀 Navegando a ${reportName}...\n`);

            if (opcionReporte === 11) {
                const { expandirMenu } = require('../servicios/autenticacion');
                await expandirMenu(reportPage, ['REPORTES', 'Reportes', 'Beneficiarios']).catch(() => {});
                await reportPage.waitForTimeout(400);
            } else if (opcionReporte === 12) {
                const { expandirMenu } = require('../servicios/autenticacion');
                await expandirMenu(reportPage, ['REPORTES', 'Reportes', 'Talento humano']).catch(() => {});
                await reportPage.waitForTimeout(400);
            } else if (opcionReporte === 4) {
                const { expandirMenu } = require('../servicios/autenticacion');
                await expandirMenu(reportPage, ['REPORTES', 'Reportes', 'Unidad']).catch(() => {});
                await reportPage.waitForTimeout(400);
            }
            
            // Si es la opcion 4 (Unidades de servicio), tomamos el ULTIMO que coincida
            // para evitar darle clic al que esta bajo "Calidad de datos"
            let reportLink = opcionReporte === 4 
                ? reportPage.locator(`a:text-is("${reportName}"), span:text-is("${reportName}")`).last()
                : reportPage.locator(`a:text-is("${reportName}"), span:text-is("${reportName}")`).first();
            
            if (await reportLink.count() === 0) {
                const contentFrame = reportPage.frame({ name: 'frameContent' });
                if (contentFrame) {
                    reportLink = opcionReporte === 4
                        ? contentFrame.locator(`a:text-is("${reportName}"), span:text-is("${reportName}")`).last()
                        : contentFrame.locator(`a:text-is("${reportName}"), span:text-is("${reportName}")`).first();
                }
            }

            if (await reportLink.count() === 0 && opcionReporte === 11) {
                reportLink = reportPage.locator('a:has-text("Formación a padres"), a:has-text("Formacion a padres"), span:has-text("Formación a padres")').first();
            }
            if (await reportLink.count() === 0 && opcionReporte === 12) {
                reportLink = reportPage.locator('a:has-text("Talento humano por servicio"), span:has-text("Talento humano por servicio")').first();
            }

            if (await reportLink.count() === 0) {
                const text = await reportPage.locator('body').innerText();
                console.log(c.amarillo('  ⚠️ Texto de la pagina principal (primeros 500 chars):\n' + text.substring(0, 500)));
                throw new Error(`No se encontro el enlace al reporte "${reportName}" en el menu.`);
            }
            
            console.log('  👉 Haciendo clic en el menu del reporte...');
            const href = await reportLink.getAttribute('href').catch(() => null);
            if (href && href !== '#' && !href.startsWith('javascript')) {
                const absoluteUrl = new URL(href, reportPage.url()).href;
                await reportPage.goto(absoluteUrl, { waitUntil: 'domcontentloaded', timeout: 120000 });
            } else {
                await reportLink.click({ force: true });
                await reportPage.waitForTimeout(5000);
            }
            
            console.log(c.verde('  ✅ Pantalla de reporte alcanzada.\n'));
            await reportPage.waitForTimeout(1200);
            reportFrame = reportPage.frame({ name: 'frameContent' }) || reportPage;

            console.log('  ⏳ Esperando filtros SSRS...');
            await reportFrame.locator('#ctl00_cphCont_rvTransversarReportes_ctl04_ctl03_ddValue').waitFor({ state: 'visible', timeout: 30000 }).catch(()=>null);
            
            try {
                if (opcionReporte === 3) {
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl03_ddValue', 'Direccion de Primera Infancia');
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl05_ddValue', 'Bogota D.C.');
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl07_ddValue', '2024'); 
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl09_ddValue', asc.numeroContrato);
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl11_ddValue', '2026');
                    
                    // Servicio *: Multi-select con (Select All)
                    const okServicio = await seleccionarSSRSMulti('ctl00_cphCont_rvTransversarReportes_ctl04_ctl13', '(Select All)') ||
                                       await seleccionarSSRSMultiByLabel('Servicio', '(Select All)');
                    await esperarSSRSAsyncWait(reportFrame, 15000);

                    // Centro Zonal de la UDS *
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl15_ddValue', obtenerCentroZonal(asc));
                    await esperarSSRSAsyncWait(reportFrame, 15000);

                    // Unidad de servicio*: Multi-select con (Select All)
                    const okUds = await seleccionarSSRSMulti('ctl00_cphCont_rvTransversarReportes_ctl04_ctl19', '(Select All)') ||
                                  await seleccionarSSRSMultiByLabel('Unidad de servicio', '(Select All)');
                    await esperarSSRSAsyncWait(reportFrame, 15000);

                    // Mes de Atención *
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl21_ddValue', mesAtencion);
                    // Estado *
                    await seleccionarSSRS('ctl00_cphCont_rvTransversarReportes_ctl04_ctl23_ddValue', 'Todos');
                } else if (opcionReporte === 4) {
                    console.log('    👉 Llenando filtros de Unidades de servicio...');
                    
                    const exito = await seleccionarSSRSByLabel('Tipo Unidad', 'Unidad de Servicio');
                    if (!exito) {
                        const html = await reportFrame.locator('body').innerHTML();
                        const fs = require('fs');
                        const path = require('path');
                        fs.writeFileSync(path.join(__dirname, '..', 'reportes', 'debug_unidades_ssrs.html'), html);
                        console.log(c.amarillo('\n    ⚠️ He guardado el HTML del formulario en reportes/debug_unidades_ssrs.html'));
                        console.log(c.amarillo('    Por favor enviaselo a la IA (o avisale) para que lea los IDs exactos.'));
                    }

                    await seleccionarSSRSByLabel('Dirección ICBF *', 'Dirección de Primera Infancia') || await seleccionarSSRSByLabel('Direccion ICBF *', 'Direccion de Primera Infancia');
                    await seleccionarSSRSByLabel('Vigencia Contrato', asc.vigenciaContrato);
                    await seleccionarSSRSByLabel('Regional UDS', 'Bogota D.C.');
                    await seleccionarSSRSByLabel('Centro Zonal de la UDS', obtenerCentroZonal(asc));
                    await seleccionarSSRSByLabel('Municipio', 'Bogota, D.C.');
                    await seleccionarSSRSByLabel('Número Contrato', asc.numeroContrato) || await seleccionarSSRSByLabel('Numero Contrato', asc.numeroContrato);
                    
                    await seleccionarSSRSByLabel('Estado UDS', 'ACTIVA') || await seleccionarSSRSByLabel('Estado UDS', 'Activo');
                    await seleccionarSSRSByLabel('Estado UDS Contrato*', 'Activo');
                    await seleccionarSSRSByLabel('Vigencia del Servicio *', '2026'); 
                    await seleccionarSSRSByLabel('Tipo de Reporte*', 'Todas las UDS');
                } else if (opcionReporte === 11) {
                    console.log('    👉 Llenando filtros de Formación a padres y/o cuidadores...');
                    await seleccionarSSRSByLabel('Dirección', 'Dirección de Primera Infancia') || await seleccionarSSRSByLabel('Direccion', 'Direccion de Primera Infancia');
                    await seleccionarSSRSByLabel('Vigencia Contrato', asc.vigenciaContrato || '2024');
                    await seleccionarSSRSByLabel('Regional de la UDS', 'Bogota D.C.') || await seleccionarSSRSByLabel('Regional', 'Bogota D.C.');
                    await seleccionarSSRSByLabel('Centro zonal de la UDS', obtenerCentroZonal(asc)) || await seleccionarSSRSByLabel('Centro zonal', obtenerCentroZonal(asc));
                    await seleccionarSSRSByLabel('Municipio de la UDS', 'Bogota, D.C.') || await seleccionarSSRSByLabel('Municipio', 'Bogota, D.C.');

                    // Código UDS: marcar NULL para traer todas las UDS del contrato
                    try {
                        const chkNull = reportFrame.locator('input[id*="cbNull"][id*="ctl13"], input[id*="cbNull"]').first();
                        if (await chkNull.count() > 0 && !(await chkNull.isChecked().catch(() => false))) {
                            await chkNull.check().catch(() => chkNull.evaluate(n => { n.checked = true; n.click && n.click(); }));
                            await reportPage.waitForTimeout(500);
                        }
                    } catch(eNull) {}

                    // Nombre EAS: se deja en Seleccione
                    // Numero del contrato
                    await seleccionarSSRSByLabel('Numero del contrato', asc.numeroContrato);
                    await reportPage.waitForTimeout(500);
                    await esperarSSRSAsyncWait(mainPage, reportFrame, 15000);

                    // Año de atención *
                    await seleccionarSSRSByLabel('Año de atención', '2026') || await seleccionarSSRSByLabel('Ano de atencion', '2026');

                    // Servicio de la UDS: se deja en blanco / "Seleccione" (instrucción explícita)

                    // Mes de Formación * (por defecto mes actual)
                    await seleccionarSSRSByLabel('Mes de Formación', mesAtencion) || await seleccionarSSRSByLabel('Mes de Formacion', mesAtencion);
                } else if (opcionReporte === 12) {
                    console.log('    👉 Llenando filtros de Talento humano por servicio...');
                    await seleccionarSSRSByLabel('Dirección ICBF', 'Dirección de Primera Infancia') || await seleccionarSSRSByLabel('Direccion ICBF', 'Direccion de Primera Infancia');
                    await seleccionarSSRSByLabel('Vigencia Contrato', asc.vigenciaContrato || '2024');
                    await seleccionarSSRSByLabel('Regional Contrato', 'Bogota D.C.');
                    await seleccionarSSRSByLabel('Número Contrato', asc.numeroContrato) || await seleccionarSSRSByLabel('Numero Contrato', asc.numeroContrato);
                    await reportPage.waitForTimeout(500);
                    await esperarSSRSAsyncWait(mainPage, reportFrame, 15000);

                    await seleccionarSSRSByLabel('Vigencia del Servicio', '2026');
                    await seleccionarSSRSByLabel('Servicio', '(Select All)') || await seleccionarSSRSByLabel('Servicio', '420267');
                    await seleccionarSSRSByLabel('Regional UDS', 'Bogota D.C.');
                    await seleccionarSSRSByLabel('Centro Zonal de la UDS', obtenerCentroZonal(asc)) || await seleccionarSSRSByLabel('Centro zonal de la UDS', obtenerCentroZonal(asc));
                    await seleccionarSSRSByLabel('Municipio', 'Bogota, D.C.');

                    // Código de la UDS: marcar NULL para traer todas las UDS
                    try {
                        const chkNull = reportFrame.locator('input[id*="cbNull"]').first();
                        if (await chkNull.count() > 0 && !(await chkNull.isChecked().catch(() => false))) {
                            await chkNull.check().catch(() => chkNull.evaluate(n => { n.checked = true; n.click && n.click(); }));
                            await reportPage.waitForTimeout(400);
                        }
                    } catch(eNull) {}

                    await seleccionarSSRSByLabel('Estado Vinculación', 'Activo') || await seleccionarSSRSByLabel('Estado Vinculacion', 'Activo');
                    await seleccionarSSRSByLabel('Tipo de Unidad', 'Unidad de Servicio');
                }
            } catch(e) {
                console.log(c.rojo("  ⚠️ Posible problema con los filtros SSRS: " + e.message));
            }
        }


        await esperarSSRSAsyncWait(reportFrame, 12000);
        await reportFrame.evaluate(() => {
            document.querySelectorAll('div[id$="_divDropDown"]').forEach(div => {
                if (div.style.display !== 'none') {
                    const baseId = div.id.replace('_divDropDown', '');
                    const el = document.getElementById(baseId);
                    if (el && el.control && typeof el.control.HideFloatingFrame === 'function') {
                        el.control.HideFloatingFrame();
                    } else {
                        div.style.display = 'none';
                    }
                }
            });
        }).catch(() => {});

        await reportPage.waitForTimeout(300);
        console.log('    👉 Generando reporte (clic en View Report)...');

        let ssrsValidationError = null;
        const onValidationDialog = async (dialog) => {
            ssrsValidationError = dialog.message();
            console.log(c.rojo(`    ❌ Alerta de validacion SSRS: ${ssrsValidationError}`));
            await dialog.accept().catch(() => {});
        };
        reportPage.on('dialog', onValidationDialog);
        try {
            const btnViewReport = reportFrame.locator('input[type="submit"][value*="View Report" i], input[type="submit"][value*="Consultar" i], #ctl00_cphCont_rvTransversarReportes_ctl04_ctl00, input[id*="ctl04_ctl00"]').first();
            if (await btnViewReport.count() > 0) {
                await btnViewReport.click({ force: true }).catch(() => btnViewReport.evaluate(b => b.click()));
            } else {
                await reportFrame.locator('#ctl00_cphCont_rvTransversarReportes_ctl04_ctl00').click().catch(() => {});
            }
            await reportPage.waitForTimeout(400);
            if (ssrsValidationError) {
                throw new Error(`Validacion SSRS fallo antes de generar reporte: ${ssrsValidationError}`);
            }
        } finally {
            reportPage.off('dialog', onValidationDialog);
        }
        console.log(c.cyan('    ⏳ Esperando a que el sistema procese el reporte (esto puede tardar unos minutos)...'));
        
        const exportButton = reportFrame.locator('#ctl00_cphCont_rvTransversarReportes_ctl05_ctl04_ctl00_ButtonImg, input[id*="ButtonImg"], a[title*="Export" i], img[alt*="Export" i], a[id*="ButtonLink"]').first();
        await exportButton.waitFor({ state: 'visible', timeout: 180000 }).catch(() => {});
        
        console.log('    👉 Iniciando descarga en Excel...');
        
        // 1. Intentar desplegar el menu de exportacion
        let exportBtn = reportFrame.locator('#ctl00_cphCont_rvTransversarReportes_ctl05_ctl04_ctl00_ButtonImg, input[id*="ButtonImg"], a[title*="Export" i], img[alt*="Export" i], a[id*="ButtonLink"]').first();
        if (await exportBtn.count() === 0) {
            exportBtn = exportButton;
        }

        if (await exportBtn.count() > 0) {
            await exportBtn.click({ force: true }).catch(() => exportBtn.evaluate(el => el.click()).catch(() => {}));
            await reportPage.waitForTimeout(800);
            
            const excelOption = reportFrame.locator('a:has-text("Excel"), a[title*="Excel" i]').first();
            if (await excelOption.count() > 0) {
                await excelOption.click({ force: true }).catch(() => {});
            }
        }

        // 2. Ejecutar la funcion interna de exportacion de SSRS $find().exportReport() por JavaScript como respaldo infalible
        reportPage.setDefaultTimeout(180000);
        
        const [download] = await Promise.all([
            reportPage.waitForEvent('download', { timeout: 180000 }).catch(() => null),
            reportFrame.evaluate(() => {
                try {
                    const form = document.querySelector('form');
                    if (form) form.target = '_self';
                    window.open = function(url) { window.location.href = url; return window; };

                    if (typeof $find !== 'undefined') {
                        const rv = $find('ctl00_cphCont_rvTransversarReportes') || 
                                   Array.from(document.querySelectorAll('[id*="rvTransversarReportes"]'))
                                       .map(e => $find(e.id))
                                       .find(c => c && typeof c.exportReport === 'function');
                        
                        if (rv && typeof rv.exportReport === 'function') {
                            try { rv.exportReport('EXCELOPENXML'); } catch(e) { rv.exportReport('Excel'); }
                            return;
                        }
                    }

                    const links = Array.from(document.querySelectorAll('a'));
                    const excelLink = links.find(a => a.textContent && a.textContent.toLowerCase().includes('excel'));
                    if (excelLink) {
                        excelLink.removeAttribute('target');
                        excelLink.click();
                    }
                } catch (e) {
                    const links = Array.from(document.querySelectorAll('a'));
                    const excelLink = links.find(a => a.textContent && a.textContent.toLowerCase().includes('excel'));
                    if (excelLink) {
                        excelLink.removeAttribute('target');
                        excelLink.click();
                    }
                }
            })
        ]);
            
        reportPage.setDefaultTimeout(30000); // restaurar
        
        const prefijo = opcionReporte === 1 ? 'Beneficiarios' : (opcionReporte === 2 ? 'Nutricion' : (opcionReporte === 4 ? 'Unidades' : (opcionReporte === 11 ? 'Formacion' : (opcionReporte === 12 ? 'TalentoHumano' : 'Asistencia'))));
        let tipoCarpeta = 'activos';
        if (opcionReporte === 2) tipoCarpeta = 'nutricion';
        if (opcionReporte === 3 || prefijo === 'Asistencia') tipoCarpeta = 'ram';
        if (opcionReporte === 4) tipoCarpeta = 'unidades';
        if (opcionReporte === 11) tipoCarpeta = 'formacion';
        if (opcionReporte === 12) tipoCarpeta = 'talento_humano';

        const asocClean = asc.nombreCorto.replace(/[^a-z0-9]/gi, '_');
        const fileName = `${prefijo}_${asocClean}.xlsx`;
        
        const destFolder = path.join(reportesDir, tipoCarpeta, asocClean);
        if (!fs.existsSync(destFolder)) fs.mkdirSync(destFolder, { recursive: true });

        // Eliminar versiones previas de este reporte para no acumular historicos
        try {
            const archivosPrevios = fs.readdirSync(destFolder).filter(f => f.startsWith(`${prefijo}_`) && f.endsWith('.xlsx'));
            archivosPrevios.forEach(p => {
                try { fs.unlinkSync(path.join(destFolder, p)); } catch(e) {}
            });
        } catch(e) {}

        const savePath = path.join(destFolder, fileName);
        try {
            await download.saveAs(savePath);
            console.log(c.verde(`    ✅ Descargado exitosamente: ${fileName}`));
        } catch (saveError) {
            console.log(c.amarillo(`    ⚠️ Recuperando reporte desde carpeta de Descargas (Modo Humano)...`));
            const downloadsFolder = path.join(require('os').homedir(), 'Downloads');
            const files = fs.readdirSync(downloadsFolder).filter(f => f.endsWith('.xlsx'));
            if (files.length > 0) {
                files.sort((a, b) => fs.statSync(path.join(downloadsFolder, b)).mtimeMs - fs.statSync(path.join(downloadsFolder, a)).mtimeMs);
                const latestFile = path.join(downloadsFolder, files[0]);
                const mtimeMs = fs.statSync(latestFile).mtimeMs;
                if (Date.now() - mtimeMs < 300000) { // Creado en los ultimos 5 minutos
                    fs.copyFileSync(latestFile, savePath);
                    console.log(c.verde(`    ✅ Reporte recuperado y guardado exitosamente: ${fileName}`));
                } else {
                    console.log(c.rojo(`    ❌ No se encontro una descarga reciente para ${asc.nombreCorto}. El archivo en Downloads es de una ejecucion anterior.`));
                }
            } else {
                console.log(c.rojo(`    ❌ No se encontro el archivo descargado en la carpeta de Descargas.`));
            }
        }

        if (prepararExcel) {
            console.log('    ⚙️ Preparando reporte en Excel (limpieza, orden y filtros)...');
            // Darle tiempo al sistema a actualizar la UI tras el postback
            await reportPage.waitForTimeout(1200); 
            const { execSync } = require('child_process');
            try {
                const psScript = path.join(__dirname, 'preparar_excel.ps1');
                execSync(`powershell -ExecutionPolicy Bypass -File "${psScript}" -FilePath "${savePath}"`, { stdio: 'inherit' });
            } catch (psError) {
                console.log(c.rojo(`    ⚠️ Hubo un problema al preparar el excel: ${psError.message}`));
            }
        }
        
        // Alinear y distribuir de inmediato al Portal Web (docs/reportes/<tipo>/<ASOCIACION>/)
        distribuirReporteAPortal(opcionReporte, asc, savePath);
        if (esAutoPush) {
            await subirReporteANube(opcionReporte, asc, savePath);
        }

        if (fs.existsSync(savePath)) {
            archivosDescargados.push(savePath);
            console.log(c.verde(`    📁 Carpeta de guardado: ${path.dirname(savePath)}\n`));
        }
        
      } catch (error) {
        console.error(c.rojo(`\n  ❌ Ocurrio un error con ${asc.nombreCorto}:`), error.message);
      } finally {
        // Cierra la pestana del reporte si se abrio en una nueva (fallback)
        if (reportPage && reportPage !== mainPage) {
            await reportPage.close().catch(() => {});
        } else if (reportPage === mainPage && i < ascValidas.length - 1 && rolesUrl) {
            console.log('  🔄 Volviendo a la seleccion de roles para la siguiente asociacion...');
            await mainPage.goto(rolesUrl, { waitUntil: 'domcontentloaded', timeout: 60000 });
            await mainPage.waitForTimeout(900);
        }
      }
  } // fin loop ascValidas
  } // fin loop reportesAProcesar

  try {
      const { consolidarBaseDatos } = require('../servicios/bd-beneficiarios');
      consolidarBaseDatos();

      // Sincronizar direcciones actualizadas de UDS desde reportes de Talento Humano hacia app-cuentame
      try {
          const thBaseDir = path.join(__dirname, '..', 'reportes', 'talento_humano');
          const portalThPath = path.join(__dirname, '..', '..', 'app-cuentame', 'direcciones_talento_humano.json');
          if (fs.existsSync(thBaseDir) && fs.existsSync(path.dirname(portalThPath))) {
              const XLSX_TH = require('xlsx');
              let mapaTh = {};
              try { if (fs.existsSync(portalThPath)) mapaTh = JSON.parse(fs.readFileSync(portalThPath, 'utf8')) || {}; } catch (e) {}
              for (const d of fs.readdirSync(thBaseDir)) {
                  const sub = path.join(thBaseDir, d);
                  if (!fs.statSync(sub).isDirectory()) continue;
                  for (const f of fs.readdirSync(sub).filter(x => x.endsWith('.xlsx'))) {
                      const wb = XLSX_TH.readFile(path.join(sub, f));
                      for (const s of wb.SheetNames) {
                          const rows = XLSX_TH.utils.sheet_to_json(wb.Sheets[s], { defval: '' });
                          for (const r of rows) {
                              const cargo = String(r['Cargo'] || '').toUpperCase();
                              const estado = String(r['Estado de vinculación'] || r['Estado de vinculacion'] || '').toUpperCase();
                              const cod = String(r['Código UDS'] || r['Codigo UDS'] || '').trim();
                              const dir = String(r['Dirección de Residencia'] || r['Direccion de Residencia'] || '').trim();
                              const nom = String(r['Nombre UDS'] || '').trim();
                              if (cod && dir && (!cargo || cargo.includes('MADRE')) && (!estado || estado.includes('ACTIVO'))) {
                                  mapaTh[cod] = {
                                      direccion: dir,
                                      nombreUds: nom,
                                      madre: [r['Primer Nombre'], r['Segundo Nombre'], r['Primer Apellido'], r['Segundo Apellido']].filter(Boolean).join(' ').trim()
                                  };
                              }
                          }
                      }
                  }
              }
              fs.writeFileSync(portalThPath, JSON.stringify(mapaTh, null, 2), 'utf8');
              console.log(c.verde(`  📍 Direcciones de Talento Humano sincronizadas (${Object.keys(mapaTh).length} UDS).`));
          }
      } catch (eTh) {}

      console.log(c.verde('  ✨ Base de Datos Master actualizada y alineada con el Portal Web!'));

      // Si es PAQUETE COMPLETO (Opción 8), Pantallazos por separado (9/10) o se solicitó explícitamente con pantallazos:
      if (opcionCLI === 8 || opcionCLI === 9 || opcionCLI === 10 || process.argv.includes('--con-pantallazos')) {
          const capBenef = (opcionCLI === 8 || opcionCLI === 9 || process.argv.includes('--con-pantallazos'));
          const capRam = (opcionCLI === 8 || opcionCLI === 10 || process.argv.includes('--con-pantallazos'));

          console.log(c.negrita(c.cyan('\n======================================================')));
          console.log(c.negrita(c.cyan(`  📸 ACTUALIZANDO PANTALLAZOS OFICIALES (${opcionCLI === 9 ? 'SOLO JARDINES' : (opcionCLI === 10 ? 'SOLO RAM' : 'PAQUETE COMPLETO')})`)));
          console.log(c.negrita(c.cyan('======================================================')));
          if (capBenef) console.log(c.verde(`  • Capturando Pantallazos de Beneficiarios Activos de cada UDS`));
          if (capRam) console.log(c.verde(`  • Capturando Pantallazos de Asistencia RAM de cada UDS`));
          try {
              if (!mainPage) {
                  const navData = await obtenerNavegador();
                  browser = navData.browser;
                  mainPage = navData.page;
                  await loginYLlegarARoles(mainPage, {
                      usuario: USUARIO,
                      password: PASSWORD,
                      gmailUser: GMAIL_USER,
                      gmailAppPassword: GMAIL_APP_PASSWORD
                  });
              }

              const { capturarPantallazosCompletos } = require('../servicios/capturador-masivo-pantallazos');
              const argMes = process.argv.find(a => a.startsWith('--mes=') || a.startsWith('--mes-atencion='));
              const mesFinal = argMes ? argMes.split('=')[1] : 'Noviembre';

              const ascValidasPant = asociacionesSeleccionadas.filter(a => a.numeroContrato);
              await capturarPantallazosCompletos({
                  page: mainPage,
                  asociaciones: ascValidasPant.length > 0 ? ascValidasPant : asociacionesSeleccionadas,
                  mesAtencion: mesFinal,
                  capturarBeneficiarios: capBenef,
                  capturarRAM: capRam,
                  forzar: true
              });
          } catch(errPant) {
              console.error(c.rojo(`  ❌ Error durante la captura de pantallazos: ${errPant.message}`));
          }
      }

      // Preguntar si desea sincronizar y desplegar a GitHub / Render
      const portalDir = path.join(__dirname, '..', '..', 'app-cuentame');
      if (fs.existsSync(portalDir) && esActualizarMaster) {
          console.log(c.cyan('\n  🌐 ¿Deseas subir la actualización al Portal Web en línea (GitHub / Render)?'));
          const subir = esAutoPush ? 's' : readline.question(c.negrita('  > Presiona ENTER para SI, o escribe "n" para omitir: ')).trim().toLowerCase();
          if (subir === '' || subir === 's' || subir === 'si' || subir === 'y') {
              console.log(c.verde('  🚀 Subiendo actualización a GitHub y Render...'));
              const { execSync } = require('child_process');
              try {
                  execSync('git add . && git commit -m "Actualizar bases de datos y reportes de asociaciones" && git push origin main', {
                      cwd: portalDir,
                      stdio: 'inherit'
                  });
                  console.log(c.verde('  🎉 ¡Despliegue completado! El Portal Web está actualizado en línea.'));
              } catch(eGit) {
                  console.log(c.amarillo(`  ⚠️ No se pudo completar git push: ${eGit.message}`));
              }
          }
      }
  } catch (eCons) {
      console.log(c.amarillo(`  ⚠️ No se pudo consolidar la Base de Datos Master: ${eCons.message}`));
  }

  console.log(c.verde('\n  ✅ Descargas de reportes completadas con exito.'));

  // Abrir automaticamente el Explorador de Windows en la carpeta contenedora del lote descargado
  if (archivosDescargados.length > 0) {
      try {
          if (archivosDescargados.length === 1) {
              const ultimo = archivosDescargados[0];
              const fileToSelect = path.resolve(ultimo).replace(/\//g, '\\');
              console.log(c.cyan(`  📂 Abriendo ubicacion del archivo: ${path.dirname(fileToSelect)}`));
              require('child_process').exec(`explorer.exe /select,"${fileToSelect}"`);
          } else {
              // Si se descargo un lote (varias asociaciones), abrir la carpeta contenedora comun (ej: reportes/formacion)
              const dirs = archivosDescargados.map(f => path.dirname(path.resolve(f)));
              const parents = [...new Set(dirs.map(d => path.dirname(d)))];
              const carpetaContenedora = (parents.length === 1 ? parents[0] : path.dirname(dirs[0])).replace(/\//g, '\\');
              console.log(c.cyan(`  📂 Abriendo carpeta contenedora del lote: ${carpetaContenedora}`));
              require('child_process').exec(`explorer.exe "${carpetaContenedora}"`);
          }
      } catch (e) {}
  }

  if (esAutoComparar || esAutoExit) {
      break;
  }

  console.log(c.cyan('\n======================================================'));
  console.log(c.cyan('  📋 ¿Qué deseas hacer ahora?'));
  console.log(c.amarillo('  1. 🔄 Descargar otro reporte'));
  console.log(c.amarillo('  2. 📂 Abrir carpeta de reportes en Explorador'));
  console.log(c.amarillo('  0. 🏠 Volver al Menú Principal (AutoTrabajo / Start)'));
  console.log(c.cyan('======================================================'));
  
  const respFinal = readline.question(c.negrita('\n  > Ingresa tu opcion (0, 1 o 2) [por defecto 0]: ')).trim();
  if (respFinal === '1') {
      continue;
  } else if (respFinal === '2') {
      try {
          const ultimo = archivosDescargados.length > 0 ? archivosDescargados[archivosDescargados.length - 1] : reportesDir;
          const fileToSelect = path.resolve(ultimo).replace(/\//g, '\\');
          require('child_process').exec(`explorer.exe /select,"${fileToSelect}"`);
      } catch (e) {}
      break;
  } else {
      console.log(c.verde('\n  👋 Volviendo al panel principal (AutoTrabajo)...\n'));
      break;
  }
  } // fin while (true)

  console.log(c.verde('\n  👋 Modulo finalizado.\n'));
  if (browser) await browser.close().catch(() => {});
  process.exit(0);
}

main().catch((err) => {
  console.error(c.rojo('\n❌ Error inesperado:'), err.message);
  process.exit(1);
});
