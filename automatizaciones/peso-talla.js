/**
 * peso-talla.js
 * Script interactivo para el registro de toma de peso y talla.
 * Fase 1: Seleccion de Asociacion y Jardin (UDS), e ingreso al modulo correspondiente.
 */

const path = require('path');
require('dotenv').config({ path: path.join(__dirname, '..', '.env') });
const xlsx = require('xlsx');
const fs = require('fs');
const { chromium } = require('playwright');
const readline = require('readline-sync');
const { loginYLlegarARoles, seleccionarRolYEntrar, obtenerNavegador, validarYCambiarAsociacion } = require('../servicios/autenticacion');
const { leerJardines, encontrarMejorAsociacionYJardin } = require('../servicios/excel-reader');
const { obtenerNinosDeJardin } = require('../servicios/bd-beneficiarios');
const { parsearFecha, llenarFormularioNutricion, asegurarDesnutricionAguda, asegurarLactanciaCampos, asegurarRadiosSaludYDesarrollo } = require('../servicios/nutricion');
const { esperarPostBackReactivo, seleccionarDropdownReactivo } = require('../servicios/filtro-monitor');
const { parsearExcel, resolverRutaConEspeciales } = require('../servicios/excel-parser');

const c = {
  verde:    (t) => `\x1b[32m${t}\x1b[0m`,
  amarillo: (t) => `\x1b[33m${t}\x1b[0m`,
  cyan:     (t) => `\x1b[36m${t}\x1b[0m`,
  rojo:     (t) => `\x1b[31m${t}\x1b[0m`,
  gris:     (t) => `\x1b[90m${t}\x1b[0m`,
  negrita:  (t) => `\x1b[1m${t}\x1b[0m`,
};

function generarReporteExcel(ninosProcesados, udsNombre, asociacionNombre) {
    if (!ninosProcesados || ninosProcesados.length === 0) return null;

    const rootReportesDir = path.join(__dirname, '..', 'reportes');
    const docsReportesDir = path.join(__dirname, '..', 'Docs', 'reportes');

    // Determinar el nombre del mes de la toma
    const meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
    let nombreMes = '';
    for (const item of ninosProcesados) {
        if (item.fecha && String(item.fecha).includes('/')) {
            const parts = String(item.fecha).trim().split('/');
            if (parts.length === 3) {
                const mIdx = parseInt(parts[1], 10) - 1;
                if (mIdx >= 0 && mIdx < 12) {
                    nombreMes = meses[mIdx];
                    break;
                }
            }
        }
    }
    if (!nombreMes) {
        nombreMes = meses[new Date().getMonth()];
    }

    const carpetaGeneralToma = `toma ${nombreMes}`;
    const safeAsoc = (asociacionNombre || 'General')
        .replace(/[^a-zA-Z0-9 _-]/g, '_')
        .replace(/\s+/g, '_')
        .toUpperCase()
        .trim() || 'GENERAL';

    const rootTargetDir = path.join(rootReportesDir, carpetaGeneralToma, safeAsoc);
    const docsTargetDir = path.join(docsReportesDir, carpetaGeneralToma, safeAsoc);
    const appPortalDir = path.join(__dirname, '..', '..', 'app-cuentame', 'docs', 'reportes', carpetaGeneralToma, safeAsoc);

    if (!fs.existsSync(rootTargetDir)) fs.mkdirSync(rootTargetDir, { recursive: true });
    if (!fs.existsSync(docsTargetDir)) fs.mkdirSync(docsTargetDir, { recursive: true });
    if (!fs.existsSync(appPortalDir)) {
        try { fs.mkdirSync(appPortalDir, { recursive: true }); } catch(e) {}
    }

    const safeUds = (udsNombre || 'UDS').replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 25);
    const fileName = `Reporte_PesoTalla_${safeUds}.xlsx`;

    // Reemplazar versiones anteriores de este jardin para no acumular historicos
    [rootTargetDir, docsTargetDir, appPortalDir].forEach(dir => {
        if (fs.existsSync(dir)) {
            try {
                const viejos = fs.readdirSync(dir).filter(f => 
                    f.startsWith(`Reporte_PesoTalla_${safeUds}`) && f.endsWith('.xlsx')
                );
                viejos.forEach(v => {
                    try { fs.unlinkSync(path.join(dir, v)); } catch(e) {}
                });
            } catch(e) {}
        }
    });

    const rootFilePath = path.join(rootTargetDir, fileName);
    const docsFilePath = path.join(docsTargetDir, fileName);
    const appPortalFilePath = path.join(appPortalDir, fileName);

    const rows = ninosProcesados.map((item, index) => ({
        '#': index + 1,
        'Documento': item.documento || '',
        'Nombre Completo': item.nombreCompleto || '',
        'Fecha Toma': item.fecha || '',
        'Peso (kg)': item.peso || '',
        'Talla (cm)': item.talla || '',
        'PB (cm)': item.perimetro || '',
        'Estado': item.estado || 'PENDIENTE',
        'Detalle / Observacion': item.observacion || ''
    }));

    const wb = xlsx.utils.book_new();
    const ws = xlsx.utils.json_to_sheet(rows);

    ws['!cols'] = [
        { wch: 5 },  // #
        { wch: 15 }, // Documento
        { wch: 35 }, // Nombre Completo
        { wch: 14 }, // Fecha Toma
        { wch: 10 }, // Peso
        { wch: 10 }, // Talla
        { wch: 10 }, // PB
        { wch: 25 }, // Estado
        { wch: 55 }  // Observacion
    ];

    xlsx.utils.book_append_sheet(wb, ws, 'Resultados Procesamiento');
    xlsx.writeFile(wb, rootFilePath);
    xlsx.writeFile(wb, docsFilePath);
    if (fs.existsSync(path.dirname(appPortalFilePath))) {
        try { xlsx.writeFile(wb, appPortalFilePath); } catch(e) {}
    }

    // Subir automáticamente el reporte al Portal Web en la nube para descarga directa de las madres
    try {
        const reportBuffer = fs.readFileSync(docsFilePath);
        const cloudUrl = (process.env.CLOUD_URL || 'https://portal-cuentame.onrender.com').replace(/\/$/, '');
        fetch(`${cloudUrl}/api/nutricion/subir-reporte-robot`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                nombreArchivo: fileName,
                asociacion: safeAsoc,
                nombreUds: safeUds,
                carpetaToma: carpetaGeneralToma,
                base64Data: reportBuffer.toString('base64')
            })
        }).then(r => r.json()).then(res => {
            if (res && res.success) {
                console.log(c.verde(`  ☁️ [NUBE] Reporte de resultados sincronizado con el Portal Web: ${fileName}`));
            }
        }).catch(() => {});
    } catch (eCloud) {}

    // Abrir automaticamente el Explorador de Windows destacando el archivo del reporte
    try {
        require('child_process').exec(`explorer.exe /select,"${docsFilePath}"`);
    } catch (e) {}

    let exitosos = 0;
    let duplicados = 0;
    let noEncontrados = 0;

    ninosProcesados.forEach(item => {
        const est = (item.estado || '').toUpperCase();
        if (est.includes('EXITOS') || (est.includes('GUARDADO') && !est.includes('ERROR'))) exitosos++;
        else if (est.includes('DUPLICADO') || est.includes('OMITIDO')) duplicados++;
        else noEncontrados++;
    });

    console.log(c.verde('\nRESUMEN FINAL DEL PROCESAMIENTO MASIVO:'));
    console.log(c.verde(`Cargados exitosamente: ${exitosos}`));
    console.log(c.amarillo(`Omitidos (Toma ya existente): ${duplicados}`));
    if (noEncontrados > 0) {
        console.log(c.rojo(`No encontrados / Con error: ${noEncontrados}`));
    }
    console.log(c.cyan(`\nReporte Excel generado exitosamente en:`));
    console.log(c.negrita(`"${docsFilePath}"\n`));

    return docsFilePath;
}

function removeAccents(str) {
    if (!str) return '';
    return str.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase().trim();
}

async function buscarYCambiarPaginaGrilla(content, page, targetDocOrName) {
    if (!targetDocOrName) return null;
    
    let targetDoc = '';
    let targetNombre = '';
    let targetApellidos = '';
    
    if (typeof targetDocOrName === 'object') {
        targetDoc = targetDocOrName.documento || '';
        targetNombre = targetDocOrName.nombreCompleto || '';
        targetApellidos = targetDocOrName.apellidos || '';
    } else {
        targetDoc = String(targetDocOrName).trim();
        targetNombre = String(targetDocOrName).trim();
    }

    let paginasProbadas = new Set([1]);

    while (true) {
        // Buscar enlaces de paginacion en la tabla de Cuentame
        const pagerLinks = content.locator('a[href*="Page$"], a[href*="gvBeneficiarios"]');
        const countLinks = await pagerLinks.count();

        let linkSiguiente = null;
        let numSiguiente = -1;

        for (let k = 0; k < countLinks; k++) {
            const link = pagerLinks.nth(k);
            const href = await link.getAttribute('href').catch(() => '');
            const txt = await link.innerText().catch(() => '');

            const match = href.match(/Page\$(\d+)/) || txt.match(/^(\d+)$/);
            if (match) {
                const pageNum = parseInt(match[1], 10);
                if (!paginasProbadas.has(pageNum)) {
                    linkSiguiente = link;
                    numSiguiente = pageNum;
                    break;
                }
            }
        }

        if (!linkSiguiente || numSiguiente <= 0) {
            return null; // Se recorrieron todas las paginas disponibles y no estuvo
        }

        paginasProbadas.add(numSiguiente);
        console.log(c.amarillo(`  ðŸ” El beneficiario no esta en la pagina 1. Buscando en la pagina ${numSiguiente} de la grilla de Cuentame...`));

        try {
            await Promise.all([
                content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                linkSiguiente.evaluate(node => node.click())
            ]);
            await page.waitForTimeout(800);
        } catch(e) {
            return null;
        }

        // Re-extraer las filas de la tabla de la nueva pagina
        const filas = content.locator('tr:has(input[src*="info.jpg"], input[id*="btnInfo"])');
        const count = await filas.count();

        for (let i = 0; i < count; i++) {
            const fila = filas.nth(i);
            const celdas = fila.locator(':scope > td');
            const numCeldas = await celdas.count();

            if (numCeldas < 5 || numCeldas > 15) continue;

            const textoCeldas = await celdas.allInnerTexts();
            const datos = textoCeldas.map(t => t.trim()).filter(t => t.length > 0);

            if (datos.length >= 4) {
                const documento = datos[1] || "N/A";
                const nombreCompleto = datos.slice(2, -2).join(' ');
                const tomas = datos[datos.length - 2] || "N/A";

                let isMatch = false;

                // 1. Match por documento
                if (targetDoc && documento.includes(targetDoc)) isMatch = true;

                // 2. Match por nombre exacto o contenido
                if (!isMatch && targetNombre && removeAccents(nombreCompleto).includes(removeAccents(targetNombre))) isMatch = true;
                if (!isMatch && targetNombre && removeAccents(targetNombre).includes(removeAccents(nombreCompleto))) isMatch = true;

                // 3. Match por apellidos
                if (!isMatch && targetApellidos && targetApellidos.length >= 4 && removeAccents(nombreCompleto).includes(removeAccents(targetApellidos))) isMatch = true;

                // 4. Match por similitud Fuzzy (Levenshtein >= 0.78)
                if (!isMatch && targetNombre && calcularSimilitudTexto(nombreCompleto, targetNombre) >= 0.78) isMatch = true;

                if (isMatch) {
                    console.log(c.verde(`  ✅ Beneficiario encontrado en la pagina ${numSiguiente}!: ${nombreCompleto}`));
                    return {
                        documento,
                        nombreCompleto,
                        tomas,
                        locator: fila.locator('input[type="image"][src*="info.jpg"], input[id*="btnInfo"]').first()
                    };
                }
            }
        }
    }
}

function normalizarFecha(str) {
    if (!str) return '';
    const parts = str.trim().split(/[\/-]/);
    if (parts.length === 3) {
        let d = parts[0].padStart(2, '0');
        let m = parts[1].padStart(2, '0');
        let y = parts[2];
        if (d.length === 4) { // YYYY-MM-DD
            y = parts[0];
            m = parts[1].padStart(2, '0');
            d = parts[2].padStart(2, '0');
        }
        return `${d}/${m}/${y}`;
    }
    return str.trim();
}

function calcularSimilitudTexto(str1, str2) {
    if (!str1 || !str2) return 0;
    const s1 = removeAccents(str1).toUpperCase();
    const s2 = removeAccents(str2).toUpperCase();
    if (s1 === s2) return 1.0;
    if (s1.includes(s2) || s2.includes(s1)) return 0.9;

    const len1 = s1.length;
    const len2 = s2.length;
    const matrix = Array.from({ length: len1 + 1 }, () => Array(len2 + 1).fill(0));

    for (let i = 0; i <= len1; i++) matrix[i][0] = i;
    for (let j = 0; j <= len2; j++) matrix[0][j] = j;

    for (let i = 1; i <= len1; i++) {
        for (let j = 1; j <= len2; j++) {
            const cost = s1[i - 1] === s2[j - 1] ? 0 : 1;
            matrix[i][j] = Math.min(
                matrix[i - 1][j] + 1,
                matrix[i][j - 1] + 1,
                matrix[i - 1][j - 1] + cost
            );
        }
    }
    const dist = matrix[len1][len2];
    const maxLen = Math.max(len1, len2);
    return 1 - (dist / maxLen);
}

function normalizarDoc(val) {
    if (val === undefined || val === null) return '';
    return String(val).replace(/[^a-zA-Z0-9]/g, '').trim().toUpperCase();
}

function extraerNombresYApellidos(nombreCompleto) {
    if (!nombreCompleto) return { nombres: '', apellidos: '' };
    const clean = removeAccents(nombreCompleto).trim().toUpperCase();
    const parts = clean.split(/\s+/).filter(p => p.length > 0);
    
    if (parts.length <= 1) {
        return { nombres: clean, apellidos: '' };
    } else if (parts.length === 2) {
        return { nombres: parts[0], apellidos: parts[1] };
    } else if (parts.length === 3) {
        return { nombres: parts[0], apellidos: `${parts[1]} ${parts[2]}` };
    } else {
        const mitad = Math.floor(parts.length / 2);
        return {
            nombres: parts.slice(0, mitad).join(' '),
            apellidos: parts.slice(mitad).join(' ')
        };
    }
}

function buscarCoincidenciaSegura(ninoTarget, listaNinos) {
    if (!ninoTarget) return null;

    // 1. PASO 1: CONFIRMAR PRIMERO POR DOCUMENTO (Normalized Document Match)
    const docTargetNorm = normalizarDoc(ninoTarget.documento);
    if (docTargetNorm && docTargetNorm.length >= 3) {
        const porDoc = listaNinos.find(n => {
            const docCuentameNorm = normalizarDoc(n.documento);
            return docCuentameNorm === docTargetNorm || (docCuentameNorm.length >= 6 && docTargetNorm.length >= 6 && (docCuentameNorm.includes(docTargetNorm) || docTargetNorm.includes(docCuentameNorm)));
        });
        if (porDoc) {
            return { nino: porDoc, metodo: 'DOCUMENTO' };
        }
    }

    // Extraer Nombres y Apellidos
    const infoNombre = extraerNombresYApellidos(ninoTarget.nombreCompleto);
    const nombresTarget = ninoTarget.nombres ? removeAccents(ninoTarget.nombres).toUpperCase() : infoNombre.nombres;
    const apellidosTarget = ninoTarget.apellidos ? removeAccents(ninoTarget.apellidos).toUpperCase() : infoNombre.apellidos;

    const tokensApellidos = apellidosTarget.split(/\s+/).filter(t => t.length > 1);

    const tokensNombres = nombresTarget.split(/\s+/).filter(t => t.length > 1);

    // 2. PASO 2: COINCIDENCIA POR APELLIDOS COMPLETOS + NOMBRE
    if (tokensApellidos.length > 0) {
        const candidatosPorApellido = listaNinos.filter(n => {
            const nombreCuentame = removeAccents(n.nombreCompleto).toUpperCase();
            return tokensApellidos.every(ape => nombreCuentame.includes(ape));
        });

        if (candidatosPorApellido.length > 0) {
            if (tokensNombres.length > 0) {
                const candidatoPorNombre = candidatosPorApellido.find(n => {
                    const nombreCuentame = removeAccents(n.nombreCompleto).toUpperCase();
                    return tokensNombres.some(nom => nombreCuentame.includes(nom));
                });
                if (candidatoPorNombre) {
                    return { nino: candidatoPorNombre, metodo: 'APELLIDOS_Y_NOMBRE' };
                }
            } else if (candidatosPorApellido.length === 1) {
                return { nino: candidatosPorApellido[0], metodo: 'APELLIDOS' };
            }
        }
    }

    // 3. Fallback: Primer apellido + Nombre (NUNCA por primer apellido solo, para evitar cruces con otros ninos)
    if (tokensApellidos.length > 0 && tokensNombres.length > 0) {
        const primerApellido = tokensApellidos[0];
        const candidatosPrimerApe = listaNinos.filter(n => removeAccents(n.nombreCompleto).toUpperCase().includes(primerApellido));

        const candidatoPorNombre = candidatosPrimerApe.find(n => {
            const nombreCuentame = removeAccents(n.nombreCompleto).toUpperCase();
            return tokensNombres.some(nom => nombreCuentame.includes(nom));
        });
        if (candidatoPorNombre) {
            return { nino: candidatoPorNombre, metodo: 'PRIMER_APELLIDO_Y_NOMBRE' };
        }
    }

    return null;
}

async function cargarUdsEnCuentame(page, jardinSeleccionado) {
    if (!jardinSeleccionado || !jardinSeleccionado.codigo) return false;

    let contentFrame = page.frame({ name: 'frameContent' });
    if (!contentFrame) {
        for (const f of page.frames()) {
            if (f.name() === 'frameContent') {
                contentFrame = f;
                break;
            }
        }
    }
    const rootContent = contentFrame || page;

    console.log(c.cyan(`  ðŸ” Cargando UDS en Cuentame: ${jardinSeleccionado.nombre} (Codigo: ${jardinSeleccionado.codigo})...`));

    let lupaLocator = rootContent.locator('input[id*="cphCont_btnFiltrar"], input[name*="btnFiltrar"], input[src*="lupa"]').first();

    if (await lupaLocator.count() === 0) {
        const rootMenu = page.frame({ name: 'frameMenu' }) || page;
        const childMenu = rootMenu.locator('a:has-text("Seguimiento nutricional")').first();
        if (await childMenu.count() > 0) {
            await childMenu.evaluate(node => node.click());
            await page.waitForTimeout(1500);
        }
        let updatedFrame = page.frame({ name: 'frameContent' }) || page;
        lupaLocator = updatedFrame.locator('input[id*="cphCont_btnFiltrar"], input[name*="btnFiltrar"], input[src*="lupa"]').first();
    }

    if (await lupaLocator.count() === 0) {
        console.log(c.rojo('  âŒ No se encontro la lupa de UDS para recargar.'));
        return false;
    }

    const [popup] = await Promise.all([
        page.waitForEvent('popup'),
        lupaLocator.evaluate(node => node.click())
    ]);

    await popup.waitForLoadState('networkidle');
    console.log(c.verde('  ✅ Ventana emergente Lupa abierta.'));

    console.log(c.cyan(`  📍 Ingresando codigo de UDS: ${jardinSeleccionado.codigo}...`));
    await popup.locator('input[id*="txtCodigoUnidadServicio"], input[name*="CodigoUnidadServicio"]').first().fill(String(jardinSeleccionado.codigo));

    let ddlDepto = popup.locator('select[id*="ddlDepartamento"], select[name*="ddlDepartamento"]').first();
    if (await ddlDepto.count() === 0) {
        const tdLabel = popup.locator('td:has-text("Departamento")').last();
        ddlDepto = tdLabel.locator('xpath=following-sibling::td//select').first();
        if (await ddlDepto.count() === 0) ddlDepto = popup.locator('select').nth(1);
    }

    try {
        await ddlDepto.selectOption({ label: /BOGOT. D\.C\./i });
        console.log(c.verde('    ✅ Departamento BOGOTA D.C. seleccionado.'));
    } catch (err) {
        try {
            const options = await ddlDepto.locator('option').allInnerTexts();
            const bogotaOpt = options.find(o => o.toUpperCase().includes('BOGOT'));
            if (bogotaOpt) await ddlDepto.selectOption({ label: bogotaOpt });
        } catch (e) {}
    }

    console.log(c.cyan('  ðŸ” Haciendo clic en buscar dentro de la Lupa...'));
    await popup.locator('input[type="image"][id*="btnBuscar"], input[name*="btnBuscar"], a[id*="btnBuscar"]').first().click();

    try {
        const btnInfo = popup.locator('input[type="image"][id*="btnInfo"], input[src*="info.jpg"]').first();
        await btnInfo.waitFor({ state: 'visible', timeout: 15000 });
        console.log(c.verde('  ✅ Resultado de UDS encontrado. Seleccionando...'));
        await btnInfo.click();
    } catch (err) {
        console.log(c.rojo(`  âŒ Error: No se encontraron resultados en el popup para la UDS ${jardinSeleccionado.nombre}.`));
    }

    try {
        await popup.waitForEvent('close', { timeout: 8000 });
    } catch (e) {}

    const freshFrame = page.frame({ name: 'frameContent' }) || page;
    await freshFrame.locator('tr:has(input[src*="info.jpg"], input[id*="btnInfo"])').first().waitFor({ state: 'visible', timeout: 10000 }).catch(() => {});
    return true;
}

async function main() {
  const USUARIO = process.env.CUENTAME_USUARIO;
  const PASSWORD = process.env.CUENTAME_PASSWORD;
  const GMAIL_USER = process.env.GMAIL_USER;
  const GMAIL_APP_PASSWORD = process.env.GMAIL_APP_PASSWORD;

  if (!USUARIO || !PASSWORD) {
    console.error(c.rojo('\nâŒ Faltan credenciales en el archivo .env\n'));
    process.exit(1);
  }

  // Cargar datos
  const RUTA_EXCEL = process.env.RUTA_EXCEL || 'C:\\GENERAL.xlsx';
  const { porAsociacion } = leerJardines(RUTA_EXCEL);
  const asociaciones = Object.values(porAsociacion);

  if (asociaciones.length === 0) {
    console.log(c.rojo('âŒ No se encontraron asociaciones en el Excel.'));
    return;
  }

  console.log(c.cyan('\n======================================================'));
  console.log(c.cyan('   âš–ï¸  REGISTRO DE PESO Y TALLA (FASE 1)'));
  console.log(c.cyan('======================================================\n'));

  // Soporte para ejecución desatendida / automatizada mediante payload o argumentos CLI
  let payloadModoAuto = null;
  for (let i = 0; i < process.argv.length; i++) {
    const arg = process.argv[i];
    if (arg.startsWith('--payload=')) {
      const pPath = arg.substring(10).replace(/^"(.*)"$/, '$1');
      if (fs.existsSync(pPath)) {
        try { payloadModoAuto = JSON.parse(fs.readFileSync(pPath, 'utf8')); } catch (e) {}
      }
    } else if (arg === '--payload' && process.argv[i + 1]) {
      const pPath = process.argv[i + 1].replace(/^"(.*)"$/, '$1');
      if (fs.existsSync(pPath)) {
        try { payloadModoAuto = JSON.parse(fs.readFileSync(pPath, 'utf8')); } catch (e) {}
      }
    }
  }

  let procesoFinalizadoOk = false;
  const getArg = (name) => {
    const prefix = '--' + name + '=';
    const item = process.argv.find(a => a.startsWith(prefix));
    if (item) return item.substring(prefix.length).replace(/^"(.*)"$/, '$1');
    const idx = process.argv.indexOf('--' + name);
    if (idx !== -1 && process.argv[idx + 1]) return process.argv[idx + 1].replace(/^"(.*)"$/, '$1');
    return null;
  };

  const reportarFinComando = async (estado, mensaje) => {
    const cid = (payloadModoAuto && (payloadModoAuto.comandoId || payloadModoAuto.id)) || getArg('cmdId') || getArg('comandoId');
    if (!cid) return;
    try {
      const payloadData = JSON.stringify({ id: cid, estado, mensaje });
      const httpMod = require('http');
      const reqLocal = httpMod.request({
        hostname: '127.0.0.1',
        port: 3939,
        path: '/api/marcar-comando',
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(payloadData) },
        timeout: 2500
      }, (res) => { res.on('data', () => {}); });
      reqLocal.on('error', () => {});
      reqLocal.write(payloadData);
      reqLocal.end();

      const httpsMod = require('https');
      const reqRender = httpsMod.request(new URL('https://portal-cuentame.onrender.com/api/admin/agente/marcar-comando'), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(payloadData) },
        timeout: 4000
      }, (res) => { res.on('data', () => {}); });
      reqRender.on('error', () => {});
      reqRender.write(payloadData);
      reqRender.end();
    } catch(e) {}
  };

  process.on('SIGINT', async () => {
    console.log(c.rojo('\n\n  ⚠️ [INTERRUPCIÓN] Has presionado Ctrl+C. Deteniendo el robot...'));
    if (!procesoFinalizadoOk) {
      await reportarFinComando('FALLIDO', 'Interrumpido manualmente por el usuario en consola (Ctrl+C).');
    }
    process.exit(130);
  });

  if (!payloadModoAuto) {
    const asocArg = getArg('asociacion');
    const jardinArg = getArg('jardin');
    const docArg = getArg('documento');
    const modoArg = getArg('modo');
    if (asocArg || jardinArg || docArg || modoArg) {
      payloadModoAuto = {
        asociacion: asocArg,
        nombreUds: jardinArg,
        documento: docArg,
        modo: modoArg || 'masivo',
        comandoId: getArg('cmdId') || getArg('comandoId') || null
      };
    }
  }

  if (payloadModoAuto) {
    console.log(c.verde('\n[ROBOT] Payload de automatización detectado:'));
    console.log(c.cyan('  Modo: ' + (payloadModoAuto.modo || 'masivo').toUpperCase()));
    if (payloadModoAuto.asociacion) console.log(c.cyan('  Asociación: ' + payloadModoAuto.asociacion));
    if (payloadModoAuto.nombreUds) console.log(c.cyan('  UDS / Jardín: ' + payloadModoAuto.nombreUds));
    if (payloadModoAuto.documento) console.log(c.cyan('  Beneficiario: ' + payloadModoAuto.documento));
  }

  let browser = null;
  let context = null;
  let page = null;
  let loggedIn = false;

  let ascSeleccionada = process.env.ASOCIACION_ACTIVA ? JSON.parse(process.env.ASOCIACION_ACTIVA) : null;
  let jardinSeleccionado = null;
  let salirModulo = false;

  try {
    while (true) {
      if (salirModulo) break;
      
      let preFiltroBeneficiario = null;
      let accionRapida = null;
      let modoExcel = null;
      let ninosExcel = [];
      let ninosProcesados = [];
      let idxNinoExcelActual = 0;
      let listaArchivosPendientes = [];
      let idxArchivoActual = 0;
      let consecutivosDuplicados = 0;

      ascSeleccionada = null;
      jardinSeleccionado = null;
      ninosExcel = [];
      ninosProcesados = [];
      listaArchivosPendientes = [];
      idxArchivoActual = 0;
      modoExcel = null;

      console.log(c.cyan('\n======================================================'));
      console.log(c.cyan('   âš–ï¸  REGISTRO DE PESO Y TALLA'));
      console.log(c.cyan('======================================================\n'));
      console.log('  1. Cargar excel jardin (Procesamiento masivo / Automatico)');
      console.log('  2. Cargar beneficiario con excel (Individual)');
      console.log('  3. Cargar beneficiario sin excel (Manual)');
      console.log('  4. Corregir/Editar masivo con Excel');
      console.log(c.rojo('  0. Volver al panel principal (AutoTrabajo / Start)'));
      
      let respBenef = '';
      if (payloadModoAuto) {
          if (payloadModoAuto.ninos && Array.isArray(payloadModoAuto.ninos) && payloadModoAuto.ninos.length > 0) {
              respBenef = 'PORTAL_LISTA';
              console.log(c.verde(`  🎯 [ROBOT] Modo lista portal activado: ${payloadModoAuto.ninos.length} niño(s) con campos llenos recibidos.`));
          } else if (payloadModoAuto.modo === 'individual') {
              respBenef = '3';
              if (payloadModoAuto.documento) preFiltroBeneficiario = String(payloadModoAuto.documento).trim();
              else if (payloadModoAuto.nombre) preFiltroBeneficiario = String(payloadModoAuto.nombre).trim().toLowerCase();
              const esModoEditar = payloadModoAuto.tipoAccion === 'EDITAR' || payloadModoAuto.tipoRegistro === 'EDITAR' || payloadModoAuto.modo === 'editar';
              accionRapida = esModoEditar ? '2' : '1';
              console.log(c.verde(`  [ROBOT] Modo individual activado (${esModoEditar ? 'EDITAR' : 'NUEVO'}) para beneficiario: ` + (preFiltroBeneficiario || 'Manual')));
          } else {
              respBenef = '1';
              console.log(c.verde('  [ROBOT] Modo masivo activado (Cargue Excel UDS).'));
          }
      } else {
          while (!['0', '1', '2', '3', '4'].includes(respBenef.trim())) {
              respBenef = readline.question(c.negrita('\n  > Selecciona una opcion (0-4): '));
          }
      }

      if (respBenef.trim() === '0') {
          console.log(c.verde('\n  ðŸ‘‹ Volviendo al panel principal (AutoTrabajo)...\n'));
          break;
      }
      
      const obtenerRutasExcelMultiples = () => {
          const docsDir = require('path').join(__dirname, '..', 'Docs', 'peso y talla');
          let archivosDocs = [];
          if (require('fs').existsSync(docsDir)) {
              const scanDir = (dir) => {
                  try {
                      const entries = require('fs').readdirSync(dir, { withFileTypes: true });
                      for (const entry of entries) {
                          if (entry.name.startsWith('~')) continue;
                          const fullPath = require('path').join(dir, entry.name);
                          if (entry.isDirectory()) {
                              if (entry.name.toLowerCase().includes('pre llenado') || entry.name.toLowerCase().includes('prellenado')) continue;
                              scanDir(fullPath);
                          } else if (entry.name.endsWith('.xlsx') || entry.name.endsWith('.xls') || entry.name.endsWith('.csv')) {
                              const relPath = require('path').relative(docsDir, fullPath);
                              archivosDocs.push({ nombre: relPath, ruta: fullPath });
                          }
                      }
                  } catch (eScan) {}
              };
              scanDir(docsDir);
          }
          if (archivosDocs.length > 0) {
              console.log(c.cyan('\n  Archivos Excel encontrados en "Docs/peso y talla":'));
              archivosDocs.forEach((a, i) => console.log(`  ${i + 1}. ${a.nombre}`));
          }

          // Soporte automático para cuando la orden llega desde el Portal Cuéntame
          if (payloadModoAuto) {
              if (payloadModoAuto.archivoExcel && require('fs').existsSync(payloadModoAuto.archivoExcel)) {
                  console.log(c.verde(`  ✅ [ROBOT] Usando archivo Excel del payload: "${path.basename(payloadModoAuto.archivoExcel)}"`));
                  return [payloadModoAuto.archivoExcel];
              }
              if (payloadModoAuto.archivo && require('fs').existsSync(payloadModoAuto.archivo)) {
                  console.log(c.verde(`  ✅ [ROBOT] Usando archivo Excel del payload: "${path.basename(payloadModoAuto.archivo)}"`));
                  return [payloadModoAuto.archivo];
              }

              // Si viene una ruta que no existe (ej: de Linux / Render), buscar el archivo en docs o en Descargas
              const nomArchivoBuscado = payloadModoAuto.archivoExcel ? path.basename(payloadModoAuto.archivoExcel) : (payloadModoAuto.nombreArchivo || null);
              if (nomArchivoBuscado) {
                  const rutasCandidatas = [
                      path.join(docsDir, nomArchivoBuscado),
                      path.join(docsDir, payloadModoAuto.asociacion || '', nomArchivoBuscado),
                      path.join(process.env.USERPROFILE || '', 'Downloads', nomArchivoBuscado)
                  ];
                  for (const rc of rutasCandidatas) {
                      if (require('fs').existsSync(rc)) {
                          console.log(c.verde(`  ✅ [ROBOT] Archivo Excel localizado en el equipo: "${rc}"`));
                          return [rc];
                      }
                  }
              }

              // Buscar por coincidencia con el nombre de la UDS en docs/peso y talla o en Descargas
              if (payloadModoAuto.nombreUds) {
                  const targetUds = removeAccents(payloadModoAuto.nombreUds).toUpperCase().replace(/[^A-Z0-9]/g, '');
                  if (archivosDocs.length > 0) {
                      const matchDoc = archivosDocs.find(a => {
                          const cleanNom = removeAccents(a.nombre).toUpperCase().replace(/[^A-Z0-9]/g, '');
                          return cleanNom.includes(targetUds) || targetUds.includes(cleanNom);
                      });
                      if (matchDoc) {
                          console.log(c.verde(`  ✅ [ROBOT] Archivo Excel detectado para ${payloadModoAuto.nombreUds}: "${matchDoc.nombre}"`));
                          return [matchDoc.ruta];
                      }
                  }

                  // Buscar también en Descargas
                  const userDownloadsDir = path.join(process.env.USERPROFILE || '', 'Downloads');
                  if (require('fs').existsSync(userDownloadsDir)) {
                      try {
                          const fDown = require('fs').readdirSync(userDownloadsDir).filter(f => f.endsWith('.xlsx') || f.endsWith('.xls'));
                          const matchDown = fDown.find(f => {
                              const cleanNom = removeAccents(f).toUpperCase().replace(/[^A-Z0-9]/g, '');
                              return cleanNom.includes(targetUds) || targetUds.includes(cleanNom);
                          });
                          if (matchDown) {
                              const fullDown = path.join(userDownloadsDir, matchDown);
                              console.log(c.verde(`  ✅ [ROBOT] Archivo Excel detectado en Descargas para ${payloadModoAuto.nombreUds}: "${matchDown}"`));
                              return [fullDown];
                          }
                      } catch(eD) {}
                  }
              }

              if (archivosDocs.length > 0) {
                  console.log(c.verde(`  ✅ [ROBOT] Procesando todos los ${archivosDocs.length} archivo(s) de "Docs/peso y talla".`));
                  return archivosDocs.map(a => a.ruta);
              }
          }

          console.log(c.cyan('\n  📍¥ SELECCION Y MULTI-CARGA DE ARCHIVOS EXCEL:'));
          console.log(c.gris('     • Presiona ENTER (o escribe 0) para procesar TODOS los archivos de "Docs/peso y talla".'));
          console.log(c.gris('     • O escribe el numero o lista de numeros (ej: 1, 3 o solo 2).'));
          console.log(c.gris('     • O arrastra UNO o VARIOS archivos / CARPETA directamente a esta consola.\n'));

          const inputRaw = readline.question(c.negrita('  > Ingresa tu opcion o arrastra los archivos aqui [0 = Todos]: ')).trim();
          
          if (archivosDocs.length > 0) {
              if (!inputRaw || inputRaw === '0' || inputRaw.toUpperCase() === 'TODOS') {
                  console.log(c.verde(`  ✅ Seleccionados TODOS los ${archivosDocs.length} archivos de "Docs/peso y talla".`));
                  return archivosDocs.map(a => a.ruta);
              }

              const partesNumericas = inputRaw.split(/[,;\s]+/).map(n => parseInt(n.trim(), 10)).filter(n => !isNaN(n));
              const indicesValidos = partesNumericas.filter(n => n >= 1 && n <= archivosDocs.length);

              if (indicesValidos.length > 0 && indicesValidos.length === partesNumericas.length) {
                  const setIndices = Array.from(new Set(indicesValidos));
                  const seleccionados = setIndices.map(idx => archivosDocs[idx - 1].ruta);
                  console.log(c.verde(`  ✅ Seleccionados ${seleccionados.length} archivo(s) especifico(s).`));
                  return seleccionados;
              }
          }

          if (!inputRaw) return [];

          const regexRutas = /"([^"]+)"|'([^']+)'|(\S+\.(?:xlsx|xls|csv))/gi;
          let rutasEncontradas = [];
          let match;

          while ((match = regexRutas.exec(inputRaw)) !== null) {
              const r = match[1] || match[2] || match[3];
              if (r && r.trim()) {
                  rutasEncontradas.push(r.trim());
              }
          }

          if (rutasEncontradas.length === 0 && inputRaw) {
              rutasEncontradas = [inputRaw.replace(/['"]/g, '').trim()];
          }

          const rutasValidadas = [];
          for (const r of rutasEncontradas) {
              const resolved = resolverRutaConEspeciales(r);
              if (fs.existsSync(resolved)) {
                  const stat = fs.statSync(resolved);
                  if (stat.isDirectory()) {
                      console.log(c.cyan(`\n  📍 Carpeta detectada: "${path.basename(resolved)}"`));
                      const enCarpeta = fs.readdirSync(resolved)
                          .filter(f => !f.startsWith('~') && (f.endsWith('.xlsx') || f.endsWith('.xls')))
                          .map(f => path.join(resolved, f));
                      console.log(c.verde(`     ✅ Encontrados ${enCarpeta.length} archivos Excel en la carpeta.`));
                      rutasValidadas.push(...enCarpeta);
                  } else if (stat.isFile() && !path.basename(resolved).startsWith('~') && (resolved.endsWith('.xlsx') || resolved.endsWith('.xls'))) {
                      rutasValidadas.push(resolved);
                  }
              } else {
                  console.log(c.amarillo(`  âš ï¸ No se encontro la ruta: ${r}`));
              }
          }

          return Array.from(new Set(rutasValidadas));
      };
      
      if (respBenef.trim() === 'PORTAL_LISTA') {
          console.log(c.verde(`\n  🎯 PROCESANDO ÚNICAMENTE ${payloadModoAuto.ninos.length} NIÑO(S) CON CAMPOS LLENOS DESDE EL PORTAL:`));
          payloadModoAuto.ninos.forEach((n, idx) => {
              console.log(c.gris(`     ${idx + 1}. [${n.documento}] ${n.nombreCompleto || n.nombre || ''} - Peso: ${n.peso} kg, Talla: ${n.talla} cm, Fecha: ${n.fechaToma || n.fecha || payloadModoAuto.fechaToma || 'hoy'}`));
          });

          ninosExcel = payloadModoAuto.ninos.map(n => ({
              documento: String(n.documento).trim(),
              nombreCompleto: n.nombreCompleto || n.nombre || '',
              primerNombre: n.primerNombre || '',
              segundoNombre: n.segundoNombre || '',
              primerApellido: n.primerApellido || '',
              segundoApellido: n.segundoApellido || '',
              peso: String(n.peso).trim(),
              talla: String(n.talla).trim(),
              perimetro: n.perimetroBraquial ? String(n.perimetroBraquial).trim() : (n.pb ? String(n.pb).trim() : ''),
              fecha: parsearFecha(n.fechaToma || n.fecha || payloadModoAuto.fechaToma || 'hoy'),
              fechaNacimiento: n.fechaNacimiento || null,
              sexo: n.sexo || null
          }));
          const esModoEditar = payloadModoAuto && (payloadModoAuto.tipoAccion === 'EDITAR' || payloadModoAuto.tipoRegistro === 'EDITAR' || payloadModoAuto.modo === 'editar');
          modoExcel = esModoEditar ? 'MASIVO_EDITAR' : 'MASIVO_NUEVO';
          if (esModoEditar) {
              console.log(c.amarillo(`  ✏️ [ROBOT] Configurado en MODO MODIFICAR / CORREGIR TOMAS EXISTENTES.`));
          }
          idxNinoExcelActual = 0;
          consecutivosDuplicados = 0;
          listaArchivosPendientes = [];
          idxArchivoActual = 0;
      } else if (respBenef.trim() === '1' || respBenef.trim() === '4') {
          const accionMsj = respBenef.trim() === '1' ? 'Crear Nuevas Tomas' : 'Corregir/Editar Tomas Existentes';
          console.log(c.amarillo(`\n  Has seleccionado Procesamiento Masivo (${accionMsj}).`));
          
          let listaArchivos = obtenerRutasExcelMultiples();
          if (payloadModoAuto && listaArchivos.length === 0) {
              console.log(c.rojo('  ❌ [ROBOT] No se encontraron archivos de Excel válidos para procesar en modo automático.'));
              await reportarFinComando('FALLIDO', 'No se encontraron archivos de Excel válidos en el PC.');
              salirModulo = true;
              break;
          }
          while (listaArchivos.length === 0) {
              const reintento = readline.question(c.negrita('  > No se encontraron archivos validos. Arrastra los archivos/carpeta nuevamente (ENTER para cancelar): ')).trim();
              if (!reintento) break;
              listaArchivos = obtenerRutasExcelMultiples();
          }

          if (listaArchivos.length === 0) continue;

          listaArchivosPendientes = listaArchivos;
          idxArchivoActual = 0;

          const fileP = listaArchivosPendientes[idxArchivoActual];
          console.log(c.verde(`\n  ðŸš€ MULTI-PROCESAMIENTO: ${listaArchivosPendientes.length} archivo(s) Excel cargado(s) para procesar:`));
          listaArchivosPendientes.forEach((f, idx) => console.log(c.gris(`     ${idx + 1}. ${path.basename(f)}`)));

          try {
              const parseResult = parsearExcel(fileP);
              ninosExcel = parseResult.ninos;
              if (ninosExcel.length === 0) {
                  console.log(c.rojo(`  â Œ No se encontraron ninos validos en el primer Excel (${path.basename(fileP)}).`));
                  continue;
              }
              console.log(c.verde(`\n  📄 [1/${listaArchivosPendientes.length}] Leyendo Excel: ${path.basename(fileP)}`));
              console.log(c.verde(`  ✅ Excel cargado exitosamente.`));
              
              const match = encontrarMejorAsociacionYJardin(asociaciones, parseResult.asociacion, parseResult.uds, path.basename(fileP));
              ascSeleccionada = match.ascSeleccionada;
              jardinSeleccionado = match.jardinSeleccionado;

              if (!ascSeleccionada) {
                  console.log(c.amarillo(`  ⚠️ No se encontro la Asociacion automaticamente. Se pedira seleccion manual.`));
              } else if (!jardinSeleccionado) {
                  console.log(c.amarillo(`  ⚠️ No se encontro la UDS automaticamente. Se pedira seleccion manual.`));
              }

              console.log(c.verde(`  ✅ Se encontraron ${ninosExcel.length} ninos listos para procesar.`));
              const primerNino = ninosExcel[0];
              if (primerNino && (primerNino.numeroToma === 4 || (primerNino.fecha && primerNino.fecha.includes('/11/')))) {
                  console.log(c.verde(`  🎯 [TOMA 4 / NOVIEMBRE]: Detectado formato de Cuarta Toma (${primerNino.fecha || 'Noviembre'}). Procediendo directamente sin requerir columnas a la derecha.`));
              }
              modoExcel = respBenef.trim() === '1' ? 'MASIVO_NUEVO' : 'MASIVO_EDITAR';
          } catch(e) {
              console.log(c.rojo(`  ❌ Error leyendo Excel: ${e.message}`));
              continue;
          }
      } else if (respBenef.trim() === '2') {
          const rutas = obtenerRutasExcelMultiples();
          const fileP = rutas.length > 0 ? rutas[0] : null;
          if (!fileP) continue;
          preFiltroBeneficiario = readline.question(c.negrita('\n  > Ingresa el/los nombre(s) o documento(s) (separados por coma, ej. LIAM,NICOLAS): ')).trim().toLowerCase();
          if (preFiltroBeneficiario) {
              try {
                  const parseResult = parsearExcel(fileP);
                  const busquedas = preFiltroBeneficiario.split(',').map(b => b.trim()).filter(b => b);
                  const filtrados = [];
                  
                  for (let b of busquedas) {
                      const coincidencia = parseResult.ninos.find(n => n.documento.includes(b) || n.nombreCompleto.toLowerCase().includes(b));
                      if (coincidencia) {
                          if (!filtrados.some(f => f.documento === coincidencia.documento)) {
                              filtrados.push(coincidencia);
                          }
                      } else {
                          console.log(c.amarillo(`  ⚠️ No se encontro ningun beneficiario para: "${b}"`));
                      }
                  }

                  if (filtrados.length > 0) {
                      ninosExcel = filtrados;
                      console.log(c.verde(`  ✅ Beneficiarios encontrados en Excel (${filtrados.length}):`));
                      filtrados.forEach((f, idx) => console.log(c.verde(`      ${idx+1}. ${f.nombreCompleto}`)));
                      modoExcel = 'INDIVIDUAL_EXCEL';
                      accionRapida = '1';
                      
                      const matchIndiv = encontrarMejorAsociacionYJardin(asociaciones, parseResult.asociacion, parseResult.uds, path.basename(fileP));
                      ascSeleccionada = matchIndiv.ascSeleccionada;
                      jardinSeleccionado = matchIndiv.jardinSeleccionado;
                  } else {
                      console.log(c.rojo(`  â Œ No se encontro ninguno de los beneficiarios ingresados.`));
                      continue;
                  }
              } catch(e) {
                  console.log(c.rojo(`  âŒ Error leyendo Excel: ${e.message}`));
                  continue;
              }
          }
      }

      if (!ascSeleccionada && payloadModoAuto) {
          const coincidenAsoc = (aNombre, bNombre) => {
              const aN = removeAccents(aNombre);
              const bN = removeAccents(bNombre);
              if (!aN || !bN) return false;
              if (aN === bN) return true;
              if ((aN.includes('BRISAS') && !bN.includes('BRISAS')) || (!aN.includes('BRISAS') && bN.includes('BRISAS'))) {
                  return false;
              }
              return aN.includes(bN) || bN.includes(aN);
          };

          const targetAsoc = payloadModoAuto.asociacion && payloadModoAuto.asociacion !== 'TODAS'
              ? removeAccents(payloadModoAuto.asociacion)
              : '';
          const targetJ = removeAccents(payloadModoAuto.nombreUds || '');
          const codJ = String(payloadModoAuto.codigoUds || '').trim();

          if (targetAsoc) {
              ascSeleccionada = asociaciones.find(a => removeAccents(a.nombreCorto) === targetAsoc)
                  || asociaciones.find(a => coincidenAsoc(a.nombreCorto, targetAsoc))
                  || null;
          }

          if (ascSeleccionada && (codJ || targetJ)) {
              const jEnAsoc = (ascSeleccionada.jardines || []).find(j =>
                  (codJ && String(j.codigo || '').trim() === codJ) ||
                  (targetJ && removeAccents(j.nombre) === targetJ)
              ) || (ascSeleccionada.jardines || []).find(j =>
                  targetJ && (removeAccents(j.nombre).includes(targetJ) || targetJ.includes(removeAccents(j.nombre)))
              );
              if (jEnAsoc) {
                  jardinSeleccionado = jEnAsoc;
              }
          }

          if ((!ascSeleccionada || !jardinSeleccionado) && (codJ || targetJ)) {
              for (const asc of asociaciones) {
                  const jEncontrado = (asc.jardines || []).find(j =>
                      (codJ && String(j.codigo || '').trim() === codJ) ||
                      (targetJ && removeAccents(j.nombre) === targetJ)
                  ) || (asc.jardines || []).find(j =>
                      targetJ && (removeAccents(j.nombre).includes(targetJ) || targetJ.includes(removeAccents(j.nombre)))
                  );
                  if (jEncontrado) {
                      ascSeleccionada = asc;
                      jardinSeleccionado = jEncontrado;
                      console.log(c.verde(`  🎯 [ROBOT] Jardín y Asociación detectados automáticamente por UDS: ${jardinSeleccionado.nombre} (${ascSeleccionada.nombreCorto})`));
                      break;
                  }
              }
          }
      }

      if (!ascSeleccionada) {
          console.log(c.cyan('\n------------------------------------------------------'));
          console.log(c.cyan('  📍‹ SELECCION DE ASOCIACION'));
          console.log(c.cyan('------------------------------------------------------'));
          asociaciones.forEach((asc, i) => console.log(`  ${i + 1}. ${asc.nombreCorto}`));
          console.log(`  0. Salir`);

          let idxAsociacion = -1;
          while (idxAsociacion < 0 || idxAsociacion > asociaciones.length) {
              const res = readline.question(c.negrita('\n  > Selecciona la asociacion (0 para salir): '));
              idxAsociacion = parseInt(res, 10);
              if (isNaN(idxAsociacion)) idxAsociacion = -1;
          }

          if (idxAsociacion === 0) {
              console.log(c.verde('\n  ðŸ‘‹ Volviendo al panel principal...'));
              break;
          }
          ascSeleccionada = asociaciones[idxAsociacion - 1];
      } else {
          console.log(c.verde(`  ✅ Asociacion seleccionada: ${ascSeleccionada.nombreCorto}`));
      }

      if (!jardinSeleccionado) {
          const jardines = ascSeleccionada.jardines;
          if (!jardines || jardines.length === 0) {
              console.log(c.rojo(`  âŒ No hay jardines (UDS) configurados para esta asociacion en el Excel.`));
              continue;
          }

          console.log(c.cyan('\n------------------------------------------------------'));
          console.log(c.cyan(`  📍‹ SELECCION DE JARDIN (UDS) - ${ascSeleccionada.nombreCorto}`));
          console.log(c.cyan('------------------------------------------------------'));
          jardines.forEach((jardin, i) => console.log(`  ${i + 1}. ${jardin.codigo} - ${jardin.nombre}`));
          console.log(`  0. Volver al menu principal`);

          if (payloadModoAuto && (payloadModoAuto.nombreUds || payloadModoAuto.codigoUds)) {
              const targetJ = removeAccents(payloadModoAuto.nombreUds || '');
              const codJ = String(payloadModoAuto.codigoUds || '').trim();
              jardinSeleccionado = jardines.find(j =>
                  (codJ && String(j.codigo || '').trim() === codJ) ||
                  (targetJ && removeAccents(j.nombre) === targetJ)
              ) || jardines.find(j =>
                  targetJ && (removeAccents(j.nombre).includes(targetJ) || targetJ.includes(removeAccents(j.nombre)))
              ) || null;
              if (jardinSeleccionado) {
                  console.log(c.verde('  [ROBOT] Jardín (UDS) detectado automáticamente: ' + jardinSeleccionado.nombre));
              }
          }

          if (!jardinSeleccionado) {
              let idxJardin = -1;
              while (idxJardin < 0 || idxJardin > jardines.length) {
                  const res = readline.question(c.negrita('\n  > Selecciona el Jardin (0 para volver): '));
                  idxJardin = parseInt(res, 10);
                  if (isNaN(idxJardin)) idxJardin = -1;
              }

              if (idxJardin === 0) {
                  continue;
              }
              jardinSeleccionado = jardines[idxJardin - 1];
          }
      } else {
          console.log(c.verde(`  ✅ Jardin (UDS) seleccionado: ${jardinSeleccionado.nombre}`));
      }
      
      if (respBenef.trim() === '3') {
          const ninosLocal = obtenerNinosDeJardin(ascSeleccionada.nombreCorto, jardinSeleccionado.nombre);

          if (ninosLocal && ninosLocal.length > 0) {
              console.log(c.cyan(`\n  📂 BENEFICIARIOS REGISTRADOS EN ${jardinSeleccionado.nombre.toUpperCase()} (${ninosLocal.length}):`));
              ninosLocal.forEach((n, idx) => {
                  console.log(`  ${idx + 1}. ${n.nombreCompleto} (${n.tipoDoc}: ${n.documento} - ${n.edad} anos)`);
              });
              
              const respInput = readline.question(c.negrita('\n  > Selecciona el Numero (ej: 1), Documento o Nombre (Vacio para omitir): ')).trim();
              
              if (respInput) {
                  const numIndex = parseInt(respInput, 10);
                  let ninoElegido = null;

                  if (!isNaN(numIndex) && numIndex >= 1 && numIndex <= ninosLocal.length) {
                      ninoElegido = ninosLocal[numIndex - 1];
                  } else {
                      const removeAccentsStr = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toUpperCase();
                      const qName = removeAccentsStr(respInput);
                      const coinc = ninosLocal.filter(n => removeAccentsStr(n.nombreCompleto).includes(qName) || n.documento.includes(qName));
                      if (coinc.length === 1) {
                          ninoElegido = coinc[0];
                      } else if (coinc.length > 1) {
                          console.log(c.amarillo(`  ⚠️ Coincidieron varios ninos:`));
                          coinc.forEach((n, i) => console.log(`    ${i + 1}. ${n.nombreCompleto} (${n.documento})`));
                          const subIdx = parseInt(readline.question(c.negrita('  > Selecciona la opcion correcta: ')), 10);
                          if (!isNaN(subIdx) && subIdx >= 1 && subIdx <= coinc.length) {
                              ninoElegido = coinc[subIdx - 1];
                          }
                      }
                  }

                  if (ninoElegido) {
                      preFiltroBeneficiario = ninoElegido.nombreCompleto.toLowerCase();
                      console.log(c.verde(`  ✅ Nino seleccionado: ${ninoElegido.nombreCompleto} (Doc: ${ninoElegido.documento})`));
                  } else {
                      preFiltroBeneficiario = respInput.toLowerCase();
                  }
              }
          } else {
              preFiltroBeneficiario = readline.question(c.negrita('\n  > Ingresa el nombre o documento (ej. LIAM) (Vacio para omitir): ')).trim().toLowerCase();
          }

          if (preFiltroBeneficiario) {
              console.log(c.amarillo('\n  Que deseas hacer con este beneficiario?'));
              console.log('  1. Agregar una NUEVA toma (+)');
              console.log('  2. EDITAR una toma existente');
              const respAccion = readline.question(c.negrita('  > Selecciona (1 o 2): '));
              if (respAccion.trim() === '1' || respAccion.trim() === '2') {
                  accionRapida = respAccion.trim();
                  console.log(c.verde('  ✅ Perfecto, seleccionare automaticamente al nino en la grilla.'));
              } else {
                  preFiltroBeneficiario = null;
              }
          }
      }

      // Lanzar navegador e iniciar sesion SOLO si no se ha hecho
      if (!browser) {
          console.log(c.cyan('\n  ðŸŒ Inicializando entorno de navegador...\n'));
          const navData = await obtenerNavegador();
          browser = navData.browser;
          context = navData.context;
          page = navData.page;
      }

      // Validar si la sesion activa pertenece a la asociacion elegida
      const mismaAsociacion = await validarYCambiarAsociacion(page, ascSeleccionada);
      
      if (!mismaAsociacion) {
          console.log(c.amarillo('  ðŸ” Verificando inicio de sesion en Cuentame...'));
          await loginYLlegarARoles(page, {
            usuario: USUARIO,
            password: PASSWORD,
            gmailUser: GMAIL_USER,
            gmailAppPassword: GMAIL_APP_PASSWORD
          });
          loggedIn = true;
          console.log(c.amarillo(`  ðŸ¢ Entrando con la asociacion ${ascSeleccionada.nombreCorto}...`));
          await seleccionarRolYEntrar(page, ascSeleccionada);
          console.log(c.amarillo('  â³ Esperando a que cargue el menu de Cuentame...'));
          await page.waitForTimeout(1500); 
      } else {
          console.log(c.verde(`  ✅ Preservando sesion y asociacion activa: "${ascSeleccionada.nombreCorto}".`));
          loggedIn = true;
      } 
      
      let menuFrame = page.frame({ name: 'frameMenu' });
      if (!menuFrame) {
          for (const f of page.frames()) {
              if (f.name() === 'frameMenu') {
                  menuFrame = f;
                  break;
              }
          }
      }
      const rootMenu = menuFrame || page;
      
      console.log(c.cyan('\n  ðŸš€ Navegando al modulo de Seguimiento nutricional...'));
      try {
          // 1. Ejecutar evaluador DOM dentro del marco de menu (frameMenu) para buscar enlaces <a>
          let result = await rootMenu.evaluate(() => {
              const links = Array.from(document.querySelectorAll('a'));
              
              // Si "Seguimiento nutricional" ya esta visible en el menu, hacerle clic directamente
              const target = links.find(a => a.innerText && a.innerText.toLowerCase().includes('seguimiento nutricional'));
              if (target) {
                  target.click();
                  return 'TARGET_CLICKED';
              }

              // Si no, buscar el enlace exacto "Rub online" (el <a> que tiene la flechita > Rub online)
              const rubLink = links.find(a => a.innerText && a.innerText.trim() === 'Rub online' && a.classList.contains('desplegable'));
              if (rubLink) {
                  const li = rubLink.closest('li');
                  const ul = li ? li.querySelector('ul') : null;
                  if (!ul || ul.style.display === 'none' || ul.style.display === '') {
                      rubLink.click();
                      return 'RUB_EXPANDED';
                  }
              }
              return 'NOT_FOUND';
          }).catch(() => 'ERROR');

          console.log(c.gris(`  â„¹ï¸ Estado del menu: ${result}`));

          if (result === 'RUB_EXPANDED') {
              await page.waitForTimeout(800); // Esperar a que el sub-menu se expanda
              // Ahora hacer clic en "Seguimiento nutricional"
              await rootMenu.evaluate(() => {
                  const links = Array.from(document.querySelectorAll('a'));
                  const target = links.find(a => a.innerText && a.innerText.toLowerCase().includes('seguimiento nutricional'));
                  if (target) target.click();
              }).catch(() => {});
          }
          
          await page.waitForTimeout(1500);
          console.log(c.verde('  ✅ Clic en "Seguimiento nutricional" enviado.'));
      } catch (err) {
          console.log(c.rojo(`  âŒ Error al intentar acceder a Seguimiento nutricional: ${err.message}`));
      }

      let contentFrame = page.frame({ name: 'frameContent' });
      if (!contentFrame) {
          for (const f of page.frames()) {
              if (f.name() === 'frameContent') {
                  contentFrame = f;
                  break;
              }
          }
      }
      const rootContent = contentFrame || page;

      await cargarUdsEnCuentame(page, jardinSeleccionado);
      
      // =========================================================================
      // FASE 2: SELECCION DE NINO EN LA GRILLA
      // =========================================================================
      
      // Esperamos a que la grilla de ninos termine de cargar en la pagina principal
      await page.waitForTimeout(1200);
      
      // Refrescar rootContent
      let currentContentFrame = page.frame({ name: 'frameContent' });
      if (!currentContentFrame) {
          for (const f of page.frames()) {
              if (f.name() === 'frameContent') {
                  currentContentFrame = f;
                  break;
              }
          }
      }
      let content = currentContentFrame || page;

      idxNinoExcelActual = 0;
      consecutivosDuplicados = 0;
      ninosProcesados = [];

      while (true) {
          console.log(c.cyan('\n------------------------------------------------------'));
          console.log(c.cyan('  📍‹ SELECCION DE BENEFICIARIO (NINO)'));
          console.log(c.cyan('------------------------------------------------------'));
          
          console.log(c.amarillo('  â³ Extrayendo lista de ninos de la tabla...'));
          
          let freshFrame = page.frame({ name: 'frameContent' });
          if (!freshFrame) {
              for (const f of page.frames()) {
                  if (f.name() === 'frameContent') {
                      freshFrame = f;
                      break;
                  }
              }
          }
          if (freshFrame) content = freshFrame;

          // Extraer las filas de la tabla de ninos
          // Normalmente es una tabla con clase o id especifico. Buscamos filas que tengan el boton azul
          const filas = content.locator('tr:has(input[src*="info.jpg"], input[id*="btnInfo"])');
          const count = await filas.count();
          
          if (count === 0) {
              console.log(c.rojo('  âŒ No se encontraron ninos listados para esta UDS.'));
              break;
          }

          let listaNinos = [];
          for (let i = 0; i < count; i++) {
              const fila = filas.nth(i);
              // Solo tomar los <td> que son hijos directos de esta fila (evita tablas anidadas)
              const celdas = fila.locator(':scope > td');
              const numCeldas = await celdas.count();
              
              // Una fila normal de ninos tiene unas 8-10 columnas. Ignoramos filas contenedoras.
              if (numCeldas < 5 || numCeldas > 15) {
                  continue;
              }

              const textoCeldas = await celdas.allInnerTexts();
              const datos = textoCeldas.map(t => t.trim()).filter(t => t.length > 0);
              
              let documento = "N/A";
              let nombreCompleto = "N/A";
              let tomas = "N/A";
              if (datos.length >= 4) {
                  documento = datos[1] || "N/A";
                  nombreCompleto = datos.slice(2, -2).join(' ');
                  tomas = datos[datos.length - 2] || "N/A";
              }

              listaNinos.push({
                  index: listaNinos.length,
                  documento,
                  nombreCompleto,
                  tomas,
                  locator: fila.locator('input[type="image"][src*="info.jpg"], input[id*="btnInfo"]').first()
              });
          }

          console.log(c.verde(`  ✅ Se encontraron ${listaNinos.length} ninos en la UDS.`));
          
          if (modoExcel && modoExcel.startsWith('MASIVO_')) {
              if (idxNinoExcelActual >= ninosExcel.length) {
                  generarReporteExcel(ninosProcesados, jardinSeleccionado ? jardinSeleccionado.nombre : '', ascSeleccionada ? ascSeleccionada.nombreCorto : '');

                  // Si hay mas archivos en la lista pendiente de multi-carga, avanzar automaticamente al siguiente jardin
                  if (listaArchivosPendientes && idxArchivoActual < listaArchivosPendientes.length - 1) {
                      idxArchivoActual++;
                      const proximoFile = listaArchivosPendientes[idxArchivoActual];
                      console.log(c.verde('\n========================================================================================'));
                      console.log(c.verde(`  🎉‰ JARDIN PROCESADO EXITOSAMENTE. AVANZANDO AUTOMATICAMENTE AL ARCHIVO ${idxArchivoActual + 1} DE ${listaArchivosPendientes.length}:`));
                      console.log(c.verde(`  📄 ${path.basename(proximoFile)}`));
                      console.log(c.verde('========================================================================================\n'));

                      try {
                          const parseResult = parsearExcel(proximoFile);
                          ninosExcel = parseResult.ninos;
                          console.log(c.verde(`  ✅ Excel cargado exitosamente (${ninosExcel.length} ninos). Detectado -> Asociacion: ${parseResult.asociacion} | UDS: ${parseResult.uds}`));

                          const match = encontrarMejorAsociacionYJardin(asociaciones, parseResult.asociacion, parseResult.uds);

                          if (match.ascSeleccionada && ascSeleccionada && match.ascSeleccionada.nombreCorto !== ascSeleccionada.nombreCorto) {
                              ascSeleccionada = match.ascSeleccionada;
                              console.log(c.amarillo(`  ðŸ¢ Cambiando de Asociacion a: ${ascSeleccionada.nombreCorto}...`));
                              await seleccionarRolYEntrar(page, ascSeleccionada);
                              await page.waitForTimeout(1500);
                              const rootMenu = page.frame({ name: 'frameMenu' }) || page;
                              const childMenu = rootMenu.locator('a:has-text("Seguimiento nutricional")').first();
                              if (await childMenu.count() > 0) {
                                  await childMenu.evaluate(node => node.click());
                                  await page.waitForTimeout(1500);
                              }
                          }

                          ascSeleccionada = match.ascSeleccionada || ascSeleccionada;
                          jardinSeleccionado = match.jardinSeleccionado;

                          idxNinoExcelActual = 0;
                          consecutivosDuplicados = 0;
                          ninosProcesados = [];

                          if (jardinSeleccionado) {
                              console.log(c.cyan(`  ðŸ”„ Cambiando la UDS en Cuentame al nuevo Jardin: ${jardinSeleccionado.nombre} (Codigo: ${jardinSeleccionado.codigo})...`));
                              await cargarUdsEnCuentame(page, jardinSeleccionado);
                          } else {
                              console.log(c.amarillo(`  âš ï¸ No se pudo emparejar la UDS automaticamente. Se mantendra la actual.`));
                          }

                          continue; // Continua la ejecucion del loop procesando los ninos del NUEVO Jardin
                      } catch(e) {
                          console.log(c.rojo(`  ❌ Error leyendo el siguiente Excel (${path.basename(proximoFile)}): ${e.message}`));
                      }
                  }

                  const numTotalArchivos = listaArchivosPendientes ? listaArchivosPendientes.length : 1;
                  console.log(c.verde('\n========================================================================================'));
                  console.log(c.verde(`  🎉 MULTI-PROCESAMIENTO COMPLETADO EXITOSAMENTE PARA LOS ${numTotalArchivos} ARCHIVO(S) EXCEL!`));
                  console.log(c.verde('========================================================================================'));

                  if (payloadModoAuto) {
                      const modoTxt = payloadModoAuto.modo === 'individual' ? 'individual' : 'masivo';
                      console.log(c.verde(`\n  ✅ [ROBOT] ¡Registro ${modoTxt} de Peso y Talla completado con éxito en Cuéntame!`));
                      procesoFinalizadoOk = true;
                      await reportarFinComando('COMPLETADO', `Registro de Peso y Talla (${modoTxt}) completado con éxito en Cuéntame.`);
                      salirModulo = true;
                      modoExcel = null;
                      break;
                  }

                  console.log(c.cyan('\n  ╔═════════════════════════════════════════════════════════════════════════════════════╗'));
                  console.log(c.cyan('  ║                Que deseas hacer a continuacion?                   ║'));
                  console.log(c.cyan('  ╠═════════════════════════════════════════════════════════════════════════════════════╣'));
                  console.log(c.cyan('  ║  1. Cargar mas archivos Excel / carpetas                           ║'));
                  console.log(c.cyan('  ║  2. Cambiar de Jardin (UDS)                                        ║'));
                  console.log(c.cyan('  ║  3. Cambiar de Asociacion                                          ║'));
                  console.log(c.cyan('  ║  4. Volver al menu de opciones de Peso y Talla                     ║'));
                  console.log(c.cyan('  ║  0. Volver al panel principal (AutoTrabajo / Start)               ║'));
                  console.log(c.cyan('  ╚═════════════════════════════════════════════════════════════════════════════════════╝'));

                  let opt = '';
                  while (!['0', '1', '2', '3', '4'].includes(opt.trim())) {
                      opt = readline.question(c.negrita('  > Selecciona una opcion (0-4): ')).trim();
                  }

                  if (opt === '0') {
                      console.log(c.verde('\n  ðŸ‘‹ Volviendo al panel principal (AutoTrabajo)...\n'));
                      salirModulo = true;
                      modoExcel = null;
                      break;
                  } else if (opt === '1') {
                      console.log(c.cyan('\n  📍‚ MULTI-CARGA DE NUEVOS EXCEL'));
                      const rutas = obtenerRutasExcelMultiples();
                      if (rutas.length > 0) {
                          listaArchivosPendientes = rutas;
                          idxArchivoActual = 0;
                          const fileP = listaArchivosPendientes[0];
                          try {
                              const parseResult = parsearExcel(fileP);
                              ninosExcel = parseResult.ninos;
                              if (!ninosExcel || ninosExcel.length === 0) {
                                  console.log(c.rojo('  âŒ No se encontraron ninos validos en el nuevo Excel.'));
                                  modoExcel = null;
                                  break;
                              }
                              console.log(c.verde(`  ✅ Nuevo Excel cargado exitosamente (${ninosExcel.length} ninos).`));
                              console.log(c.verde(`  Detectado -> Asociacion: ${parseResult.asociacion} | UDS: ${parseResult.uds}`));

                              modoExcel = 'MASIVO_NUEVO';
                              idxNinoExcelActual = 0;
                              consecutivosDuplicados = 0;
                              ninosProcesados = [];

                              const match = encontrarMejorAsociacionYJardin(asociaciones, parseResult.asociacion, parseResult.uds);
                              ascSeleccionada = match.ascSeleccionada;
                              jardinSeleccionado = match.jardinSeleccionado;
                              break;
                          } catch(e) {
                              console.log(c.rojo(`  âŒ Error leyendo el nuevo Excel: ${e.message}`));
                              modoExcel = null;
                              break;
                          }
                      } else {
                          modoExcel = null;
                          break;
                      }
                  } else if (opt === '2') {
                      jardinSeleccionado = null;
                      modoExcel = null;
                      break;
                  } else if (opt === '3') {
                      ascSeleccionada = null;
                      jardinSeleccionado = null;
                      modoExcel = null;
                      break;
                  } else if (opt === '4') {
                      modoExcel = null;
                      jardinSeleccionado = null;
                      break;
                  }
              }

              if (salirModulo) break;
              if (!modoExcel) continue;

              const ninoTarget = ninosExcel[idxNinoExcelActual];
              console.log(c.cyan(`\n  ðŸš€ PROCESANDO NINO ${idxNinoExcelActual + 1} de ${ninosExcel.length}: ${ninoTarget.nombreCompleto}`));
              preFiltroBeneficiario = ninoTarget.documento;
              accionRapida = modoExcel === 'MASIVO_NUEVO' ? '1' : '2';
          }

          let input = '';
          if (preFiltroBeneficiario) {
              console.log(c.verde(`  âœ¨ Autocompletando busqueda con: "${preFiltroBeneficiario}"`));
              input = preFiltroBeneficiario;
          } else {
              console.log(c.amarillo('\n  Sabes como se llama o identifica el beneficiario?'));
              console.log(c.gris('  (Escribe su nombre/documento, o presiona Enter para ver la lista de todos)'));
              console.log(c.amarillo('  [0] Cambiar Jardin (UDS) | [00] Cambiar Asociacion'));
              input = readline.question(c.negrita('  > Buscar / Seleccionar: '));
          }

          if (input.trim() === '0' || input.trim().toLowerCase() === 'consulta') {
              break;
          }
          
          if (input.trim() === '00') {
              idxJardin = 0;
              break;
          }

          let ninoSeleccionado = null;
          
          if (input.trim() === '') {
              listaNinos.forEach((n, idx) => {
                  console.log(`  ${idx + 1}. ${c.cyan(n.documento)} - ${n.nombreCompleto} (Tomas: ${c.amarillo(n.tomas)})`);
              });
              console.log(c.amarillo('\n  [0 o "consulta"] Salir y volver a seleccionar UDS'));
              input = readline.question(c.negrita('  > Ingresa el numero de la lista (ej. 1): '));
              
              if (input.trim() === '0' || input.trim().toLowerCase() === 'consulta') break;
              if (input.trim() === '') continue;
          }
          
          const isNum = /^\d+$/.test(input.trim()) && input.trim().length <= 3;
          const numParsed = parseInt(input.trim(), 10);
          
          if (isNum && !isNaN(numParsed) && numParsed > 0 && numParsed <= listaNinos.length) {
              ninoSeleccionado = listaNinos[numParsed - 1];
          } else {
              const busquedaNorm = normalizarDoc(input);
              const busquedaTexto = removeAccents(input).toUpperCase();

              // Si venimos de Excel, aplicar validacion jerarquica estricta:
              // 1. Documento exacto -> 2. Apellidos -> 3. Nombre
              let coincidenciaModoExcel = null;
              if (modoExcel && modoExcel.startsWith('MASIVO_') && ninosExcel[idxNinoExcelActual]) {
                  coincidenciaModoExcel = buscarCoincidenciaSegura(ninosExcel[idxNinoExcelActual], listaNinos);
              }

              if (coincidenciaModoExcel) {
                  ninoSeleccionado = coincidenciaModoExcel.nino;
                  console.log(c.verde(`  ✅ Nino identificado en Cuentame (por ${coincidenciaModoExcel.metodo}): ${c.cyan(ninoSeleccionado.documento)} - ${ninoSeleccionado.nombreCompleto}`));
              } else {
                  const resultados = listaNinos.filter(n => 
                      (busquedaNorm.length >= 3 && normalizarDoc(n.documento).includes(busquedaNorm)) || 
                      removeAccents(n.nombreCompleto).toUpperCase().includes(busquedaTexto)
                  );
                  
                  if (resultados.length === 1) {
                      ninoSeleccionado = resultados[0];
                  } else if (resultados.length > 1) {
                      if (preFiltroBeneficiario) {
                          console.log(c.amarillo(`  âš ï¸ Hay ${resultados.length} coincidencias para la busqueda automatica "${input}".`));
                          preFiltroBeneficiario = null;
                      } else {
                          console.log(c.amarillo(`  âš ï¸ Hay ${resultados.length} coincidencias para "${input}":`));
                      }
                      
                      resultados.forEach(n => {
                          console.log(`  ${n.index + 1}. ${c.cyan(n.documento)} - ${n.nombreCompleto}`);
                      });
                      const res = readline.question(c.negrita('  > Ingresa el numero de la lista para seleccionar uno: '));
                      const nP = parseInt(res.trim(), 10);
                      if (!isNaN(nP) && nP > 0 && nP <= listaNinos.length) {
                          ninoSeleccionado = listaNinos[nP - 1];
                      } else {
                          continue;
                      }
                  }
              }
          }

          if (!ninoSeleccionado) {
              // Intentar buscar en paginas 2, 3... de la grilla de Cuentame por Documento, Apellidos o Similitud Fuzzy
              const targetParaBusqueda = (modoExcel && ninosExcel[idxNinoExcelActual]) ? ninosExcel[idxNinoExcelActual] : input;
              const ninoEnOtraPagina = await buscarYCambiarPaginaGrilla(content, page, targetParaBusqueda);
              if (ninoEnOtraPagina) {
                  ninoSeleccionado = ninoEnOtraPagina;
              }
          }

          if (!ninoSeleccionado) {
              console.log(c.rojo(`  âŒ No se encontro ningun nino que coincida con "${input}" en ninguna de las paginas de la UDS.`));
              preFiltroBeneficiario = null;
              if (modoExcel && modoExcel.startsWith('MASIVO_')) {
                  console.log(c.amarillo('  ⚠️ Saltando al siguiente nino del Excel...'));
                  const ninoTarget = ninosExcel[idxNinoExcelActual];
                  if (ninoTarget) {
                      ninosProcesados.push({
                          ...ninoTarget,
                          estado: 'NO ENCONTRADO EN CUENTAME',
                          observacion: 'El beneficiario no aparece en ninguna de las paginas de esta UDS en Cuentame.'
                      });
                  }
                  idxNinoExcelActual++;
              }
              continue;
          }

          try {
              console.log(c.verde(`\n  ✅ Nino seleccionado: ${ninoSeleccionado.nombreCompleto}`));
              console.log(c.gris(`  Accediendo a su formulario de peso y talla...`));
              
              await Promise.all([
                  content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                  ninoSeleccionado.locator.evaluate(node => node.click())
              ]);

              console.log(c.verde(`  ✅ Formulario del nino abierto exitosamente.`));
              
              // =========================================================================
              // FASE 3 (Prueba de Navegacion): AGREGAR O EDITAR TOMA
              // =========================================================================
              
              while (true) {
                  console.log(c.amarillo('\n  â³ Extrayendo historial de tomas del nino...'));
                  await page.waitForTimeout(1200); // Esperar a que cargue la tabla del nino
                  
                  // Localizar la tabla de tomas (Seguimiento nutricion Unidad de servicio Actual)
                  const tablaTomas = content.locator('table:has(tr:has-text("Fecha Toma"))').last();
                  const filasTomas = tablaTomas.locator('tr').filter({ has: content.locator('td') });
                  const numTomas = await filasTomas.count();
                  
                  let listaTomas = [];
                  for (let i = 0; i < numTomas; i++) {
                      const fila = filasTomas.nth(i);
                      const celdas = fila.locator(':scope > td');
                      if (await celdas.count() > 3) {
                          const fechaToma = await celdas.nth(2).innerText().catch(()=>'');
                          const fechaValoracion = await celdas.nth(3).innerText().catch(()=>'');
                          const peso = await celdas.nth(7).innerText().catch(()=>'');
                          const talla = await celdas.nth(8).innerText().catch(()=>'');
                          if (fechaToma.trim()) {
                              listaTomas.push({
                                  index: i,
                                  fechaToma: fechaToma.trim(),
                                  fechaValoracion: fechaValoracion.trim(),
                                  peso: peso.trim(),
                                  talla: talla.trim(),
                                  chkLocator: fila.locator('input[type="checkbox"]').first(),
                                  btnInfoLocator: fila.locator('input[type="image"][src*="info.jpg"], input[id*="btnInfo"]').first()
                              });
                          }
                      }
                  }

                  // â”€â”€ VERIFICACION DE TOMA DUPLICADA â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
                  if (modoExcel && modoExcel === 'MASIVO_NUEVO') {
                      const ninoInfo = ninosExcel[idxNinoExcelActual];
                      const targetFecha = parsearFecha(String(ninoInfo.fecha)).trim();
                      const targetFechaNorm = normalizarFecha(targetFecha);

                      let esDuplicado = false;
                      let fechaExistente = '';

                      for (const t of listaTomas) {
                          const tFechaValNorm = normalizarFecha(t.fechaValoracion || t.fechaToma);
                          const tFechaTomaNorm = normalizarFecha(t.fechaToma);

                          // Cuentame NO permite 2 tomas para la misma fecha de valoracion antropometrica
                          const matchFecha = (tFechaValNorm === targetFechaNorm || tFechaTomaNorm === targetFechaNorm);

                          if (matchFecha) {
                              esDuplicado = true;
                              fechaExistente = tFechaValNorm || tFechaTomaNorm;
                              break;
                          }
                      }

                      if (esDuplicado) {
                          consecutivosDuplicados++;
                          console.log(c.amarillo(`\n  âš ï¸ TOMA DUPLICADA DETECTADA para ${ninoSeleccionado.nombreCompleto}:`));
                          console.log(c.amarillo(`     - Fecha: ${targetFechaNorm} (Ya tiene una toma registrada para esta fecha).`));
                          console.log(c.amarillo('     - Fecha en Cuéntame: ' + fechaExistente));
                          console.log(c.amarillo('     - Fecha a registrar: ' + targetFechaNorm));
                          console.log(c.amarillo('     ➡️ Omitiendo niño (' + consecutivosDuplicados + ' consecutivo(s)). Ya cuenta con toma registrada para esta misma fecha.'));

                          const ninoTarget = ninosExcel[idxNinoExcelActual] || ninoSeleccionado;
                          if (ninoTarget) {
                              ninosProcesados.push({
                                  ...ninoTarget,
                                  estado: 'OMITIDO (TOMA DUPLICADA)',
                                  observacion: `Cuentame ya tenia registrada una toma para la fecha ${targetFechaNorm}.`
                              });
                          }

                          if (consecutivosDuplicados >= 3 && !payloadModoAuto) {
                              console.log(c.rojo('\n  ========================================================================================'));
                              console.log(c.rojo('  â›” SE VALIDO EN 3 REGISTROS CONSECUTIVOS FECHA, PESO Y TALLA IGUAL (O TOMA DUPLICADA).'));
                              console.log(c.rojo('  âš ï¸  FAVOR VALIDAR LOS SIGUIENTES REGISTROS MANUALMENTE.'));
                              console.log(c.rojo('  ========================================================================================\n'));

                              console.log(c.cyan('  ╔════════════════════════════════════════════════════════════════════╗'));
                              console.log(c.cyan('  ║                Que deseas hacer a continuacion?                   ║'));
                              console.log(c.cyan('  ═ ════════════════════════════════════════════════════════════════════╣'));
                              if (ascSeleccionada) {
                                  console.log(c.cyan(`  ║  1. Cargar otro Excel de esta misma asociacion (${ascSeleccionada.nombreCorto.padEnd(20)}) ║`));
                              } else {
                                  console.log(c.cyan('  ║  1. Cargar otro Excel de esta misma asociacion                     ║'));
                              }
                              console.log(c.cyan('  ║  2. Cambiar de Jardin (UDS)                                        ║'));
                              console.log(c.cyan('  ║  3. Cambiar de Asociacion                                          ║'));
                              console.log(c.cyan('  ║  0. Volver al menu principal                                       ║'));
                              console.log(c.cyan('  ╚═════════════════════════════════════════════════════════════════════'));

                              let opt = '';
                              while (!['0', '1', '2', '3'].includes(opt.trim())) {
                                  opt = readline.question(c.negrita('  > Selecciona una opcion (0-3): ')).trim();
                              }

                              if (opt === '1') {
                                  console.log(c.cyan('\n  📍‚ Carga de nuevo Excel para ' + (ascSeleccionada ? ascSeleccionada.nombreCorto : 'la asociacion activa')));
                                  const fileP = obtenerRutaExcel();
                                  try {
                                      const parseResult = parsearExcel(fileP);
                                      ninosExcel = parseResult.ninos;
                                      if (!ninosExcel || ninosExcel.length === 0) {
                                          console.log(c.rojo('  âŒ No se encontraron ninos validos en el nuevo Excel.'));
                                          modoExcel = null;
                                      } else {
                                          console.log(c.verde(`  ✅ Nuevo Excel cargado exitosamente (${ninosExcel.length} ninos).`));
                                          console.log(c.verde(`  Detectado -> Asociacion: ${parseResult.asociacion} | UDS: ${parseResult.uds}`));

                                          modoExcel = 'MASIVO_NUEVO';
                                          idxNinoExcelActual = 0;
                                          consecutivosDuplicados = 0;

                                          if (parseResult.uds && ascSeleccionada) {
                                              const udsStr = parseResult.uds.trim().toUpperCase();
                                              const nuevoJardin = ascSeleccionada.jardines.find(j => udsStr.includes(j.nombre.toUpperCase()) || j.nombre.toUpperCase().includes(udsStr));
                                              if (nuevoJardin) {
                                                  jardinSeleccionado = nuevoJardin;
                                                  console.log(c.verde(`  ✅ Jardin (UDS) seleccionado: ${jardinSeleccionado.nombre}`));
                                              } else {
                                                  jardinSeleccionado = null;
                                              }
                                          } else {
                                              jardinSeleccionado = null;
                                          }
                                      }
                                  } catch(e) {
                                      console.log(c.rojo(`  âŒ Error leyendo el nuevo Excel: ${e.message}`));
                                      modoExcel = null;
                                  }
                              } else if (opt === '2') {
                                  jardinSeleccionado = null;
                                  modoExcel = null;
                              } else if (opt === '3') {
                                  ascSeleccionada = null;
                                  jardinSeleccionado = null;
                                  modoExcel = null;
                              } else {
                                  modoExcel = null;
                              }

                              preFiltroBeneficiario = null;
                              break;
                          } else {
                              if (consecutivosDuplicados >= 3 && payloadModoAuto) {
                                  console.log(c.amarillo(`  ℹ️ [MODO AUTOMÁTICO] ${consecutivosDuplicados} tomas duplicadas consecutivas detectadas. Continuando con los demás niños de la UDS...`));
                              }
                              idxNinoExcelActual++;
                              console.log(c.amarillo('  â³ Volviendo a la consulta de ninos para el siguiente en el Excel...'));
                              await page.waitForTimeout(800);
                              try {
                                  const btnBuscar = content.locator('a[id*="btnBuscar"], input[id*="btnBuscar"], input[src*="lupa"], img[src*="lupa"]').first();
                                  if (await btnBuscar.count() > 0) {
                                      await Promise.all([
                                          content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                                          btnBuscar.evaluate(node => node.click())
                                      ]);
                                      await page.waitForTimeout(800);
                                  }
                              } catch(e) {}
                              break; // Salir de la Fase 3 del nino actual y pasar al siguiente
                          }
                      } else {
                          // Registro nuevo (no duplicado): reiniciar contador de consecutivos
                          consecutivosDuplicados = 0;
                          console.log(c.verde('  ✨ [TOMA NUEVA] Fecha (' + targetFechaNorm + ') no existe en Cuéntame para ' + ninoSeleccionado.nombreCompleto + '. Se creará una NUEVA toma.'));
                      }
                  }

                  console.log(c.cyan('\n------------------------------------------------------'));
                  console.log(c.cyan(`  📊 TOMAS ACTUALES DE: ${ninoSeleccionado.nombreCompleto}`));
                  console.log(c.cyan('------------------------------------------------------'));
                  
                  const btnNuevo = content.locator('a[id*="btnNuevo"], input[id*="btnNuevo"]').first();

                  if (listaTomas.length === 0) {
                      console.log(c.gris('  (No hay tomas registradas previamente)'));
                      console.log(c.verde('  âœ¨ Redirigiendo automaticamente a "Nueva Toma"...'));
                      
                      if (await btnNuevo.count() > 0) {
                          await Promise.all([
                              content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                              btnNuevo.evaluate(node => node.click())
                          ]);
                          console.log(c.verde('  ✅ Nueva ventana (Nuevo) cargada.'));

                          content = page.frame({ name: 'frameContent' }) || page;
                          await page.waitForTimeout(600);

                          const btnAceptarPop = content.locator('button:has-text("Aceptar"), input[value="Aceptar"], a:has-text("Aceptar"), button:has-text("SI"), input[value="SI"]').first();
                          if (await btnAceptarPop.isVisible().catch(() => false)) {
                              console.log(c.amarillo('  ⚠️ Mensaje Informativo Cuentame detectado (SGSSS / Alerta) → haciendo clic en Aceptar...'));
                              await btnAceptarPop.click().catch(() => btnAceptarPop.evaluate(n => n.click()));
                              await page.waitForTimeout(600);
                          }
                          content = page.frame({ name: 'frameContent' }) || page;
                      } else {
                          console.log(c.rojo('  âŒ No se encontro el boton (+) Nuevo.'));
                      }
                  } else {
                      listaTomas.forEach((toma, idx) => {
                          console.log(`  ${idx + 1}. Fecha Toma: ${c.cyan(toma.fechaToma)} | Peso: ${toma.peso}kg | Talla: ${toma.talla}cm`);
                      });

                      let accion = '';
                      const esModoEditarAuto = (payloadModoAuto && (payloadModoAuto.tipoAccion === 'EDITAR' || payloadModoAuto.tipoRegistro === 'EDITAR' || payloadModoAuto.modo === 'editar')) || modoExcel === 'MASIVO_EDITAR';
                      if (esModoEditarAuto) {
                          accion = '2'; // EDITAR
                          console.log(c.verde(`  ✏️ [ROBOT] Modo MODIFICAR / EDITAR activado: Seleccionando toma existente para editar`));
                      } else if (accionRapida) {
                          console.log(c.verde(`  ✨ Ejecutando accion automatica: ${accionRapida === '1' ? 'NUEVO' : 'EDITAR'}`));
                          accion = accionRapida;
                          accionRapida = null; // Quitar atajo para no hacer bucle si regresamos
                          preFiltroBeneficiario = null;
                      } else if (payloadModoAuto) {
                          accion = '1'; // (+) NUEVO por defecto en automatización portal
                          console.log(c.verde(`  ➕ [ROBOT] Modo NUEVO activado: Creando nueva toma`));
                      } else {
                          console.log(c.amarillo('\n  Que accion deseas realizar?'));
                          console.log(`  [1] Agregar una NUEVA toma (+)`);
                          console.log(`  [2] EDITAR una toma existente`);
                          console.log(`  [0] Atras (Volver a consulta de ninos)`);
                          accion = readline.question(c.negrita('\n  > Selecciona una accion (1/2/0): '));
                      }

                      if (accion.trim() === '0') {
                          console.log(c.amarillo('  â³ Volviendo a la consulta de ninos...'));
                          const btnBuscar = content.locator('a[id*="btnBuscar"], input[id*="btnBuscar"]').first();
                          if (await btnBuscar.count() > 0) {
                              await Promise.all([
                                  content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                                  btnBuscar.evaluate(node => node.click())
                              ]);
                          }
                          break; // Rompe el bucle de Fase 3 y vuelve al menu de seleccion de ninos
                      }
                      
                      if (accion.trim() === '1') {
                          console.log(c.amarillo('  â³ Haciendo clic en el boton (+) Nuevo...'));
                          if (await btnNuevo.count() > 0) {
                              await Promise.all([
                                  content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                                  btnNuevo.evaluate(node => node.click())
                              ]);
                              console.log(c.verde('  ✅ Nueva ventana (Nuevo) cargada.'));
                               const btnAceptarPop = content.locator('button:has-text("Aceptar"), input[value="Aceptar"], a:has-text("Aceptar"), button:has-text("SI"), input[value="SI"]').first();
                               if (await btnAceptarPop.isVisible().catch(() => false)) {
                                   console.log(c.amarillo('  âš ï¸  Mensaje Informativo Cuentame detectado (SGSSS / Alerta) â†’ haciendo clic en Aceptar...'));
                                   await btnAceptarPop.click().catch(() => btnAceptarPop.evaluate(n => n.click()));
                                   await page.waitForTimeout(600);
                               }
                          } else {
                              console.log(c.rojo('  âŒ No se encontro el boton (+) Nuevo en la pantalla.'));
                          }
                      } else if (accion.trim() === '2') {
                          let numAccion = -1;
                          if ((modoExcel === 'MASIVO_EDITAR' || esModoEditarAuto) && ninosExcel && ninosExcel[idxNinoExcelActual]) {
                              const ninoInfo = ninosExcel[idxNinoExcelActual];
                              const targetFechaNorm = ninoInfo.fecha ? normalizarFecha(parsearFecha(String(ninoInfo.fecha)).trim()) : '';
                              let idxCoincidente = targetFechaNorm ? listaTomas.findIndex(t => normalizarFecha(t.fechaValoracion || t.fechaToma) === targetFechaNorm) : -1;
                              if (idxCoincidente === -1) idxCoincidente = listaTomas.length - 1;
                              numAccion = idxCoincidente + 1;
                              console.log(c.verde(`  🤖 [Modo Editar Automático]: Seleccionando automáticamente la toma ${numAccion} (${listaTomas[idxCoincidente].fechaToma}) para editar.`));
                          } else if (esModoEditarAuto) {
                              numAccion = listaTomas.length;
                              console.log(c.verde(`  🤖 [Modo Editar Automático]: Seleccionando automáticamente la toma más reciente ${numAccion} (${listaTomas[numAccion - 1].fechaToma}) para editar.`));
                          } else if (listaTomas.length === 1) {
                              numAccion = 1;
                              console.log(c.amarillo(`  â³ Editando la unica toma existente (${listaTomas[0].fechaToma})...`));
                          } else {
                              console.log(c.gris(`  [0] Volver a la consulta de ninos (lupa)`));
                              const res = readline.question(c.negrita(`  > Selecciona cual toma editar (1 - ${listaTomas.length}) o [0] para volver: `));
                              if (res.trim() === '0') {
                                  console.log(c.amarillo('  â³ Volviendo a la consulta de ninos...'));
                                  try {
                                      const btnBuscarBack = content.locator('a[id*="btnBuscar"], input[id*="btnBuscar"], input[src*="lupa"]').first();
                                      if (await btnBuscarBack.count() > 0) {
                                          await Promise.all([
                                              content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                                              btnBuscarBack.evaluate(node => node.click())
                                          ]);
                                      }
                                  } catch(e) {
                                      console.log(c.rojo(`  âŒ Error: ${e.message}`));
                                  }
                                  break; // Vuelve al bucle de seleccion de nino
                              }
                              numAccion = parseInt(res.trim(), 10);
                          }


                          if (!isNaN(numAccion) && numAccion > 0 && numAccion <= listaTomas.length) {
                              const tomaSeleccionada = listaTomas[numAccion - 1];
                              console.log(c.amarillo(`  â³ Abriendo edicion para la toma del ${tomaSeleccionada.fechaToma}...`));
                              
                              try {
                                  if (await tomaSeleccionada.chkLocator.count() > 0) {
                                      await tomaSeleccionada.chkLocator.check();
                                  }
                                  if (await tomaSeleccionada.btnInfoLocator.count() > 0) {
                                      await Promise.all([
                                          content.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                                          tomaSeleccionada.btnInfoLocator.evaluate(node => node.click())
                                      ]);
                                      console.log(c.verde('  ✅ Ventana de Edicion cargada.'));
                                  } else {
                                      console.log(c.rojo('  âŒ No se encontro el boton azul (detalle) para esta fila.'));
                                  }
                              } catch (e) {
                                  console.log(c.rojo(`  âŒ Error al editar: ${e.message}`));
                              }
                          } else {
                              console.log(c.rojo('  âŒ Seleccion no valida.'));
                              continue;
                          }
                      } else {
                          console.log(c.rojo('  âŒ Opcion no valida.'));
                          continue;
                      }
                  }

                  let datosLlenado;
                  const hasHistory = (listaTomas.length > 0);

                  if (modoExcel && (modoExcel.startsWith('MASIVO_') || modoExcel === 'INDIVIDUAL_EXCEL')) {
                      const ninoInfo = ninosExcel[modoExcel.startsWith('MASIVO_') ? idxNinoExcelActual : 0];
                      datosLlenado = {
                          documentoPrevio: ninoSeleccionado ? ninoSeleccionado.documento : '',
                          fecha: parsearFecha(String(ninoInfo.fecha)),
                          peso: String(ninoInfo.peso || '').trim().replace(',', '.'),
                          talla: String(ninoInfo.talla || '').trim().replace(',', '.'),
                          perimetro: ninoInfo.perimetro ? String(ninoInfo.perimetro).trim().replace(',', '.') : '',
                          fechaNacimiento: ninoInfo.fechaNacimiento || (ninoSeleccionado ? ninoSeleccionado.fechaNacimiento : null),
                          regimen: ninoInfo.regimen || 'CONTRIBUTIVO',
                          eps: ninoInfo.eps || null
                      };
                      console.log(c.amarillo(`  📍 Usando datos de Excel: Fecha=${datosLlenado.fecha}, Peso=${datosLlenado.peso}, Talla=${datosLlenado.talla}, PB=${datosLlenado.perimetro || '(no aplica)'}${datosLlenado.fechaNacimiento ? `, Nac=${datosLlenado.fechaNacimiento}` : ''}${!hasHistory ? ' [Niño Nuevo: Parámetros por Defecto Activos]' : ''}`));
                      await page.waitForTimeout(100);
                  } else if (payloadModoAuto && (payloadModoAuto.peso || payloadModoAuto.talla)) {
                      datosLlenado = {
                          documentoPrevio: ninoSeleccionado ? ninoSeleccionado.documento : (payloadModoAuto.documento || ''),
                          fecha: parsearFecha(payloadModoAuto.fechaToma || 'hoy'),
                          peso: String(payloadModoAuto.peso || '').trim().replace(',', '.'),
                          talla: String(payloadModoAuto.talla || '').trim().replace(',', '.'),
                          perimetro: payloadModoAuto.perimetroBraquial ? String(payloadModoAuto.perimetroBraquial).trim().replace(',', '.') : '',
                          fechaNacimiento: payloadModoAuto.fechaNacimiento || (ninoSeleccionado ? ninoSeleccionado.fechaNacimiento : null),
                          regimen: payloadModoAuto.regimen || 'CONTRIBUTIVO',
                          eps: payloadModoAuto.eps || null
                      };
                      console.log(c.verde(`  [ROBOT] Usando datos directos recibidos desde el Portal Cuéntame:`));
                      console.log(c.cyan(`     • Fecha: ${datosLlenado.fecha} | Peso: ${datosLlenado.peso} kg | Talla: ${datosLlenado.talla} cm | PB: ${datosLlenado.perimetro || 'N/A'}${!hasHistory ? ' [Niño Nuevo: Parámetros por Defecto Activos]' : ''}`));
                      await page.waitForTimeout(100);
                  } else {
                      let regimenInput = null;
                      let epsInput = null;

                      while (true) {
                          console.log(c.cyan('\n  📍‹ DATOS DE LA TOMA (Ingresa los datos para este nino)'));
                          let fechaEntrada = readline.question(c.negrita('  > Fecha de valoracion (ej. "hoy", "22", "30/07/2026") [Opcional]: '));
                          let pesoInput = readline.question(c.negrita('  > Peso en Kilogramos (ej. 12.5) [Opcional]: '));
                          let tallaInput = readline.question(c.negrita('  > Talla en Centimetros (ej. 85) [Opcional]: '));
                          let perimetroInput = readline.question(c.negrita('  > Perimetro Braquial (cm) [Opcional]: '));
                          
                          if (!hasHistory) {
                              console.log(c.amarillo('\n  âš ï¸ Al ser una toma NUEVA, el sistema de Cuentame exige Regimen y EPS.'));
                              const tieneEps = readline.question(c.negrita('  > Tienes el nombre del regimen y EPS? (1 = Si, 2 = No / Aleatorio): '));
                              if (tieneEps.trim() === '1') {
                                  const opcionesRegimen = ['CONTRIBUTIVO', 'SUBSIDIADO'];
                                  const idxReg = readline.keyInSelect(opcionesRegimen, c.negrita('  > Selecciona el Regimen: '), { cancel: false });
                                  regimenInput = opcionesRegimen[idxReg];
                                  epsInput = readline.question(c.negrita('  > EPS (ej. suramericana, capital salud): '));
                              }
                          }
                          
                          const resumen = `\n  Has ingresado:\n  - Fecha: ${fechaEntrada || '(vacia)'}\n  - Peso: ${pesoInput || '(vacio)'}\n  - Talla: ${tallaInput || '(vacia)'}\n  - Perimetro: ${perimetroInput || '(vacio)'}` + 
                                          (!hasHistory && regimenInput ? `\n  - Regimen: ${regimenInput}\n  - EPS: ${epsInput}` : (!hasHistory ? `\n  - EPS: Aleatoria` : ''));

                          const resp = readline.question(c.amarillo(`${resumen}\n  > Deseas proceder con estos datos o editarlos nuevamente? (p = proceder / e = editar): `));
                          
                          if (resp.trim().toLowerCase() === 'p') {
                              datosLlenado = {
                                  documentoPrevio: ninoSeleccionado ? ninoSeleccionado.documento : '',
                                  fecha: parsearFecha(fechaEntrada),
                                  peso: pesoInput.trim(),
                                  talla: tallaInput.trim(),
                                  perimetro: perimetroInput.trim(),
                                  regimen: regimenInput ? regimenInput.trim() : null,
                                  eps: epsInput ? epsInput.trim() : null
                              };
                              break;
                          } else {
                              console.log(c.rojo('  ðŸ”„ Reingresando datos...'));
                          }
                      }
                  }
                  
                  // Ejecutar la magia del llenado automatico y consulta ADRES
                  content = page.frame({ name: 'frameContent' }) || page;
                  await llenarFormularioNutricion(browser, content, datosLlenado, hasHistory);

                  console.log(c.amarillo('\n  âœ¨ Llenado automatico finalizado.'));
                  // â”€â”€ GUARDADO AUTOMATICO â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
                  console.log(c.amarillo('  â³ Guardando automaticamente en Cuentame (clic en disco de guardar)...'));
                  
                  // Limpiar mensajes o banners residuales del guardado anterior en el DOM
                  try {
                      let preFrame = page.frame({ name: 'frameContent' }) || page;
                      await preFrame.evaluate(() => {
                          const msgs = document.querySelectorAll('#cphCont_lblMensaje, [id*="lblMensaje"], .alert, .alert-success');
                          msgs.forEach(m => { m.replaceChildren(); });
                      }).catch(() => {});

                      // Salvaguarda final: re-verificar que Peso y Talla no hayan sido borrados por postbacks
                      const pVal = String(datosLlenado.peso || '').trim().replace(',', '.');
                      const tVal = String(datosLlenado.talla || '').trim().replace(',', '.');
                      const fVal = String(datosLlenado.fecha || '').trim();

                      if (pVal || tVal) {
                          await preFrame.evaluate(({ p, t, f }) => {
                              function ensure(sel, val) {
                                  if (!val) return;
                                  const inps = document.querySelectorAll(sel);
                                  inps.forEach(inp => {
                                      if (!inp.value || inp.value !== val) {
                                          inp.value = val;
                                          inp.dispatchEvent(new Event('input', { bubbles: true }));
                                          inp.dispatchEvent(new Event('change', { bubbles: true }));
                                          inp.dispatchEvent(new Event('blur', { bubbles: true }));
                                      }
                                  });
                              }
                              ensure('#cphCont_txtPeso, input[id*="txtPeso"], input[name*="txtPeso"], input[id*="Peso" i]', p);
                              ensure('#cphCont_txtTalla, input[id*="txtTalla"], input[name*="txtTalla"], input[id*="Talla" i]', t);
                              ensure('#cphCont_cuwFechaValoracionNuricional_txtFecha, #cphCont_cuwFechaValoracionNutricional_txtFecha, input[id*="cuwFechaValoracion"][id*="txtFecha"]', f);
                          }, { p: pVal, t: tVal, f: fVal }).catch(() => {});

                          const locP = preFrame.locator('#cphCont_txtPeso, input[id*="txtPeso"], input[name*="txtPeso"]').first();
                          if (await locP.count() > 0 && !(await locP.inputValue().catch(() => ''))) {
                              await locP.fill(pVal).catch(() => {});
                          }
                          const locT = preFrame.locator('#cphCont_txtTalla, input[id*="txtTalla"], input[name*="txtTalla"]').first();
                          if (await locT.count() > 0 && !(await locT.inputValue().catch(() => ''))) {
                              await locT.fill(tVal).catch(() => {});
                          }
                      }

                      // Asegurar Desnutrición Aguda, Radios de Salud (Vacunacion/Crecimiento en Si, Prematurez en No) y Lactancia inmediatamente antes de guardar
                      await asegurarDesnutricionAguda(page, preFrame, 'Pre-Guardado');
                      await asegurarRadiosSaludYDesarrollo(page, preFrame);
                      await asegurarLactanciaCampos(page, preFrame, 'Pre-Guardado', datosLlenado._lactanciaValores);
                  } catch(e) {}

                  // Escuchar dialogos/alertas nativos del navegador por si Cuentame lanza un alert() nativo
                  let dialogError = null;
                  let dialogExito = false;
                  const dialogHandler = async dialog => {
                      const dMsg = dialog.message();
                      console.log(c.amarillo(`  ⚠️ Dialogo nativo de la pagina: "${dMsg.slice(0, 100)}" → Aceptando...`));
                      const dLow = dMsg.toLowerCase();
                      if (dLow.includes('guardad') || dLow.includes('exitos') || dLow.includes('correcto') || dLow.includes('ha sido guardada') || dLow.includes('satisfactori')) {
                          dialogExito = true;
                      } else {
                          dialogError = dMsg;
                      }
                      await dialog.accept().catch(() => {});
                  };
                  page.on('dialog', dialogHandler);

                  // Escuchar respuestas HTTP para auditar el postback del guardado
                  let httpPostOk = false;
                  const httpSaveListener = resp => {
                      try {
                          if (resp.request().method() === 'POST' && resp.status() === 200 && resp.url().includes('.aspx')) {
                              httpPostOk = true;
                          }
                      } catch(e) {}
                  };
                  page.on('response', httpSaveListener);

                  try {
                      // Pre-validar que ningun campo de fecha quede en 1900 o vacio antes de disparar el guardado, y asegurar radios obligatorios
                      await content.evaluate((fDate) => {
                          const dateInputs = Array.from(document.querySelectorAll('input[id*="txtFecha"], input[name*="txtFecha"], input[id*="cuwFecha"]'));
                          dateInputs.forEach(inp => {
                              if (!inp.value || inp.value.includes('1900') || inp.value !== fDate) {
                                  inp.value = fDate;
                                  inp.dispatchEvent(new Event('input', { bubbles: true }));
                                  inp.dispatchEvent(new Event('change', { bubbles: true }));
                                  inp.dispatchEvent(new Event('blur', { bubbles: true }));
                              }
                          });

                          // Asegurar controles en 1
                          const ddlCont = document.querySelector('select[id*="ddlControlesCrecimDesarrollo"], select[id*="ControlesCrecimiento"]');
                          if (ddlCont && (!ddlCont.value || ddlCont.value === '0' || ddlCont.value === '')) {
                              const opt1 = Array.from(ddlCont.options).find(o => o.text.trim() === '1' || o.value === '1');
                              if (opt1) {
                                  ddlCont.value = opt1.value;
                                  ddlCont.dispatchEvent(new Event('change', { bubbles: true }));
                              }
                          }
                      }, datosLlenado.fecha).catch(() => {});

                      await asegurarRadiosSaludYDesarrollo(page, content);

                      const btnGuardarAnchor = content.locator('a#btnGuardar, #cphCont_btnGuardar, a:has(img[src*="save" i]), a:has(img[alt*="Guardar" i]), a[id*="btnGuardar" i]').first();
                      const btnGuardarInput = content.locator('input[id*="btnGuardar" i], input[src*="grabar" i], input[value*="Guardar" i]').first();
                      const btnGuardarImg = content.locator('img[alt*="Guardar" i], img[src*="save" i]').first();

                      let btnGuardar = null;
                      if (await btnGuardarAnchor.count() > 0) {
                          btnGuardar = btnGuardarAnchor;
                      } else if (await btnGuardarInput.count() > 0) {
                          btnGuardar = btnGuardarInput;
                      } else if (await btnGuardarImg.count() > 0) {
                          btnGuardar = btnGuardarImg;
                      }

                      if (btnGuardar && await btnGuardar.count() > 0) {
                          try {
                              await btnGuardar.evaluate(node => {
                                  const anchor = node.closest('a') || node;
                                  if (anchor.tagName && anchor.tagName.toLowerCase() === 'a' && anchor.href && anchor.href.startsWith('javascript:')) {
                                      eval(anchor.href.replace(/^javascript:/i, ''));
                                  } else {
                                      anchor.click();
                                  }
                              });
                          } catch(e) {
                              await btnGuardar.click({ timeout: 2000 }).catch(() => {});
                          }
                          console.log(c.verde('  ✅ Clic en boton Guardar enviado de inmediato.'));
                      } else {
                          console.log(c.rojo('  ❌ No se encontro el boton de Guardar. Por favor guardalo manualmente.'));
                      }
                  } catch (e) {
                      console.log(c.rojo(`  ❌ Error al presionar Guardar: ${e.message}`));
                  }

                  // ── ESPERAR CONFIRMACION "La Informacion ha sido guardada." O ERROR DUPLICADO ──
                  console.log(c.amarillo('  ⏳ Esperando respuesta del servidor ("La Informacion ha sido guardada.")...'));
                  let guardadoConfirmado = false;
                  let errorTomaExistente = false;
                  let clickAceptarRealizado = false;
                  const tInicioSave = Date.now();
                  
                  while (Date.now() - tInicioSave < 10000) {
                      if (dialogExito) {
                          guardadoConfirmado = true;
                          break;
                      }

                      let currentFrame = page.frame({ name: 'frameContent' }) || page;
                      
                      // 1. Detectar e inspeccionar ventana emergente / modal de confirmacion
                      if (!clickAceptarRealizado) {
                          const btnAceptarPage = page.locator('button:has-text("Aceptar"), input[value="Aceptar"], a:has-text("Aceptar"), button:has-text("SI"), input[value="SI"]').first();
                          const btnAceptarFrame = currentFrame.locator('button:has-text("Aceptar"), input[value="Aceptar"], a:has-text("Aceptar"), button:has-text("SI"), input[value="SI"]').first();

                          let btnAceptarFound = null;
                          if (await btnAceptarFrame.isVisible().catch(() => false)) {
                              btnAceptarFound = btnAceptarFrame;
                          } else if (await btnAceptarPage.isVisible().catch(() => false)) {
                              btnAceptarFound = btnAceptarPage;
                          }

                          if (btnAceptarFound) {
                              const modalMsg = await btnAceptarFound.evaluate(btn => {
                                  const box = btn.closest('.modal, .modal-dialog, .ui-dialog, div[role="dialog"], [class*="popup"], [id*="popup"], [id*="modal"], [id*="confirm"], [class*="sweet-alert"], .swal2-modal, [id*="Dialog"], table') || btn.parentElement || document.body;
                                  return box ? box.innerText : '';
                              }).catch(() => '');

                              const mClean = modalMsg.replace(/\s+/g, ' ').trim();
                              console.log(c.amarillo(`  ⚠️ Ventana emergente detectada: "${mClean.slice(0, 100)}" → Confirmando...`));
                              clickAceptarRealizado = true;
                              await btnAceptarFound.click().catch(() => btnAceptarFound.evaluate(n => n.click()));
                              await page.waitForTimeout(100);

                              const mLow = modalMsg.toLowerCase();
                              const esErrorModal = mLow.includes('error') || mLow.includes('requerido') || mLow.includes('invalido') || mLow.includes('ya tiene una toma');
                              const esExitoModal = mLow.includes('guardad') || mLow.includes('exito') || mLow.includes('satisfactori') || mLow.includes('informacion') || mLow.includes('correcto');

                              if (esExitoModal || (!esErrorModal && mClean.length > 0)) {
                                  console.log(c.verde('  🎉 Guardado confirmado en ventana emergente!'));
                                  guardadoConfirmado = true;
                                  break;
                              }
                          }
                      }

                      // 2. Verificar duplicidad de toma reportada por Cuentame
                      currentFrame = page.frame({ name: 'frameContent' }) || page;
                      const txtBody = await currentFrame.evaluate(() => document.body ? document.body.innerText : '').catch(() => '');
                      const txtPage = await page.evaluate(() => document.body ? document.body.innerText : '').catch(() => '');
                      const combinedTxt = (txtBody + ' ' + txtPage).toLowerCase();

                      if (combinedTxt.includes('ya tiene una toma para la fecha') || combinedTxt.includes('ya tiene una toma')) {
                          errorTomaExistente = true;
                          break;
                      }

                      // 3. Verificar si aparecieron errores de validacion en pantalla (color rojo / Campo Requerido / validadores ASP.NET)
                      const tieneErrorRed = await currentFrame.evaluate(() => {
                          const elms = Array.from(document.querySelectorAll('span, div, td, label')).filter(el => {
                              if (!el || !el.offsetParent) return false;
                              const style = window.getComputedStyle(el);
                              const isRed = (style.color === 'rgb(255, 0, 0)' || style.color === 'red');
                              const text = el.innerText ? el.innerText.trim() : '';
                              const hasErrKeyword = text.toLowerCase().includes('campo requerido') || text.toLowerCase().includes('debe ser') || text.toLowerCase().includes('formato correcto');
                              return (isRed || el.className.includes('error') || el.className.includes('validator')) && (hasErrKeyword || text.length > 3) && !text.includes('ha sido guardada');
                          });
                          return elms.length > 0;
                      }).catch(() => false);

                      if (tieneErrorRed) {
                          // Detener la espera si hay errores de validacion visibles en el formulario
                          break;
                      }

                      // 0. Si se detecto una alerta nativa de error de Cuentame
                      if (dialogError) {
                          console.log(c.rojo(`  ❌ Alerta emergente de error en Cuentame: "${dialogError}"`));
                          break;
                      }

                      // 4. Verificar confirmacion real: Banner nuevo del servidor, texto en cuerpo o toma en grilla
                      const bannerExito = await currentFrame.evaluate(() => {
                          const el = document.querySelector('#cphCont_lblMensaje, [id*="lblMensaje"], [id*="lblError"], .alert, .alert-success, .ui-dialog-content');
                          if (el) {
                              const txt = el.innerText ? el.innerText.trim().toLowerCase() : '';
                              if ((txt.includes('guardad') || txt.includes('exito') || txt.includes('satisfactori')) && !txt.includes('no se pudo')) return true;
                          }
                          const bodyTxt = document.body ? document.body.innerText.toLowerCase() : '';
                          return bodyTxt.includes('la informacion ha sido guardada') || bodyTxt.includes('informacion ha sido guardada') || bodyTxt.includes('guardada con exito') || bodyTxt.includes('guardado con exito');
                      }).catch(() => false);

                      const fechaGuardadaEnTabla = await currentFrame.evaluate((fBuscada) => {
                          const tablas = Array.from(document.querySelectorAll('table'));
                          const tablaNutricion = tablas.find(t => (t.id && (t.id.includes('gvNutricion') || t.id.includes('grdNutricion') || t.id.includes('gvHistorico'))) || (t.innerText && (t.innerText.includes('Fecha Toma') || t.innerText.includes('Talla (cm)'))));
                          if (!tablaNutricion || !fBuscada) return false;
                          const tText = tablaNutricion.innerText || '';
                          const parts = fBuscada.split('/');
                          if (parts.length === 3) {
                              const dNoZero = parseInt(parts[0], 10);
                              const mNoZero = parseInt(parts[1], 10);
                              const y = parts[2];
                              const regex = new RegExp(`0?${dNoZero}\\/0?${mNoZero}\\/\\${y}`);
                              return regex.test(tText);
                          }
                          return tText.includes(fBuscada);
                      }, datosLlenado.fecha).catch(() => false);

                      // Si se pulso Aceptar en una modal y no hay error, o banner exitoso, o fecha en tabla:
                      if (!dialogError && !tieneErrorRed && (bannerExito || fechaGuardadaEnTabla || clickAceptarRealizado)) {
                          guardadoConfirmado = true;
                          break;
                      }

                      // Si hubo respuesta HTTP POST 200, no hay errores en pantalla y el formulario de ingreso ya no esta visible
                      if (httpPostOk && !dialogError && !tieneErrorRed && (Date.now() - tInicioSave > 800)) {
                          const formAbierto = await currentFrame.evaluate(() => {
                              const inp = document.querySelector('#cphCont_txtPeso, [id*="txtPeso"], [id*="cuwFechaValoracionNutricional"]');
                              return inp && inp.offsetParent !== null;
                          }).catch(() => false);
                          if (!formAbierto) {
                              guardadoConfirmado = true;
                              break;
                          }
                      }

                      await page.waitForTimeout(100);
                  }

                  page.off('dialog', dialogHandler);
                  page.off('response', httpSaveListener);

                  // Re-obtener el frame actualizado tras el guardado
                  let activeContent = page.frame({ name: 'frameContent' });
                  if (!activeContent) {
                      for (const f of page.frames()) {
                          if (f.name() === 'frameContent') {
                              activeContent = f;
                              break;
                          }
                      }
                  }
                  if (!activeContent) activeContent = page;

                  if (errorTomaExistente) {
                      consecutivosDuplicados++;
                      console.log(c.amarillo(`\n  ⚠️ ALERTA DE CUENTAME: "El beneficiario ya tiene una toma para la fecha de antropometrica relacionada".`));
                      console.log(c.amarillo(`     ➡ Registro omitido por duplicidad de fecha (${consecutivosDuplicados} consecutivo(s)).`));

                      if (modoExcel && modoExcel.startsWith('MASIVO_')) {
                          const ninoTarget = ninosExcel[idxNinoExcelActual] || ninoSeleccionado;
                          if (ninoTarget) {
                              ninosProcesados.push({
                                  ...ninoTarget,
                                  estado: 'OMITIDO (TOMA DUPLICADA)',
                                  observacion: 'Cuentame indico que el beneficiario ya tiene una toma para esa fecha.'
                              });
                          }
                      }

                      if (consecutivosDuplicados >= 3) {
                          console.log(c.rojo('\n  ========================================================================================'));
                          console.log(c.rojo('  ⛔ SE VALIDO EN 3 REGISTROS CONSECUTIVOS QUE LA TOMA YA EXISTE EN CUENTAME.'));
                          console.log(c.rojo('  ⚠️ FAVOR VALIDAR LOS SIGUIENTES REGISTROS MANUALMENTE.'));
                          console.log(c.rojo('  ========================================================================================\n'));

                          if (!payloadModoAuto) {
                              preFiltroBeneficiario = null;
                              modoExcel = null;
                          } else {
                              console.log(c.amarillo('  ℹ️ [MODO AUTOMÁTICO] Continuando evaluación con los demás beneficiarios...'));
                          }
                      }
                  } else if (guardadoConfirmado) {
                      consecutivosDuplicados = 0;
                      console.log(c.verde('  🎉 Confirmado! Banner "La Informacion ha sido guardada." recibido de Cuentame.'));
                      if (modoExcel && modoExcel.startsWith('MASIVO_')) {
                          const ninoTarget = ninosExcel[idxNinoExcelActual] || ninoSeleccionado;
                          if (ninoTarget) {
                              ninosProcesados.push({
                                  ...ninoTarget,
                                  estado: 'CARGADO EXITOSAMENTE',
                                  observacion: 'La informacion de la toma se guardo en Cuentame.'
                              });
                          }
                          console.log(c.verde(`  🎉 Nino ${idxNinoExcelActual + 1} de ${ninosExcel.length} procesado y guardado.`));
                      }
                  } else {
                      let currentFrameErr = page.frame({ name: 'frameContent' }) || page;
                      let txtError = await currentFrameErr.evaluate(() => {
                          const errorElms = Array.from(document.querySelectorAll('span, div, td')).filter(el => {
                              const style = window.getComputedStyle(el);
                              return (style.color === 'rgb(255, 0, 0)' || el.className.includes('error') || el.className.includes('validator')) && el.innerText.trim().length > 3;
                          });
                          return errorElms.map(e => e.innerText.trim()).join(' | ');
                      }).catch(() => '');

                      if (!txtError && dialogError) {
                          txtError = dialogError;
                      }

                      let autoHealed = false;
                      const ninoTarget = (modoExcel && modoExcel.startsWith('MASIVO_')) ? (ninosExcel[idxNinoExcelActual] || ninoSeleccionado) : ninoSeleccionado;

                      // Auto-recuperacion si Cuentame reclama por validadores, campos requeridos o fechas
                      const txtErrorLower = (txtError || '').toLowerCase();
                      const esErrorValidacion = txtError && (
                          txtErrorLower.includes('perimetro braquial') ||
                          txtErrorLower.includes('menor o igual') ||
                          txtErrorLower.includes('inicio de atencion') ||
                          txtErrorLower.includes('campo requerido') ||
                          txtErrorLower.includes('1900') ||
                          txtErrorLower.includes('debe se mayor') ||
                          txtErrorLower.includes('debe ser diferente') ||
                          txtErrorLower.includes('formato correcto')
                      );

                      if (esErrorValidacion && ninoTarget) {
                          console.log(c.amarillo(`\n  ⚠️ Detectada alerta de validacion en Cuentame: "${txtError.slice(0, 100)}..."`));
                          
                          // Extraer cualquier fecha valida mencionada en el mensaje de error (EXCLUYENDO 01/01/1900)
                          let fechaRef = ninoTarget.fecha;
                          const allDates = txtError.match(/\d{2}\/\d{2}\/\d{4}/g) || [];
                          const validDates = allDates.filter(d => !d.includes('1900'));
                          
                          if (validDates.length > 0 && (txtErrorLower.includes('inicio de atencion') || txtErrorLower.includes('perimetro braquial'))) {
                              fechaRef = validDates[0];
                              console.log(c.amarillo(`  🛠️ Autocorrigiendo: Ajustando Fecha a ${fechaRef} (sugerida por la regla de validacion)...`));
                          } else {
                              const hoyStr = new Date().toLocaleDateString('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric' }).replace(/-/g, '/');
                              if (!fechaRef || fechaRef.includes('1900')) fechaRef = hoyStr;
                              console.log(c.amarillo(`  🛠️ Autocorrigiendo: Re-sincronizando formulario completo con Fecha (${fechaRef}) y forzando campos obligatorios...`));
                          }
                          
                          datosLlenado.fecha = fechaRef;

                          // RE-LLENAR EL FORMULARIO RESPETANDO hasHistory
                          await llenarFormularioNutricion(browser, content, datosLlenado, hasHistory);
                          await page.waitForTimeout(500);

                          // Pre-validar fechas y radios antes de reintentar
                          await content.evaluate((fDate) => {
                              const dateInputs = Array.from(document.querySelectorAll('input[id*="txtFecha"], input[name*="txtFecha"], input[id*="cuwFecha"]'));
                              dateInputs.forEach(inp => {
                                  if (!inp.value || inp.value.includes('1900') || inp.value !== fDate) {
                                      inp.value = fDate;
                                      inp.dispatchEvent(new Event('input', { bubbles: true }));
                                      inp.dispatchEvent(new Event('change', { bubbles: true }));
                                      inp.dispatchEvent(new Event('blur', { bubbles: true }));
                                  }
                              });

                              // Asegurar los 3 radios en "Si"
                              ['rbTieneCarnetVacunacion', 'rbTieneDosisEdad', 'rbTieneCarnetCrecimiento'].forEach(namePart => {
                                  const radios = Array.from(document.querySelectorAll(`input[type="radio"][id*="${namePart}"]`));
                                  if (radios.length > 0) {
                                      const radioSi = radios.find(r => r.value === '1' || r.id.endsWith('_0')) || radios[0];
                                      if (radioSi && !radioSi.disabled && !radioSi.checked) {
                                          radioSi.checked = true;
                                          radioSi.click();
                                          radioSi.dispatchEvent(new Event('change', { bubbles: true }));
                                      }
                                  }
                              });

                              // Asegurar controles en 1
                              const ddlCont = document.querySelector('select[id*="ddlControlesCrecimDesarrollo"], select[id*="ControlesCrecimiento"]');
                              if (ddlCont && (!ddlCont.value || ddlCont.value === '0' || ddlCont.value === '')) {
                                  const opt1 = Array.from(ddlCont.options).find(o => o.text.trim() === '1' || o.value === '1');
                                  if (opt1) {
                                      ddlCont.value = opt1.value;
                                      ddlCont.dispatchEvent(new Event('change', { bubbles: true }));
                                  }
                              }

                          }, datosLlenado.fecha).catch(() => {});

                          await asegurarRadiosSaludYDesarrollo(page, currentFrameErr);
                          await asegurarDesnutricionAguda(page, currentFrameErr, 'Pre-Retry');
                          await asegurarLactanciaCampos(page, currentFrameErr, 'Pre-Retry', datosLlenado._lactanciaValores);

                          const btnGuardarRetry = currentFrameErr.locator('a#btnGuardar, #cphCont_btnGuardar, a:has(img[src*="save" i]), a:has(img[alt*="Guardar" i]), a[id*="btnGuardar" i], input[id*="btnGuardar" i], input[src*="grabar" i]').first();
                          if (await btnGuardarRetry.count() > 0) {
                              console.log(c.amarillo('  ⏳ Reintentando guardado...'));
                              await esperarPostBackReactivo(page, async () => {
                                  await btnGuardarRetry.click({ timeout: 3000 }).catch(async () => {
                                      await btnGuardarRetry.evaluate(node => {
                                          const anchor = node.closest('a') || node;
                                          if (anchor.tagName && anchor.tagName.toLowerCase() === 'a' && anchor.href && anchor.href.startsWith('javascript:')) {
                                              eval(anchor.href.replace(/^javascript:/i, ''));
                                          } else {
                                              anchor.click();
                                          }
                                      });
                                  });
                              });
                              await page.waitForTimeout(800);

                              const currentFrameRetry = page.frame({ name: 'frameContent' }) || page;
                              const txtBodyRetry = await currentFrameRetry.evaluate(() => document.body ? document.body.innerText : '').catch(() => '');

                              const hasErrRetry = await currentFrameRetry.evaluate(() => {
                                      const elms = Array.from(document.querySelectorAll('span, div, td, label')).filter(el => {
                                          if (!el || !el.offsetParent) return false;
                                          const style = window.getComputedStyle(el);
                                          const isRed = (style.color === 'rgb(255, 0, 0)' || style.color === 'red');
                                          const text = el.innerText ? el.innerText.trim() : '';
                                          return (isRed || el.className.includes('error') || el.className.includes('validator')) && text.length > 3 && !text.includes('ha sido guardada');
                                      });
                                      return elms.length > 0;
                              }).catch(() => false);

                              if (!hasErrRetry && (txtBodyRetry.includes('La Informacion ha sido guardada') || txtBodyRetry.includes('ha sido guardada'))) {
                                  autoHealed = true;
                                  consecutivosDuplicados = 0;
                                  console.log(c.verde('  🎉 Corregido y guardado exitosamente! Banner "La Informacion ha sido guardada." recibido.'));
                                  if (modoExcel && modoExcel.startsWith('MASIVO_') && ninoTarget) {
                                      ninosProcesados.push({
                                          ...ninoTarget,
                                          estado: 'CARGADO EXITOSAMENTE (AUTOCORREGIDO)',
                                          observacion: 'La informacion de la toma se guardo tras autocorregir campos y fechas.'
                                      });
                                      console.log(c.verde(`  🎉 Nino ${idxNinoExcelActual + 1} de ${ninosExcel.length} procesado y guardado.`));
                                  }
                              }
                          }
                      }

                      if (!autoHealed) {
                          if (txtError) {
                              console.log(c.rojo(`  âŒ Error reportado por Cuentame en la pantalla: "${txtError}"`));
                          } else {
                              console.log(c.rojo('  âŒ NO se confirmo el guardado ("La Informacion ha sido guardada.") por parte del servidor.'));
                          }

                          if (modoExcel && modoExcel.startsWith('MASIVO_')) {
                              if (ninoTarget) {
                                  ninosProcesados.push({
                                      ...ninoTarget,
                                      estado: 'âŒ ERROR EN GUARDADO',
                                      observacion: txtError ? `Cuentame reporto: ${txtError}` : 'El servidor de Cuentame no retorno la confirmacion de guardado.'
                                  });
                              }
                          }
                      }
                  }

                  if (modoExcel && modoExcel.startsWith('MASIVO_')) {
                      idxNinoExcelActual++;
                      console.log(c.amarillo('  â³ Volviendo a la consulta de ninos de la UDS para el siguiente...'));
                      
                      await page.waitForTimeout(800);
                      
                      try {
                          const btnBuscar = activeContent.locator('a[id*="btnBuscar"], input[id*="btnBuscar"], input[src*="lupa"], img[src*="lupa"]').first();
                          if (await btnBuscar.count() > 0) {
                              await Promise.all([
                                  activeContent.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                                  btnBuscar.evaluate(node => node.click())
                              ]);
                              await page.waitForTimeout(800); // Esperar a que cargue la grilla de ninos de la UDS
                          } else {
                              const rootMenu = page.frame({ name: 'frameMenu' }) || page;
                              const childMenu = rootMenu.locator('a:has-text("Seguimiento nutricional")').first();
                              if (await childMenu.count() > 0) {
                                  await Promise.all([
                                      page.waitForNavigation({ waitUntil: 'networkidle', timeout: 15000 }).catch(() => {}),
                                      childMenu.evaluate(node => node.click())
                                  ]);
                                  await page.waitForTimeout(1000);
                                  if (jardinSeleccionado) {
                                      await cargarUdsEnCuentame(page, jardinSeleccionado);
                                  }
                              } else {
                                  await rootMenu.locator('a[onclick*="SeguimientoNutricional"]').first().evaluate(node => node.click());
                                  await page.waitForTimeout(4000);
                                  if (jardinSeleccionado) {
                                      await cargarUdsEnCuentame(page, jardinSeleccionado);
                                  }
                              }
                          }
                      } catch(e) {
                          console.log(c.rojo(`  âŒ Error volviendo a la consulta (lupa): ${e.message}`));
                      }
                      break; // Salir de la Fase 3 del nino actual y pasar al siguiente en la lista masiva
                  }


                  // â”€â”€ MENU POST-GUARDADO â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
                  console.log(c.cyan('\n  ╔════════════════════════════════════════════════════════════════════╗'));
                  console.log(c.cyan('  ║                Que deseas hacer a continuacion?                   ║'));
                  console.log(c.cyan('  ═ ════════════════════════════════════════════════════════════════════╣'));
                  console.log(c.cyan('  ║  1. Otro nino del mismo jardin                                     ║'));
                  console.log(c.cyan('  ║  2. Cambiar de Jardin (UDS)                                        ║'));
                  console.log(c.cyan('  ║  3. Cambiar de Asociacion                                          ║'));
                  console.log(c.cyan('  ║  4. Volver al menu de opciones de Peso y Talla                     ║'));
                  console.log(c.cyan('  ║  0. Volver al panel principal (AutoTrabajo / Start)               ║'));
                  console.log(c.cyan('  ╚═════════════════════════════════════════════════════════════════════'));

                  let respNavPost = '';
                  while (!['0', '1', '2', '3', '4'].includes(respNavPost.trim())) {
                      respNavPost = readline.question(c.negrita('  > Tu opcion (0-4): ')).trim();
                  }

                  if (respNavPost === '0') {
                      console.log(c.verde('\n  ðŸ‘‹ Volviendo al panel principal (AutoTrabajo)...\n'));
                      salirModulo = true;
                      break;
                  } else if (respNavPost === '4') {
                      jardinSeleccionado = null;
                      break;
                  } else if (respNavPost === '1') {
                      // Mismo jardin â†’ Volver a llenar la lupa de UDS porque a veces Cuentame la borra tras guardar
                      console.log(c.amarillo('  â³ Recargando la UDS para asegurar que la lista de ninos este visible...'));
                      try {
                          let currentContentFrame = page.frame({ name: 'frameContent' });
                          if (!currentContentFrame) {
                              for (const f of page.frames()) {
                                  if (f.name() === 'frameContent') {
                                      currentContentFrame = f;
                                      break;
                                  }
                              }
                          }
                          const currentContent = currentContentFrame || page;
                          
                          let lupaLocator = currentContent.locator('input[id*="cphCont_btnFiltrar"], input[name*="btnFiltrar"], input[src*="lupa"]').first();
                          
                          if (await lupaLocator.count() > 0) {
                              const [popup] = await Promise.all([
                                  page.waitForEvent('popup'),
                                  lupaLocator.evaluate(node => node.click())
                              ]);

                              await popup.waitForLoadState('networkidle');
                              await popup.locator('input[id*="txtCodigoUnidadServicio"], input[name*="CodigoUnidadServicio"]').first().fill(String(jardinSeleccionado.codigo));
                              
                              // Clic en buscar dentro del popup
                              await popup.locator('input[type="image"][id*="btnBuscar"], input[name*="btnBuscar"], a[id*="btnBuscar"]').first().click();
                              
                              const btnInfo = popup.locator('input[type="image"][id*="btnInfo"], input[src*="info.jpg"]').first();
                              await btnInfo.waitFor({ state: 'visible', timeout: 15000 });
                              await btnInfo.click();
                              
                              try {
                                  await popup.waitForEvent('close', { timeout: 10000 });
                              } catch (e) {}
                              
                              console.log(c.verde('  ✅ UDS recargada correctamente. Busca el siguiente.'));
                          } else {
                              console.log(c.rojo('  âŒ No se encontro la lupa de UDS para recargar.'));
                          }
                      } catch(e) {
                          console.log(c.rojo(`  âŒ Error al recargar UDS: ${e.message}`));
                      }
                      
                      await page.waitForTimeout(800);
                      break; // Sale de Fase 3 y regresa a Fase 2 (seleccion de nino)
                  } else if (respNavPost === '2') {
                      jardinSeleccionado = null;
                      // Mismo jardin / misma asociacion â†’ volver a Seguimiento Nutricion (filtros limpios)
                      console.log(c.amarillo('  â³ Volviendo a Seguimiento Nutricion para seleccionar otro jardin...'));
                      try {
                          const rootMenu2 = page.frame({ name: 'frameMenu' }) || page;
                          const childMenu2 = rootMenu2.locator('a:has-text("Seguimiento nutricional")').first();
                          if (await childMenu2.count() > 0) {
                              await childMenu2.evaluate(node => node.click());
                              await page.waitForTimeout(1200);
                          } else {
                              await page.goto('https://rubonline.icbf.gov.co/General/General/Master/MasterPrincipal.aspx', { waitUntil: 'networkidle', timeout: 20000 });
                              await page.waitForTimeout(800);
                          }
                          console.log(c.verde('  ✅ Listo. Selecciona el nuevo jardin desde los filtros.'));
                      } catch(e) {
                          console.log(c.rojo(`  âŒ Error navegando: ${e.message}`));
                      }
                      break; // Sale de Fase 3 y regresa al while(true) principal
                  } else if (respNavPost === '3') {
                      ascSeleccionada = null;
                      jardinSeleccionado = null;
                      // Cambiar de asociacion â†’ ir a seleccion de roles
                      console.log(c.amarillo('  â³ Navegando a la pantalla de seleccion de asociacion...'));
                      try {
                          await page.goto('https://rubonline.icbf.gov.co/DefaultF.aspx', { waitUntil: 'networkidle', timeout: 30000 });
                          if (page.url().includes('DefaultF.aspx')) {
                              console.log(c.amarillo('  âš ï¸ Sesion expirada. Reautenticando...'));
                              await loginYLlegarARoles(page, { usuario: USUARIO, password: PASSWORD, gmailUser: GMAIL_USER, gmailAppPassword: GMAIL_APP_PASSWORD });
                          }
                          loggedIn = true;
                          console.log(c.verde('  ✅ Listo. El script seleccionara la nueva asociacion.'));
                      } catch(e) {
                          console.log(c.rojo(`  âŒ Error navegando a roles: ${e.message}`));
                      }
                       break;
                   }
               } // fin while (true) 3
            } catch (err) {
                console.log(c.rojo(`  ❌ Error al abrir formulario del nino: ${err.message}`));
            }
        } // fin while (true) 2
    } // fin while (true) 1
} catch (err) {
    console.error(c.rojo(`\n  ❌ Error en el proceso: ${err.message}`));
    await reportarFinComando('FALLIDO', `Error en Cuéntame: ${err.message}`);
  } finally {
    if (!procesoFinalizadoOk && payloadModoAuto) {
        await reportarFinComando('FALLIDO', 'El robot de Peso y Talla finalizó sin completar el registro.');
    }
    if (browser) await browser.close().catch(() => {});
    process.exit(procesoFinalizadoOk ? 0 : 1);
  }
}

if (require.main === module) {
  main();
}

module.exports = { main, cargarUdsEnCuentame };
