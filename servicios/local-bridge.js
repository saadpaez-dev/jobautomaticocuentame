/**
 * local-bridge.js
 * Servidor HTTP local (http://127.0.0.1:3939) y Cliente Poller en la nube
 * que conecta el Portal Web (Render/celulares/remoto) con el bot local de Playwright (jobautomatico).
 *
 * Características:
 * 1. Escucha en http://127.0.0.1:3939 para peticiones locales directas.
 * 2. Consulta activamente cada 3s en la nube (Render) por órdenes enviadas desde móviles/web.
 * 3. Al recibir una orden, abre inmediatamente la terminal con Sincronizar_Cola_RAM.bat.
 *
 * Uso:
 *   node servicios/local-bridge.js
 *   (o arrancarlo desde Iniciar_Agente_Local.bat)
 */

'use strict';

process.on('uncaughtException', (err) => {
    console.error(`[${new Date().toLocaleTimeString()}] [WARN] Excepción capturada (agente protegido):`, err && err.message ? err.message : err);
});
process.on('unhandledRejection', (reason) => {
    console.error(`[${new Date().toLocaleTimeString()}] [WARN] Promesa rechazada (agente protegido):`, reason && reason.message ? reason.message : reason);
});

const http = require('http');
const https = require('https');
const fs = require('fs');
const { spawn } = require('child_process');
const path = require('path');
const url = require('url');
require('dotenv').config({ path: path.join(__dirname, '..', '.env') });
const WhatsAppBridge = require('./whatsapp-bridge');
const { escanearTicketsMIS } = require('./gmail-reader');

const PUERTO = 3939;
const HOST = '127.0.0.1';
const ROOT = path.join(__dirname, '..');
const RENDER_API = 'https://portal-cuentame.onrender.com';
const waBridge = new WhatsAppBridge(RENDER_API, (...args) => log('info', args.join(' ')));

// ─── Colores para consola ────────────────────────────────────────────────────
const c = {
    verde:    (t) => `\x1b[32m${t}\x1b[0m`,
    amarillo: (t) => `\x1b[33m${t}\x1b[0m`,
    cyan:     (t) => `\x1b[36m${t}\x1b[0m`,
    rojo:     (t) => `\x1b[31m${t}\x1b[0m`,
    gris:     (t) => `\x1b[90m${t}\x1b[0m`,
    negrita:  (t) => `\x1b[1m${t}\x1b[0m`,
};

// ─── Estado: proceso en ejecución ───────────────────────────────────────────
let procesoActivo = null;
let comandoActivo = null; // { id, accion, inicio }
const comandosDespachados = new Map(); // id -> timestamp para evitar doble despacho SSE + polling
let revisandoComandos = false;
let ultimaSincronizacion = { radicado: null, timestamp: 0 };

// ─── Helpers ─────────────────────────────────────────────────────────────────
function responderJSON(res, statusCode, body) {
    const json = JSON.stringify(body);
    res.writeHead(statusCode, {
        'Content-Type':                        'application/json',
        'Access-Control-Allow-Origin':         '*',
        'Access-Control-Allow-Methods':        'GET, POST, OPTIONS',
        'Access-Control-Allow-Headers':        'Content-Type',
        'Access-Control-Allow-Private-Network': 'true',
    });
    res.end(json);
}

function log(nivel, msg) {
    const ts = new Date().toLocaleTimeString('es-CO');
    const prefijos = { info: c.cyan('[INFO]'), ok: c.verde('[OK]'), warn: c.amarillo('[WARN]'), err: c.rojo('[ERR]') };
    console.log(`${c.gris(ts)} ${prefijos[nivel] || '[LOG]'} ${msg}`);
}

// ─── Lanzar sincronizar-cola-ram.js en una terminal nueva visible ─────────────
function lanzarSincronizacion(radicado) {
    const ahora = Date.now();
    const tiempoDesdeUltima = ahora - ultimaSincronizacion.timestamp;

    // Si ya se lanzó la misma orden o una sincronización en los últimos 20 segundos, evitar duplicar terminal
    if (tiempoDesdeUltima < 20000 && (ultimaSincronizacion.radicado === radicado || !radicado || !ultimaSincronizacion.radicado)) {
        log('warn', `⚠️ Orden RAM duplicada o ya en proceso (${radicado || 'TODOS'}). Se omite apertura de terminal repetida.`);
        return { ok: true, duplicado: true, pid: null };
    }

    ultimaSincronizacion = { radicado, timestamp: ahora };
    const batPath = path.join(ROOT, 'Sincronizar_Cola_RAM.bat');

    log('info', `Lanzando sincronización RAM${radicado ? ` radicado: ${radicado}` : ' (todos los pendientes)'}...`);

    const args = ['/c', 'start', 'SINCRONIZANDO RAMS', 'cmd.exe', '/c', batPath];
    if (radicado) {
        args.push(radicado);
    }

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore',
    });

    proc.on('error', (err) => log('err', `No se pudo abrir la terminal: ${err.message}`));
    proc.unref();

    log('ok', `Terminal abierta en pantalla para ejecución (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Formación a Familias en terminal visible ─────────────────────────
function lanzarFormacion(payload, cmdId = 'auto') {
    const colaDir = path.join(ROOT, 'logs', 'cola_comandos');
    if (!fs.existsSync(colaDir)) fs.mkdirSync(colaDir, { recursive: true });
    const payloadPath = path.join(colaDir, `formacion_${cmdId}.json`);
    fs.writeFileSync(payloadPath, JSON.stringify(payload, null, 2), 'utf8');

    const desc = payload.jardin || (Array.isArray(payload.jardines) ? `${payload.jardines.length} jardines` : payload.asociacion || 'Todas');
    log('info', `🎓 Lanzando robot de Formación a Familias (${desc})...`);

    const batPath = path.join(ROOT, 'Formacion_Familias.bat');
    const args = ['/c', 'start', 'FORMACION A FAMILIAS - CUENTAME', 'cmd.exe', '/c', batPath, `--payload`, payloadPath];

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', `No se pudo abrir terminal de Formación: ${err.message}`));
    proc.unref();

    log('ok', `Terminal de Formación a Familias abierta en pantalla (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Captura de Pantallazos Oficiales en terminal visible ──────────────
function lanzarCapturaPantallazo(payload = {}, cmdId = 'auto') {
    const desc = payload.jardin || payload.asociacion || (payload.masivo ? 'Masivo' : 'Auto');
    log('info', `📸 Lanzando robot de Captura de Pantallazos (${desc}) en Cuéntame...`);

    const colaDir = path.join(ROOT, 'logs', 'cola_comandos');
    if (!fs.existsSync(colaDir)) fs.mkdirSync(colaDir, { recursive: true });
    const payloadPath = path.join(colaDir, `pantallazo_${cmdId}.json`);
    const payloadConCmd = { ...payload, comandoId: cmdId };
    fs.writeFileSync(payloadPath, JSON.stringify(payloadConCmd, null, 2), 'utf8');

    const batPath = path.join(ROOT, 'Capturar_Pantallazos.bat');
    const args = ['/c', 'start', 'CAPTURANDO PANTALLAZOS (BENEFICIARIOS ACTIVOS) - CUENTAME', 'cmd.exe', '/c', batPath, '--payload', payloadPath];

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', `No se pudo abrir terminal de Pantallazos: ${err.message}`));
    proc.unref();

    log('ok', `Terminal de Captura de Pantallazos abierta en pantalla (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Captura de Pantallazo RAM ──────────────
function lanzarCapturaPantallazoRAM(payload = {}, cmdId = 'auto') {
    const desc = payload.jardin || payload.asociacion || 'Auto';
    log('info', `📸 Lanzando robot de Captura de Pantallazo RAM (${desc} - ${payload.mes || 'Mes'}) en Cuéntame...`);

    const colaDir = path.join(ROOT, 'logs', 'cola_comandos');
    if (!fs.existsSync(colaDir)) fs.mkdirSync(colaDir, { recursive: true });
    const payloadPath = path.join(colaDir, `pantallazo_ram_${cmdId}.json`);
    fs.writeFileSync(payloadPath, JSON.stringify(payload, null, 2), 'utf8');

    const batPath = path.join(ROOT, 'Capturar_Pantallazo_RAM.bat');
    const args = ['/c', 'start', 'CAPTURANDO PANTALLAZO RAM - CUENTAME', 'cmd.exe', '/c', batPath, '--payload', payloadPath];

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', `No se pudo abrir terminal de Pantallazo RAM: ${err.message}`));
    proc.unref();

    log('ok', `Terminal de Captura de Pantallazo RAM abierta en pantalla (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Sincronización de Base de Pantallazos hacia la Nube ──────────────
function lanzarSincronizacionBasePantallazos(cmdId = 'auto') {
    log('info', `🔄 Lanzando sincronizador de base de pantallazos PC -> Render...`);

    const scriptPath = path.join(ROOT, 'servicios', 'sincronizar-base-pantallazos.js');
    const args = ['/c', 'start', 'SINCRONIZANDO BASE DE PANTALLAZOS', 'cmd.exe', '/c', 'node', scriptPath];

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', `No se pudo abrir terminal de sincronización: ${err.message}`));
    proc.unref();

    log('ok', `Terminal de Sincronización de Pantallazos abierta en pantalla (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Descarga y Actualización de Reportes / BD ──────────────
function lanzarActualizacionReportes(payload = {}, cmdId = 'auto') {
    log('info', '📊 Lanzando robot de Actualización de BD y Reportes en Cuéntame...');

    const batPath = path.join(ROOT, 'Descargar_Reportes_BD.bat');
    const opcion = payload.opcion || 5;
    const asoc = payload.asociacion || 'TODAS';
    const mesParam = payload.mes ? `--mes=${payload.mes}` : '';
    const mesTomaParam = payload.mesToma ? `--mes-toma=${payload.mesToma}` : '';
    const pantallazosParam = (payload.incluirPantallazos || opcion === 8) ? '--con-pantallazos' : '';
    const autoPush = payload.autoPush !== false ? `--auto-push` : '';

    const args = ['/c', 'start', 'ACTUALIZANDO BD Y REPORTES - CUENTAME', 'cmd.exe', '/c', batPath, `--opcion=${opcion}`, `"--asociacion=${asoc}"`, mesParam, mesTomaParam, pantallazosParam, autoPush, '--auto-exit'].filter(Boolean);

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', 'No se pudo abrir terminal de Reportes: ' + err.message));
    proc.unref();

    log('ok', 'Terminal de Actualización de BD abierta en pantalla (PID ' + proc.pid + ')');
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Generación de Cuentas de Cobro y Paz y Salvo ─────────────
function lanzarGeneracionCuentasCobro(payload = {}, cmdId = 'auto') {
    const mes = payload.mes || 'anterior';
    const asoc = payload.asociacion || 'TODAS';
    const enviarMail = payload.enviarCorreo ? '--enviar-correo' : '';
    
    log('info', '🧾 Lanzando robot de Cuentas de Cobro y Paz y Salvo (Periodo: ' + mes + ', Asociación: ' + asoc + ', Correo: ' + (payload.enviarCorreo ? 'SI' : 'NO') + ')...');

    const batPath = path.join(ROOT, 'Generar_Cuentas_Cobro.bat');
    const args = ['/c', 'start', 'CUENTAS DE COBRO Y PAZ Y SALVO', 'cmd.exe', '/c', batPath, `--mes=${mes}`, `--asociacion=${asoc}`, enviarMail, '--auto-exit'].filter(Boolean);

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', 'No se pudo abrir terminal de Cuentas de Cobro: ' + err.message));
    proc.unref();

    log('ok', 'Terminal de Cuentas de Cobro abierta en pantalla (PID ' + proc.pid + ')');
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Desvinculación de Beneficiarios en terminal visible ─────────────
function lanzarDesvinculacion(payload = {}, cmdId = 'auto') {
    const colaDir = path.join(ROOT, 'logs', 'cola_comandos');
    if (!fs.existsSync(colaDir)) fs.mkdirSync(colaDir, { recursive: true });
    const payloadPath = path.join(colaDir, `desvinculacion_${cmdId}.json`);
    const payloadConCmd = { ...payload, comandoId: cmdId };
    fs.writeFileSync(payloadPath, JSON.stringify(payloadConCmd, null, 2), 'utf8');

    const desc = Array.isArray(payload.desvinculaciones)
        ? `Lote de ${payload.desvinculaciones.length} niños (${payload.jardin || 'UDS'})`
        : (payload.nino ? `${payload.nino} (${payload.documento || ''})` : (payload.jardin || 'Beneficiario'));
    log('info', `❌ Lanzando robot de Desvinculación de Beneficiarios (${desc})...`);

    const batPath = path.join(ROOT, 'Desvincular_Beneficiario.bat');
    const args = ['/c', 'start', 'DESVINCULANDO BENEFICIARIO - CUENTAME', 'cmd.exe', '/c', batPath, `--payload=${payloadPath}`, '--auto-exit'];

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', `No se pudo abrir terminal de Desvinculación: ${err.message}`));
    proc.unref();

    log('ok', `Terminal de Desvinculación abierta en pantalla (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Registro de Peso y Talla en terminal visible ────────────────────
// ─── Lanzar Ticket de Error de Digitación en terminal visible ─────────────
function lanzarTicketErrores(payload = {}, cmdId = 'auto') {
    const colaDir = path.join(ROOT, 'logs', 'cola_comandos');
    if (!fs.existsSync(colaDir)) fs.mkdirSync(colaDir, { recursive: true });
    const payloadPath = path.join(colaDir, `ticket_${cmdId}.json`);
    const payloadConCmd = { ...payload, comandoId: cmdId };
    fs.writeFileSync(payloadPath, JSON.stringify(payloadConCmd, null, 2), 'utf8');

    const desc = payload.numDocBusq ? `Doc: ${payload.numDocBusq}` : `${payload.pNombreBusq || ''} ${payload.pApellidoBusq || ''}`.trim();
    log('info', `📝 Lanzando robot de Reportar Error de Digitación (${desc || payload.asociacion || 'Ticket'})...`);

    const batPath = path.join(ROOT, 'Generar_Ticket_Errores.bat');
    const args = ['/c', 'start', 'REPORTAR ERROR DE DIGITACION - CUENTAME', 'cmd.exe', '/c', batPath, `--payload=${payloadPath}`, '--auto-exit'];

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', 'No se pudo abrir terminal de Ticket: ' + err.message));
    proc.unref();

    log('ok', 'Terminal de Reportar Error de Digitación abierta en pantalla (PID ' + proc.pid + ')');
    return { ok: true, pid: proc.pid };
}

function lanzarRegistroPesoTalla(payload = {}, cmdId = 'auto') {
    const modo = payload.modo || 'masivo';
    log('info', `⚖️ Lanzando robot de Registro de Peso y Talla (${modo.toUpperCase()}) en Cuéntame...`);

    const colaDir = path.join(ROOT, 'logs', 'cola_comandos');
    if (!fs.existsSync(colaDir)) fs.mkdirSync(colaDir, { recursive: true });

    // Si viene base64Data del Excel, guardarlo directamente en docs/peso y talla local
    if (payload.base64Data && payload.nombreArchivo) {
        try {
            const rawBase64 = payload.base64Data.includes('base64,') ? payload.base64Data.split('base64,')[1] : payload.base64Data;
            const destDir = path.join(ROOT, 'docs', 'peso y talla');
            if (!fs.existsSync(destDir)) fs.mkdirSync(destDir, { recursive: true });
            const localFilePath = path.join(destDir, payload.nombreArchivo);
            fs.writeFileSync(localFilePath, Buffer.from(rawBase64, 'base64'));
            payload.archivoExcel = localFilePath;
            log('ok', `📄 Archivo Excel guardado localmente en: ${localFilePath}`);
        } catch(eGuardar) {
            log('err', `Error guardando archivo Excel local: ${eGuardar.message}`);
        }
    }

    // Resolver ruta local del archivo Excel si es necesario (ej: si venía ruta de Linux/Render)
    if (payload.archivoExcel && !fs.existsSync(payload.archivoExcel)) {
        const nomBase = path.basename(payload.archivoExcel);
        const userDownloads = path.join(process.env.USERPROFILE || '', 'Downloads', nomBase);
        const rutasCandidatas = [
            path.join(ROOT, 'docs', 'peso y talla', nomBase),
            path.join(ROOT, 'docs', 'peso y talla', payload.asociacion || '', nomBase),
            userDownloads
        ];
        for (const rc of rutasCandidatas) {
            if (fs.existsSync(rc)) {
                payload.archivoExcel = rc;
                log('ok', `📄 Archivo Excel localizado en el equipo: ${rc}`);
                break;
            }
        }
    }

    // Si se enviaron niños explícitamente desde el portal, no requerimos buscar Excel del UDS
    const tieneListaNinos = Array.isArray(payload.ninos) && payload.ninos.length > 0;
    if (tieneListaNinos) {
        log('info', `🎯 [PORTAL] Orden con ${payload.ninos.length} niño(s) específicos con campos diligenciados. Se procesarán únicamente ellos.`);
    }

    // Si aún no se localizó archivo y no hay lista de niños y se tiene nombreUds, buscar en Downloads por si el usuario lo descargó allí
    if (!tieneListaNinos && (!payload.archivoExcel || !fs.existsSync(payload.archivoExcel))) {
        const userDownloadsDir = path.join(process.env.USERPROFILE || '', 'Downloads');
        if (fs.existsSync(userDownloadsDir)) {
            try {
                const filesDown = fs.readdirSync(userDownloadsDir).filter(f => f.endsWith('.xlsx') || f.endsWith('.xls'));
                if (payload.nombreUds) {
                    const cleanUds = payload.nombreUds.toLowerCase().replace(/[^a-z0-9]/g, '');
                    const matchF = filesDown.find(f => f.toLowerCase().replace(/[^a-z0-9]/g, '').includes(cleanUds));
                    if (matchF) {
                        payload.archivoExcel = path.join(userDownloadsDir, matchF);
                        log('ok', `📄 Archivo Excel detectado en Descargas por UDS: ${payload.archivoExcel}`);
                    }
                }
            } catch(eDown) {}
        }
    }

    const payloadPath = path.join(colaDir, `peso_talla_${cmdId}.json`);
    const payloadConCmd = { ...payload, comandoId: cmdId };
    fs.writeFileSync(payloadPath, JSON.stringify(payloadConCmd, null, 2), 'utf8');

    const batPath = path.join(ROOT, 'Registrar_Peso_Talla.bat');
    const args = ['/c', 'start', 'REGISTRO PESO Y TALLA - CUENTAME', 'cmd.exe', '/c', batPath, `--payload=${payloadPath}`];

    if (payload.archivoExcel && fs.existsSync(payload.archivoExcel)) {
        args.push(`--excel=${payload.archivoExcel}`);
    }
    if (payload.asociacion) {
        args.push(`--asociacion=${payload.asociacion}`);
    }
    if (payload.nombreUds) {
        args.push(`--jardin=${payload.nombreUds}`);
    }
    if (payload.documento) {
        args.push(`--documento=${payload.documento}`);
    }
    if (payload.modo) {
        args.push(`--modo=${modo}`);
    }

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', `No se pudo abrir terminal de Peso y Talla: ${err.message}`));
    proc.unref();

    log('ok', `Terminal de Registro de Peso y Talla abierta en pantalla (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Lanzar Consulta de Beneficiario en Cuéntame (Historial) ─────────────────
function lanzarConsultaBeneficiario(payload = {}, cmdId = 'auto') {
    const doc = payload.documento || payload.doc || 'General';
    log('info', `🔍 Lanzando robot de Consulta de Beneficiario en Cuéntame (Doc: ${doc})...`);

    const colaDir = path.join(ROOT, 'logs', 'cola_comandos');
    if (!fs.existsSync(colaDir)) fs.mkdirSync(colaDir, { recursive: true });
    const payloadPath = path.join(colaDir, `consulta_${cmdId}.json`);
    const payloadConCmd = { ...payload, comandoId: cmdId };
    fs.writeFileSync(payloadPath, JSON.stringify(payloadConCmd, null, 2), 'utf8');

    const batPath = path.join(ROOT, 'Consultar_Beneficiario.bat');
    const args = ['/c', 'start', 'CONSULTA BENEFICIARIO - CUENTAME', 'cmd.exe', '/c', batPath, '--payload', payloadPath, `--cmdId=${cmdId}`];

    const proc = spawn('cmd.exe', args, {
        cwd: ROOT,
        detached: true,
        stdio: 'ignore'
    });
    proc.on('error', (err) => log('err', `No se pudo abrir terminal de Consulta de Beneficiario: ${err.message}`));
    proc.unref();

    log('ok', `Terminal de Consulta de Beneficiario abierta en pantalla (PID ${proc.pid})`);
    return { ok: true, pid: proc.pid };
}

// ─── Despachar cualquier orden recibida de la Nube ───────────────────────────
async function despacharComando(cmd) {
    if (!cmd || !cmd.id) return;
    const ahora = Date.now();
    const prevDespacho = comandosDespachados.get(cmd.id);
    if (prevDespacho && (ahora - prevDespacho) < 120000) {
        return; // Evitar doble lanzamiento si coincide SSE con sondeo
    }
    comandosDespachados.set(cmd.id, ahora);
    if (comandosDespachados.size > 150) {
        for (const [k, ts] of comandosDespachados.entries()) {
            if ((ahora - ts) > 300000) comandosDespachados.delete(k);
        }
    }

    const accion = cmd.accion || 'EJECUTAR_RAM';
    comandoActivo = { id: cmd.id, accion, inicio: ahora };

    try {
        if (accion === 'REGISTRO_PESO_TALLA') {
            log('ok', `⚖️ [LATENCIA 0] ¡Orden de REGISTRO DE PESO Y TALLA (${cmd.payload?.modo || 'masivo'}) recibida!`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando robot de Peso y Talla en PC...');
            lanzarRegistroPesoTalla(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de Peso y Talla abierta en PC.');
        } else if (accion === 'EJECUTAR_RAM') {
            log('ok', `⚡ [LATENCIA 0] ¡Orden RAM recibida! Radicado: ${cmd.radicado || 'TODOS'}`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando robot de RAM en PC...');
            lanzarSincronizacion(cmd.radicado);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de ejecución de RAM abierta en PC.');
        } else if (accion === 'EJECUTAR_FORMACION') {
            log('ok', `🎓 [LATENCIA 0] ¡Orden de FORMACIÓN A FAMILIAS recibida!`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando robot de Formación a Familias en PC...');
            lanzarFormacion(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de Formación a Familias abierta en PC.');
        } else if (accion === 'CAPTURAR_PANTALLAZO_RAM' || (accion === 'CAPTURAR_PANTALLAZO' && cmd.payload?.tipo === 'RAM')) {
            log('ok', `📸 [LATENCIA 0] ¡Orden de CAPTURA DE PANTALLAZO RAM recibida!`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando captura de pantallazo RAM en Cuéntame...');
            lanzarCapturaPantallazoRAM(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de Captura de Pantallazo RAM abierta en PC.');
        } else if (accion === 'CAPTURAR_PANTALLAZO') {
            log('ok', `📸 [LATENCIA 0] ¡Orden de CAPTURA DE PANTALLAZO recibida!`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando captura de pantallazos en Cuéntame...');
            lanzarCapturaPantallazo(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de Captura de Pantallazos abierta en PC.');
        } else if (accion === 'ACTUALIZAR_REPORTES' || accion === 'ACTUALIZAR_BASE_DATOS') {
            log('ok', '📊 [LATENCIA 0] ¡Orden de ACTUALIZACIÓN DE BASE DE DATOS Y REPORTES recibida!');
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando descarga y actualización de reportes en Cuéntame...');
            lanzarActualizacionReportes(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de Reportes y BD abierta en PC.');
        } else if (accion === 'GENERAR_CUENTAS_COBRO' || accion === 'CUENTAS_COBRO') {
            log('ok', '🧾 [LATENCIA 0] ¡Orden de GENERACIÓN DE CUENTAS DE COBRO recibida!');
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando robot de Cuentas de Cobro en PC...');
            lanzarGeneracionCuentasCobro(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de Cuentas de Cobro abierta en PC.');
        } else if (accion === 'EJECUTAR_DESVINCULACION' || accion === 'DESVINCULAR_BENEFICIARIO') {
            const cant = Array.isArray(cmd.payload?.desvinculaciones) ? cmd.payload.desvinculaciones.length : 1;
            const label = cant > 1 ? `Lote de ${cant} niños (${cmd.payload?.jardin || ''})` : `${cmd.payload?.nino || ''} (${cmd.payload?.documento || ''})`;
            log('ok', `❌ [LATENCIA 0] ¡Orden de DESVINCULACIÓN recibida! ${label}`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando robot de desvinculación en PC...');
            lanzarDesvinculacion(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de desvinculación abierta en PC.');
        } else if (accion === 'SINCRONIZAR_BASE_PANTALLAZOS') {
            log('ok', `🔄 [LATENCIA 0] ¡Orden de SINCRONIZACIÓN DE BASE DE PANTALLAZOS recibida!`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Sincronizando pantallazos con Render...');
            lanzarSincronizacionBasePantallazos(cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Sincronizador activo en PC.');
        } else if (accion === 'CONSULTAR_BENEFICIARIO_CUENTAME' || accion === 'CONSULTAR_BENEFICIARIO') {
            log('ok', `🔍 [LATENCIA 0] ¡Orden de CONSULTA DE BENEFICIARIO CUÉNTAME recibida! Doc: ${cmd.payload?.documento || ''}`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando robot de consulta en Cuéntame...');
            lanzarConsultaBeneficiario(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de consulta en Cuéntame abierta en PC.');
        } else if (accion === 'REPORTAR_ERROR_DIGITACION' || accion === 'GENERAR_TICKET_ERRORES') {
            log('ok', `📝 [LATENCIA 0] ¡Orden de REPORTAR ERROR DE DIGITACIÓN recibida! Doc: ${cmd.payload?.numDocBusq || cmd.payload?.pNombreBusq || ''}`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando robot de Ticket de Errores en Cuéntame...');
            lanzarTicketErrores(cmd.payload || {}, cmd.id);
            await marcarComandoEnNube(cmd.id, 'EJECUTANDO', 'Terminal de Reportar Error de Digitación abierta en PC.');
        } else if (accion === 'WHATSAPP_CONECTAR') {
            log('ok', `📱 [WhatsApp] Iniciando vinculación WhatsApp Web...`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Iniciando WhatsApp Web en tu PC...');
            waBridge.iniciar().catch(err => log('err', `WhatsApp iniciar error: ${err.message}`));
            await marcarComandoEnNube(cmd.id, 'COMPLETADO', 'WhatsApp Web iniciado. Espera el QR o la conexión en el Portal.');
        } else if (accion === 'WHATSAPP_SINCRONIZAR') {
            log('ok', `🔄 [WhatsApp] Sincronizando contactos y etiquetas...`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Leyendo contactos y etiquetas de WhatsApp...');
            const rSync = await waBridge.sincronizarContactosYEtiquetas();
            await marcarComandoEnNube(cmd.id, 'COMPLETADO', `Sincronizados ${rSync.contactos} contactos y ${rSync.etiquetas} etiquetas.`);
        } else if (accion === 'WHATSAPP_DESCONECTAR') {
            log('ok', `🔌 [WhatsApp] Cerrando sesión de WhatsApp...`);
            await waBridge.cerrarSesion();
            await marcarComandoEnNube(cmd.id, 'COMPLETADO', 'Sesión de WhatsApp cerrada.');
        } else if (accion === 'WHATSAPP_ENVIAR') {
            log('ok', `💬 [WhatsApp] Enviando mensaje/archivo a ${(cmd.payload?.destinatarios || []).length} destinatario(s)...`);
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Enviando por WhatsApp desde tu PC...');
            const rEnv = await waBridge.enviarMensaje(cmd.payload || {});
            const msgRes = `Enviados: ${rEnv.enviados}` + (rEnv.fallidos.length ? ` | Fallidos: ${rEnv.fallidos.length}` : '');
            await marcarComandoEnNube(cmd.id, rEnv.enviados > 0 ? 'COMPLETADO' : 'ERROR', msgRes);
        } else if (accion === 'ESCANEAR_TICKETS_MIS') {
            log('info', '📬 [Tickets MIS] Escaneando correos nuevos en Gmail (Notificaciones.Mis@icbf.gov.co)...');
            await marcarComandoEnNube(cmd.id, 'EN_PROCESO', 'Escaneando correos nuevos de tickets MIS...');
            const dias = Number(cmd.payload?.dias || 45);
            const max = Number(cmd.payload?.max || 30);
            const nuevos = await ejecutarEscaneoTicketsMISUnico(dias, max);
            const msgRes = nuevos.length > 0
                ? `Se sincronizaron ${nuevos.length} correo(s) nuevo(s) de tickets MIS.`
                : 'Sin correos nuevos (todos los tickets ya estaban escaneados).';
            log('ok', `📬 [Tickets MIS] ${msgRes}`);
            await marcarComandoEnNube(cmd.id, 'COMPLETADO', msgRes);
        } else {
            log('warn', `Acción desconocida recibida: ${accion}`);
        }
    } catch (err) {
        log('err', `Error ejecutando ${accion}: ${err.message}`);
        console.error(err);
        await marcarComandoEnNube(cmd.id, 'ERROR', `Fallo en PC: ${err.message}`).catch(() => {});
    }
}

// ─── Comunicación con la Nube (Render): Tiempo Real (SSE) + Fallback ────────
let streamReq = null;
let reconectarTimeout = null;
let sseConectado = false;
let sseFallosConsecutivos = 0;
let pausaSondeoHasta = 0;

function conectarStreamRender() {
    if (streamReq) {
        try { streamReq.destroy(); } catch(e) {}
        streamReq = null;
    }

    try {
        const streamUrl = new url.URL(`${RENDER_API}/api/admin/agente/stream`);
        log('info', `Conectando canal de eventos en tiempo real (SSE) con Render...`);

        streamReq = https.get(streamUrl, (res) => {
            if (res.statusCode !== 200) {
                sseConectado = false;
                res.resume();
                if (res.statusCode === 429) {
                    const retryAfter = parseInt(res.headers['retry-after'] || '0', 10);
                    const esperaMs = retryAfter > 0
                        ? Math.min(retryAfter * 1000, 120000)
                        : Math.min(30000 * Math.pow(2, sseFallosConsecutivos), 120000);
                    sseFallosConsecutivos++;
                    pausaSondeoHasta = Math.max(pausaSondeoHasta, Date.now() + 45000);
                    log('warn', `Canal SSE limitado temporalmente (HTTP 429). Reintentando en ${Math.round(esperaMs / 1000)}s...`);
                    programarReconexion(esperaMs);
                } else {
                    const esperaMs = Math.min(10000 * Math.pow(1.5, sseFallosConsecutivos), 30000);
                    sseFallosConsecutivos++;
                    log('warn', `Canal SSE no disponible (HTTP ${res.statusCode}). Reintentando en ${Math.round(esperaMs / 1000)}s...`);
                    programarReconexion(esperaMs);
                }
                return;
            }

            sseConectado = true;
            sseFallosConsecutivos = 0;
            log('ok', `⚡ Conexión en TIEMPO REAL establecida con Render (Latencia Cero).`);

            let buffer = '';
            res.on('data', (chunk) => {
                buffer += chunk.toString();
                const lineas = buffer.split('\n\n');
                buffer = lineas.pop(); // guardar fragmento incompleto

                for (const bloque of lineas) {
                    if (!bloque.trim()) continue;
                    procesarBloqueSSE(bloque);
                }
            });

            res.on('end', () => {
                sseConectado = false;
                log('warn', `Canal SSE cerrado por el servidor. Reconectando en 8s...`);
                programarReconexion(8000);
            });

            res.on('error', (err) => {
                sseConectado = false;
                log('warn', `Error en canal SSE: ${err.message}. Reconectando...`);
                programarReconexion(10000);
            });
        });

        streamReq.on('error', (err) => {
            sseConectado = false;
            log('warn', `Fallo de conexión SSE (${err.message}). Activo fallback de consulta periódica.`);
            programarReconexion(12000);
        });

        streamReq.setTimeout(45000, () => {
            sseConectado = false;
            log('warn', `Timeout en canal SSE sin datos. Reiniciando stream...`);
            if (streamReq) streamReq.destroy();
        });

    } catch(e) {
        sseConectado = false;
        log('err', `Error iniciando stream SSE: ${e.message}`);
        programarReconexion(15000);
    }
}

function programarReconexion(delayMs = 10000) {
    if (reconectarTimeout) clearTimeout(reconectarTimeout);
    reconectarTimeout = setTimeout(conectarStreamRender, delayMs);
}

async function procesarBloqueSSE(bloque) {
    const lineas = bloque.split('\n');
    let evento = 'message';
    let dataStr = '';

    for (const l of lineas) {
        if (l.startsWith('event:')) evento = l.substring(6).trim();
        else if (l.startsWith('data:')) dataStr = l.substring(5).trim();
    }

    if (evento === 'ping') return;

    if (evento === 'comando' && dataStr) {
        try {
            const cmd = JSON.parse(dataStr);
            if (cmd && cmd.id) {
                await despacharComando(cmd);
            }
        } catch(e) {
            log('err', `Error procesando comando SSE: ${e.message}`);
        }
    }
}

async function consultarComandosEnNube() {
    if (revisandoComandos || Date.now() < pausaSondeoHasta) return;
    revisandoComandos = true;

    try {
        const urlStr = `${RENDER_API}/api/admin/agente/comandos-pendientes`;
        const data = await new Promise((resolve, reject) => {
            const req = https.get(urlStr, { timeout: 8000 }, (res) => {
                if (res.statusCode === 429) {
                    res.resume();
                    const retryAfter = parseInt(res.headers['retry-after'] || '0', 10);
                    pausaSondeoHasta = Date.now() + (retryAfter > 0 ? retryAfter * 1000 : 45000);
                    return resolve(null);
                }
                let body = '';
                res.on('data', chunk => body += chunk);
                res.on('end', () => {
                    try { resolve(JSON.parse(body)); } catch(e) { resolve(null); }
                });
            });
            req.on('error', reject);
            req.on('timeout', () => { req.abort(); reject(new Error('Timeout')); });
        });

        if (data && data.comandos && data.comandos.length > 0) {
            for (const cmd of data.comandos) {
                await despacharComando(cmd);
            }
        }
    } catch(e) {
        log('warn', `Error de sondeo de comandos: ${e.message}`);
    } finally {
        revisandoComandos = false;
    }
}

async function marcarComandoEnNube(id, estado, mensaje) {
    if (['COMPLETADO', 'FALLIDO', 'ERROR', 'INTERRUMPIDO', 'CANCELADO', 'OMITIDO', 'SINCRONIZADO'].includes(estado)) {
        if (comandoActivo && comandoActivo.id === id) {
            comandoActivo = null;
        }
    }
    try {
        const postData = JSON.stringify({ id, estado, mensaje });
        await new Promise((resolve) => {
            const u = new url.URL(`${RENDER_API}/api/admin/agente/marcar-comando`);
            const req = https.request(u, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Content-Length': Buffer.byteLength(postData)
                },
                timeout: 5000
            }, (res) => {
                res.on('data', () => {});
                res.on('end', resolve);
            });
            req.on('error', () => resolve());
            req.on('timeout', () => { req.abort(); resolve(); });
            req.write(postData);
            req.end();
        });
    } catch(e) {}
}

async function limpiarAlCerrar(motivo) {
    if (comandoActivo && comandoActivo.id) {
        const idCmd = comandoActivo.id;
        comandoActivo = null;
        log('warn', `⚠️ Cerrando puente local. Marcando comando activo ${idCmd} como FALLIDO...`);
        try {
            await marcarComandoEnNube(idCmd, 'FALLIDO', `Robot/Agente cerrado en el PC (${motivo}).`);
        } catch(e) {}
    }
}

process.on('SIGINT', async () => {
    console.log(c.amarillo('\n\n🛑 Has presionado Ctrl+C. Deteniendo Agente Local...'));
    await limpiarAlCerrar('Ctrl+C del usuario');
    process.exit(0);
});

process.on('SIGTERM', async () => {
    await limpiarAlCerrar('Proceso terminado');
    process.exit(0);
});

// ─── Servidor HTTP Local (127.0.0.1:3939) ────────────────────────────────────
const server = http.createServer((req, res) => {
    const parsed = url.parse(req.url, true);
    const ruta = parsed.pathname;
    const query = parsed.query;

    // CORS preflight
    if (req.method === 'OPTIONS') {
        res.writeHead(204, {
            'Access-Control-Allow-Origin':         '*',
            'Access-Control-Allow-Methods':        'GET, POST, OPTIONS',
            'Access-Control-Allow-Headers':        'Content-Type',
            'Access-Control-Allow-Private-Network': 'true',
        });
        return res.end();
    }

    log('info', `${req.method} ${req.url}`);

    // ── GET /api/ping ──
    if (ruta === '/api/ping' && req.method === 'GET') {
        return responderJSON(res, 200, {
            ok: true,
            version: '2.0.0',
            agente: 'local-bridge-cuentame',
            mensaje: '🤖 Agente Local activo y listo para ejecutar RAMs.',
            timestamp: new Date().toISOString(),
        });
    }

    // ── POST / GET /api/marcar-comando ──
    if (ruta === '/api/marcar-comando') {
        if (req.method === 'POST') {
            let data = '';
            req.on('data', chunk => data += chunk);
            req.on('end', async () => {
                try {
                    const parsed = JSON.parse(data || '{}');
                    if (parsed.id) {
                        await marcarComandoEnNube(parsed.id, parsed.estado || 'COMPLETADO', parsed.mensaje || '');
                        log('ok', `Comando ${parsed.id} reportado como ${parsed.estado} a la Nube.`);
                    }
                    return responderJSON(res, 200, { ok: true });
                } catch(e) {
                    return responderJSON(res, 500, { ok: false, error: e.message });
                }
            });
            return;
        } else {
            if (query.id) {
                marcarComandoEnNube(query.id, query.estado || 'COMPLETADO', query.mensaje || '');
                log('ok', `Comando ${query.id} reportado como ${query.estado} a la Nube.`);
            }
            return responderJSON(res, 200, { ok: true });
        }
    }

    // ── GET /api/ejecutar-ram ──
    if (ruta === '/api/ejecutar-ram' && req.method === 'GET') {
        const radicado = query.radicado || null;
        const resultado = lanzarSincronizacion(radicado);

        return responderJSON(res, 200, {
            ok: true,
            mensaje: `✅ Robot de sincronización iniciado. Revisa la nueva terminal que se abrió en tu computador.`,
            radicado: radicado || 'TODOS_LOS_PENDIENTES',
            pid: resultado.pid,
        });
    }

    // ── GET / POST /api/ejecutar-formacion ──
    if (ruta === '/api/ejecutar-formacion' || ruta === '/api/formacion-familias') {
        const cmdId = 'local_' + Date.now();
        const resultado = lanzarFormacion(query, cmdId);
        return responderJSON(res, 200, {
            ok: true,
            mensaje: '🎓 Robot de Formación a Familias iniciado en terminal local.',
            pid: resultado.pid
        });
    }

        // ── GET / POST /api/desvincular-beneficiario ──
    if (ruta === '/api/desvincular-beneficiario' || ruta === '/api/ejecutar-desvinculacion') {
        const cmdId = 'local_' + Date.now();
        const resultado = lanzarDesvinculacion(query, cmdId);
        return responderJSON(res, 200, {
            ok: true,
            mensaje: '❌ Robot de desvinculación iniciado en terminal local.',
            pid: resultado.pid
        });
    }

    // ── GET / POST /api/consultar-beneficiario ──
    if (ruta === '/api/consultar-beneficiario') {
        if (req.method === 'POST') {
            let body = '';
            req.on('data', chunk => body += chunk);
            req.on('end', () => {
                try {
                    const payload = JSON.parse(body || '{}');
                    const cmdId = payload.comandoId || payload.id || ('DIR_CONSULTA_' + Date.now());
                    comandosDespachados.set(cmdId, Date.now());
                    const resultado = lanzarConsultaBeneficiario(payload, cmdId);
                    return responderJSON(res, 200, {
                        ok: true,
                        directa: true,
                        cmdId,
                        mensaje: '🔍 Consulta de beneficiario iniciada directamente en Agente Local.',
                        pid: resultado.pid
                    });
                } catch(e) {
                    return responderJSON(res, 400, { ok: false, error: e.message });
                }
            });
            return;
        } else {
            const cmdId = query.comandoId || query.id || ('DIR_CONSULTA_' + Date.now());
            comandosDespachados.set(cmdId, Date.now());
            const resultado = lanzarConsultaBeneficiario(query, cmdId);
            return responderJSON(res, 200, {
                ok: true,
                directa: true,
                cmdId,
                mensaje: '🔍 Consulta de beneficiario iniciada directamente en Agente Local.',
                pid: resultado.pid
            });
        }
    }

    // ── GET /api/capturar-pantallazo ──
    if (ruta === '/api/capturar-pantallazo' && req.method === 'GET') {
        const resultado = lanzarCapturaPantallazo(query);
        return responderJSON(res, 200, {
            ok: true,
            mensaje: '📸 Robot de captura de pantallazos iniciado en terminal local.',
            pid: resultado.pid
        });
    }

    // ── GET /api/capturar-pantallazo-ram ──
    if (ruta === '/api/capturar-pantallazo-ram' && req.method === 'GET') {
        const resultado = lanzarCapturaPantallazoRAM(query);
        return responderJSON(res, 200, {
            ok: true,
            mensaje: '📸 Robot de captura de pantallazo RAM iniciado en terminal local.',
            pid: resultado.pid
        });
    }

    // ── GET /api/sincronizar-pantallazos ──
    if (ruta === '/api/sincronizar-pantallazos' && req.method === 'GET') {
        const resultado = lanzarSincronizacionBasePantallazos();
        return responderJSON(res, 200, {
            ok: true,
            mensaje: '🔄 Sincronizador de base de pantallazos iniciado en terminal local.',
            pid: resultado.pid
        });
    }

    // ── GET /api/estado ──
    if (ruta === '/api/estado' && req.method === 'GET') {
        const activo = procesoActivo && procesoActivo.exitCode === null;
        return responderJSON(res, 200, {
            ok: true,
            en_ejecucion: activo,
            pid: procesoActivo ? procesoActivo.pid : null,
        });
    }

    return responderJSON(res, 404, { ok: false, error: `Ruta no encontrada: ${ruta}` });
});

server.on('error', (err) => {
    if (err.code === 'EADDRINUSE') {
        console.error(c.rojo(`\n❌ El puerto ${PUERTO} ya está en uso. ¿Ya tienes el Agente Local corriendo?\n`));
    } else {
        console.error(c.rojo(`\n❌ Error del servidor: ${err.message}\n`));
    }
    process.exit(1);
});

server.listen(PUERTO, HOST, () => {
    console.clear();
    console.log(c.cyan(`
  ╔══════════════════════════════════════════════════════╗
  ║   🤖  AGENTE LOCAL CUÉNTAME — Portal Bridge v2.0    ║
  ╚══════════════════════════════════════════════════════╝`));
    console.log(c.verde(`\n  ✅ Servidor local escuchando en: http://${HOST}:${PUERTO}`));
    console.log(c.verde(`  ☁️  Conectado con el Portal Web (Render): Escuchando órdenes desde celulares y web...`));
    console.log(c.amarillo(`\n  Endpoints locales:`));
    console.log(c.gris(`     GET http://${HOST}:${PUERTO}/api/ping            → Verificar estado`));
    console.log(c.gris(`     GET http://${HOST}:${PUERTO}/api/ejecutar-ram    → Lanzar sincronización`));
    console.log(c.gris(`     GET http://${HOST}:${PUERTO}/api/estado          → Estado del proceso\n`));
    console.log(c.cyan(`  📱 Puedes enviar la orden "⚡ Ejecutar" desde tu celular o desde el PC.`));
    console.log(c.gris(`\n  Presiona Ctrl+C para detener el agente.\n`));
    console.log(c.gris(`  ─────────────────────────────────────────────────────────`));
    console.log(c.gris(`  Log de actividad en vivo:\n`));

    // 1. Iniciar conexión SSE en TIEMPO REAL con Render (Latencia Cero)
    conectarStreamRender();

    // 2. Consulta periódica adaptativa (25s si SSE está activo, 10s si SSE está caído) para evitar HTTP 429
    const programarSondeo = () => {
        setTimeout(async () => {
            await consultarComandosEnNube();
            programarSondeo();
        }, sseConectado ? 25000 : 10000);
    };
    programarSondeo();
    // Y una primera consulta inmediata de respaldo
    consultarComandosEnNube();

    // 3. Si ya existe sesión previa de WhatsApp (.wwebjs_auth), reconectar automáticamente en segundo plano
    if (fs.existsSync(path.join(ROOT, '.wwebjs_auth'))) {
        setTimeout(() => {
            log('info', '💬 Reconectando sesión guardada de WhatsApp Web...');
            waBridge.iniciar().catch(() => {});
        }, 2000);
    }

    // Respaldo y restauración automática de apodos y auto-respuesta WhatsApp (Render efímero)
    const waBackupPath = path.join(ROOT, 'logs', 'wa_config_backup.json');
    const sincronizarBackupWA = async () => {
        try {
            const [rEst, rAr] = await Promise.all([
                waBridge.getJsonRender('/api/admin/whatsapp/estado'),
                waBridge.getJsonRender('/api/admin/whatsapp/autorespuesta')
            ]);
            let localBk = { apodos: {}, autorespuesta: null };
            try { if (fs.existsSync(waBackupPath)) localBk = JSON.parse(fs.readFileSync(waBackupPath, 'utf8')) || localBk; } catch (e) {}

            if (rEst && rEst.success && Array.isArray(rEst.madresEmparejadas)) {
                const remApodos = {};
                rEst.madresEmparejadas.forEach(m => { if (m.apodo) remApodos[m.cedula] = m.apodo; });
                if (Object.keys(remApodos).length > 0) {
                    localBk.apodos = { ...localBk.apodos, ...remApodos };
                } else if (Object.keys(localBk.apodos || {}).length > 0) {
                    await waBridge.postRender('/api/admin/whatsapp/restaurar-apodos', { apodos: localBk.apodos });
                    log('ok', `♻️ [WhatsApp] Apodos restaurados automáticamente (${Object.keys(localBk.apodos).length}).`);
                }
            }
            if (rAr && rAr.success && rAr.config) {
                if (rAr.config.actualizado) {
                    localBk.autorespuesta = rAr.config;
                } else if (localBk.autorespuesta && localBk.autorespuesta.actualizado) {
                    await waBridge.postRender('/api/admin/whatsapp/autorespuesta', localBk.autorespuesta);
                    log('ok', '♻️ [WhatsApp] Configuración de auto-respuesta restaurada automáticamente.');
                }
            }
            fs.writeFileSync(waBackupPath, JSON.stringify(localBk, null, 2), 'utf8');
        } catch (e) {}
    };
    setTimeout(sincronizarBackupWA, 5000);
    setInterval(sincronizarBackupWA, 60000);

    // Escaneo único de Tickets MIS al iniciar el agente (sin bucle continuo), ignorando UIDs ya procesados
    const ticketsMisCachePath = path.join(__dirname, '..', 'tickets_mis_escaneados.json');
    global.ejecutarEscaneoTicketsMISUnico = async (dias = 45, max = 30) => {
        if (!process.env.GMAIL_USER || !process.env.GMAIL_APP_PASSWORD) return [];
        let uidsEscaneados = [];
        try {
            if (fs.existsSync(ticketsMisCachePath)) {
                const raw = JSON.parse(fs.readFileSync(ticketsMisCachePath, 'utf8'));
                if (Array.isArray(raw?.uids)) uidsEscaneados = raw.uids.map(Number);
            }
        } catch (_) {}

        const nuevos = await escanearTicketsMIS(process.env.GMAIL_USER, process.env.GMAIL_APP_PASSWORD, {
            dias,
            max,
            uidsIgnorar: uidsEscaneados
        });

        if (nuevos.length > 0) {
            await waBridge.postRender('/api/admin/tickets-mis/sync', { tickets: nuevos });
            const setUids = new Set(uidsEscaneados);
            nuevos.forEach(t => { if (t.uid) setUids.add(Number(t.uid)); });
            try {
                fs.writeFileSync(ticketsMisCachePath, JSON.stringify({
                    actualizado: new Date().toISOString(),
                    uids: Array.from(setUids).slice(-500)
                }, null, 2), 'utf8');
            } catch (_) {}
        }
        return nuevos;
    };

    setTimeout(async () => {
        try {
            const nuevos = await global.ejecutarEscaneoTicketsMISUnico(45, 30);
            if (nuevos.length > 0) {
                log('ok', `📬 [Inicio MIS] ${nuevos.length} ticket(s) nuevo(s) sincronizados desde Gmail.`);
            } else {
                log('info', '📬 [Inicio MIS] Sin tickets nuevos en Gmail (ya escaneados previamente).');
            }
        } catch (e) {
            // Silencioso si falla IMAP al iniciar
        }
    }, 15000);
});
