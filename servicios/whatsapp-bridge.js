const fs = require('fs');
const path = require('path');
const http = require('http');
const https = require('https');
const url = require('url');
const QRCode = require('qrcode');
const { Client, LocalAuth, MessageMedia } = require('whatsapp-web.js');

const ROOT = path.join(__dirname, '..');

function resolverExecutableChrome() {
    const candidatos = [
        'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
        'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
        'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
        'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe'
    ];
    for (const p of candidatos) {
        if (fs.existsSync(p)) return p;
    }
    return undefined;
}

class WhatsAppBridge {
    constructor(renderApiUrl, logger = console.log) {
        this.renderApi = (renderApiUrl || 'https://portal-cuentame.onrender.com').replace(/\/+$/, '');
        this.log = logger;
        this.client = null;
        this.estado = 'DESCONECTADO';
        this.qrDataUrl = null;
        this.info = null;
        this.etiquetas = [];
        this.contactos = [];
        this.inicializando = false;
        this._cacheAutoResp = { ts: 0, cfg: null };
        this._cacheMadres = { ts: 0, lista: [] };
        this._ultimoAutoReply = new Map();
    }

    getJsonRender(rutaApi) {
        return new Promise((resolve) => {
            try {
                const u = new url.URL(`${this.renderApi}${rutaApi}`);
                const mod = u.protocol === 'https:' ? https : http;
                const req = mod.get(u, { timeout: 12000 }, (res) => {
                    let raw = '';
                    res.on('data', d => raw += d);
                    res.on('end', () => {
                        try { resolve(JSON.parse(raw)); } catch (e) { resolve(null); }
                    });
                });
                req.on('error', () => resolve(null));
                req.on('timeout', () => { req.destroy(); resolve(null); });
            } catch (e) {
                resolve(null);
            }
        });
    }

    async obtenerConfigAutoRespuesta() {
        if (Date.now() - this._cacheAutoResp.ts < 30000 && this._cacheAutoResp.cfg) {
            return this._cacheAutoResp.cfg;
        }
        const r = await this.getJsonRender('/api/admin/whatsapp/autorespuesta');
        if (r && r.success && r.config) {
            this._cacheAutoResp = { ts: Date.now(), cfg: r.config };
            return r.config;
        }
        return this._cacheAutoResp.cfg || { habilitado: false };
    }

    async obtenerMadresEmparejadas() {
        if (Date.now() - this._cacheMadres.ts < 60000 && this._cacheMadres.lista.length > 0) {
            return this._cacheMadres.lista;
        }
        const r = await this.getJsonRender('/api/admin/whatsapp/estado');
        if (r && r.success && Array.isArray(r.madresEmparejadas)) {
            this._cacheMadres = { ts: Date.now(), lista: r.madresEmparejadas };
            return r.madresEmparejadas;
        }
        return this._cacheMadres.lista || [];
    }

    async transcribirAudioGemini(base64Data, mimeType, apiKey) {
        if (!base64Data || !apiKey) return '';
        try {
            const resp = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${encodeURIComponent(apiKey)}`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    contents: [{
                        parts: [
                            { text: 'Transcribe exactamente esta nota de voz en español. Devuelve solo la transcripción literal sin comentarios.' },
                            { inline_data: { mime_type: (mimeType || 'audio/ogg').split(';')[0], data: base64Data } }
                        ]
                    }]
                })
            });
            const j = await resp.json();
            return String(j?.candidates?.[0]?.content?.parts?.[0]?.text || '').trim();
        } catch (e) {
            return '';
        }
    }

    async manejarMensajeEntrante(msg) {
        try {
            if (!msg || msg.fromMe || msg.isStatus) return;
            const from = String(msg.from || '');
            if (!from || from.endsWith('@g.us') || from === 'status@broadcast') return;

            let telRaw = from.replace(/@.*/, '').replace(/\D/g, '');
            if (from.endsWith('@lid') || telRaw.length < 10) {
                try {
                    const contact = await msg.getContact();
                    if (contact && contact.number) {
                        telRaw = String(contact.number).replace(/\D/g, '');
                    }
                } catch (e) {}
            }
            const ult10 = telRaw.slice(-10);

            const [cfg, madres] = await Promise.all([
                this.obtenerConfigAutoRespuesta(),
                this.obtenerMadresEmparejadas()
            ]);

            const madre = madres.find(m => {
                const m10 = String(m.telefono || '').replace(/\D/g, '').slice(-10);
                return (m.chatId && m.chatId === from) || (ult10 && m10 && ult10 === m10);
            }) || null;

            if (cfg.soloMadres !== false && !madre) return;

            const esAudio = Boolean(msg.hasMedia && (msg.type === 'ptt' || msg.type === 'audio'));
            let transcripcion = '';
            if (esAudio) {
                this.log(`🎤 [WhatsApp] Nota de voz recibida de ${madre ? `${madre.nombre} (${madre.jardin})` : telRaw}`);
                if (cfg.transcribirAudio && cfg.geminiApiKey) {
                    try {
                        const media = await msg.downloadMedia();
                        if (media && media.data) {
                            transcripcion = await this.transcribirAudioGemini(media.data, media.mimetype, cfg.geminiApiKey);
                            if (transcripcion) this.log(`📝 [Audio Transcrito]: "${transcripcion}"`);
                        }
                    } catch (e) {}
                }
            } else {
                this.log(`📩 [WhatsApp] Mensaje de ${madre ? `${madre.nombre} (${madre.jardin})` : telRaw}: ${(msg.body || '').slice(0, 80)}`);
            }

            // Verificar horario de oficina (hora local del PC en Colombia)
            const ahora = new Date();
            const dia = ahora.getDay(); // 0=Dom .. 6=Sab
            const diasLab = Array.isArray(cfg.diasLaborales) ? cfg.diasLaborales : [1, 2, 3, 4, 5];
            const minActual = ahora.getHours() * 60 + ahora.getMinutes();
            const parseMin = (hhmm, def) => {
                const m = String(hhmm || '').match(/^(\d{1,2}):(\d{2})$/);
                return m ? (parseInt(m[1], 10) * 60 + parseInt(m[2], 10)) : def;
            };
            const minIni = parseMin(cfg.horaInicio, 8 * 60);
            const minFin = parseMin(cfg.horaFin, 17 * 60);
            const enHorario = diasLab.includes(dia) && minActual >= minIni && minActual <= minFin;

            let autoRespondido = false;
            if (cfg.habilitado) {
                const cooldownMs = Math.max(1, Number(cfg.cooldownMinutos || 60)) * 60000;
                const prevTs = this._ultimoAutoReply.get(from) || 0;
                if (Date.now() - prevTs >= cooldownMs) {
                    let plantilla = '';
                    if (!enHorario) {
                        if (cfg.habilitarFueraHorario !== false) plantilla = cfg.mensajeFueraHorario || '';
                    } else if (esAudio) {
                        if (cfg.habilitarAudio !== false && cfg.mensajeAudio) plantilla = cfg.mensajeAudio;
                        else if (cfg.habilitarEnHorario !== false) plantilla = cfg.mensajeEnHorario || '';
                    } else {
                        if (cfg.habilitarEnHorario !== false) plantilla = cfg.mensajeEnHorario || '';
                    }

                    if (plantilla.trim()) {
                        const primerNom = (s) => {
                            const w = String(s || '').trim().split(/\s+/)[0] || '';
                            return w ? (w[0].toUpperCase() + w.slice(1).toLowerCase()) : '';
                        };
                        const nomCompleto = madre ? madre.nombre : (msg._data?.notifyName || telRaw);
                        const nomCorto = (madre && madre.apodo) ? madre.apodo : primerNom(nomCompleto);
                        const textoFinal = plantilla
                            .replace(/\/nombrecompleto\b/gi, nomCompleto || '')
                            .replace(/\/nombre\b/gi, nomCorto || '')
                            .replace(/\/jardin\b/gi, madre?.jardin || '')
                            .replace(/\/asociacion\b/gi, madre?.asociacion || '')
                            .replace(/\/transcripcion\b/gi, transcripcion || '');

                        await this.client.sendMessage(from, textoFinal);
                        this._ultimoAutoReply.set(from, Date.now());
                        autoRespondido = true;
                        this.log(`🤖 [Auto-Respuesta ${enHorario ? 'En Horario' : 'Fuera de Oficina'}] enviada a ${nomCorto || telRaw}`);
                    }
                }
            }

            await this.postRender('/api/admin/whatsapp/mensaje-entrante', {
                telefono: telRaw,
                madre: madre ? madre.nombre : '',
                jardin: madre ? madre.jardin : '',
                asociacion: madre ? madre.asociacion : '',
                tipo: esAudio ? 'audio' : (msg.type || 'chat'),
                texto: esAudio ? '🎤 Nota de voz' : String(msg.body || '').slice(0, 300),
                transcripcion,
                autoRespondido,
                enHorario
            });
        } catch (e) {
            this.log('⚠️ [WhatsApp] Error procesando mensaje entrante:', e.message);
        }
    }

    postRender(rutaApi, payloadObj) {
        return new Promise((resolve) => {
            try {
                const u = new url.URL(`${this.renderApi}${rutaApi}`);
                const body = JSON.stringify(payloadObj);
                const mod = u.protocol === 'https:' ? https : http;
                const req = mod.request(u, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'Content-Length': Buffer.byteLength(body)
                    },
                    timeout: 15000
                }, (res) => {
                    res.on('data', () => {});
                    res.on('end', () => resolve(true));
                });
                req.on('error', () => resolve(false));
                req.on('timeout', () => { req.destroy(); resolve(false); });
                req.write(body);
                req.end();
            } catch (e) {
                resolve(false);
            }
        });
    }

    descargarBufferRender(rutaRelativa) {
        return new Promise((resolve, reject) => {
            try {
                const fullUrl = rutaRelativa.startsWith('http') ? rutaRelativa : `${this.renderApi}${rutaRelativa}`;
                const u = new url.URL(fullUrl);
                const mod = u.protocol === 'https:' ? https : http;
                const req = mod.get(u, { timeout: 25000 }, (res) => {
                    if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location) {
                        return this.descargarBufferRender(res.headers.location).then(resolve).catch(reject);
                    }
                    if (res.statusCode !== 200) {
                        return reject(new Error(`El archivo solicitado no está disponible en el servidor (HTTP ${res.statusCode}).`));
                    }
                    const chunks = [];
                    res.on('data', d => chunks.push(d));
                    res.on('end', () => {
                        const buf = Buffer.concat(chunks);
                        const cd = res.headers['content-disposition'] || '';
                        let filename = '';
                        const m = cd.match(/filename="?([^";]+)"?/i);
                        if (m) filename = m[1];
                        const mime = (res.headers['content-type'] || 'application/octet-stream').split(';')[0].trim();
                        resolve({ buffer: buf, mime, filename });
                    });
                });
                req.on('error', reject);
                req.on('timeout', () => { req.destroy(); reject(new Error('Timeout descargando archivo del portal')); });
            } catch (e) {
                reject(e);
            }
        });
    }

    async publicarEstado(extra = {}) {
        await this.postRender('/api/admin/whatsapp/estado-agente', {
            estado: this.estado,
            qrDataUrl: this.qrDataUrl,
            telefonoConectado: this.info?.telefono || '',
            nombreConectado: this.info?.nombre || '',
            etiquetas: this.etiquetas,
            contactos: this.contactos,
            ultimaSincronizacion: new Date().toISOString(),
            ...extra
        });
    }

    async iniciar() {
        if (this.inicializando && (Date.now() - (this._inicioTs || 0) < 60000)) return;
        if (this.client && this.estado === 'CONECTADO') {
            await this.sincronizarContactosYEtiquetas();
            return;
        }

        this.inicializando = true;
        this._inicioTs = Date.now();
        if (this._authWatchdog) { clearTimeout(this._authWatchdog); this._authWatchdog = null; }
        this.estado = 'INICIANDO';
        this.qrDataUrl = null;
        await this.publicarEstado({ mensaje: 'Iniciando navegador de WhatsApp Web en tu PC...' });

        if (this.client) {
            try { await this.client.destroy(); } catch (e) {}
            this.client = null;
        }

        const executablePath = resolverExecutableChrome();
        this.client = new Client({
            authStrategy: new LocalAuth({ dataPath: path.join(ROOT, '.wwebjs_auth') }),
            puppeteer: {
                headless: true,
                executablePath,
                args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage', '--disable-gpu']
            }
        });

        this.client.on('qr', async (qr) => {
            try {
                this.estado = 'ESPERANDO_QR';
                this.qrDataUrl = await QRCode.toDataURL(qr, { width: 320, margin: 2 });
                this.log('📱 [WhatsApp] Código QR generado. Escanéalo desde el Portal Web.');
                await this.publicarEstado({ mensaje: 'Escanea este código QR con tu WhatsApp Business.' });
            } catch (e) {
                this.log('❌ [WhatsApp] Error generando imagen QR:', e.message);
            }
        });

        this.client.on('authenticated', async () => {
            this.qrDataUrl = null;
            this.estado = 'AUTENTICADO';
            this.log('🔐 [WhatsApp] Sesión autenticada correctamente.');
            await this.publicarEstado({ mensaje: 'Sesión autenticada. Cargando contactos y etiquetas...' });

            if (this._authWatchdog) clearTimeout(this._authWatchdog);
            this._authWatchdog = setTimeout(async () => {
                if (this.estado === 'CONECTADO' || !this.client) return;
                try {
                    const st = await Promise.race([
                        this.client.getState().catch(() => null),
                        new Promise(r => setTimeout(() => r(null), 5000))
                    ]);
                    this.log(`⏳ [WhatsApp] Watchdog post-auth (getState=${st || 'N/A'})...`);
                    if (st === 'CONNECTED' || this.client.info?.wid?.user) {
                        this.inicializando = false;
                        this.estado = 'CONECTADO';
                        const wid = this.client.info?.wid || {};
                        this.info = {
                            telefono: wid.user || '',
                            nombre: this.client.info?.pushname || 'WhatsApp Business'
                        };
                        this.log(`✅ [WhatsApp] Conectado vía watchdog como ${this.info.nombre} (${this.info.telefono}).`);
                        await this.publicarEstado({ mensaje: 'WhatsApp conectado. Sincronizando contactos...' });
                        await this.sincronizarContactosYEtiquetas().catch(() => {});
                    } else {
                        this.log('🔄 [WhatsApp] Reintentando conexión tras espera prolongada...');
                        this.inicializando = false;
                        await this.iniciar();
                    }
                } catch (eWd) {}
            }, 30000);
        });

        this.client.on('ready', async () => {
            if (this._authWatchdog) { clearTimeout(this._authWatchdog); this._authWatchdog = null; }
            this.inicializando = false;
            this.qrDataUrl = null;
            this.estado = 'CONECTADO';
            const wid = this.client.info?.wid || {};
            this.info = {
                telefono: wid.user || '',
                nombre: this.client.info?.pushname || 'WhatsApp Business'
            };
            this.log(`✅ [WhatsApp] Conectado como ${this.info.nombre} (${this.info.telefono}).`);
            await this.publicarEstado({ mensaje: 'WhatsApp conectado. Sincronizando contactos...' });
            await this.sincronizarContactosYEtiquetas().catch(errSync => {
                this.log('⚠️ [WhatsApp] Error parcial sincronizando contactos/etiquetas:', errSync.message);
            });
        });

        this.client.on('auth_failure', async (msg) => {
            this.inicializando = false;
            this.estado = 'ERROR';
            this.qrDataUrl = null;
            this.log('❌ [WhatsApp] Fallo de autenticación:', msg);
            await this.publicarEstado({ mensaje: 'Fallo de autenticación. Genera un nuevo QR.' });
        });

        this.client.on('disconnected', async (reason) => {
            this.inicializando = false;
            this.estado = 'DESCONECTADO';
            this.qrDataUrl = null;
            this.info = null;
            this.log('🔌 [WhatsApp] Desconectado:', reason);
            await this.publicarEstado({ mensaje: `Desconectado (${reason || 'sesión cerrada'}).` });
        });

        this.client.on('message', (msg) => {
            this.manejarMensajeEntrante(msg);
        });

        try {
            await this.client.initialize();
        } catch (e) {
            this.inicializando = false;
            this.estado = 'ERROR';
            this.log('❌ [WhatsApp] Error al inicializar:', e.message);
            await this.publicarEstado({ mensaje: `Error iniciando WhatsApp Web: ${e.message}` });
        }
    }

    async sincronizarContactosYEtiquetas() {
        if (!this.client || this.estado !== 'CONECTADO') {
            throw new Error('WhatsApp no está conectado aún.');
        }

        // 1. Contactos (con timeout de seguridad de 20s)
        const rawContacts = await Promise.race([
            this.client.getContacts().catch(() => []),
            new Promise(r => setTimeout(() => r([]), 20000))
        ]);
        const contactosMap = new Map();
        for (const c of rawContacts) {
            if (!c || c.isGroup || !c.id || !c.id._serialized) continue;
            const chatId = c.id._serialized;
            // Excluir @lid (IDs internos de 14-15 dígitos que no son números de teléfono)
            if (!chatId.endsWith('@c.us')) continue;
            const num = String(c.number || chatId.split('@')[0] || '').replace(/\D/g, '');
            if (!num || num.length < 7 || num.length > 13) continue;
            const nombre = String(c.name || c.pushname || c.shortName || num).trim();
            if (!contactosMap.has(chatId)) {
                contactosMap.set(chatId, {
                    chatId,
                    nombre,
                    telefono: num,
                    esContacto: Boolean(c.isMyContact)
                });
            }
        }
        this.contactos = Array.from(contactosMap.values())
            .sort((a, b) => (Number(b.esContacto) - Number(a.esContacto)) || a.nombre.localeCompare(b.nombre, 'es', { sensitivity: 'base' }))
            .slice(0, 4000);

        // 2. Etiquetas de WhatsApp Business (si la cuenta es WA Business)
        const etiquetasList = [];
        try {
            if (typeof this.client.getLabels === 'function') {
                const labels = await Promise.race([
                    this.client.getLabels().catch(() => []),
                    new Promise(r => setTimeout(() => r([]), 15000))
                ]);
                for (const lbl of labels || []) {
                    let chatsEnEtiqueta = [];
                    try {
                        const chats = await lbl.getChats();
                        for (const ch of chats || []) {
                            const cid = ch.id?._serialized || '';
                            if (!cid || ch.isGroup) continue;
                            const tel = String(cid.split('@')[0] || '').replace(/\D/g, '');
                            chatsEnEtiqueta.push({
                                chatId: cid,
                                nombre: String(ch.name || tel).trim(),
                                telefono: tel
                            });
                        }
                    } catch (eCh) {}
                    etiquetasList.push({
                        id: lbl.id,
                        nombre: lbl.name,
                        color: lbl.hexColor || '#16a34a',
                        totalChats: chatsEnEtiqueta.length,
                        chats: chatsEnEtiqueta
                    });
                }
            }
        } catch (eLbl) {
            this.log('⚠️ [WhatsApp] No se pudieron leer etiquetas (solo disponible en WhatsApp Business):', eLbl.message);
        }
        this.etiquetas = etiquetasList;

        this.log(`🔄 [WhatsApp] Sincronizados ${this.contactos.length} contacto(s) y ${this.etiquetas.length} etiqueta(s).`);
        await this.publicarEstado({
            mensaje: `Conectado y sincronizado: ${this.contactos.length} contactos, ${this.etiquetas.length} etiquetas.`
        });
        return { contactos: this.contactos.length, etiquetas: this.etiquetas.length };
    }

    normalizarChatId(destino) {
        if (destino.chatId && destino.chatId.includes('@')) return destino.chatId;
        let digits = String(destino.telefono || '').replace(/\D/g, '');
        if (!digits) return null;
        if (digits.length === 10 && digits.startsWith('3')) {
            digits = '57' + digits;
        }
        return `${digits}@c.us`;
    }

    async enviarMensaje(payload = {}) {
        if (!this.client || this.estado !== 'CONECTADO') {
            throw new Error('WhatsApp no está conectado en el Agente Local. Escanea el QR primero.');
        }

        const destinatarios = Array.isArray(payload.destinatarios) ? payload.destinatarios : [];
        if (destinatarios.length === 0) {
            throw new Error('No se especificaron destinatarios.');
        }

        const mensaje = String(payload.mensaje || '').trim();
        let media = null;

        if (payload.archivoBase64 && payload.archivoNombre) {
            media = new MessageMedia(
                payload.archivoMime || 'application/octet-stream',
                payload.archivoBase64,
                payload.archivoNombre
            );
        } else if (payload.urlDescarga) {
            const { buffer, mime, filename } = await this.descargarBufferRender(payload.urlDescarga);
            media = new MessageMedia(
                mime || 'application/octet-stream',
                buffer.toString('base64'),
                payload.archivoNombre || filename || 'Reporte_Cuentame.xlsx'
            );
        }

        if (!media && !mensaje) {
            throw new Error('Debes escribir un mensaje o adjuntar un reporte/archivo.');
        }

        let enviados = 0;
        const fallidos = [];

        for (const dest of destinatarios) {
            const chatId = this.normalizarChatId(dest);
            if (!chatId) {
                fallidos.push({ nombre: dest.nombre || 'Desconocido', error: 'Número inválido' });
                continue;
            }
            try {
                if (media) {
                    await this.client.sendMessage(chatId, media, { caption: mensaje || undefined });
                } else {
                    await this.client.sendMessage(chatId, mensaje);
                }
                enviados++;
                await new Promise(r => setTimeout(r, 800));
            } catch (eSend) {
                fallidos.push({ nombre: dest.nombre || chatId, error: eSend.message });
            }
        }

        return { enviados, fallidos };
    }

    async cerrarSesion() {
        if (this.client) {
            try { await this.client.logout(); } catch (e) {}
            try { await this.client.destroy(); } catch (e) {}
            this.client = null;
        }
        this.estado = 'DESCONECTADO';
        this.qrDataUrl = null;
        this.info = null;
        this.etiquetas = [];
        this.contactos = [];
        await this.publicarEstado({ mensaje: 'Sesión de WhatsApp cerrada.' });
    }
}

module.exports = WhatsAppBridge;
