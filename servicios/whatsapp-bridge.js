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
        if (this.inicializando) return;
        if (this.client && this.estado === 'CONECTADO') {
            await this.sincronizarContactosYEtiquetas();
            return;
        }

        this.inicializando = true;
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
        });

        this.client.on('ready', async () => {
            this.inicializando = false;
            this.qrDataUrl = null;
            this.estado = 'CONECTADO';
            const wid = this.client.info?.wid || {};
            this.info = {
                telefono: wid.user || '',
                nombre: this.client.info?.pushname || 'WhatsApp Business'
            };
            this.log(`✅ [WhatsApp] Conectado como ${this.info.nombre} (${this.info.telefono}).`);
            await this.sincronizarContactosYEtiquetas();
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

        // 1. Contactos
        const rawContacts = await this.client.getContacts().catch(() => []);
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
                const labels = await this.client.getLabels();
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
