/**
 * gmail-reader.js
 * Lee el código 2FA enviado por el sistema Cuéntame al correo Gmail.
 * El email de Cuéntame es HTML puro codificado en Base64.
 */

const { ImapFlow } = require('imapflow');

const TIMEOUT_MS = 180000;
const POLL_INTERVAL_MS = 3000;

/**
 * Limpia todos los correos de notificaciones de Cuéntame antes de iniciar sesión,
 * para asegurar que no leamos un código viejo por error.
 */
async function limpiarBuzon2FA(gmailUser, appPassword) {
  const cleanPass = (appPassword || '').replace(/\s+/g, '').replace(/["']/g, '');
  if (!gmailUser || !cleanPass) return;

  const c = new ImapFlow({
    host: 'imap.gmail.com', port: 993, secure: true,
    auth: { user: gmailUser, pass: cleanPass },
    logger: false
  });
  c.on('error', () => {});
  
  try {
    await c.connect();
    const lock = await c.getMailboxLock('INBOX');
    try {
      const status = await c.status('INBOX', { messages: true });
      const total = status.messages || 0;
      if (total > 0) {
        const startSeq = Math.max(1, total - 25);
        const toDeleteUids = [];
        for await (let msg of c.fetch(`${startSeq}:${total}`, { envelope: true, uid: true })) {
          const fromAddr = msg.envelope && msg.envelope.from && msg.envelope.from[0] ? msg.envelope.from[0].address.toLowerCase() : '';
          const subj = msg.envelope ? (msg.envelope.subject || '').toLowerCase() : '';
          if (fromAddr.includes('icbf.gov.co') || subj.includes('cuentame') || subj.includes('codigo') || subj.includes('código')) {
            toDeleteUids.push(msg.uid);
          }
        }
        if (toDeleteUids.length > 0) {
          await c.messageFlagsAdd(toDeleteUids, ['\\Deleted'], { uid: true });
          console.log(`  🧹 Limpieza previa: se eliminaron ${toDeleteUids.length} correos de 2FA antiguos.`);
        }
      }
    } finally {
      lock.release();
    }
  } catch (err) {
    // Si falla la limpieza previa, ignorar silenciosamente
  } finally {
    try { await c.logout(); } catch (_) {}
  }
}

/**
 * Espera y obtiene el código 2FA enviado por Cuéntame al Gmail.
 * Asegurándose de leer únicamente correos que llegaron DESPUÉS del login.
 * 
 * @param {string} gmailUser - Correo Gmail (ej: saad.paez@gmail.com)
 * @param {string} appPassword - App Password de 16 caracteres
 * @param {Date} fechaInicio - Momento exacto en que se inició el login
 * @returns {Promise<string>} El código de 6 dígitos
 */
async function obtenerCodigo2FA(gmailUser, appPassword, fechaInicio) {
  const cleanPass = (appPassword || '').replace(/\s+/g, '').replace(/["']/g, '');
  const readline = require('readline-sync');

  if (!gmailUser || !cleanPass) {
    console.log('  ⚠️ Credenciales de Gmail no configuradas en .env. Por favor ingresa el código manualmente.');
    return readline.question('  > Ingresa el código 2FA (6 dígitos): ').trim();
  }

  const c = new ImapFlow({
    host: 'imap.gmail.com', port: 993, secure: true,
    auth: { user: gmailUser, pass: cleanPass },
    logger: false
  });
  c.on('error', () => {});
  
  console.log('  📧 Conectando a Gmail para leer el código 2FA...');
  
  try {
    await c.connect();
    const deadline = Date.now() + TIMEOUT_MS;
    
    while (Date.now() < deadline) {
      const lock = await c.getMailboxLock('INBOX');
      try {
        // IMAP NOOP es necesario para refrescar la bandeja y detectar correos nuevos
        await c.noop();
        const status = await c.status('INBOX', { messages: true });
        const total = status.messages || 0;
        
        if (total > 0) {
          const startSeq = Math.max(1, total - 15);
          const uidsParaBorrar = [];

          for await (let msg of c.fetch(`${startSeq}:${total}`, { envelope: true, internalDate: true, source: true, uid: true })) {
            const fromAddr = msg.envelope && msg.envelope.from && msg.envelope.from[0] ? msg.envelope.from[0].address.toLowerCase() : '';
            const subj = msg.envelope ? (msg.envelope.subject || '').toLowerCase() : '';
            
            if (fromAddr.includes('icbf.gov.co') || subj.includes('cuentame') || subj.includes('codigo') || subj.includes('código')) {
              uidsParaBorrar.push(msg.uid);
              const fechaBuffer = new Date(fechaInicio.getTime() - 180000);
              
              if (msg.internalDate && msg.internalDate >= fechaBuffer) {
                const fullRawText = msg.source ? msg.source.toString('utf-8') : '';
                
                let decodedContent = fullRawText;
                const base64Blocks = fullRawText.match(/([A-Za-z0-9+/=]{30,})/g);
                if (base64Blocks) {
                  for (const block of base64Blocks) {
                    try {
                      const dec = Buffer.from(block, 'base64').toString('utf-8');
                      if (/\d{6}/.test(dec)) {
                        decodedContent += '\n' + dec;
                      }
                    } catch(e) {}
                  }
                }

                const textClean = decodedContent.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');
                const match = textClean.match(/\b(\d{6})\b/);
                
                if (match && match[1]) {
                  console.log(`\n  ✅ Código 2FA recibido automáticamente: ${match[1]}`);
                  
                  if (uidsParaBorrar.length > 0) {
                    try {
                      await c.messageFlagsAdd(uidsParaBorrar, ['\\Deleted'], { uid: true });
                      console.log(`  🧹 Limpiados ${uidsParaBorrar.length} correos de 2FA del buzón.`);
                    } catch (errDel) {}
                  }
                  
                  lock.release();
                  try { await c.logout(); } catch (_) {}
                  return match[1];
                }
              }
            }
          }
        }
      } finally {
        lock.release();
      }
      
      const seg = Math.round((deadline - Date.now()) / 1000);
      process.stdout.write(`\r  ⏳ Esperando código de Cuéntame... (${seg}s)  `);
      await new Promise(r => setTimeout(r, POLL_INTERVAL_MS));
    }
  } catch (err) {
    console.log(`\n  ⚠️ No se pudo leer el correo automáticamente de Gmail: ${err.message}`);
  } finally {
    try { await c.logout(); } catch (_) {}
  }

  // Fallback si falla la conexión IMAP o si expira el tiempo
  console.log('\n  👉 Ingresa manualmente el código 2FA recibido en tu correo.');
  let codManual = '';
  while (!/^\d{6}$/.test(codManual)) {
    codManual = readline.question('  > Ingresa el código 2FA (6 dígitos): ').trim();
    if (!/^\d{6}$/.test(codManual)) {
      console.log('  ⚠️ El código debe tener 6 dígitos numéricos. Inténtalo de nuevo.');
    }
  }
  return codManual;
}

/**
 * Espera y obtiene la contraseña temporal enviada por Cuéntame (mts.notificaciones) al correo Gmail.
 *
 * @param {string} gmailUser - Correo Gmail
 * @param {string} appPassword - App Password de 16 caracteres
 * @param {Date} fechaInicio - Momento de inicio del proceso
 * @returns {Promise<string>} La contraseña temporal (ej: 0L1unwEctf)
 */
async function obtenerContrasenaTemporal(gmailUser, appPassword, fechaInicio) {
  const cleanPass = (appPassword || '').replace(/\s+/g, '').replace(/["']/g, '');
  const readline = require('readline-sync');

  if (!gmailUser || !cleanPass) {
    console.log('  ⚠️ Credenciales de Gmail no configuradas en .env.');
    return readline.question('  > Ingresa manualmente la contraseña temporal del correo: ').trim();
  }

  const c = new ImapFlow({
    host: 'imap.gmail.com', port: 993, secure: true,
    auth: { user: gmailUser, pass: cleanPass },
    logger: false
  });
  c.on('error', () => {});

  console.log('  📧 Conectando a Gmail para leer la contraseña temporal...');

  try {
    await c.connect();
    const deadline = Date.now() + TIMEOUT_MS;

    while (Date.now() < deadline) {
      const lock = await c.getMailboxLock('INBOX');
      try {
        await c.noop();
        const status = await c.status('INBOX', { messages: true });
        const total = status.messages || 0;

        if (total > 0) {
          const startSeq = Math.max(1, total - 15);
          for await (let msg of c.fetch(`${startSeq}:${total}`, { envelope: true, internalDate: true, source: true, uid: true })) {
            const fromAddr = msg.envelope && msg.envelope.from && msg.envelope.from[0] ? msg.envelope.from[0].address.toLowerCase() : '';
            const subj = msg.envelope ? (msg.envelope.subject || '').toLowerCase() : '';

            if (fromAddr.includes('icbf.gov.co') || subj.includes('contraseña') || subj.includes('contrasena') || subj.includes('restablecimiento')) {
              const fechaBuffer = new Date(fechaInicio.getTime() - 180000);
              if (msg.internalDate && msg.internalDate >= fechaBuffer) {
                const fullRawText = msg.source ? msg.source.toString('utf-8') : '';
                let decodedContent = fullRawText;

                const base64Blocks = fullRawText.match(/([A-Za-z0-9+/=]{30,})/g);
                if (base64Blocks) {
                  for (const block of base64Blocks) {
                    try {
                      const dec = Buffer.from(block, 'base64').toString('utf-8');
                      decodedContent += '\n' + dec;
                    } catch(e) {}
                  }
                }

                const textClean = decodedContent.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');
                const match = textClean.match(/Su nueva contrase\u00f1a temporal es:\s*([A-Za-z0-9]+)/i) ||
                              textClean.match(/contrase\u00f1a temporal es:\s*([A-Za-z0-9]+)/i) ||
                              textClean.match(/temporal es:\s*([A-Za-z0-9]+)/i);

                if (match && match[1]) {
                  const passTemp = match[1].trim();
                  console.log(`\n  ✅ Contraseña temporal recibida de Gmail: ${passTemp}`);
                  lock.release();
                  try { await c.logout(); } catch (_) {}
                  return passTemp;
                }
              }
            }
          }
        }
      } finally {
        lock.release();
      }

      const seg = Math.round((deadline - Date.now()) / 1000);
      process.stdout.write(`\r  ⏳ Esperando correo con contraseña temporal de Cuéntame... (${seg}s)  `);
      await new Promise(r => setTimeout(r, POLL_INTERVAL_MS));
    }
  } catch (err) {
    console.log(`\n  ⚠️ No se pudo leer el correo automáticamente: ${err.message}`);
  } finally {
    try { await c.logout(); } catch (_) {}
  }

  return readline.question('\n  > Ingresa manualmente la contraseña temporal recibida por correo: ').trim();
}

function decodificarQuotedPrintable(str) {
  if (!str) return '';
  const sinSoftBreaks = str.replace(/=\r?\n/g, '');
  const bytes = [];
  for (let i = 0; i < sinSoftBreaks.length; i++) {
    if (sinSoftBreaks[i] === '=' && /^[0-9A-Fa-f]{2}$/.test(sinSoftBreaks.slice(i + 1, i + 3))) {
      bytes.push(parseInt(sinSoftBreaks.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      bytes.push(sinSoftBreaks.charCodeAt(i) & 0xff);
    }
  }
  return Buffer.from(bytes).toString('utf8');
}

function mapearAsociacionDesdeEAS(eas = '') {
  const up = String(eas || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  if (up.includes('BRISAS') && up.includes('BUENAVISTA')) return 'BRISAS DE BUENAVISTA';
  if (up.includes('BUENAVISTA')) return 'BUENAVISTA';
  if (up.includes('BARRIO') && up.includes('UNIDO')) return 'BARRIOS UNIDOS';
  if (up.includes('CANAIMA')) return 'CANAIMA';
  if (up.includes('DELICIAS')) return 'DELICIAS DEL CARMEN';
  if (up.includes('PROGRESO')) return 'PROGRESO INFANTIL';
  if (up.includes('VERBENAL')) return 'VERBENAL Y REFUGIO';
  return eas ? String(eas).trim() : '';
}

/**
 * Escanea el buzón de Gmail buscando notificaciones de tickets MIS
 * enviadas por Notificaciones.Mis@icbf.gov.co.
 */
async function escanearTicketsMIS(gmailUser, appPassword, opciones = {}) {
  const cleanPass = (appPassword || '').replace(/\s+/g, '').replace(/["']/g, '');
  if (!gmailUser || !cleanPass) {
    throw new Error('Credenciales de Gmail no configuradas en .env (GMAIL_USER / GMAIL_APP_PASSWORD).');
  }
  const dias = Number(opciones.dias || 45);
  const max = Number(opciones.max || 30);
  const ignorarSet = new Set(Array.isArray(opciones.uidsIgnorar) ? opciones.uidsIgnorar.map(Number) : []);
  const since = new Date(Date.now() - dias * 24 * 60 * 60 * 1000);

  const c = new ImapFlow({
    host: 'imap.gmail.com', port: 993, secure: true,
    auth: { user: gmailUser, pass: cleanPass },
    logger: false
  });
  c.on('error', () => {});

  const resultados = [];
  try {
    await c.connect();
    const lock = await c.getMailboxLock('INBOX');
    try {
      const uids1 = await c.search({ from: 'Notificaciones.Mis@icbf.gov.co', since }, { uid: true });
      const uids2 = await c.search({ from: 'mis2.aplicaciones2@icbf.gov.co', since }, { uid: true });
      const uids = [...new Set([...(uids1 || []), ...(uids2 || [])])].sort((a, b) => a - b);
      const recientes = uids.slice(-max).filter(uid => !ignorarSet.has(Number(uid)));
      if (recientes.length === 0) return [];

      for await (const msg of c.fetch(recientes, { envelope: true, source: true, uid: true }, { uid: true })) {
        const asunto = (msg.envelope && msg.envelope.subject) ? String(msg.envelope.subject) : '';
        const fechaCorreo = (msg.envelope && msg.envelope.date) ? new Date(msg.envelope.date).toISOString() : new Date().toISOString();
        const raw = msg.source ? msg.source.toString('utf8') : '';

        // Extraer cuerpo HTML/texto (soporta quoted-printable y base64)
        let cuerpo = raw;
        const bodyIdx = raw.search(/\r?\n\r?\n/);
        if (bodyIdx >= 0) cuerpo = raw.slice(bodyIdx + 2);
        if (/Content-Transfer-Encoding:\s*quoted-printable/i.test(raw)) {
          cuerpo = decodificarQuotedPrintable(cuerpo);
        } else if (/Content-Transfer-Encoding:\s*base64/i.test(raw)) {
          const b64 = cuerpo.replace(/[^A-Za-z0-9+/=]/g, '');
          try { cuerpo = Buffer.from(b64, 'base64').toString('utf8'); } catch (_) {}
        }

        const textoLimpio = cuerpo
          .replace(/<img[^>]*>/gi, ' ')
          .replace(/<style[\s\S]*?<\/style>/gi, ' ')
          .replace(/<[^>]+>/g, ' ')
          .replace(/&nbsp;/gi, ' ')
          .replace(/&aacute;/gi, 'á').replace(/&eacute;/gi, 'é').replace(/&iacute;/gi, 'í').replace(/&oacute;/gi, 'ó').replace(/&uacute;/gi, 'ú')
          .replace(/&Aacute;/gi, 'Á').replace(/&Eacute;/gi, 'É').replace(/&Iacute;/gi, 'Í').replace(/&Oacute;/gi, 'Ó').replace(/&Uacute;/gi, 'Ú')
          .replace(/&ntilde;/gi, 'ñ').replace(/&Ntilde;/gi, 'Ñ')
          .replace(/\s+/g, ' ')
          .trim();

        const mTicket = asunto.match(/(?:Solicitud|ticket)\s*(?:#|N[°o]?\.?)?\s*\[?\s*(\d{5,8})\s*\]?/i)
          || textoLimpio.match(/(?:ticket\s*(?:No\.?|N[°o]?\.?|N\.°)|Solicitud\s*N[°o]?)\s*\[?\s*(\d{5,8})\s*\]?/i);
        const ticketNumero = mTicket ? mTicket[1] : '';
        if (!ticketNumero) continue;

        const esSolucionado = /solucionado|resuelta|cierre/i.test(asunto) || /fue resuelta por/i.test(textoLimpio);
        const mTipo = textoLimpio.match(/atender tu solicitud\s*:\s*(.+?)\s+en la cual/i);
        const tipoDesdeAsunto = asunto.replace(/^RE:\s*/i, '').trim();
        const mNit = textoLimpio.match(/Nit:\s*(\d+)/i);
        const mEas = textoLimpio.match(/Nombre del EAS que requiere el ajuste:\s*(.+?)\s+(?:N[uú]mero de Contrato|Contrato)/i);
        const mContrato = textoLimpio.match(/N[uú]mero de Contrato:\s*(\d+)/i);
        const mSol = textoLimpio.match(/Soluci[oó]n N[°o]?\s*2\s+(.+?)(?:Por favor|¡\s*Gracias|NOTA DE CONFIDENCIALIDAD|$)/i)
          || textoLimpio.match(/Soluci[oó]n N[°o]?\s*1\s+(.+?)(?:¡\s*Gracias|NOTA DE CONFIDENCIALIDAD|$)/i)
          || textoLimpio.match(/Soluci[oó]n:\s*(.+?)(?:Tu opini[oó]n|¡\s*Gracias|NOTA DE CONFIDENCIALIDAD|$)/i);

        const eas = mEas ? mEas[1].trim() : '';
        resultados.push({
          uid: msg.uid,
          ticketNumero,
          estado: esSolucionado ? 'SOLUCIONADO' : 'CREADO',
          asunto: asunto.trim(),
          fechaCorreo,
          tipoSolicitud: mTipo ? mTipo[1].trim() : (esSolucionado ? 'Cierre / Solución Ticket MIS' : (tipoDesdeAsunto || 'Solicitud MIS')),
          nit: mNit ? mNit[1].trim() : '',
          eas,
          asociacion: mapearAsociacionDesdeEAS(eas),
          contrato: mContrato ? mContrato[1].trim() : '',
          solucion: mSol ? mSol[1].trim().slice(0, 600) : '',
          extracto: textoLimpio.slice(0, 500)
        });
      }
    } finally {
      lock.release();
    }
  } finally {
    try { await c.logout(); } catch (_) {}
  }

  return resultados.sort((a, b) => new Date(b.fechaCorreo) - new Date(a.fechaCorreo));
}

module.exports = { obtenerCodigo2FA, limpiarBuzon2FA, obtenerContrasenaTemporal, escanearTicketsMIS };
