/**
 * filtro-monitor.js
 * Monitor reactivo de alto rendimiento para filtros, postbacks y UpdatePanels de Cuéntame (ASP.NET & SSRS).
 * Elimina esperas ciegas (sleeps/waitForTimeout) sustituyéndolas por detección de eventos de red y estado del DOM.
 */

const c = {
  verde:    (t) => `\x1b[32m${t}\x1b[0m`,
  amarillo: (t) => `\x1b[33m${t}\x1b[0m`,
  cyan:     (t) => `\x1b[36m${t}\x1b[0m`,
  rojo:     (t) => `\x1b[31m${t}\x1b[0m`,
  gris:     (t) => `\x1b[90m${t}\x1b[0m`,
  negrita:  (t) => `\x1b[1m${t}\x1b[0m`,
};

function removeAccents(str) {
  if (!str) return '';
  return String(str)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[\u00a0\s]+/g, " ")
    .replace(/[*:]/g, "")
    .toUpperCase()
    .trim();
}

/**
 * Espera a que termine un PostBack asíncrono de ASP.NET (UpdatePanel) de forma reactiva y determinista.
 * Monitorea tanto la respuesta HTTP Delta de MicrosoftAjax como el PageRequestManager nativo.
 *
 * @param {import('playwright').Page} page - Página principal
 * @param {Function} accionDisparadora - Función async que dispara el evento (click, select, etc.)
 * @param {number} timeoutMs - Tiempo máximo de espera (por defecto 15s)
 * @returns {Promise<{ netMs: number, totalMs: number }>}
 */
async function esperarPostBackReactivo(page, accionDisparadora, timeoutMs = 15000) {
  const t0 = Date.now();
  let netMs = 0;

  try {
    const urlBase = page.url().split('?')[0];

    // 1. Escuchar la respuesta HTTP del postback parcial
    const responsePromise = page.waitForResponse(resp => {
      try {
        const req = resp.request();
        if (req.method() !== 'POST') return false;
        if (resp.status() !== 200) return false;
        const u = resp.url();
        const esMismaUrl = u.includes(urlBase) || u.includes('.aspx');
        const esAjax = resp.headers()['x-microsoftajax'] || req.headers()['x-microsoftajax'];
        return esMismaUrl || !!esAjax;
      } catch(e) { return false; }
    }, { timeout: timeoutMs }).catch(() => null);

    // 2. Ejecutar la acción que dispara el postback
    if (typeof accionDisparadora === 'function') {
      await accionDisparadora();
    }

    // 3. Esperar a que la red responda
    const resp = await responsePromise;
    netMs = Date.now() - t0;

    // 4. Esperar a que ASP.NET PageRequestManager procese el DOM y libere el estado de postback
    await page.waitForFunction(() => {
      if (typeof Sys === 'undefined' || !Sys.WebForms || !Sys.WebForms.PageRequestManager) return true;
      try {
        const prm = Sys.WebForms.PageRequestManager.getInstance();
        return !prm.get_isInAsyncPostBack();
      } catch(e) { return true; }
    }, { timeout: 3000 }).catch(() => {});

  } catch (err) {
    // Si hubo timeout u otro detalle, continuar sin bloquear
  }

  const totalMs = Date.now() - t0;
  return { netMs, totalMs };
}

/**
 * Espera reactiva al indicador de carga de SQL Server Reporting Services (ReportViewer AsyncWait).
 * @param {import('playwright').Page|import('playwright').Frame} frame - Frame o página del reporte
 * @param {number} timeoutMs - Tiempo máximo
 */
async function esperarSSRSAsyncWait(frame, timeoutMs = 15000) {
  const t0 = Date.now();
  try {
    await frame.waitForFunction(() => {
      const waitDiv = document.querySelector('div[id*="AsyncWait"], table[id*="AsyncWait"]');
      if (!waitDiv) return true;
      const s = window.getComputedStyle(waitDiv);
      return s.display === 'none' || s.visibility === 'hidden' || waitDiv.offsetParent === null;
    }, { timeout: timeoutMs }).catch(() => {});
  } catch(e) {}
  return Date.now() - t0;
}

/**
 * Selecciona una opción en un <select> de ASP.NET de forma determinista y reactiva.
 * Si el select tiene onchange con __doPostBack, espera el postback sin sleeps ciegos.
 *
 * @param {import('playwright').Page} page - Página principal
 * @param {import('playwright').Frame|import('playwright').Page} frame - Frame donde reside el select
 * @param {string|import('playwright').Locator} selectorOrLoc - Selector CSS o Locator del select
 * @param {string|number} valueOrText - Texto u opción a seleccionar
 * @param {object} opciones - Opciones adicionales (dependienteSelector, timeoutMs, nombreEtiqueta)
 */
async function seleccionarDropdownReactivo(page, frame, selectorOrLoc, valueOrText, opciones = {}) {
  const { dependienteSelector = null, timeoutMs = 12000, nombreEtiqueta = '' } = opciones;
  const t0 = Date.now();
  const loc = typeof selectorOrLoc === 'string' ? frame.locator(selectorOrLoc).first() : selectorOrLoc;

  try {
    await loc.waitFor({ state: 'attached', timeout: 5000 }).catch(() => {});
    
    // Si el select todavía no tiene opciones (ej. acaba de dispararse la carga dependiente),
    // esperar activamente hasta que el DOM lo pueble (máximo 4s)
    if (frame && typeof frame.waitForFunction === 'function') {
      await frame.waitForFunction((el) => {
        return el && el.options && (el.options.length > 1 || (el.options.length === 1 && el.options[0].value !== "" && el.options[0].value !== "-1" && el.options[0].value !== "0"));
      }, await loc.elementHandle().catch(() => null), { timeout: 4000 }).catch(() => {});
    }

    // Inspeccionar las opciones actuales del select y si requiere postback
    const info = await loc.evaluate((el, { targetVal }) => {
      const norm = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\u00a0\s]+/g, " ").replace(/[*:]/g, "").toUpperCase().trim();
      el.disabled = false;
      el.classList.remove('aspNetDisabled');

      const onchange = el.getAttribute('onchange') || '';
      const tienePostBack = onchange.includes('__doPostBack') || onchange.includes('postback') || onchange.includes('submit');

      const options = Array.from(el.options).map((o, idx) => ({
        index: idx,
        value: o.value,
        text: (o.text || o.innerText || '').trim(),
        textNorm: norm(o.text || o.innerText || ''),
        valNorm: norm(o.value)
      }));

      let matchedIdx = -1;
      let matchedVal = null;
      let matchedText = '';

      if (typeof targetVal === 'number') {
        if (targetVal >= 0 && targetVal < options.length) {
          matchedIdx = targetVal;
          matchedVal = options[targetVal].value;
          matchedText = options[targetVal].text;
        }
      } else if (targetVal !== null && targetVal !== undefined && targetVal !== '') {
        const s = norm(String(targetVal));
        
        // 1. Coincidencia exacta
        let m = options.find(o => o.textNorm === s || o.valNorm === s);
        
        // 2. Coincidencia de mes (ej. "NOVIEMBRE" <-> "11", etc.)
        if (!m) {
          const mapaMeses = {
            'ENERO': '1', 'FEBRERO': '2', 'MARZO': '3', 'ABRIL': '4', 'MAYO': '5', 'JUNIO': '6',
            'JULIO': '7', 'AGOSTO': '8', 'SEPTIEMBRE': '9', 'OCTUBRE': '10', 'NOVIEMBRE': '11', 'DICIEMBRE': '12'
          };
          const numMes = mapaMeses[s] || mapaMeses[s.slice(0, 3)];
          if (numMes) {
            m = options.find(o => o.valNorm === numMes || o.textNorm.startsWith(numMes + ' ') || o.textNorm.startsWith(numMes + '-') || o.textNorm.startsWith(numMes + '.'));
          }
        }

        // 3. StartsWith
        if (!m) {
          m = options.find(o => o.textNorm.startsWith(s));
        }

        // 4. Includes
        if (!m) {
          m = options.find(o => o.textNorm.includes(s) || (s.length > 3 && s.includes(o.textNorm)));
        }

        if (m) {
          matchedIdx = m.index;
          matchedVal = m.value;
          matchedText = m.text;
        }
      }

      const curVal = el.value;
      const curIdx = el.selectedIndex;
      const yaSeleccionado = (matchedIdx === curIdx || (matchedVal !== null && curVal === matchedVal));

      return {
        tienePostBack,
        optionsCount: options.length,
        matchedIdx,
        matchedVal,
        matchedText,
        yaSeleccionado,
        curText: el.options[curIdx] ? el.options[curIdx].text : ''
      };
    }, { targetVal: valueOrText });

    const etiquetaLog = nombreEtiqueta || (typeof selectorOrLoc === 'string' ? selectorOrLoc : 'select');

    if (info.matchedIdx === -1) {
      console.log(c.amarillo(`    ⚠️ [Filtro] "${etiquetaLog}": No se encontró opción para "${valueOrText}" (${info.optionsCount} disponibles)`));
      return false;
    }

    if (info.yaSeleccionado) {
      // Ya tiene la opción correcta
      return true;
    }

    // Si requiere postback, envolver la selección en esperarPostBackReactivo
    if (info.tienePostBack) {
      const res = await esperarPostBackReactivo(page, async () => {
        await loc.selectOption({ index: info.matchedIdx }).catch(() => {});
      }, timeoutMs);

      // Si hay un control dependiente, esperar a que se pueble
      if (dependienteSelector) {
        await frame.waitForFunction((depSel) => {
          const el = document.querySelector(depSel);
          return el && !el.disabled && el.options && el.options.length > 1;
        }, dependienteSelector, { timeout: 5000 }).catch(() => {});
      }

      console.log(c.verde(`    ⚡ [Filtro reactivo] "${etiquetaLog}" -> ${info.matchedText} (${res.totalMs}ms)`));
      return true;
    } else {
      await loc.selectOption({ index: info.matchedIdx }).catch(() => {});
      const totalMs = Date.now() - t0;
      console.log(c.verde(`    ⚡ [Filtro local] "${etiquetaLog}" -> ${info.matchedText} (${totalMs}ms)`));
      return true;
    }

  } catch (err) {
    console.log(c.amarillo(`    ⚠️ [Filtro] Error al seleccionar en "${nombreEtiqueta || selectorOrLoc}": ${err.message}`));
    return false;
  }
}

/**
 * Espera a que termine cualquier postback asíncrono activo de ASP.NET AJAX y SSRS
 */
async function esperarPostBackSSRS(page, reportFrame, timeoutMs = 15000) {
  const t0 = Date.now();
  await page.waitForTimeout(400);

  await reportFrame.waitForFunction(() => {
    try {
      if (typeof Sys !== 'undefined' && Sys.WebForms && Sys.WebForms.PageRequestManager) {
        const prm = Sys.WebForms.PageRequestManager.getInstance();
        if (prm.get_isInAsyncPostBack()) return false;
      }
      const waitDiv = document.querySelector('div[id*="AsyncWait"], table[id*="AsyncWait"]');
      if (waitDiv) {
        const s = window.getComputedStyle(waitDiv);
        if (s.display !== 'none' && s.visibility !== 'hidden' && waitDiv.offsetParent !== null) {
          return false;
        }
      }
      return true;
    } catch(e) { return true; }
  }, { timeout: timeoutMs }).catch(() => {});

  await page.waitForTimeout(250);
  return Date.now() - t0;
}

/**
 * Selecciona reactivamente un filtro select en SSRS ReportViewer asegurando la cascada
 */
async function seleccionarSSRSReactivo(page, reportFrame, labelOId, valueOrText, opciones = {}) {
  const { timeoutMs = 15000 } = opciones;
  const t0 = Date.now();

  try {
    const targetLabel = removeAccents(labelOId);

    // 1. Encontrar el control select en el reporte
    let selectInfo = await reportFrame.evaluate(({ targetLabel, labelOId }) => {
      const norm = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\u00a0\s]+/g, " ").replace(/[*:]/g, "").toUpperCase().trim();
      const target = norm(labelOId || targetLabel);

      // A. ID exacto
      let select = document.getElementById(labelOId);
      if (!select || select.tagName !== 'SELECT') {
        select = null;
      }

      // B. Búsqueda celda a celda en tabla de parámetros de SSRS
      if (!select) {
        const allTds = Array.from(document.querySelectorAll('td'));
        for (const td of allTds) {
          if (td.querySelector('select, input[type="text"], div[id*="ddDropDownButton"]')) continue;
          const text = norm(td.innerText);
          if (text && (text === target || text.startsWith(target) || target.startsWith(text))) {
            const nextTd = td.nextElementSibling;
            if (nextTd) {
              const s = nextTd.querySelector('select');
              if (s) { select = s; break; }
            }
          }
        }
      }

      // C. Fallback por label o span
      if (!select) {
        const allLabels = Array.from(document.querySelectorAll('label, span'));
        for (const lbl of allLabels) {
          if (lbl.children.length > 0) continue;
          const text = norm(lbl.innerText);
          if (text && (text === target || text.startsWith(target))) {
            if (lbl.htmlFor) {
              const el = document.getElementById(lbl.htmlFor);
              if (el && el.tagName === 'SELECT') { select = el; break; }
            }
            const parentTd = lbl.closest('td');
            if (parentTd && parentTd.nextElementSibling) {
              const s = parentTd.nextElementSibling.querySelector('select');
              if (s) { select = s; break; }
            }
          }
        }
      }

      if (!select) return null;
      select.disabled = false;
      select.classList.remove('aspNetDisabled');

      const options = Array.from(select.options).map((o, idx) => ({
        index: idx,
        value: o.value,
        text: (o.text || o.innerText || '').trim(),
        textNorm: norm(o.text || o.innerText || ''),
        valNorm: norm(o.value)
      }));

      return {
        id: select.id,
        name: select.name,
        options,
        curIdx: select.selectedIndex
      };
    }, { targetLabel, labelOId });

    if (!selectInfo) {
      console.log(c.amarillo(`    ⚠️ [SSRS] Control select no encontrado para "${labelOId}"`));
      return false;
    }

    // 2. Si el select no tiene opciones válidas todavía (o solo 'Seleccione' / '<Select a Value>'),
    // esperar hasta 12s a que el servidor de SSRS cargue las opciones por cascada
    const tieneOpcionesValidas = (opts) => opts && opts.some(o => o.textNorm && !o.textNorm.includes('SELECCIONE') && !o.textNorm.includes('SELECT A VALUE') && o.textNorm.length > 0);

    if (!tieneOpcionesValidas(selectInfo.options)) {
      await reportFrame.waitForFunction(({ selId }) => {
        const s = document.getElementById(selId);
        if (!s || !s.options) return false;
        const norm = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\u00a0\s]+/g, " ").replace(/[*:]/g, "").toUpperCase().trim();
        return Array.from(s.options).some(o => {
          const t = norm(o.text || o.innerText || '');
          return t && !t.includes('SELECCIONE') && !t.includes('SELECT A VALUE');
        });
      }, { selId: selectInfo.id }, { timeout: 12000 }).catch(() => {});

      const reOpts = await reportFrame.evaluate((id) => {
        const norm = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\u00a0\s]+/g, " ").replace(/[*:]/g, "").toUpperCase().trim();
        const s = document.getElementById(id);
        if (!s) return [];
        return Array.from(s.options).map((o, idx) => ({
          index: idx,
          value: o.value,
          text: (o.text || o.innerText || '').trim(),
          textNorm: norm(o.text || o.innerText || ''),
          valNorm: norm(o.value)
        }));
      }, selectInfo.id).catch(() => []);

      if (reOpts.length > 0) {
        selectInfo.options = reOpts;
        selectInfo.curIdx = await reportFrame.evaluate((id) => document.getElementById(id)?.selectedIndex || 0, selectInfo.id).catch(() => 0);
      }
    }

    if (selectInfo.options.length === 0) {
      console.log(c.amarillo(`    ⚠️ [SSRS] Control sin opciones para "${labelOId}"`));
      return false;
    }

    // 3. Encontrar índice objetivo con coincidencia inteligente y STOPWORDS
    const sSearch = removeAccents(String(valueOrText));
    let matchedIdx = -1;
    let matchedText = '';

    if (typeof valueOrText === 'number') {
      matchedIdx = valueOrText;
      matchedText = selectInfo.options[matchedIdx]?.text || '';
    } else {
      // A. Coincidencia exacta
      let m = selectInfo.options.find(o => o.textNorm === sSearch || o.valNorm === sSearch);
      // B. Coincidencia de prefijo (solo si la búsqueda tiene más de 4 caracteres)
      if (!m && sSearch.length > 4) m = selectInfo.options.find(o => o.textNorm.startsWith(sSearch));
      // C. Coincidencia de inclusión completa
      if (!m) m = selectInfo.options.find(o => o.textNorm.includes(sSearch));
      // D. Coincidencia inversa (la búsqueda incluye la opción completa)
      if (!m) m = selectInfo.options.find(o => sSearch.includes(o.textNorm) && o.textNorm.length > 4);
      // E. Coincidencia por palabras clave excluyendo STOPWORDS
      if (!m) {
        const STOPWORDS = new Set(['DE', 'DEL', 'LA', 'LAS', 'EL', 'LOS', 'EN', 'Y', 'O', 'DIRECCION', 'UNIDAD', 'SERVICIO', 'ZONAL', 'CENTRO', 'CZ', 'PARA', 'POR', 'CON']);
        const keywords = sSearch.split(/[\s,.-]+/).filter(w => w.length > 3 && !STOPWORDS.has(w));
        if (keywords.length > 0) {
          let bestScore = 0;
          let bestOpt = null;
          for (const opt of selectInfo.options) {
            let score = 0;
            for (const kw of keywords) {
              if (opt.textNorm.includes(kw)) score++;
            }
            if (score > bestScore) {
              bestScore = score;
              bestOpt = opt;
            }
          }
          if (bestScore > 0) m = bestOpt;
        }
      }
      if (m) {
        matchedIdx = m.index;
        matchedText = m.text;
      }
    }

    if (matchedIdx === -1) {
      console.log(c.amarillo(`    ⚠️ [SSRS] No se encontró opción "${valueOrText}" en "${labelOId}" (opciones: ${selectInfo.options.map(o => o.text).slice(0, 4).join(', ')})`));
      return false;
    }

    if (matchedIdx === selectInfo.curIdx) {
      return true; // Ya está seleccionada
    }

    // 4. Ejecutar selección y esperar postback
    const selectLoc = reportFrame.locator(`#${selectInfo.id}`);
    await selectLoc.selectOption({ index: matchedIdx }).catch(() => {});
    await esperarPostBackSSRS(page, reportFrame, timeoutMs);

    const totalMs = Date.now() - t0;
    console.log(c.verde(`    ⚡ [SSRS reactivo] "${labelOId}" -> ${matchedText} (${totalMs}ms)`));
    return true;

  } catch (err) {
    console.log(c.amarillo(`    ⚠️ [SSRS] Error en "${labelOId}": ${err.message}`));
    return false;
  }
}

/**
 * Selecciona valores en un control multi-select de SSRS ReportViewer (divDropDown con checkboxes)
 */
async function seleccionarSSRSMultiReactivo(page, reportFrame, labelOId, desiredValues, opciones = {}) {
  const { timeoutMs = 15000 } = opciones;
  const t0 = Date.now();
  const targetLabel = removeAccents(labelOId);

  try {
    // 1. Encontrar control dropdown button y su baseId
    const controlInfo = await reportFrame.evaluate(({ targetLabel, labelOId }) => {
      const norm = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\u00a0\s]+/g, " ").replace(/[*:]/g, "").toUpperCase().trim();
      const target = norm(labelOId || targetLabel);

      let btn = null;
      let baseId = '';

      // A. ID exacto o con sufijo _ddDropDownButton
      const directEl = document.getElementById(labelOId);
      if (directEl) {
        if (directEl.id.includes('_ddDropDownButton')) {
          btn = directEl;
          baseId = directEl.id.replace('_ddDropDownButton', '');
        } else {
          // Buscar el botón dropdown dentro del elemento contenedor
          const childBtn = directEl.querySelector('div[id*="ddDropDownButton"], input[id*="ddDropDownButton"], a[id*="ddDropDownButton"], div[id*="DropDown"]') ||
                           document.getElementById(`${labelOId}_ddDropDownButton`);
          if (childBtn) {
            btn = childBtn;
            baseId = labelOId.replace('_ddDropDownButton', '');
          } else {
            btn = directEl;
            baseId = labelOId.replace('_ddDropDownButton', '');
          }
        }
      }

      // B. Si aún no hay botón, intentar buscar `${labelOId}_ddDropDownButton` directamente
      if (!btn || btn.id === labelOId) {
        const dropBtn = document.getElementById(`${labelOId}_ddDropDownButton`);
        if (dropBtn) {
          btn = dropBtn;
          baseId = labelOId;
        }
      }

      // C. Búsqueda celda a celda por texto de etiqueta
      if (!btn || btn.id === labelOId) {
        const allTds = Array.from(document.querySelectorAll('td'));
        for (const td of allTds) {
          if (td.querySelector('select, input[type="text"], div[id*="ddDropDownButton"]')) continue;
          const text = norm(td.innerText);
          if (text && (text === target || text.startsWith(target) || target.startsWith(text))) {
            const nextTd = td.nextElementSibling;
            if (nextTd) {
              const b = nextTd.querySelector('div[id*="ddDropDownButton"], input[id*="ddDropDownButton"], div[id*="DropDown"]');
              if (b) {
                btn = b;
                baseId = b.id.replace('_ddDropDownButton', '');
                break;
              }
            }
          }
        }
      }

      // D. Búsqueda por label o span
      if (!btn || btn.id === labelOId) {
        const allLabels = Array.from(document.querySelectorAll('label, span'));
        for (const lbl of allLabels) {
          if (lbl.children.length > 0) continue;
          const text = norm(lbl.innerText);
          if (text && (text === target || text.startsWith(target))) {
            const parentTd = lbl.closest('td');
            if (parentTd && parentTd.nextElementSibling) {
              const b = parentTd.nextElementSibling.querySelector('div[id*="ddDropDownButton"], input[id*="ddDropDownButton"], div[id*="DropDown"]');
              if (b) {
                btn = b;
                baseId = b.id.replace('_ddDropDownButton', '');
                break;
              }
            }
          }
        }
      }

      if (!btn && !baseId) return null;
      if (!baseId && btn) baseId = btn.id.replace('_ddDropDownButton', '');
      const btnFinalId = (btn && btn.id.includes('_ddDropDownButton')) ? btn.id : `${baseId}_ddDropDownButton`;

      // Habilitar controles si estuvieran desactivados por ASP.NET
      const btnEl = document.getElementById(btnFinalId) || btn;
      if (btnEl) {
        btnEl.disabled = false;
        btnEl.removeAttribute('disabled');
        btnEl.classList.remove('aspNetDisabled');
      }
      const txtEl = document.getElementById(`${baseId}_txtValue`);
      if (txtEl) {
        txtEl.disabled = false;
        txtEl.removeAttribute('disabled');
        txtEl.classList.remove('aspNetDisabled');
      }

      return { btnId: btnFinalId, baseId };
    }, { targetLabel, labelOId });

    if (!controlInfo) {
      console.log(c.amarillo(`    ⚠️ [SSRS Multi] Dropdown no encontrado para "${labelOId}"`));
      return false;
    }

    const { btnId, baseId } = controlInfo;
    const divDropDownId = `${baseId}_divDropDown`;
    const txtValueId = `${baseId}_txtValue`;

    // 2. Abrir dropdown haciendo clic en el botón desplegable
    const btnLoc = reportFrame.locator(`#${btnId}, #${baseId}_ddDropDownButton, div[id*="${baseId}"][id*="ddDropDownButton"]`).first();
    let divVis = await reportFrame.locator(`#${divDropDownId}`).isVisible().catch(() => false);

    if (!divVis) {
      if (await btnLoc.count() > 0) {
        await btnLoc.click({ force: true }).catch(() => btnLoc.evaluate(b => b.click()));
      } else {
        await reportFrame.evaluate(({ btnId, baseId }) => {
          const b = document.getElementById(btnId) || document.getElementById(`${baseId}_ddDropDownButton`);
          if (b) {
            b.click();
            if (b.onclick) b.onclick();
          }
        }, { btnId, baseId });
      }
      await reportFrame.waitForTimeout(400);
      divVis = await reportFrame.locator(`#${divDropDownId}`).isVisible().catch(() => false);
    }

    // Si aún no está visible, forzar visualización mediante DOM
    if (!divVis) {
      await reportFrame.evaluate(({ divDropDownId }) => {
        const div = document.getElementById(divDropDownId);
        if (div) {
          div.style.display = 'block';
          div.style.visibility = 'visible';
        }
      }, { divDropDownId });
      await reportFrame.waitForTimeout(300);
    }

    // 3. Marcar los checkboxes solicitados en el dropdown
    const targetVals = String(desiredValues).split(',').map(v => removeAccents(v)).filter(Boolean);
    const isSelectAll = (desiredValues === '(Select All)' || desiredValues === '(Check All)' || String(desiredValues).toLowerCase().includes('all') || String(desiredValues).toLowerCase().includes('todo'));

    const checkResult = await reportFrame.evaluate(({ divDropDownId, targetVals, isSelectAll }) => {
      const norm = (str) => (str || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\u00a0\s]+/g, " ").replace(/[*:]/g, "").toUpperCase().trim();
      const div = document.getElementById(divDropDownId);
      if (!div) return { ok: false, msg: 'divDropDown no existe' };

      const chks = Array.from(div.querySelectorAll('input[type="checkbox"]'));
      if (chks.length === 0) return { ok: false, msg: 'No se encontraron checkboxes en divDropDown' };

      // Extraer pares de checkbox y texto por fila o contenedor
      const items = chks.map((chk, i) => {
        const tr = chk.closest('tr') || chk.parentElement;
        const text = norm(tr ? tr.innerText : '');
        return { chk, text, index: i };
      });

      // Encontrar el checkbox "Select All"
      let selectAllItem = items.find(it => it.text.includes('SELECT ALL') || it.text.includes('CHECK ALL') || it.text.includes('SELECCIONAR TODO') || it.text.includes('SELECCIONAR'));
      if (!selectAllItem && items.length > 0) {
        selectAllItem = items[0]; // En SSRS el primer checkbox siempre es Select All
      }

      if (isSelectAll) {
        if (selectAllItem) {
          if (!selectAllItem.chk.checked) {
            selectAllItem.chk.click();
          }
          selectAllItem.chk.checked = true;
          selectAllItem.chk.dispatchEvent(new Event('change', { bubbles: true }));
        }
        // Asegurar que todos los demás queden marcados
        items.forEach(it => {
          if (!it.chk.checked) {
            it.chk.click();
            it.chk.checked = true;
            it.chk.dispatchEvent(new Event('change', { bubbles: true }));
          }
        });
        return { ok: true, total: items.length, selectAll: true };
      } else {
        if (selectAllItem && selectAllItem.chk.checked) {
          selectAllItem.chk.click();
          selectAllItem.chk.checked = false;
          selectAllItem.chk.dispatchEvent(new Event('change', { bubbles: true }));
        }

        const STOPWORDS = new Set(['DE', 'DEL', 'LA', 'LAS', 'EL', 'LOS', 'EN', 'Y', 'O', 'ASOCIACION', 'PROGRAMA', 'PADRES', 'USUARIOS', 'HOGARES', 'BIENESTAR', 'BARRIO']);
        let marcados = 0;
        items.forEach(it => {
          if (it === selectAllItem) return;
          let coincide = targetVals.some(t => it.text === t || it.text.startsWith(t) || it.text.includes(t) || t.includes(it.text));
          if (!coincide) {
            const words = targetVals.map(tv => tv.split(/[\s,.-]+/).filter(w => w.length > 3 && !STOPWORDS.has(w))).flat();
            if (words.length > 0) {
              coincide = words.some(w => it.text.includes(w));
            }
          }
          if (coincide) {
            if (!it.chk.checked) it.chk.click();
            it.chk.checked = true;
            it.chk.dispatchEvent(new Event('change', { bubbles: true }));
            marcados++;
          } else {
            if (it.chk.checked) it.chk.click();
            it.chk.checked = false;
            it.chk.dispatchEvent(new Event('change', { bubbles: true }));
          }
        });
        return { ok: true, total: items.length, marcados };
      }
    }, { divDropDownId, targetVals, isSelectAll });

    // 4. Cerrar dropdown: Clic en el botón para que SSRS ejecute su cierre y actualice txtValue
    divVis = await reportFrame.locator(`#${divDropDownId}`).isVisible().catch(() => false);
    if (divVis) {
      if (await btnLoc.count() > 0) {
        await btnLoc.click({ force: true }).catch(() => {});
      }
      await reportFrame.waitForTimeout(300);
      divVis = await reportFrame.locator(`#${divDropDownId}`).isVisible().catch(() => false);
      if (divVis) {
        await reportFrame.locator('body').click({ position: { x: 5, y: 5 } }).catch(() => {});
        await reportFrame.waitForTimeout(300);
      }
      await reportFrame.evaluate(({ divDropDownId }) => {
        const div = document.getElementById(divDropDownId);
        if (div) div.style.display = 'none';
      }, { divDropDownId });
    }

    // Asegurar que el txtValue tenga el texto correspondiente
    await reportFrame.evaluate(({ txtValueId, isSelectAll, desiredValues }) => {
      const txt = document.getElementById(txtValueId);
      if (txt && (!txt.value || txt.value.trim() === '')) {
        txt.value = isSelectAll ? '(Select All)' : String(desiredValues);
        txt.dispatchEvent(new Event('change', { bubbles: true }));
      }
    }, { txtValueId, isSelectAll, desiredValues });

    // Esperar a que el postback que pueda disparar el multi-select termine limpiamente
    await esperarPostBackSSRS(page, reportFrame, 15000);

    const valTxt = await reportFrame.locator(`#${txtValueId}`).inputValue().catch(() => '');
    const totalMs = Date.now() - t0;
    console.log(c.verde(`    ⚡ [SSRS Multi reactivo] "${labelOId}" -> [${valTxt || (isSelectAll ? '(Select All)' : desiredValues)}] (${totalMs}ms)`));
    return true;

  } catch (err) {
    console.log(c.amarillo(`    ⚠️ [SSRS Multi] Error en "${labelOId}": ${err.message}`));
    return false;
  }
}

module.exports = {
  esperarPostBackReactivo,
  esperarSSRSAsyncWait,
  seleccionarDropdownReactivo,
  seleccionarSSRSReactivo,
  seleccionarSSRSMultiReactivo,
  removeAccents
};
