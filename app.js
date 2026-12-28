'use strict';

/* ==================== CLAVES DE ALMACENAMIENTO LOCAL ==================== */
const LS_CFG = 'cb_api_config_v1';
const LS_MAP_PREFIX = 'cb_colmap_v1_';
const LS_EXC = 'cb_excepciones_v1';
const LS_LOG = 'cb_local_log_v1';
const LS_SINI_PREFIX = 'cb_sini_v1_';
const SHARED_CACHE = 'conciliacion-shared-v1';
const SHARED_KEY_URL = new URL('./__shared_receipt__', location.href).href;

const SHEETJS_CDN = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';

const state = {
  cfg: loadJson(LS_CFG, { url: '', token: '' }),
  resumen: null,
  img: null, // { base64, hash, mimeType, sizeKb, previewUrl }
  ocrComisionRecibo: null,
  rawRows: [], // matriz de filas del CSV/Excel
  headerRowIdx: 0,
  parsedLineas: [],
  extHasSaldoCol: false,
  extFilename: '',
  extSepDirective: null,
  excepciones: loadJson(LS_EXC, null),
  localLog: loadJson(LS_LOG, []),
  busy: false
};

/* ========================== UTILIDADES BÁSICAS ========================== */
const $ = (id) => document.getElementById(id);

function loadJson(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch (_) {
    return fallback;
  }
}

function saveJson(key, val) {
  try { localStorage.setItem(key, JSON.stringify(val)); } catch (_) {}
}

function esc(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function round2(n) {
  const x = Number(n) || 0;
  return Math.round((x + (x >= 0 ? 1e-9 : -1e-9)) * 100) / 100;
}

function fmtMoney(n, moneda = 'Bs') {
  const v = round2(n);
  const s = v.toLocaleString('es-VE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  return moneda ? `${s} ${moneda}` : s;
}

function todayISO() {
  const d = new Date();
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function pad2(v) {
  return String(Number(v)).padStart(2, '0');
}

function parseNumero(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  let s = String(val).replace(/\u00A0/g, ' ').trim();
  if (!s) return 0;
  let neg = false;
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1).trim(); }
  // Elimina prefijos/sufijos de moneda (ej. "Bs. -32.500,00" sin dejar el punto de "Bs.")
  s = s.replace(/^([+\-])?\s*(?:bs\.?|ves|usd|eur|[\$€])\s*/i, (_, sign) => sign || '');
  s = s.replace(/\s*(?:bs\.?|ves|usd|eur|[\$€])\s*$/i, '');
  s = s.replace(/[^0-9.,\-]/g, '');
  if (!s) return 0;
  if (s.includes('-')) { neg = true; s = s.replace(/-/g, ''); }
  const lc = s.lastIndexOf(',');
  const ld = s.lastIndexOf('.');
  if (lc !== -1 && ld !== -1) {
    s = lc > ld ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  } else if (lc !== -1) {
    const dec = s.slice(lc + 1);
    s = (dec.length === 1 || dec.length === 2) ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  } else if (ld !== -1 && s.split('.').length > 2) {
    s = s.replace(/\./g, '');
  }
  const num = parseFloat(s);
  if (!Number.isFinite(num)) return 0;
  return neg ? -num : num;
}

function normalizarFechaISO(val) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number' && val > 20000 && val < 80000) {
    // Número de serie de Excel (base 1899-12-30 en UTC para evitar desfases)
    const utcMs = Date.UTC(1899, 11, 30) + Math.round(val) * 86400000;
    const d = new Date(utcMs);
    return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
  }
  const s = String(val).trim();
  let m;
  if ((m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/))) {
    return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  }
  if ((m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/))) {
    return `${m[3]}-${pad2(m[2])}-${pad2(m[1])}`;
  }
  if ((m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2})$/))) {
    const yy = Number(m[3]);
    return `${yy >= 70 ? 1900 + yy : 2000 + yy}-${pad2(m[2])}-${pad2(m[1])}`;
  }
  return '';
}

function normalizarHeader(txt) {
  return String(txt || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
}

let toastTimer = null;
function toast(msg, kind = '') {
  const el = $('toast');
  el.textContent = msg;
  el.className = `toast ${kind}`;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.add('hidden'), 3600);
}

function setStatus(txt) {
  $('statusLine').textContent = txt;
}

function pushLocalLog(entry) {
  state.localLog.unshift({
    ts: new Date().toLocaleString('es-VE'),
    ...entry
  });
  state.localLog = state.localLog.slice(0, 40);
  saveJson(LS_LOG, state.localLog);
  renderLocalLog();
}

/* =========================== CLIENTE HTTP API =========================== */
function hasConfig() {
  return Boolean(state.cfg.url && state.cfg.token);
}

async function apiCall(action, payload = {}) {
  if (!hasConfig()) {
    openSettings();
    throw new Error('Configura tu URL /exec y APP_API_TOKEN primero.');
  }
  const resp = await fetch(state.cfg.url, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    redirect: 'follow',
    body: JSON.stringify({
      token: state.cfg.token,
      action,
      ...payload
    })
  });
  const txt = await resp.text();
  let json;
  try {
    json = JSON.parse(txt);
  } catch (_) {
    throw new Error('Respuesta no válida del servidor (verifica que la URL termine en /exec y tenga acceso "Cualquier usuario").');
  }
  if (!json.ok && !json.bloqueado) {
    throw new Error(json.error || 'Error en la operación.');
  }
  return json;
}

/* ============================ NAVEGACIÓN UI ============================ */
function goTab(tabName, mode = null) {
  document.querySelectorAll('.tab-panel').forEach((p) => p.classList.toggle('active', p.id === `tab-${tabName}`));
  document.querySelectorAll('.nav-btn').forEach((b) => b.classList.toggle('active', b.dataset.tab === tabName));
  if (tabName === 'precarga' && mode) setPrecargaMode(mode);
  window.scrollTo({ top: 0, behavior: 'instant' });
}

function setPrecargaMode(mode) {
  const isPrc = mode !== 'manual';
  $('segPrecarga').classList.toggle('active', isPrc);
  $('segManual').classList.toggle('active', !isPrc);
  $('panelPrecarga').classList.toggle('hidden', !isPrc);
  $('panelManual').classList.toggle('hidden', isPrc);
}

function openSettings() {
  $('cfgApiUrl').value = state.cfg.url || '';
  $('cfgApiToken').value = state.cfg.token || '';
  $('cfgShowToken').checked = false;
  $('cfgApiToken').type = 'password';
  $('settingsModal').classList.remove('hidden');
}

function closeSettings() {
  $('settingsModal').classList.add('hidden');
}

/* ======================= CARGA DE RESUMEN Y COMBOS ====================== */
async function refreshResumen(silent = false) {
  if (!hasConfig()) {
    $('setupBanner').classList.remove('hidden');
    setStatus('Sin configurar');
    return;
  }
  $('setupBanner').classList.add('hidden');
  setStatus('Sincronizando…');
  try {
    const res = await apiCall('resumen');
    state.resumen = res.data;
    populateSelects();
    renderResumen();
    setStatus(`Conectado · ${res.data.fechaServidor}`);
    if (!silent) toast('Datos actualizados', 'ok');
  } catch (err) {
    setStatus('Error de conexión');
    if (!silent) toast(err.message, 'err');
  }
}

function populateSelects() {
  const cuentas = (state.resumen && state.resumen.cuentas) || [];
  const optsCuenta = cuentas.map((c) =>
    `<option value="${esc(c.idCuenta)}">${esc(c.idCuenta)} · ${esc(c.alias || c.banco)}</option>`
  ).join('');

  $('resumenCuentaFilter').innerHTML = `<option value="">Todas las cuentas</option>${optsCuenta}`;
  ['prcCuenta', 'manCuenta', 'extCuenta', 'audCuenta'].forEach((id) => {
    const prev = $(id).value;
    $(id).innerHTML = optsCuenta || '<option value="">Sin cuentas</option>';
    if (prev && cuentas.some((c) => c.idCuenta === prev)) $(id).value = prev;
  });

  filterCategorias('prcCategoria', $('prcTipo').value);
  filterCategorias('manCategoria', $('manTipo').value);
  filterCategorias('posCategoria', 'Ingreso');

  const tasa = state.resumen?.configResumen?.tasaBcvRef || 0;
  $('badgeBcv').textContent = tasa > 0 ? `BCV: ${fmtMoney(tasa, 'Bs')}` : 'BCV: —';
  if (!$('manTasaBcv').value && tasa > 0) $('manTasaBcv').value = String(tasa);
  updateComisionEstimadaUI();
}

function filterCategorias(selectId, tipo) {
  const cats = (state.resumen && state.resumen.categorias) || [];
  const filtradas = cats.filter((c) => c.tipoAplicable === 'Ambos' || c.tipoAplicable === tipo);
  const prev = $(selectId).value;
  $(selectId).innerHTML = (filtradas.length ? filtradas : [{ nombre: 'Otros' }])
    .map((c) => `<option value="${esc(c.nombre)}">${esc(c.nombre)}</option>`).join('');
  if (prev && filtradas.some((c) => c.nombre === prev)) $(selectId).value = prev;
}

function pillClassForEstado(est) {
  if (est === 'OK') return 'pill-ok';
  if (est === 'OK_Con_Alertas') return 'pill-warn';
  if (est === 'Descuadrado' || est === 'Bloqueado') return 'pill-err';
  return 'pill-muted';
}

function renderResumen() {
  const cont = $('resumenCards');
  if (!state.resumen || !state.resumen.cuentas.length) {
    cont.innerHTML = '<div class="card muted-center">No hay cuentas configuradas en la pestaña <code>Cuentas</code>.</div>';
    return;
  }
  const filtro = $('resumenCuentaFilter').value;
  const tasa = state.resumen.configResumen?.tasaBcvRef || 0;
  const list = filtro ? state.resumen.cuentas.filter((c) => c.idCuenta === filtro) : state.resumen.cuentas;

  cont.innerHTML = list.map((c) => {
    const usd = tasa > 0 ? fmtMoney(c.saldoBancarioConfirmado / tasa, 'USD') : '—';
    const lote = c.ultimoLote;
    const loteBadge = lote
      ? `<span class="pill ${pillClassForEstado(lote.estado)}">${esc(lote.idLote)} · ${esc(lote.estado)}</span>`
      : '<span class="pill pill-muted">Sin lotes</span>';

    return `
      <div class="card">
        <div class="row-between">
          <div>
            <strong>${esc(c.alias || c.banco)}</strong>
            <div class="small muted">${esc(c.idCuenta)} · ${esc(c.banco)}</div>
          </div>
          ${loteBadge}
        </div>
        <div style="margin-top:10px;">
          <div class="kpi-label">Saldo bancario confirmado (solo Movimientos)</div>
          <div class="balance-main">${fmtMoney(c.saldoBancarioConfirmado, c.moneda === 'VES' ? 'Bs' : c.moneda)}</div>
          <div class="small muted">Ref. USD: ${usd}</div>
        </div>
        <div class="kpi-grid">
          <div class="kpi-box">
            <div class="kpi-label">En tránsito · Ingresos</div>
            <div class="kpi-value ok">+${fmtMoney(c.enTransitoIngresos, 'Bs')}</div>
          </div>
          <div class="kpi-box">
            <div class="kpi-label">En tránsito · Salidas</div>
            <div class="kpi-value err">-${fmtMoney(c.enTransitoSalidas, 'Bs')}</div>
          </div>
          <div class="kpi-box">
            <div class="kpi-label">Precargas pend. / vencidas</div>
            <div class="kpi-value ${c.precargasVencidas > 0 ? 'warn' : ''}">${c.precargasPendientes} / ${c.precargasVencidas}</div>
          </div>
          <div class="kpi-box">
            <div class="kpi-label">Banco sin precarga</div>
            <div class="kpi-value ${c.sinPrecargaCount > 0 ? 'warn' : ''}">${c.sinPrecargaCount}</div>
          </div>
        </div>
        ${lote ? `<div class="small muted" style="margin-top:8px;">Último cierre (${esc(lote.periodo)}): dif. ${fmtMoney(lote.diferenciaBs, 'Bs')} · ${lote.alertasCount} alerta(s)</div>` : ''}
      </div>
    `;
  }).join('');
}

/* ==================== IMAGEN: COMPRESIÓN JPEG + SHA-256 ================= */
function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunk = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

async function sha256Hex(buffer) {
  if (!window.crypto || !crypto.subtle) return '';
  const digest = await crypto.subtle.digest('SHA-256', buffer);
  return Array.from(new Uint8Array(digest)).map((b) => b.toString(16).padStart(2, '0')).join('');
}

async function compressToJpeg(file, maxSide = 1280, quality = 0.82) {
  let bitmap;
  if ('createImageBitmap' in window) {
    bitmap = await createImageBitmap(file);
  } else {
    bitmap = await new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const im = new Image();
      im.onload = () => { URL.revokeObjectURL(url); resolve(im); };
      im.onerror = reject;
      im.src = url;
    });
  }
  let w = bitmap.width;
  let h = bitmap.height;
  if (Math.max(w, h) > maxSide) {
    const scale = maxSide / Math.max(w, h);
    w = Math.round(w * scale);
    h = Math.round(h * scale);
  }
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, w, h);
  ctx.drawImage(bitmap, 0, 0, w, h);
  if (bitmap.close) bitmap.close();

  const blob = await new Promise((resolve, reject) => {
    canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('No se pudo comprimir la imagen.'))), 'image/jpeg', quality);
  });
  return blob;
}

async function handleImageSelected(file) {
  if (!file) return;
  clearOcrAlert();
  try {
    const blob = await compressToJpeg(file, 1280, 0.82);
    const buf = await blob.arrayBuffer();
    const hash = await sha256Hex(buf);
    const base64 = arrayBufferToBase64(buf);
    if (state.img && state.img.previewUrl) URL.revokeObjectURL(state.img.previewUrl);
    const previewUrl = URL.createObjectURL(blob);

    state.img = {
      base64,
      hash,
      mimeType: 'image/jpeg',
      sizeKb: Math.round(blob.size / 1024),
      previewUrl
    };
    state.ocrComisionRecibo = null;

    $('imgPreview').src = previewUrl;
    $('imgSizeInfo').textContent = `JPEG comprimido: ${state.img.sizeKb} KB`;
    $('imgHashInfo').textContent = hash ? `SHA-256: ${hash.slice(0, 20)}…` : 'SHA-256 calculado en servidor';
    $('imgPreviewWrap').classList.remove('hidden');
    $('btnClearImg').classList.remove('hidden');
    $('btnAnalizarImg').disabled = false;
    $('hashBadge').classList.toggle('hidden', !hash);
    toast('Imagen lista para analizar o precargar', 'ok');
  } catch (err) {
    toast(`Error con imagen: ${err.message}`, 'err');
  }
}

function clearImage() {
  if (state.img && state.img.previewUrl) URL.revokeObjectURL(state.img.previewUrl);
  state.img = null;
  state.ocrComisionRecibo = null;
  $('inputImagen').value = '';
  $('imgPreviewWrap').classList.add('hidden');
  $('btnClearImg').classList.add('hidden');
  $('btnAnalizarImg').disabled = true;
  $('btnGuardarPrecarga').disabled = false;
  $('hashBadge').classList.add('hidden');
  clearOcrAlert();
  updateComisionEstimadaUI();
}

function showOcrAlert(msg, kind = 'warn') {
  const el = $('ocrAlert');
  el.textContent = msg;
  el.className = `alert alert-${kind}`;
}
function clearOcrAlert() {
  $('ocrAlert').className = 'alert hidden';
}

async function analizarImagenConIA() {
  if (!state.img || state.busy) return;
  state.busy = true;
  $('btnAnalizarImg').disabled = true;
  $('btnAnalizarImg').textContent = 'Analizando…';
  clearOcrAlert();

  try {
    const res = await apiCall('analizar_imagen', {
      imagenBase64: state.img.base64,
      hashImagen: state.img.hash,
      mimeType: state.img.mimeType
    });
    const d = res.data;
    if (d.bloqueadoDuplicado) {
      const ex = d.precargaExistente;
      showOcrAlert(`DUPLICADO BLOQUEADO: ${d.mensaje} Monto: ${fmtMoney(ex.montoBs, 'Bs')}.`, 'err');
      $('btnGuardarPrecarga').disabled = true;
      toast('Captura duplicada detectada antes de usar IA', 'err');
      return;
    }
    $('btnGuardarPrecarga').disabled = false;
    const o = d.datos || {};
    if (o.monto !== null && o.monto !== undefined) $('prcMonto').value = String(o.monto).replace('.', ',');
    if (o.fecha && normalizarFechaISO(o.fecha)) $('prcFecha').value = normalizarFechaISO(o.fecha);
    if (o.referencia) $('prcRef').value = String(o.referencia);
    if (o.concepto) $('prcConcepto').value = String(o.concepto);
    if (o.es_pago_movil === true) $('prcMedio').value = 'Pago Móvil';
    if (typeof o.es_mismo_banco === 'boolean') $('prcMismoBanco').checked = o.es_mismo_banco;
    state.ocrComisionRecibo = (o.comision_en_recibo !== null && o.comision_en_recibo !== undefined)
      ? round2(parseNumero(o.comision_en_recibo))
      : null;

    updateComisionEstimadaUI();
    showOcrAlert('Datos extraídos. Verifica Cuenta, Tipo (Ingreso/Salida) y Categoría antes de guardar.', 'ok');
    toast('Comprobante leído correctamente', 'ok');
  } catch (err) {
    showOcrAlert(err.message, 'err');
    toast(err.message, 'err');
  } finally {
    state.busy = false;
    $('btnAnalizarImg').textContent = 'Leer con IA';
    $('btnAnalizarImg').disabled = !state.img;
  }
}

function updateComisionEstimadaUI() {
  const show = $('prcTipo').value === 'Salida' && $('prcMedio').value === 'Pago Móvil';
  $('pmComisionBox').classList.toggle('hidden', !show);
  if (!show) return;

  const monto = round2(parseNumero($('prcMonto').value));
  const cfg = state.resumen?.configResumen || {};
  let com = 0;
  if (state.ocrComisionRecibo !== null) {
    com = state.ocrComisionRecibo;
  } else if (monto > 0) {
    if ($('prcMismoBanco').checked) {
      com = round2(monto * ((cfg.porcComisionPmMismoBanco || 0) / 100));
    } else {
      com = round2(Math.max(monto * ((cfg.porcComisionPmOtroBanco || 0) / 100), cfg.comisionMinPmBs || 0));
    }
  }
  $('prcComisionEst').textContent = fmtMoney(com, 'Bs');
}

/* ==================== GUARDAR PRECARGA / MOVIMIENTO ==================== */
async function submitPrecarga(e, forceDup = false) {
  if (e) e.preventDefault();
  if (state.busy) return;
  const montoBs = round2(parseNumero($('prcMonto').value));
  if (montoBs <= 0) return toast('Ingresa un monto mayor a 0', 'err');

  state.busy = true;
  $('btnGuardarPrecarga').disabled = true;
  $('btnGuardarPrecarga').textContent = 'Guardando…';

  try {
    const payload = {
      cuenta: $('prcCuenta').value,
      tipo: $('prcTipo').value,
      montoBs,
      fechaOperacionEst: $('prcFecha').value,
      medio: $('prcMedio').value,
      categoria: $('prcCategoria').value,
      referenciaReportada: $('prcRef').value.trim(),
      concepto: $('prcConcepto').value.trim(),
      notas: $('prcNotas').value.trim(),
      origen: state.img ? 'Imagen' : 'Manual',
      esMismoBanco: $('prcMismoBanco').checked,
      confirmarPosibleDuplicado: forceDup
    };
    if (state.img) {
      payload.imagenBase64 = state.img.base64;
      payload.hashImagen = state.img.hash;
      payload.mimeType = state.img.mimeType;
    }

    const res = await apiCall('registrar_precarga', payload);
    const d = res.data;
    if (!d.guardado && d.requiereConfirmacion) {
      const simTxt = (d.precargaSimilar && typeof d.precargaSimilar === 'object')
        ? `${d.precargaSimilar.idPrecarga || ''} (${fmtMoney(d.precargaSimilar.montoBs || 0, 'Bs')} · ${d.precargaSimilar.fecha || ''})`.trim()
        : String(d.precargaSimilar || '');
      const ok = confirm(`Posible precarga duplicada similar a ${simTxt}. ¿Guardar de todas formas?`);
      state.busy = false;
      $('btnGuardarPrecarga').disabled = false;
      $('btnGuardarPrecarga').textContent = 'Guardar precarga (no afecta saldo)';
      if (ok) return submitPrecarga(null, true);
      return;
    }

    pushLocalLog({
      kind: payload.tipo,
      title: `Precarga ${d.idPrecarga} (${payload.origen})`,
      detail: `${payload.cuenta} · ${fmtMoney(montoBs, 'Bs')} · ${payload.categoria}`
    });
    toast(`Precarga ${d.idPrecarga} guardada (límite ${d.fechaLimiteRevision})`, 'ok');
    $('formPrecarga').reset();
    $('prcFecha').value = todayISO();
    clearImage();
    filterCategorias('prcCategoria', $('prcTipo').value);
    updateComisionEstimadaUI();
    refreshResumen(true);
  } catch (err) {
    toast(err.message, 'err');
  } finally {
    state.busy = false;
    $('btnGuardarPrecarga').disabled = false;
    $('btnGuardarPrecarga').textContent = 'Guardar precarga (no afecta saldo)';
  }
}

async function submitManual(e) {
  e.preventDefault();
  if (state.busy) return;
  const montoBs = round2(parseNumero($('manMonto').value));
  if (montoBs <= 0) return toast('Ingresa un monto mayor a 0', 'err');

  state.busy = true;
  $('btnGuardarManual').disabled = true;
  $('btnGuardarManual').textContent = 'Registrando…';

  try {
    const comisionManualBs = round2(parseNumero($('manComision').value));
    const tasaBcv = parseNumero($('manTasaBcv').value);
    const payload = {
      cuenta: $('manCuenta').value,
      tipo: $('manTipo').value,
      montoBs,
      fechaOperacion: $('manFecha').value,
      hora: $('manHora').value,
      medio: $('manMedio').value,
      categoria: $('manCategoria').value,
      referencia: $('manRef').value.trim(),
      beneficiarioOrigen: $('manBenef').value.trim(),
      concepto: $('manConcepto').value.trim(),
      notas: $('manNotas').value.trim(),
      comisionManualBs: comisionManualBs > 0 ? comisionManualBs : 0,
      tasaBcv: tasaBcv > 0 ? tasaBcv : '',
      conciliado: $('manConciliado').checked
    };
    const res = await apiCall('registrar_movimiento_manual', payload);
    const d = res.data;
    pushLocalLog({
      kind: payload.tipo,
      title: `Movimiento ${d.idMov}${d.idMovComision ? ' + ' + d.idMovComision : ''}`,
      detail: `${payload.cuenta} · ${fmtMoney(montoBs, 'Bs')} · ${payload.categoria}`
    });
    toast(`Movimiento ${d.idMov} registrado`, 'ok');
    $('formManual').reset();
    $('manFecha').value = todayISO();
    populateSelects();
    refreshResumen(true);
  } catch (err) {
    toast(err.message, 'err');
  } finally {
    state.busy = false;
    $('btnGuardarManual').disabled = false;
    $('btnGuardarManual').textContent = 'Registrar movimiento directo';
  }
}

/* ==================== PARSER CSV / EXCEL (CON MAPEO) ==================== */
function extractSepDirective(text) {
  // Soporta directiva Excel al inicio del archivo: SEP=, | SEP=; | SEP=| | SEP=\t
  const m = text.match(/^\s*sep=([^\r\n])\s*(?:\r?\n|$)/i);
  if (!m) return { sep: null, body: text };
  return { sep: m[1], body: text.slice(m[0].length) };
}

function detectDelimiter(text) {
  const sample = text.split(/\r?\n/).filter((l) => l.trim()).slice(0, 8).join('\n');
  const counts = {
    ';': (sample.match(/;/g) || []).length,
    ',': (sample.match(/,/g) || []).length,
    '\t': (sample.match(/\t/g) || []).length,
    '|': (sample.match(/\|/g) || []).length
  };
  const best = Object.entries(counts).sort((a, b) => b[1] - a[1])[0];
  return (best && best[1] > 0) ? best[0] : ';';
}

function parseCSV(text, delim) {
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const nxt = text[i + 1];
    if (inQuotes) {
      if (ch === '"' && nxt === '"') { field += '"'; i++; }
      else if (ch === '"') inQuotes = false;
      else field += ch;
    } else {
      if (ch === '"') inQuotes = true;
      else if (ch === delim) { row.push(field.trim()); field = ''; }
      else if (ch === '\r' && nxt === '\n') { row.push(field.trim()); rows.push(row); row = []; field = ''; i++; }
      else if (ch === '\n' || ch === '\r') { row.push(field.trim()); rows.push(row); row = []; field = ''; }
      else field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) { row.push(field.trim()); rows.push(row); }
  return rows.filter((r) => r.some((c) => String(c || '').trim() !== ''));
}

function loadSheetJS() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = SHEETJS_CDN;
    s.onload = () => resolve(window.XLSX);
    s.onerror = () => reject(new Error('No se pudo cargar el lector de Excel. Exporta el extracto como CSV (funciona sin conexión).'));
    document.head.appendChild(s);
  });
}

function getSaldoInicialKey(cuenta, periodo) {
  return `${LS_SINI_PREFIX}${cuenta}_${periodo}`;
}

function tryAutoSelectCuentaFromFilename(filename) {
  const m = String(filename || '').match(/(?:x{2,}|\*{2,}|_)(\d{4})\b/i);
  if (!m) return false;
  const last4 = m[1];
  const sel = $('extCuenta');
  for (const opt of sel.options) {
    if (opt.textContent.includes(last4) || opt.value.includes(last4)) {
      if (sel.value !== opt.value) {
        sel.value = opt.value;
        if (!$('extSaldoInicial').dataset.edited) {
          $('extSaldoInicial').value = '';
          delete $('extSaldoInicial').dataset.restored;
        }
      }
      return true;
    }
  }
  return false;
}

function restoreSavedSaldoInicial(cuenta, periodo) {
  if (!cuenta || !/^\d{4}-\d{2}$/.test(periodo || '')) return false;
  const saved = loadJson(getSaldoInicialKey(cuenta, periodo), null);
  if (saved && saved.saldoInicial !== undefined && saved.saldoInicial !== null && saved.saldoInicial !== '') {
    if (!$('extSaldoInicial').dataset.edited) {
      $('extSaldoInicial').value = String(saved.saldoInicial).replace('.', ',');
      $('extSaldoInicial').dataset.restored = '1';
      return true;
    }
  }
  return false;
}

async function handleExtractoFile(file) {
  if (!file) return;
  state.extFilename = file.name;
  state.extSepDirective = null;
  $('extFileInfo').textContent = `Leyendo ${file.name}…`;
  try {
    const ext = file.name.split('.').pop().toLowerCase();
    const buf = await file.arrayBuffer();
    let rows = [];
    let delimInfo = '';
    if (ext === 'xlsx' || ext === 'xls') {
      const XLSX = await loadSheetJS();
      const wb = XLSX.read(buf, { type: 'array', cellDates: false });
      const ws = wb.Sheets[wb.SheetNames[0]];
      rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' })
        .filter((r) => r.some((c) => String(c ?? '').trim() !== ''));
    } else {
      let text;
      try {
        text = new TextDecoder('utf-8', { fatal: true }).decode(buf);
      } catch (_) {
        text = new TextDecoder('windows-1252').decode(buf);
      }
      text = text.replace(/^\uFEFF/, '');
      const sepInfo = extractSepDirective(text);
      state.extSepDirective = sepInfo.sep;
      const delim = sepInfo.sep || detectDelimiter(sepInfo.body);
      delimInfo = ` · sep "${delim === '\t' ? 'TAB' : delim}"${sepInfo.sep ? ' (SEP=)' : ''}`;
      rows = parseCSV(sepInfo.body, delim);
    }

    if (rows.length < 2) throw new Error('El archivo no tiene suficientes filas.');
    tryAutoSelectCuentaFromFilename(file.name);
    state.rawRows = rows;
    state.headerRowIdx = detectHeaderRowIndex(rows);

    $('extFileInfo').textContent = `${file.name} · ${rows.length} fila(s)${delimInfo}`;
    $('extMapperCard').classList.remove('hidden');
    populateHeaderRowSelect();
    const presetHit = applyColumnOptionsAndAutoMap();
    // Si el mapeo coincide con el preset guardado o es el formato estándar de 4 columnas, colapsa el detalle
    const stdOk = $('mapFecha').value !== '' &&
      (($('mapAmountMode').value === 'one' && $('mapMontoUnico').value !== '') ||
       ($('mapAmountMode').value === 'two' && ($('mapDebito').value !== '' || $('mapCredito').value !== '')));
    if (presetHit || stdOk) {
      $('mapperBody').classList.add('hidden');
      $('btnToggleMapper').textContent = 'Mostrar';
    } else {
      $('mapperBody').classList.remove('hidden');
      $('btnToggleMapper').textContent = 'Ocultar';
    }
    reparseExtracto();
  } catch (err) {
    $('extFileInfo').textContent = err.message;
    toast(err.message, 'err');
  }
}

function detectHeaderRowIndex(rows) {
  const limit = Math.min(rows.length, 15);
  let bestIdx = 0;
  let bestScore = -1;
  for (let i = 0; i < limit; i++) {
    const joined = rows[i].map(normalizarHeader).join(' ');
    let score = 0;
    if (joined.includes('fecha')) score += 3;
    if (joined.includes('ref')) score += 2;
    if (joined.includes('desc') || joined.includes('concepto') || joined.includes('detalle')) score += 2;
    if (joined.includes('debito') || joined.includes('cargo') || joined.includes('debe')) score += 2;
    if (joined.includes('credito') || joined.includes('abono') || joined.includes('haber')) score += 2;
    if (joined.includes('saldo')) score += 1;
    if (joined.includes('monto') || joined.includes('importe')) score += 2;
    if (score > bestScore) { bestScore = score; bestIdx = i; }
  }
  return bestIdx;
}

function populateHeaderRowSelect() {
  const limit = Math.min(state.rawRows.length, 16);
  let html = '';
  for (let i = 0; i < limit; i++) {
    const preview = state.rawRows[i].slice(0, 4).join(' | ').slice(0, 50);
    html += `<option value="${i}">Fila ${i + 1}: ${esc(preview)}</option>`;
  }
  $('mapHeaderRow').innerHTML = html;
  $('mapHeaderRow').value = String(state.headerRowIdx);
}

function findColIdx(headers, terms) {
  for (let i = 0; i < headers.length; i++) {
    const h = normalizarHeader(headers[i]);
    if (terms.some((t) => h.includes(t))) return String(i);
  }
  return '';
}

function applyColumnOptionsAndAutoMap() {
  const headers = state.rawRows[state.headerRowIdx] || [];
  const opts = '<option value="">— No usar —</option>' +
    headers.map((h, i) => `<option value="${i}">${i + 1}: ${esc(String(h || 'Col ' + (i + 1)))}</option>`).join('');

  ['mapFecha', 'mapRef', 'mapDesc', 'mapDebito', 'mapCredito', 'mapMontoUnico', 'mapSaldo'].forEach((id) => {
    $(id).innerHTML = opts;
  });

  const cuenta = $('extCuenta').value;
  const headerSig = headers.map(normalizarHeader).join('|');
  const saved = loadJson(LS_MAP_PREFIX + cuenta, null);
  let presetHit = false;
  if (saved && saved.headerCount === headers.length && (!saved.headerSig || saved.headerSig === headerSig)) {
    $('mapFecha').value = saved.fecha;
    $('mapRef').value = saved.ref;
    $('mapDesc').value = saved.desc;
    $('mapAmountMode').value = saved.mode;
    $('mapDebito').value = saved.debito;
    $('mapCredito').value = saved.credito;
    $('mapMontoUnico').value = saved.montoUnico;
    $('mapSaldo').value = saved.saldo;
    presetHit = true;
  } else {
    $('mapFecha').value = findColIdx(headers, ['fecha']);
    $('mapRef').value = findColIdx(headers, ['referencia', 'ref', 'comprobante', 'documento']);
    $('mapDesc').value = findColIdx(headers, ['descripcion', 'concepto', 'detalle', 'movimiento']);
    const deb = findColIdx(headers, ['debito', 'cargo', 'debe', 'egreso', 'salida', 'retiro']);
    const cre = findColIdx(headers, ['credito', 'abono', 'haber', 'ingreso', 'deposito']);
    const uni = findColIdx(headers, ['monto', 'importe', 'valor']);
    if (deb !== '' || cre !== '') {
      $('mapAmountMode').value = 'two';
      $('mapDebito').value = deb;
      $('mapCredito').value = cre;
    } else {
      $('mapAmountMode').value = 'one';
      $('mapMontoUnico').value = uni;
    }
    $('mapSaldo').value = findColIdx(headers, ['saldo']);
  }
  toggleAmountModeUI();
  return presetHit;
}

function toggleAmountModeUI() {
  const two = $('mapAmountMode').value === 'two';
  $('twoColWrap').classList.toggle('hidden', !two);
  $('oneColWrap').classList.toggle('hidden', two);
}

function reparseExtracto() {
  const iFecha = $('mapFecha').value;
  const iRef = $('mapRef').value;
  const iDesc = $('mapDesc').value;
  const mode = $('mapAmountMode').value;
  const iDeb = $('mapDebito').value;
  const iCre = $('mapCredito').value;
  const iUni = $('mapMontoUnico').value;
  const iSaldo = $('mapSaldo').value;

  const lineas = [];
  let sumDeb = 0;
  let sumCre = 0;
  let minF = '9999-99-99';
  let maxF = '0000-00-00';

  if (iFecha !== '') {
    for (let r = state.headerRowIdx + 1; r < state.rawRows.length; r++) {
      const row = state.rawRows[r];
      const f = normalizarFechaISO(row[Number(iFecha)]);
      if (!f) continue;

      let debito = 0;
      let credito = 0;
      if (mode === 'two') {
        debito = iDeb !== '' ? round2(Math.abs(parseNumero(row[Number(iDeb)]))) : 0;
        credito = iCre !== '' ? round2(Math.abs(parseNumero(row[Number(iCre)]))) : 0;
      } else if (iUni !== '') {
        const m = round2(parseNumero(row[Number(iUni)]));
        if (m < 0) debito = Math.abs(m);
        else if (m > 0) credito = m;
      }
      if (debito === 0 && credito === 0) continue;

      const rawSaldo = iSaldo !== '' ? row[Number(iSaldo)] : '';
      const hasSaldo = rawSaldo !== '' && rawSaldo !== null && rawSaldo !== undefined;
      const saldoDespues = hasSaldo ? round2(parseNumero(rawSaldo)) : null;

      lineas.push({
        fecha: f,
        referencia: iRef !== '' ? String(row[Number(iRef)] ?? '').trim() : '',
        descripcion: iDesc !== '' ? String(row[Number(iDesc)] ?? '').trim() : '',
        debito,
        credito,
        saldoDespues
      });
      sumDeb = round2(sumDeb + debito);
      sumCre = round2(sumCre + credito);
      if (f < minF) minF = f;
      if (f > maxF) maxF = f;
    }
  }

  state.parsedLineas = lineas;
  state.extHasSaldoCol = iSaldo !== '' && lineas.some((l) => l.saldoDespues !== null);
  const badgeEl = $('mapSummaryBadge');
  if (badgeEl) {
    const modoTxt = mode === 'two' ? '2 cols (D/C)' : '1 col con signo';
    const saldoTxt = state.extHasSaldoCol ? 'con Saldo' : 'sin Saldo';
    badgeEl.textContent = `${modoTxt} · ${saldoTxt}`;
    badgeEl.className = 'pill pill-ok';
  }
  if (lineas.length > 0) {
    $('extFechaDesde').value = minF;
    $('extFechaHasta').value = maxF;
    const periodo = minF.slice(0, 7);
    $('extPeriodo').value = periodo;

    // Auto-sugerir saldo inicial y final si hay columna Saldo después
    const first = lineas[0];
    const last = lineas[lineas.length - 1];
    if (first.saldoDespues !== null && last.saldoDespues !== null) {
      const asc = first.fecha <= last.fecha;
      const cronoFirst = asc ? first : last;
      const cronoLast = asc ? last : first;
      if (!$('extSaldoInicial').dataset.edited) {
        const sugIni = round2(cronoFirst.saldoDespues - cronoFirst.credito + cronoFirst.debito);
        $('extSaldoInicial').value = String(sugIni).replace('.', ',');
        delete $('extSaldoInicial').dataset.restored;
      }
      if (!$('extSaldoFinal').dataset.edited) {
        $('extSaldoFinal').value = String(cronoLast.saldoDespues).replace('.', ',');
      }
    } else {
      // CSV sin columna Saldo (ej. Banesco): recupera Saldo Inicial guardado del mes
      restoreSavedSaldoInicial($('extCuenta').value, periodo);
    }
  }

  // Vista previa (primeras 5 filas)
  $('extPreviewTable').querySelector('tbody').innerHTML = lineas.slice(0, 5).map((l) => `
    <tr>
      <td>${esc(l.fecha)}</td>
      <td>${esc(l.referencia)}</td>
      <td>${esc(l.descripcion.slice(0, 26))}</td>
      <td>${fmtMoney(l.debito, '')}</td>
      <td>${fmtMoney(l.credito, '')}</td>
      <td>${l.saldoDespues !== null ? fmtMoney(l.saldoDespues, '') : '—'}</td>
    </tr>
  `).join('') || '<tr><td colspan="6" class="muted">Sin movimientos válidos con este mapeo.</td></tr>';

  updateControl1Preview(sumCre, sumDeb);
}

function countSameRefDebitPairs(lineas) {
  const byKey = new Map();
  for (const l of lineas) {
    if (l.debito > 0 && l.referencia) {
      const k = `${l.fecha}|${l.referencia}`;
      if (!byKey.has(k)) byKey.set(k, []);
      byKey.get(k).push(l);
    }
  }
  let labeledCom = 0;
  let sameDescPairs = 0;
  for (const grp of byKey.values()) {
    if (grp.length < 2) continue;
    const descs = grp.map((x) => normalizarHeader(x.descripcion));
    const hasComLabel = descs.some((d) => /\bcom\b|comision/.test(d));
    if (hasComLabel) {
      labeledCom++;
    } else if (descs[0] === descs[1] && descs[0].includes('pago movil')) {
      sameDescPairs++;
    }
  }
  return { labeledCom, sameDescPairs };
}

function updateControl1Preview(sumCreIn = null, sumDebIn = null) {
  const sumCre = sumCreIn !== null ? sumCreIn : round2(state.parsedLineas.reduce((a, l) => a + l.credito, 0));
  const sumDeb = sumDebIn !== null ? sumDebIn : round2(state.parsedLineas.reduce((a, l) => a + l.debito, 0));
  const neto = round2(sumCre - sumDeb);
  const rawIni = $('extSaldoInicial').value.trim();
  const rawFin = $('extSaldoFinal').value.trim();
  const hasIni = rawIni !== '';
  const hasFin = rawFin !== '';
  const sIni = hasIni ? round2(parseNumero(rawIni)) : 0;
  const sFin = hasFin ? round2(parseNumero(rawFin)) : 0;
  const esperado = round2(sIni + neto);
  const diff = round2(sFin - esperado);
  const ok = hasIni && hasFin && Math.abs(diff) <= 0.001;

  let statusLine;
  if (!hasIni || !hasFin) {
    const falta = !hasIni && !hasFin
      ? 'Ingresa Saldo inicial y Saldo final del banco'
      : (!hasIni ? 'Ingresa Saldo inicial (día 1 del mes)' : 'Ingresa Saldo final actual del banco');
    statusLine = `<span class="pill pill-warn">${falta}</span>`;
  } else {
    statusLine = `<span class="pill ${ok ? 'pill-ok' : 'pill-err'}">${ok ? 'Control 1 OK' : 'Desfase ' + fmtMoney(diff, 'Bs')}</span>`;
  }

  const notas = [];
  if ($('extSaldoInicial').dataset.restored === '1') {
    notas.push('Saldo inicial recuperado del último cierre de este mes (verifícalo si cambiaste de mes).');
  }
  if (!state.extHasSaldoCol) {
    notas.push('Este CSV no incluye columna Saldo: escribe el Saldo final que ves en el banco para validar Control 1.');
  }
  const { labeledCom, sameDescPairs } = countSameRefDebitPairs(state.parsedLineas);
  if (sameDescPairs > 0) {
    notas.push(`Aviso: ${sameDescPairs} par(es) de Pago Móvil comparten fecha, referencia y descripción (monto + comisión sin etiqueta "Com").`);
  } else if (labeledCom > 0) {
    notas.push(`Detectados ${labeledCom} par(es) Pago Móvil + comisión etiquetada.`);
  }

  $('extCheckBox').innerHTML = `
    <div><strong>${state.parsedLineas.length} línea(s)</strong> · Créditos: <strong>+${fmtMoney(sumCre, 'Bs')}</strong> · Débitos: <strong>-${fmtMoney(sumDeb, 'Bs')}</strong> · Neto: <strong>${neto >= 0 ? '+' : ''}${fmtMoney(neto, 'Bs')}</strong></div>
    <div style="margin-top:4px;">Esperado: <strong>${hasIni ? fmtMoney(esperado, 'Bs') : '—'}</strong> · Banco: <strong>${hasFin ? fmtMoney(sFin, 'Bs') : '—'}</strong> · ${statusLine}</div>
    ${notas.map((n) => `<div class="muted" style="margin-top:4px;">• ${esc(n)}</div>`).join('')}
  `;
}

async function importarExtracto() {
  if (state.busy) return;
  if (state.parsedLineas.length === 0) return toast('No hay líneas válidas para importar', 'err');

  const cuenta = $('extCuenta').value;
  const periodo = $('extPeriodo').value;
  if (!/^\d{4}-\d{2}$/.test(periodo)) return toast('Indica un periodo válido (YYYY-MM)', 'err');

  if ($('extSaldoInicial').value.trim() === '' || $('extSaldoFinal').value.trim() === '') {
    return toast('Ingresa Saldo inicial y Saldo final del banco (Bs) antes de importar', 'warn');
  }

  const headerRow = state.rawRows[state.headerRowIdx] || [];
  if ($('mapSavePreset').checked) {
    saveJson(LS_MAP_PREFIX + cuenta, {
      headerCount: headerRow.length,
      headerSig: headerRow.map(normalizarHeader).join('|'),
      fecha: $('mapFecha').value,
      ref: $('mapRef').value,
      desc: $('mapDesc').value,
      mode: $('mapAmountMode').value,
      debito: $('mapDebito').value,
      credito: $('mapCredito').value,
      montoUnico: $('mapMontoUnico').value,
      saldo: $('mapSaldo').value
    });
  }

  const saldoInicialNum = round2(parseNumero($('extSaldoInicial').value));
  const saldoFinalNum = round2(parseNumero($('extSaldoFinal').value));

  state.busy = true;
  $('btnImportarExtracto').disabled = true;
  $('btnImportarExtracto').textContent = 'Importando y auditando…';

  try {
    const res = await apiCall('importar_extracto', {
      cuenta,
      periodo,
      fechaDesde: $('extFechaDesde').value,
      fechaHasta: $('extFechaHasta').value,
      saldoInicial: saldoInicialNum,
      saldoFinalBanco: saldoFinalNum,
      lineas: state.parsedLineas
    });

    renderExtractoResult(res);
    if (res.bloqueado) {
      toast('Importación bloqueada por Control 1', 'err');
      return;
    }

    // Guarda Saldo inicial del mes para que mañana no tengas que reescribirlo
    saveJson(getSaldoInicialKey(cuenta, periodo), {
      saldoInicial: saldoInicialNum,
      updatedAt: todayISO()
    });
    delete $('extSaldoInicial').dataset.restored;

    state.excepciones = {
      cuenta,
      idLote: res.idLote,
      candidatosNivel2: res.candidatosNivel2 || [],
      sinPrecarga: res.sinPrecarga || [],
      precargasVencidas: res.precargasVencidas || []
    };
    saveJson(LS_EXC, state.excepciones);
    renderExcepciones();

    pushLocalLog({
      kind: 'Lote',
      title: `Lote ${res.idLote} (${res.estadoAuditoria})`,
      detail: `${cuenta} · nuevas=${res.lineasNuevas}, ausentes=${res.lineasAusentes}, dif=${fmtMoney(res.diferenciaBs, 'Bs')}`
    });
    toast(`Cierre ${res.idLote}: ${res.estadoAuditoria}`, res.estadoAuditoria === 'OK' ? 'ok' : 'warn');
    refreshResumen(true);
  } catch (err) {
    toast(err.message, 'err');
  } finally {
    state.busy = false;
    $('btnImportarExtracto').disabled = false;
    $('btnImportarExtracto').textContent = 'Importar extracto y auditar';
  }
}

function renderExtractoResult(res) {
  const card = $('extResultCard');
  card.classList.remove('hidden');
  if (res.bloqueado) {
    card.innerHTML = `
      <div class="row-between">
        <h2 class="section-title">Lote ${esc(res.idLote)}</h2>
        <span class="pill pill-err">Bloqueado</span>
      </div>
      <div class="alert alert-err">${esc(res.error)} (Desfase: ${fmtMoney(res.diferenciaInternaBs, 'Bs')})</div>
      ${(res.alertas || []).map((a) => `<div class="small muted">• ${esc(a)}</div>`).join('')}
    `;
    return;
  }

  card.innerHTML = `
    <div class="row-between">
      <h2 class="section-title">Resultado ${esc(res.idLote)}</h2>
      <span class="pill ${pillClassForEstado(res.estadoAuditoria)}">${esc(res.estadoAuditoria)}</span>
    </div>
    <div class="kpi-grid">
      <div class="kpi-box"><div class="kpi-label">Saldo Banco / Movimientos</div><div class="small"><strong>${fmtMoney(res.saldoFinalBanco, 'Bs')}</strong> / ${fmtMoney(res.saldoFinalMovimientos, 'Bs')}</div></div>
      <div class="kpi-box"><div class="kpi-label">Diferencia Bs</div><div class="kpi-value ${Math.abs(res.diferenciaBs) > 0.001 ? 'err' : 'ok'}">${fmtMoney(res.diferenciaBs, 'Bs')}</div></div>
      <div class="kpi-box"><div class="kpi-label">Nuevas / Ausentes / Alteradas</div><div class="small"><strong>${res.lineasNuevas}</strong> / ${res.lineasAusentes} / ${res.filasAlteradas}</div></div>
      <div class="kpi-box"><div class="kpi-label">Auto Nivel 1 / Comisiones</div><div class="small"><strong>${res.conciliadosNivel1}</strong> / ${res.comisionesAuto}</div></div>
    </div>
    ${(res.alertas || []).length ? `<div class="alert alert-warn">${res.alertas.map((a) => `• ${esc(a)}`).join('<br>')}</div>` : '<div class="alert alert-ok">Todos los controles de auditoría pasaron sin alertas.</div>'}
  `;
}

function renderExcepciones() {
  const exc = state.excepciones;
  const card = $('excepcionesCard');
  if (!exc || (!exc.candidatosNivel2.length && !exc.sinPrecarga.length && !exc.precargasVencidas.length)) {
    card.classList.add('hidden');
    return;
  }
  card.classList.remove('hidden');

  const cats = (state.resumen && state.resumen.categorias) || [{ nombre: 'Otros', tipoAplicable: 'Ambos' }];
  const catOptsFor = (tipo) => cats
    .filter((c) => c.tipoAplicable === 'Ambos' || c.tipoAplicable === tipo)
    .map((c) => `<option value="${esc(c.nombre)}">${esc(c.nombre)}</option>`).join('');

  $('excNivel2Wrap').innerHTML = exc.candidatosNivel2.length
    ? `<h3 class="section-subtitle">Nivel 2 · Coincidencias probables (${exc.candidatosNivel2.length})</h3>` +
      exc.candidatosNivel2.map((c, idx) => {
        const b = c.lineaBanco;
        const pOpts = c.precargasCandidatas.map((p) =>
          `<option value="${esc(p.idPrecarga)}">${esc(p.idPrecarga)} · ${esc(p.fecha)} · Ref:${esc(p.referencia)} · ${esc(p.concepto)}</option>`
        ).join('');
        return `
          <div class="exc-item" data-n2-idx="${idx}">
            <label class="checkbox-row">
              <input type="checkbox" class="n2-check" data-linea="${esc(b.idLinea)}">
              <span><strong>${esc(b.idLinea)}</strong> · ${esc(b.fecha)} · ${esc(b.tipo)} ${fmtMoney(b.montoBs, 'Bs')}</span>
            </label>
            <div class="small muted">Banco: ${esc(b.descripcion)} (Ref: ${esc(b.referencia || '—')})</div>
            <select class="input n2-prec-sel" data-linea="${esc(b.idLinea)}">${pOpts}</select>
          </div>
        `;
      }).join('')
    : '';

  $('excSinPrecWrap').innerHTML = exc.sinPrecarga.length
    ? `<h3 class="section-subtitle">Sin precarga (${exc.sinPrecarga.length})</h3>` +
      exc.sinPrecarga.map((b) => `
        <div class="exc-item" data-sp-linea="${esc(b.idLinea)}">
          <label class="checkbox-row">
            <input type="checkbox" class="sp-check" data-linea="${esc(b.idLinea)}">
            <span><strong>${esc(b.idLinea)}</strong> · ${esc(b.fecha)} · ${esc(b.tipo)} ${fmtMoney(b.montoBs, 'Bs')}</span>
          </label>
          <div class="small muted">${esc(b.descripcion)} (Ref: ${esc(b.referencia || '—')})</div>
          <div class="grid-2">
            <select class="input sp-medio" data-linea="${esc(b.idLinea)}">
              <option value="Otro">Otro</option>
              <option value="Pago Móvil">Pago Móvil</option>
              <option value="Transferencia">Transferencia</option>
              <option value="POS">POS</option>
              <option value="Comisión">Comisión</option>
              <option value="Efectivo">Efectivo</option>
            </select>
            <select class="input sp-cat" data-linea="${esc(b.idLinea)}">${catOptsFor(b.tipo)}</select>
          </div>
          <input class="input sp-concepto" data-linea="${esc(b.idLinea)}" type="text" value="${esc(b.descripcion)}" placeholder="Concepto">
        </div>
      `).join('')
    : '';

  $('excVencidasWrap').innerHTML = exc.precargasVencidas.length
    ? `<h3 class="section-subtitle">Precargas vencidas (${exc.precargasVencidas.length})</h3>` +
      exc.precargasVencidas.map((p) => `
        <div class="alert alert-warn"><strong>${esc(p.idPrecarga)}</strong> · ${esc(p.fechaOperacionEst)} (límite ${esc(p.fechaLimiteRevision)}) · ${esc(p.tipo)} ${fmtMoney(p.montoBs, 'Bs')} — ${esc(p.concepto)}</div>
      `).join('')
    : '';
}

async function aplicarExcepciones() {
  if (state.busy || !state.excepciones) return;
  const cuenta = state.excepciones.cuenta || $('extCuenta').value;
  const emparejamientos = [];
  const clasificaciones = [];
  const lotesPos = [];

  document.querySelectorAll('.n2-check:checked').forEach((chk) => {
    const idL = chk.dataset.linea;
    const sel = document.querySelector(`.n2-prec-sel[data-linea="${CSS.escape(idL)}"]`);
    if (sel && sel.value) emparejamientos.push({ idLineaBanco: idL, idPrecarga: sel.value });
  });

  document.querySelectorAll('.sp-check:checked').forEach((chk) => {
    const idL = chk.dataset.linea;
    const medio = document.querySelector(`.sp-medio[data-linea="${CSS.escape(idL)}"]`)?.value || 'Otro';
    const categoria = document.querySelector(`.sp-cat[data-linea="${CSS.escape(idL)}"]`)?.value || 'Otros';
    const concepto = document.querySelector(`.sp-concepto[data-linea="${CSS.escape(idL)}"]`)?.value || '';
    clasificaciones.push({ idLineaBanco: idL, medio, categoria, concepto });
  });

  const posLineaId = $('posLineaId').value.trim();
  const posPrecRaw = $('posPrecargasIds').value.trim();
  if (posLineaId && posPrecRaw) {
    const idsPrecargas = posPrecRaw.split(',').map((s) => s.trim()).filter(Boolean);
    if (idsPrecargas.length) {
      lotesPos.push({
        idLineaBanco: posLineaId,
        idsPrecargas,
        categoria: $('posCategoria').value || 'Ventas',
        concepto: $('posConcepto').value.trim()
      });
    }
  }

  if (!emparejamientos.length && !clasificaciones.length && !lotesPos.length) {
    return toast('Marca al menos una excepción o completa el bloque POS', 'warn');
  }

  state.busy = true;
  $('btnResolverExcepciones').disabled = true;
  $('btnResolverExcepciones').textContent = 'Aplicando…';

  try {
    const res = await apiCall('resolver_excepciones', {
      cuenta,
      emparejamientos,
      clasificaciones,
      lotesPos
    });
    const d = res.data;

    // Retirar los elementos ya resueltos de la bandeja local
    const resolvedN2 = new Set(emparejamientos.map((x) => x.idLineaBanco));
    const resolvedSp = new Set([
      ...clasificaciones.map((x) => x.idLineaBanco),
      ...lotesPos.map((x) => x.idLineaBanco)
    ]);
    state.excepciones.candidatosNivel2 = state.excepciones.candidatosNivel2.filter((x) => !resolvedN2.has(x.lineaBanco.idLinea));
    state.excepciones.sinPrecarga = state.excepciones.sinPrecarga.filter((x) => !resolvedSp.has(x.idLinea));
    saveJson(LS_EXC, state.excepciones);
    renderExcepciones();

    $('posLineaId').value = '';
    $('posPrecargasIds').value = '';
    $('posConcepto').value = '';

    toast(`Aplicadas: ${d.excepcionesAplicadas} · Estado: ${d.nuevoEstadoAuditoria || 'OK'} (dif ${fmtMoney(d.nuevaDiferenciaBs || 0, 'Bs')})`, 'ok');
    pushLocalLog({
      kind: 'Lote',
      title: `Excepciones resueltas (${d.excepcionesAplicadas})`,
      detail: `${cuenta} · ${d.nuevoEstadoAuditoria} · dif=${fmtMoney(d.nuevaDiferenciaBs || 0, 'Bs')}`
    });
    refreshResumen(true);
  } catch (err) {
    toast(err.message, 'err');
  } finally {
    state.busy = false;
    $('btnResolverExcepciones').disabled = false;
    $('btnResolverExcepciones').textContent = 'Aplicar excepciones seleccionadas';
  }
}

/* ==================== AUDITORÍA Y LOG LOCAL ==================== */
async function runAuditoriaIntegridad() {
  if (state.busy) return;
  const cuenta = $('audCuenta').value;
  if (!cuenta) return toast('Selecciona una cuenta', 'warn');

  state.busy = true;
  $('btnAuditarIntegridad').disabled = true;
  try {
    const res = await apiCall('auditar_integridad', { cuenta });
    const d = res.data;
    const clean = d.filasAlteradas === 0 && d.huerfanas === 0 && d.movEliminados === 0;
    const box = $('audResultBox');
    box.classList.remove('hidden');
    box.innerHTML = `
      <span class="pill ${clean ? 'pill-ok' : 'pill-err'}">${clean ? 'Integridad OK' : 'Alertas detectadas'}</span>
      <div class="small" style="margin-top:6px;">
        Filas alteradas: <strong>${d.filasAlteradas}</strong> ·
        Vínculos huérfanos: <strong>${d.huerfanas}</strong> ·
        Movimientos eliminados: <strong>${d.movEliminados}</strong>
      </div>
    `;
    toast(clean ? 'Integridad intacta' : 'Se detectaron alertas de integridad', clean ? 'ok' : 'err');
  } catch (err) {
    toast(err.message, 'err');
  } finally {
    state.busy = false;
    $('btnAuditarIntegridad').disabled = false;
  }
}

function renderLocalLog() {
  const el = $('localLogList');
  if (!state.localLog.length) {
    el.innerHTML = '<div class="small muted">Sin actividad registrada aún en este dispositivo.</div>';
    return;
  }
  el.innerHTML = state.localLog.map((x) => `
    <div class="log-item ${esc(x.kind)}">
      <div class="row-between"><strong>${esc(x.title)}</strong><span class="muted">${esc(x.ts)}</span></div>
      <div class="muted">${esc(x.detail)}</div>
    </div>
  `).join('');
}

/* ==================== WEB SHARE TARGET (ANDROID) ==================== */
async function checkSharedReceipt() {
  const params = new URLSearchParams(location.search);
  if (params.get('shared') !== '1' || !('caches' in window)) return;
  try {
    const cache = await caches.open(SHARED_CACHE);
    const resp = await cache.match(SHARED_KEY_URL);
    if (resp) {
      const blob = await resp.blob();
      await cache.delete(SHARED_KEY_URL);
      const name = decodeURIComponent(resp.headers.get('X-Filename') || 'comprobante.jpg');
      const file = new File([blob], name, { type: blob.type || 'image/jpeg' });
      goTab('precarga', 'precarga');
      await handleImageSelected(file);
    }
  } catch (_) {}
  // Limpiar parámetro de URL para evitar recarga repetida
  history.replaceState({}, '', location.pathname);
}

/* =========================== INICIALIZACIÓN =========================== */
function bindEvents() {
  document.querySelectorAll('.nav-btn').forEach((b) =>
    b.addEventListener('click', () => goTab(b.dataset.tab))
  );
  document.querySelectorAll('.quick-btn').forEach((b) =>
    b.addEventListener('click', () => goTab(b.dataset.goTab, b.dataset.mode || null))
  );
  $('segPrecarga').addEventListener('click', () => setPrecargaMode('precarga'));
  $('segManual').addEventListener('click', () => setPrecargaMode('manual'));

  $('btnRefresh').addEventListener('click', () => refreshResumen(false));
  $('btnOpenSettings').addEventListener('click', openSettings);
  $('btnOpenSettings2').addEventListener('click', openSettings);
  $('btnSetupNow').addEventListener('click', openSettings);
  $('btnCloseSettings').addEventListener('click', closeSettings);
  $('cfgShowToken').addEventListener('change', (e) => {
    $('cfgApiToken').type = e.target.checked ? 'text' : 'password';
  });
  $('btnSaveSettings').addEventListener('click', async () => {
    const url = $('cfgApiUrl').value.trim();
    const token = $('cfgApiToken').value.trim();
    if (!url || !token) return toast('Completa URL y token', 'err');
    if (!url.endsWith('/exec')) toast('Aviso: normalmente la URL de Apps Script termina en /exec', 'warn');
    state.cfg = { url, token };
    saveJson(LS_CFG, state.cfg);
    closeSettings();
    await refreshResumen(false);
  });
  $('btnDisconnect').addEventListener('click', () => {
    if (!confirm('¿Eliminar URL y token guardados en este dispositivo?')) return;
    localStorage.removeItem(LS_CFG);
    state.cfg = { url: '', token: '' };
    state.resumen = null;
    closeSettings();
    $('setupBanner').classList.remove('hidden');
    setStatus('Sin configurar');
    renderResumen();
    toast('Credenciales eliminadas', 'ok');
  });

  $('resumenCuentaFilter').addEventListener('change', renderResumen);

  // Precarga & Imagen
  $('inputImagen').addEventListener('change', (e) => handleImageSelected(e.target.files[0]));
  $('btnClearImg').addEventListener('click', clearImage);
  $('btnAnalizarImg').addEventListener('click', analizarImagenConIA);
  $('prcTipo').addEventListener('change', () => {
    filterCategorias('prcCategoria', $('prcTipo').value);
    updateComisionEstimadaUI();
  });
  $('prcMedio').addEventListener('change', updateComisionEstimadaUI);
  $('prcMonto').addEventListener('input', () => { state.ocrComisionRecibo = null; updateComisionEstimadaUI(); });
  $('prcMismoBanco').addEventListener('change', () => { state.ocrComisionRecibo = null; updateComisionEstimadaUI(); });
  $('formPrecarga').addEventListener('submit', (e) => submitPrecarga(e, false));

  // Manual directo
  $('manTipo').addEventListener('change', () => filterCategorias('manCategoria', $('manTipo').value));
  $('formManual').addEventListener('submit', submitManual);

  // Extracto CSV/Excel
  $('inputExtracto').addEventListener('change', (e) => {
    delete $('extSaldoInicial').dataset.edited;
    delete $('extSaldoInicial').dataset.restored;
    delete $('extSaldoFinal').dataset.edited;
    $('extSaldoFinal').value = '';
    handleExtractoFile(e.target.files[0]);
  });
  $('extCuenta').addEventListener('change', () => {
    delete $('extSaldoInicial').dataset.edited;
    delete $('extSaldoInicial').dataset.restored;
    $('extSaldoInicial').value = '';
    if (state.rawRows.length) {
      applyColumnOptionsAndAutoMap();
      reparseExtracto();
    } else {
      restoreSavedSaldoInicial($('extCuenta').value, $('extPeriodo').value);
    }
  });
  $('extPeriodo').addEventListener('change', () => {
    if (!$('extSaldoInicial').dataset.edited) {
      delete $('extSaldoInicial').dataset.restored;
      $('extSaldoInicial').value = '';
      restoreSavedSaldoInicial($('extCuenta').value, $('extPeriodo').value);
      updateControl1Preview();
    }
  });
  $('btnToggleMapper').addEventListener('click', () => {
    const hidden = $('mapperBody').classList.toggle('hidden');
    $('btnToggleMapper').textContent = hidden ? 'Mostrar' : 'Ocultar';
  });
  $('mapHeaderRow').addEventListener('change', () => {
    state.headerRowIdx = Number($('mapHeaderRow').value);
    applyColumnOptionsAndAutoMap();
    reparseExtracto();
  });
  $('mapAmountMode').addEventListener('change', () => { toggleAmountModeUI(); reparseExtracto(); });
  ['mapFecha', 'mapRef', 'mapDesc', 'mapDebito', 'mapCredito', 'mapMontoUnico', 'mapSaldo'].forEach((id) => {
    $(id).addEventListener('change', reparseExtracto);
  });
  $('extSaldoInicial').addEventListener('input', () => { $('extSaldoInicial').dataset.edited = '1'; delete $('extSaldoInicial').dataset.restored; updateControl1Preview(); });
  $('extSaldoFinal').addEventListener('input', () => { $('extSaldoFinal').dataset.edited = '1'; updateControl1Preview(); });
  $('btnImportarExtracto').addEventListener('click', importarExtracto);

  // Excepciones
  $('btnResolverExcepciones').addEventListener('click', aplicarExcepciones);
  $('btnClearExcepciones').addEventListener('click', () => {
    state.excepciones = null;
    localStorage.removeItem(LS_EXC);
    renderExcepciones();
  });

  // Auditoría y log local
  $('btnAuditarIntegridad').addEventListener('click', runAuditoriaIntegridad);
  $('btnClearLog').addEventListener('click', () => {
    if (!confirm('¿Borrar el registro local de este dispositivo? (No afecta Google Sheets.)')) return;
    state.localLog = [];
    localStorage.removeItem(LS_LOG);
    renderLocalLog();
  });
  $('btnExportLog').addEventListener('click', () => {
    const blob = new Blob([JSON.stringify(state.localLog, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `log_conciliacion_${todayISO()}.json`;
    a.click();
    URL.revokeObjectURL(url);
  });
}

function registerSW() {
  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
}

document.addEventListener('DOMContentLoaded', () => {
  $('prcFecha').value = todayISO();
  $('manFecha').value = todayISO();
  $('extPeriodo').value = todayISO().slice(0, 7);

  bindEvents();
  renderLocalLog();
  renderExcepciones();
  registerSW();
  checkSharedReceipt();
  refreshResumen(true);
});
