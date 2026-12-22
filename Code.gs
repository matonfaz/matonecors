/**
 * Matón Recors — API Web Bidireccional para Google Sheets (Google Apps Script)
 * Hoja objetivo: "Control de Ventas y Consignas - El Chorro" / pestaña "Registro_Ventas"
 *
 * INSTRUCCIONES DE INSTALACIÓN:
 * 1. Abre tu Google Sheet Master -> Extensiones -> Apps Script.
 * 2. Pega todo este archivo en Code.gs y cambia CONFIG.API_TOKEN por una clave propia
 *    (o guárdala en Configuración del proyecto -> Propiedades del script con clave "API_TOKEN").
 * 3. Haz clic en Implementar -> Nueva implementación -> Tipo: "Aplicación web":
 *    - Ejecutar como: Yo (tu cuenta)
 *    - Quién tiene acceso: Cualquier usuario (requerido para evitar bloqueo CORS desde GitHub Pages;
 *      la lectura y escritura quedan protegidas por API_TOKEN).
 * 4. Copia la URL terminada en /exec y pégala junto con tu token en MASTER_API_CONFIG de index.html
 *    (o desde el botón ⚙️ en la barra superior de la web).
 *
 * NOTA SOBRE CORS EN APPS SCRIPT:
 * Google Apps Script no permite cabeceras CORS personalizadas ni preflight OPTIONS.
 * Por eso index.html envía GET simples y POST con Content-Type: "text/plain;charset=utf-8"
 * (solicitud CORS simple sin preflight) y token incluido en el payload/query.
 */

const CONFIG = {
  API_TOKEN: "CAMBIA_ESTE_TOKEN_MATON_2026",
  SHEET_VENTAS: "Registro_Ventas",
  SHEET_RESUMEN_DIARIO: "Resumen_Diario",
  SHEET_CONSIGNAS_ZERO: "Consignas_Zero",
  SHEET_CATALOGO_CDS: "Catalogo_CDs",
  SHEET_CATALOGO_LPS_ALIASES: ["Catálogo_LPs", "Catalogo_LPs"],
  SHEET_CONSIGNA_LM_ALIASES: ["Consigna Lalo Martínez", "Consigna Lalo Martinez", "Consigna_Lalo_Martinez", "Consigna_LM"],
  // false = solo escribe columnas de captura (A:J, P, S, T) y copia fórmulas en K:O, Q:R, U
  // sin rellenar con valores estáticos si faltara una fórmula (más seguro para auditoría).
  // Cambia a true únicamente si tu hoja NO usa fórmulas en K:O, Q:R, U.
  ESCRIBIR_CALCULADAS_SI_NO_HAY_FORMULA: false,
  TASA_CLIP: 0.0406
};

const ESQUEMA_DUENOS = {
  MR:    { comisionDueno: 0.00 },
  P:     { comisionDueno: 1.00 },
  PM:    { comisionDueno: 0.50 },
  LM:    { comisionDueno: 0.70 },
  Nat:   { comisionDueno: 1.00 },
  RO:    { comisionDueno: 1.00 },
  JJ:    { comisionDueno: 0.70 },
  IH:    { comisionDueno: 0.70 },
  DO:    { comisionDueno: 0.70 },
  Wario: { comisionDueno: 0.70 },
  TC:    { comisionDueno: 0.70 },
  Z:     { comisionDueno: 0.00, especialZero: true }
};

const TX_PROPERTY_PREFIX = "MATON_TX_";

function obtenerTokenConfigurado_() {
  try {
    const propToken = PropertiesService.getScriptProperties().getProperty("API_TOKEN");
    if (propToken && String(propToken).trim()) return String(propToken).trim();
  } catch (e) {
    // Continuar con CONFIG.API_TOKEN
  }
  return String(CONFIG.API_TOKEN || "").trim();
}

function validarToken_(tokenRecibido) {
  const esperado = obtenerTokenConfigurado_();
  return esperado.length > 0 && String(tokenRecibido || "").trim() === esperado;
}

function crearRespuestaJSON_(objeto) {
  return ContentService
    .createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * GET: Lee Registro_Ventas, Resumen_Diario, Consignas_Zero y Catalogo_CDs
 * (y deja lista la estructura para Catálogo_LPs y Consigna Lalo Martínez si existen).
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!validarToken_(params.token)) {
      return crearRespuestaJSON_({ ok: false, error: "Token inválido o faltante." });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "America/Monterrey";
    const sheetVentas = ss.getSheetByName(CONFIG.SHEET_VENTAS);

    if (!sheetVentas) {
      return crearRespuestaJSON_({
        ok: false,
        error: 'No se encontró la pestaña "' + CONFIG.SHEET_VENTAS + '".'
      });
    }

    const ventas = leerVentasDesdeHoja_(sheetVentas, tz);
    const respuesta = {
      ok: true,
      timestamp: new Date().toISOString(),
      totalVentas: ventas.length,
      ventas: ventas
    };

    if (params.soloVentas !== "1") {
      const sheetResumen = ss.getSheetByName(CONFIG.SHEET_RESUMEN_DIARIO);
      if (sheetResumen) {
        respuesta.gastosDiarios = leerGastosDiariosDesdeHoja_(sheetResumen, tz);
      }
      const sheetZero = ss.getSheetByName(CONFIG.SHEET_CONSIGNAS_ZERO);
      if (sheetZero) {
        respuesta.consignasZero = leerConsignasZeroDesdeHoja_(sheetZero, tz);
      }
      const sheetCDs = ss.getSheetByName(CONFIG.SHEET_CATALOGO_CDS);
      if (sheetCDs) {
        respuesta.catalogoCDs = leerCatalogoCDsDesdeHoja_(sheetCDs);
      }
      // Estructura lista para futuras/adicionales pestañas del Master
      const sheetLPs = buscarHojaPorAlias_(ss, CONFIG.SHEET_CATALOGO_LPS_ALIASES);
      if (sheetLPs) {
        respuesta.catalogoLPs = leerHojaGenericaComoObjetos_(sheetLPs, tz);
      }
      const sheetLM = buscarHojaPorAlias_(ss, CONFIG.SHEET_CONSIGNA_LM_ALIASES);
      if (sheetLM) {
        respuesta.consignaLaloMartinez = leerHojaGenericaComoObjetos_(sheetLM, tz);
      }
    }

    return crearRespuestaJSON_(respuesta);
  } catch (err) {
    return crearRespuestaJSON_({
      ok: false,
      error: "Error en doGet: " + (err && err.message ? err.message : String(err))
    });
  }
}

/**
 * POST: Recibe una venta nueva desde el POS, valida token y campos básicos,
 * deduplica por client_tx_id / id (idempotente para cola offline),
 * genera [DUEÑO]_[FORMATO]_[NNN] (ej. MR_CD_001, LM_CD_001) escaneando toda la col A,
 * y escribe solo columnas de captura (A:J, P, S, T) preservando fórmulas en K:O, Q:R, U.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const payload = parsearPayloadPost_(e);
    const token = payload.token || (e && e.parameter ? e.parameter.token : "");

    if (!validarToken_(token)) {
      return crearRespuestaJSON_({ ok: false, error: "Token inválido o no autorizado." });
    }

    const ventaInput = payload.venta || payload;
    const errorValidacion = validarVenta_(ventaInput);
    if (errorValidacion) {
      return crearRespuestaJSON_({ ok: false, error: errorValidacion });
    }

    lock.waitLock(15000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "America/Monterrey";
    const sheet = ss.getSheetByName(CONFIG.SHEET_VENTAS);

    if (!sheet) {
      return crearRespuestaJSON_({
        ok: false,
        error: 'No se encontró la pestaña "' + CONFIG.SHEET_VENTAS + '".'
      });
    }

    const headerRow = encontrarFilaEncabezado_(sheet);
    const lastDataRow = encontrarUltimaFilaDatos_(sheet, headerRow);
    const idsExistentes = obtenerIdsExistentes_(sheet, headerRow, lastDataRow);

    const dueno = String(ventaInput.dueno || "MR").trim();
    const formato = String(ventaInput.formato || "CD").trim();
    const idRecibido = String(ventaInput.id || "").trim();
    const clientTxId = String(payload.client_tx_id || ventaInput.client_tx_id || "").trim();
    const esReintentoCola = Boolean(payload.fromQueue || ventaInput.fromQueue);

    // 1) Idempotencia por client_tx_id (si el primer intento ya se guardó en el Master)
    if (clientTxId) {
      const idPrevioTx = buscarIdPorClientTxId_(clientTxId);
      if (idPrevioTx) {
        const filaTx = buscarFilaPorId_(idsExistentes, idPrevioTx);
        if (filaTx > 0) {
          const filaValoresTx = sheet.getRange(filaTx, 1, 1, 21).getValues()[0];
          const ventaExistenteTx = mapearFilaAVenta_(filaValoresTx, tz, filaTx - headerRow);
          Logger.log("[MatonRecors] Reintento duplicado por client_tx_id=" + clientTxId + " -> id=" + ventaExistenteTx.id + " (fila " + filaTx + ")");
          return crearRespuestaJSON_({
            ok: true,
            duplicate: true,
            id: ventaExistenteTx.id,
            client_tx_id: clientTxId,
            row: filaTx,
            venta: ventaExistenteTx,
            message: "Venta ya registrada previamente (idempotencia por client_tx_id)."
          });
        }
      }
    }

    // 2) Idempotencia y respeto de ID asignado ([DUEÑO]_[FORMATO]_[NNN]) en reintentos de cola
    let idFinal = "";
    const formatoIdValido = /^[A-Z0-9]+_[A-Z0-9]+_\d{3,}$/i.test(idRecibido);

    if (idRecibido) {
      const filaDuplicada = buscarFilaPorId_(idsExistentes, idRecibido);
      if (filaDuplicada > 0) {
        const filaValores = sheet.getRange(filaDuplicada, 1, 1, 21).getValues()[0];
        const ventaExistente = mapearFilaAVenta_(filaValores, tz, filaDuplicada - headerRow);
        if (clientTxId) guardarMapaClientTxId_(clientTxId, ventaExistente.id);
        Logger.log("[MatonRecors] Reintento duplicado por id=" + ventaExistente.id + " (fila " + filaDuplicada + ")");
        return crearRespuestaJSON_({
          ok: true,
          duplicate: true,
          id: ventaExistente.id,
          client_tx_id: clientTxId,
          row: filaDuplicada,
          venta: ventaExistente,
          message: "La venta ya existía en Registro_Ventas (sin duplicar fila)."
        });
      }
      if (formatoIdValido && (esReintentoCola || payload.respectAssignedId)) {
        idFinal = normalizarIdEstructurado_(idRecibido);
      }
    }

    // 3) Si no venía un ID estructurado de reintento, calcular el consecutivo real en col A
    if (!idFinal) {
      idFinal = generarSiguienteIdUnico_(idsExistentes, dueno, formato);
    }

    // 4) Preparar valores de captura (A:J, P, S, T) y respaldos opcionales para columnas calculadas
    const fecha = normalizarFechaISO_(ventaInput.fecha, tz) || Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    const lugar = String(ventaInput.lugar || "El Chorro").trim();
    const artista = String(ventaInput.artista || "").trim();
    const titulo = String(ventaInput.titulo || "").trim();
    const precio = limpiarNumero_(ventaInput.precio);
    const metodo = String(ventaInput.metodo || "efe").trim();
    const envio = limpiarNumero_(ventaInput.envio);
    const costoUnitario = limpiarNumero_(ventaInput.costoUnitario != null ? ventaInput.costoUnitario : ventaInput.costoBase);
    const finanzas = calcularFinanzasVenta_(precio, metodo, envio, dueno, costoUnitario);

    const comClip = ventaInput.comClip != null && ventaInput.comClip !== "" ? limpiarNumero_(ventaInput.comClip) : finanzas.comClip;
    const ingresoNeto = ventaInput.ingresoNeto != null && ventaInput.ingresoNeto !== "" ? limpiarNumero_(ventaInput.ingresoNeto) : finanzas.ingresoNeto;
    const comDuenoPct = ventaInput.comDuenoPct != null && ventaInput.comDuenoPct !== "" ? limpiarNumero_(ventaInput.comDuenoPct) : finanzas.comDuenoPct;
    const gananciaDueno = ventaInput.gananciaDueno != null && ventaInput.gananciaDueno !== "" ? limpiarNumero_(ventaInput.gananciaDueno) : finanzas.gananciaDueno;
    const gananciaMaton = ventaInput.gananciaMaton != null && ventaInput.gananciaMaton !== "" ? limpiarNumero_(ventaInput.gananciaMaton) : finanzas.gananciaMaton;
    const margenPct = precio > 0 ? +(gananciaMaton / precio).toFixed(4) : 0;
    const statusPago = String(ventaInput.statusPago || (dueno.toUpperCase() === "MR" ? "N/A" : "Pendiente")).trim();
    const notas = String(ventaInput.notas || "").trim();
    const anio = parseInt(ventaInput.anio, 10) || parseInt(fecha.substring(0, 4), 10) || new Date().getFullYear();

    const targetRow = lastDataRow + 1;
    if (targetRow > sheet.getMaxRows()) {
      sheet.insertRowAfter(sheet.getMaxRows());
    }

    const valoresCompletos = [
      idFinal,                     // A (1)  ID                [CAPTURA]
      fecha,                       // B (2)  Fecha             [CAPTURA]
      lugar,                       // C (3)  Lugar             [CAPTURA]
      formato,                     // D (4)  Formato           [CAPTURA]
      artista,                     // E (5)  Artista           [CAPTURA]
      titulo,                      // F (6)  Título            [CAPTURA]
      dueno,                       // G (7)  Dueño             [CAPTURA]
      precio,                      // H (8)  Precio            [CAPTURA]
      metodo,                      // I (9)  Método            [CAPTURA]
      envio || "",                 // J (10) Envío             [CAPTURA]
      comClip,                     // K (11) Com CLIP          [FÓRMULA]
      ingresoNeto,                 // L (12) Ingreso Neto      [FÓRMULA]
      comDuenoPct,                 // M (13) Com Dueño %       [FÓRMULA]
      gananciaDueno,               // N (14) Ganancia Dueño    [FÓRMULA]
      gananciaMaton,               // O (15) Ganancia Matón    [FÓRMULA]
      costoUnitario || "",         // P (16) Costo             [CAPTURA]
      gananciaMaton,               // Q (17) Margen Bruto      [FÓRMULA]
      margenPct,                   // R (18) Margen %          [FÓRMULA]
      statusPago,                  // S (19) Status            [CAPTURA]
      notas,                       // T (20) Notas             [CAPTURA]
      anio                         // U (21) Año               [FÓRMULA]
    ];

    escribirFilaSinRomperFormulas_(sheet, headerRow, lastDataRow, targetRow, valoresCompletos);
    SpreadsheetApp.flush();

    if (clientTxId) {
      guardarMapaClientTxId_(clientTxId, idFinal);
    }

    // Leer de vuelta la fila guardada para reconciliar localStorage con lo evaluado por el Master
    const filaGuardada = sheet.getRange(targetRow, 1, 1, 21).getValues()[0];
    const ventaGuardada = mapearFilaAVenta_(filaGuardada, tz, targetRow - headerRow);

    Logger.log("[MatonRecors] Venta registrada: id=" + idFinal + " | fila=" + targetRow + " | dueno=" + dueno + " | formato=" + formato + " | artista=" + artista + " | client_tx_id=" + (clientTxId || "N/A"));

    return crearRespuestaJSON_({
      ok: true,
      duplicate: false,
      id: String(ventaGuardada.id || idFinal),
      client_tx_id: clientTxId,
      row: targetRow,
      venta: ventaGuardada
    });
  } catch (err) {
    Logger.log("[MatonRecors] Error doPost: " + (err && err.message ? err.message : String(err)));
    return crearRespuestaJSON_({
      ok: false,
      error: "Error en doPost: " + (err && err.message ? err.message : String(err))
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // Lock no adquirido
    }
  }
}

/* ============================================================================
 * HELPERS DE ID ÚNICO, IDEMPOTENCIA Y ESCRITURA SEGURA DE FÓRMULAS
 * ============================================================================ */

function sanitizarSegmentoId_(valor, fallback) {
  const limpio = String(valor || "")
    .trim()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/"/g, "IN")
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, "");
  return limpio || fallback;
}

function normalizarIdEstructurado_(idTexto) {
  const partes = String(idTexto || "").trim().split("_");
  if (partes.length < 3) return String(idTexto || "").trim().toUpperCase();
  const seq = partes[partes.length - 1].replace(/\D/g, "");
  const d = sanitizarSegmentoId_(partes[0], "MR");
  const f = sanitizarSegmentoId_(partes.slice(1, partes.length - 1).join(""), "ITEM");
  return d + "_" + f + "_" + seq.padStart(3, "0");
}

function generarSiguienteIdUnico_(idsExistentes, dueno, formato) {
  const prefijoDueno = sanitizarSegmentoId_(dueno, "MR");
  const prefijoFormato = sanitizarSegmentoId_(formato, "ITEM");
  const prefijo = prefijoDueno + "_" + prefijoFormato;
  const regex = new RegExp("^" + prefijo + "_(\\d+)$", "i");

  let maxConsecutivo = 0;
  for (let i = 0; i < idsExistentes.length; i++) {
    const idTexto = idsExistentes[i].id;
    const match = idTexto.match(regex);
    if (match) {
      const num = parseInt(match[1], 10);
      if (!isNaN(num) && num > maxConsecutivo) {
        maxConsecutivo = num;
      }
    }
  }

  const siguiente = String(maxConsecutivo + 1).padStart(3, "0");
  return prefijo + "_" + siguiente;
}

function obtenerIdsExistentes_(sheet, headerRow, lastDataRow) {
  const lista = [];
  if (lastDataRow <= headerRow) return lista;

  const numRows = lastDataRow - headerRow;
  const colA = sheet.getRange(headerRow + 1, 1, numRows, 1).getValues();
  for (let i = 0; i < colA.length; i++) {
    const idTexto = String(colA[i][0] !== null && colA[i][0] !== undefined ? colA[i][0] : "").trim();
    if (idTexto) {
      lista.push({ id: idTexto, row: headerRow + 1 + i });
    }
  }
  return lista;
}

function buscarFilaPorId_(idsExistentes, idBuscado) {
  const objetivo = String(idBuscado || "").trim().toUpperCase();
  if (!objetivo) return -1;
  for (let i = 0; i < idsExistentes.length; i++) {
    if (idsExistentes[i].id.toUpperCase() === objetivo) {
      return idsExistentes[i].row;
    }
  }
  return -1;
}

function buscarIdPorClientTxId_(clientTxId) {
  try {
    const props = PropertiesService.getScriptProperties();
    return props.getProperty(TX_PROPERTY_PREFIX + clientTxId) || "";
  } catch (e) {
    return "";
  }
}

function guardarMapaClientTxId_(clientTxId, idFinal) {
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty(TX_PROPERTY_PREFIX + clientTxId, String(idFinal));
  } catch (e) {
    // No bloquear escritura si PropertiesService alcanzó cuota
  }
}

function encontrarFilaEncabezado_(sheet) {
  const maxCheck = Math.min(sheet.getLastRow() || 10, 10);
  if (maxCheck < 1) return 1;
  const rango = sheet.getRange(1, 1, maxCheck, 6).getValues();
  for (let i = 0; i < rango.length; i++) {
    const colA = String(rango[i][0] || "").replace(/^\uFEFF/, "").trim().toUpperCase();
    if (colA === "ID") return i + 1;
  }
  return 1;
}

function encontrarUltimaFilaDatos_(sheet, headerRow) {
  const maxRow = sheet.getLastRow();
  if (maxRow <= headerRow) return headerRow;

  // Escanea columnas de captura (A:J) para ubicar la última fila con datos reales,
  // ignorando filas inferiores vacías que solo tengan formato o fórmulas arrastradas.
  const datos = sheet.getRange(headerRow + 1, 1, maxRow - headerRow, 10).getValues();
  for (let i = datos.length - 1; i >= 0; i--) {
    const r = datos[i];
    const tieneCaptura =
      String(r[0] || "").trim() !== "" || // A: ID
      String(r[4] || "").trim() !== "" || // E: Artista
      String(r[5] || "").trim() !== "";   // F: Título
    if (tieneCaptura) {
      return headerRow + 1 + i;
    }
  }
  return headerRow;
}

/**
 * Escritura segura sobre fórmulas arrastradas:
 * - Solo escribe valores en columnas de captura: A:J (1..10), P (16), S (19), T (20).
 * - En columnas calculadas K:O (11..15), Q:R (17..18), U (21):
 *   1) Si hay ARRAYFORMULA o targetRow ya tiene fórmula arrastrada, NO toca la celda.
 *   2) Si lastDataRow tiene fórmula en esa columna, copia la fórmula a targetRow (PASTE_FORMULA).
 *   3) Si no había fórmula, deja la celda vacía para auditoría (a menos que ESCRIBIR_CALCULADAS_SI_NO_HAY_FORMULA sea true).
 */
function escribirFilaSinRomperFormulas_(sheet, headerRow, lastDataRow, targetRow, valores) {
  const numCols = 21;
  const colsCaptura = { 1: true, 2: true, 3: true, 4: true, 5: true, 6: true, 7: true, 8: true, 9: true, 10: true, 16: true, 19: true, 20: true };
  const colsCalculadas = { 11: true, 12: true, 13: true, 14: true, 15: true, 17: true, 18: true, 21: true };

  const formulasHeader = sheet.getRange(headerRow, 1, 1, numCols).getFormulas()[0];
  const formulasFila1 = (headerRow + 1 <= sheet.getMaxRows())
    ? sheet.getRange(headerRow + 1, 1, 1, numCols).getFormulas()[0]
    : new Array(numCols).fill("");
  const formulasPrev = (lastDataRow > headerRow)
    ? sheet.getRange(lastDataRow, 1, 1, numCols).getFormulas()[0]
    : new Array(numCols).fill("");
  const formulasTarget = sheet.getRange(targetRow, 1, 1, numCols).getFormulas()[0];

  for (let c = 1; c <= numCols; c++) {
    const idx = c - 1;
    const tieneArrayFormula =
      /ARRAYFORMULA/i.test(formulasHeader[idx] || "") ||
      /ARRAYFORMULA/i.test(formulasFila1[idx] || "");

    if (colsCaptura[c]) {
      if (!tieneArrayFormula) {
        sheet.getRange(targetRow, c).setValue(valores[idx]);
      }
      continue;
    }

    if (colsCalculadas[c]) {
      // 1) Respetar ARRAYFORMULA o fórmula pre-arrastrada en targetRow
      if (tieneArrayFormula || (formulasTarget[idx] && formulasTarget[idx].length > 0)) {
        continue;
      }
      // 2) Copiar fórmula relativa desde la fila de datos anterior
      if (lastDataRow > headerRow && formulasPrev[idx] && formulasPrev[idx].length > 0) {
        sheet
          .getRange(lastDataRow, c)
          .copyTo(sheet.getRange(targetRow, c), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
        continue;
      }
      // 3) Evitar sobreescribir con valor estático salvo que el usuario lo habilite explícitamente
      if (CONFIG.ESCRIBIR_CALCULADAS_SI_NO_HAY_FORMULA) {
        sheet.getRange(targetRow, c).setValue(valores[idx]);
      }
    }
  }
}

function parsearPayloadPost_(e) {
  if (!e) return {};
  if (e.postData && e.postData.contents) {
    const texto = String(e.postData.contents).trim();
    if (texto) {
      try {
        return JSON.parse(texto);
      } catch (err) {
        // Fallback si vino codificado como parámetro de formulario
      }
    }
  }
  if (e.parameter && e.parameter.payload) {
    return JSON.parse(e.parameter.payload);
  }
  return (e && e.parameter) ? e.parameter : {};
}

function validarVenta_(v) {
  if (!v || typeof v !== "object") return "Cuerpo de venta vacío o inválido.";
  if (!String(v.artista || "").trim()) return "El campo 'artista' es obligatorio.";
  if (!String(v.titulo || "").trim()) return "El campo 'titulo' es obligatorio.";
  const precio = limpiarNumero_(v.precio);
  if (isNaN(precio) || precio < 0) return "El campo 'precio' debe ser un número mayor o igual a 0.";
  if (v.fecha && !/^\d{4}-\d{2}-\d{2}$/.test(String(v.fecha).trim())) {
    const parsed = normalizarFechaISO_(v.fecha, "America/Monterrey");
    if (!/^\d{4}-\d{2}-\d{2}$/.test(parsed)) return "El campo 'fecha' no tiene un formato válido (YYYY-MM-DD).";
  }
  return "";
}

function calcularFinanzasVenta_(precio, metodo, envio, dueno, costoBase) {
  const pVenta = limpiarNumero_(precio);
  const cEnvio = limpiarNumero_(envio);
  const cBase = limpiarNumero_(costoBase);
  const mPago = String(metodo || "efe").toLowerCase();

  if (mPago.indexOf("cortes") !== -1 || mPago.indexOf("promo") !== -1) {
    return { comClip: 0, ingresoNeto: 0, comDuenoPct: 0, gananciaDueno: 0, gananciaMaton: 0 };
  }

  const comClip = mPago === "clip" ? +(pVenta * CONFIG.TASA_CLIP).toFixed(2) : 0;
  const ingresoNeto = +(pVenta - comClip - cEnvio).toFixed(2);

  let gananciaDueno = 0;
  let gananciaMaton = 0;
  let comDuenoPct = 0;

  if (String(dueno).toUpperCase() === "Z") {
    gananciaDueno = cBase > 0 ? cBase : +(pVenta * 0.60).toFixed(2);
    gananciaMaton = +(ingresoNeto - gananciaDueno).toFixed(2);
    comDuenoPct = pVenta > 0 ? +(gananciaDueno / pVenta).toFixed(4) : 0;
  } else {
    const regla = buscarReglaDueno_(dueno);
    comDuenoPct = regla.comisionDueno;
    gananciaDueno = +(ingresoNeto * comDuenoPct).toFixed(2);
    gananciaMaton = +(ingresoNeto - gananciaDueno).toFixed(2);
  }

  return { comClip: comClip, ingresoNeto: ingresoNeto, comDuenoPct: comDuenoPct, gananciaDueno: gananciaDueno, gananciaMaton: gananciaMaton };
}

function buscarReglaDueno_(dueno) {
  const clave = String(dueno || "").trim();
  if (ESQUEMA_DUENOS[clave]) return ESQUEMA_DUENOS[clave];
  const upper = clave.toUpperCase();
  const keys = Object.keys(ESQUEMA_DUENOS);
  for (let i = 0; i < keys.length; i++) {
    if (keys[i].toUpperCase() === upper) return ESQUEMA_DUENOS[keys[i]];
  }
  return { comisionDueno: 0 };
}

/* ============================================================================
 * LECTURA DE HOJAS (doGet)
 * ============================================================================ */

function buscarHojaPorAlias_(ss, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const s = ss.getSheetByName(aliases[i]);
    if (s) return s;
  }
  return null;
}

function leerVentasDesdeHoja_(sheet, tz) {
  const headerRow = encontrarFilaEncabezado_(sheet);
  const lastDataRow = encontrarUltimaFilaDatos_(sheet, headerRow);
  if (lastDataRow <= headerRow) return [];

  const rows = sheet.getRange(headerRow + 1, 1, lastDataRow - headerRow, 21).getValues();
  const ventas = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!r || (String(r[0] || "").trim() === "" && String(r[4] || "").trim() === "" && String(r[5] || "").trim() === "")) {
      continue;
    }
    ventas.push(mapearFilaAVenta_(r, tz, ventas.length + 1));
  }
  return ventas;
}

function mapearFilaAVenta_(r, tz, fallbackSeq) {
  const rawId = String(r[0] !== null && r[0] !== undefined ? r[0] : "").trim();
  const fecha = normalizarFechaISO_(r[1], tz);
  return {
    id: rawId || String(fallbackSeq),
    fecha: fecha,
    lugar: String(r[2] || "El Chorro").trim(),
    formato: String(r[3] || "CD").trim(),
    artista: String(r[4] || "").trim(),
    titulo: String(r[5] || "").trim(),
    dueno: String(r[6] || "MR").trim(),
    precio: limpiarNumero_(r[7]),
    metodo: String(r[8] || "efe").trim(),
    envio: limpiarNumero_(r[9]),
    comClip: limpiarNumero_(r[10]),
    ingresoNeto: limpiarNumero_(r[11]),
    comDuenoPct: limpiarNumero_(r[12]),
    gananciaDueno: limpiarNumero_(r[13]),
    gananciaMaton: limpiarNumero_(r[14]),
    costoUnitario: limpiarNumero_(r[15]),
    statusPago: String(r[18] || "").trim(),
    notas: String(r[19] || "").trim(),
    anio: parseInt(r[20], 10) || (fecha ? parseInt(fecha.substring(0, 4), 10) : new Date().getFullYear())
  };
}

function leerGastosDiariosDesdeHoja_(sheet, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return {};
  const rows = sheet.getRange(3, 1, lastRow - 2, 8).getValues();
  const gastos = {};
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!r || !r[0]) continue;
    const fechaStr = normalizarFechaISO_(r[0], tz);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fechaStr)) continue;
    gastos[fechaStr] = {
      renta: limpiarNumero_(r[4]),
      apoyo: limpiarNumero_(r[5]),
      otros: limpiarNumero_(r[7])
    };
  }
  return gastos;
}

function leerConsignasZeroDesdeHoja_(sheet, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 6) return [];
  const rows = sheet.getRange(6, 1, lastRow - 5, 14).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const idRef = String(r[1] || r[0] || "").trim();
    if (idRef.indexOf("Z-") !== 0) continue;
    list.push({
      idRef: idRef,
      artista: String(r[2] || "").trim(),
      titulo: String(r[3] || "").trim(),
      formato: String(r[4] || "LP").trim(),
      edicion: String(r[5] || "").trim(),
      estado: String(r[6] || "").trim(),
      costoBase: limpiarNumero_(r[7]),
      pvp: limpiarNumero_(r[8]),
      status: String(r[11] || "Disponible").trim(),
      fechaVenta: normalizarFechaISO_(r[12], tz),
      notas: String(r[13] || "").trim()
    });
  }
  return list;
}

function leerCatalogoCDsDesdeHoja_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const range = sheet.getRange(2, 1, lastRow - 1, 4);
  const rows = range.getValues();
  const formulas = range.getFormulas();
  const richTexts = range.getRichTextValues();
  const cds = [];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!r || (!r[0] && !r[1])) continue;
    let linkUrl = "";
    const formulaColD = formulas[i][3] || "";
    const matchFormula = formulaColD.match(/"(https?:\/\/[^"]+)"/);
    if (matchFormula) {
      linkUrl = matchFormula[1];
    } else if (richTexts[i][3] && richTexts[i][3].getLinkUrl()) {
      linkUrl = richTexts[i][3].getLinkUrl();
    } else if (String(r[3] || "").indexOf("http") === 0) {
      linkUrl = String(r[3]).trim();
    }

    cds.push({
      artista: String(r[0] || "").replace(/^'/, "").trim(),
      titulo: String(r[1] || "").replace(/^'/, "").trim(),
      precio: limpiarNumero_(r[2]),
      enlace: linkUrl
    });
  }
  return cds;
}

function leerHojaGenericaComoObjetos_(sheet, tz) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];
  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map((h, idx) => String(h || ("col_" + (idx + 1))).trim());
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const tieneAlgo = row.some(cell => String(cell !== null && cell !== undefined ? cell : "").trim() !== "");
    if (!tieneAlgo) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const val = row[c];
      obj[headers[c]] = (val instanceof Date && !isNaN(val.getTime()))
        ? normalizarFechaISO_(val, tz)
        : val;
    }
    out.push(obj);
  }
  return out;
}

function normalizarFechaISO_(valor, tz) {
  if (valor === null || valor === undefined || valor === "") return "";
  if (valor instanceof Date && !isNaN(valor.getTime())) {
    return Utilities.formatDate(valor, tz || "America/Monterrey", "yyyy-MM-dd");
  }
  const str = String(valor).trim();
  const matchYMD = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (matchYMD) {
    return matchYMD[1] + "-" + matchYMD[2].padStart(2, "0") + "-" + matchYMD[3].padStart(2, "0");
  }
  const matchDMY = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (matchDMY) {
    return matchDMY[3] + "-" + matchDMY[2].padStart(2, "0") + "-" + matchDMY[1].padStart(2, "0");
  }
  return str;
}

function limpiarNumero_(val) {
  if (val === null || val === undefined || val === "") return 0;
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  const limpio = String(val).replace(/[^0-9.-]+/g, "");
  const num = parseFloat(limpio);
  return isNaN(num) ? 0 : num;
}
