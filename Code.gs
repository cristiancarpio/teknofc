// ============================================================
//  TEKNO FC — BACKEND LOBO DE WALL STREET
//  Google Apps Script  |  Code.gs
// ============================================================

// ── CONFIGURACIÓN ────────────────────────────────────────────
const CONFIG = {
  SPREADSHEET_ID: SpreadsheetApp.getActiveSpreadsheet().getId(),
  TELEGRAM_TOKEN: "TU_TOKEN_AQUI",       // ← reemplazá
  TELEGRAM_CHAT_ID: "TU_CHAT_ID_AQUI",  // ← reemplazá
  IMGBB_API_KEY: "TU_IMGBB_API_KEY",    // ← reemplazá
  PIN_SOCIO_A: "1234",                   // ← cambiá
  PIN_SOCIO_B: "5678",                   // ← cambiá
  META_MENSUAL: 500000,                  // ARS — el BOTÍN DEL MES

  // Recargos por zona (ARS)
  ZONAS: {
    "Capital":       0,
    "GBA Norte":  3000,
    "GBA Sur":    3500,
    "GBA Oeste":  3000,
    "Interior":   5000,
    "Envío Socio": 0,
    "Envío Cadete": 2500
  },

  // Sheets
  SHEET_CATALOGO:  "Catalogo de costos",
  SHEET_PEDIDOS:   "Gestion de pedidos",
  SHEET_CAJA:      "Caja y ganancias"
};

// ── ROUTER DOGET ─────────────────────────────────────────────
function doGet(e) {
  return HtmlService
    .createHtmlOutputFromFile("Index")
    .setTitle("Tekno FC — Panel del Lobo")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

// ── ROUTER doPost (API REST) ──────────────────────────────────
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch(err) { body = {}; }

  const actions = {
    login:          () => login(body),
    getCatalogo:    () => getCatalogo(),
    addProducto:    () => addProducto(body),
    getPedidos:     () => getPedidos(),
    addPedido:      () => addPedido(body),
    getDashboard:   () => getDashboard(),
    uploadImgBB:    () => uploadImgBB(body),
    getZonas:       () => ({ zonas: CONFIG.ZONAS }),
    liquidarEnvio:  () => liquidarEnvio(body),
  };

  const fn = actions[body.action];
  if (!fn) return resp({ error: "Acción desconocida" });

  try { return resp(fn()); }
  catch(err) { return resp({ error: err.message }); }
}

function resp(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── LOGIN ─────────────────────────────────────────────────────
function login({ pin }) {
  if (pin === CONFIG.PIN_SOCIO_A) return { ok: true, socio: "Socio A" };
  if (pin === CONFIG.PIN_SOCIO_B) return { ok: true, socio: "Socio B" };
  return { ok: false, error: "PIN incorrecto, rey. Intentá de nuevo." };
}

// ── CATÁLOGO ──────────────────────────────────────────────────
function getCatalogo() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sh = ss.getSheetByName(CONFIG.SHEET_CATALOGO);
  const rows = sh.getDataRange().getValues();
  const [header, ...data] = rows;
  const productos = data
    .filter(r => r[0])
    .map(r => ({
      id:        r[0],
      nombre:    r[1],
      costo:     r[5],   // Precio de compra
      precio:    r[6],   // Price (venta)
      imagen:    r[8],   // Image_link
      categoria: r[15]   // custom_label_0 → categoría
    }));
  return { productos };
}

function addProducto({ nombre, costo, precio, imagen, categoria, socio }) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sh = ss.getSheetByName(CONFIG.SHEET_CATALOGO);
  const lastRow = sh.getLastRow();
  const nuevoId = "TK-" + String(lastRow).padStart(2, "0");
  const now = new Date().toLocaleDateString("es-AR");

  sh.appendRow([
    nuevoId, nombre, "", "in stock", "new",
    costo + " ARS", precio + " ARS", "wa.link/vcpzar",
    imagen, "", "tekno fc", nombre, categoria,
    "", "", "", "", "", "", ""
  ]);

  return { ok: true, id: nuevoId, mensaje: "💥 Producto cargado. ¡A venderlo!" };
}

// ── PEDIDOS ───────────────────────────────────────────────────
function getPedidos() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sh = ss.getSheetByName(CONFIG.SHEET_PEDIDOS);
  const rows = sh.getDataRange().getValues();
  if (rows.length < 2) return { pedidos: [] };
  const [header, ...data] = rows;
  const pedidos = data
    .filter(r => r[0])
    .map((r, i) => ({
      row:       i + 2,
      fecha:     r[0],
      cliente:   r[1],
      celular:   r[2],
      producto:  r[3],
      total:     r[4],
      seña:      r[5],
      pendiente: r[6],
      socio:     r[7],
      ganancia:  r[8],
      fuente:    r[9],
      zona:      r[10] || "",
      direccion: r[11] || "",
      estado:    r[12] || "Pendiente"
    }));
  return { pedidos };
}

function addPedido({ cliente, celular, producto, total, seña, socio, fuente, zona, direccion }) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const shPedidos = ss.getSheetByName(CONFIG.SHEET_PEDIDOS);
  const shCatalogo = ss.getSheetByName(CONFIG.SHEET_CATALOGO);

  // Buscar costo del producto
  const catRows = shCatalogo.getDataRange().getValues();
  let costo = 0;
  for (let i = 1; i < catRows.length; i++) {
    if (String(catRows[i][1]).toLowerCase() === String(producto).toLowerCase() ||
        String(catRows[i][0]).toLowerCase() === String(producto).toLowerCase()) {
      costo = parseFloat(String(catRows[i][5]).replace(/[^0-9.]/g, "")) || 0;
      break;
    }
  }

  const recargo = CONFIG.ZONAS[zona] || 0;
  const pendiente = parseFloat(total) - parseFloat(seña || 0);
  const ganancia  = parseFloat(total) - costo - recargo;
  const fecha     = new Date().toLocaleDateString("es-AR");

  shPedidos.appendRow([
    fecha, cliente, celular, producto, total, seña || 0,
    pendiente, socio, ganancia, fuente, zona, direccion, "Pendiente"
  ]);

  // Actualizar Caja
  actualizarCaja(parseFloat(total), costo, ganancia);

  // Telegram BOOM
  enviarTelegram(socio, ganancia);

  return {
    ok: true,
    ganancia,
    pendiente,
    mensaje: "💰 ¡Pedido registrado! ¡Eso es dinero en el bolsillo!"
  };
}

// ── CAJA ──────────────────────────────────────────────────────
function actualizarCaja(venta, costo, ganancia) {
  const ss   = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sh   = ss.getSheetByName(CONFIG.SHEET_CAJA);
  const mes  = getMesActual();
  const rows = sh.getDataRange().getValues();
  let found  = false;

  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === mes) {
      sh.getRange(i + 1, 2).setValue((rows[i][1] || 0) + venta);
      sh.getRange(i + 1, 3).setValue((rows[i][2] || 0) + costo);
      sh.getRange(i + 1, 4).setValue((rows[i][3] || 0) + ganancia);
      found = true;
      break;
    }
  }

  if (!found) {
    sh.appendRow([mes, venta, costo, ganancia]);
  }
}

function getMesActual() {
  const meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
                 "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
  return meses[new Date().getMonth()];
}

// ── DASHBOARD ─────────────────────────────────────────────────
function getDashboard() {
  const ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const shC   = ss.getSheetByName(CONFIG.SHEET_CAJA);
  const shP   = ss.getSheetByName(CONFIG.SHEET_PEDIDOS);
  const mes   = getMesActual();

  const cajaRows = shC.getDataRange().getValues();
  let totalVentas = 0, totalGanancia = 0;
  for (let i = 1; i < cajaRows.length; i++) {
    if (cajaRows[i][0] === mes) {
      totalVentas   = cajaRows[i][1] || 0;
      totalGanancia = cajaRows[i][3] || 0;
      break;
    }
  }

  const pedRows = shP.getDataRange().getValues();
  let aporteA = 0, aporteB = 0, cantA = 0, cantB = 0;
  let ultimaVenta = null;

  for (let i = 1; i < pedRows.length; i++) {
    if (!pedRows[i][0]) continue;
    const g = parseFloat(pedRows[i][8]) || 0;
    const s = pedRows[i][7];
    if (String(s).includes("A")) { aporteA += g; cantA++; }
    else { aporteB += g; cantB++; }
    ultimaVenta = pedRows[i][0];
  }

  const progreso = Math.min(100, Math.round((totalGanancia / CONFIG.META_MENSUAL) * 100));
  const restante = Math.max(0, CONFIG.META_MENSUAL - totalGanancia);

  // Chequear 24hs sin ventas
  let sinVentas24h = false;
  if (!ultimaVenta) {
    sinVentas24h = true;
  } else {
    const partes = String(ultimaVenta).split("/");
    if (partes.length === 3) {
      const dUlt = new Date(partes[2], partes[1] - 1, partes[0]);
      const diff  = (new Date() - dUlt) / (1000 * 60 * 60);
      sinVentas24h = diff > 24;
    }
  }

  return {
    mes, totalVentas, totalGanancia,
    meta: CONFIG.META_MENSUAL, progreso, restante,
    aporteA, aporteB, cantA, cantB,
    sinVentas24h
  };
}

// ── LIQUIDAR ENVÍO ────────────────────────────────────────────
function liquidarEnvio({ cliente, celular, direccion, pendiente, producto }) {
  const texto =
    `🛵 *ENVÍO TEKNO FC*\n` +
    `━━━━━━━━━━━━━━━━\n` +
    `👤 Cliente: ${cliente}\n` +
    `📦 Producto: ${producto}\n` +
    `📍 Dirección: ${direccion}\n` +
    `💵 *COBRAR: $${Number(pendiente).toLocaleString("es-AR")}*\n` +
    `━━━━━━━━━━━━━━━━\n` +
    `📲 Tel cliente: ${celular}\n` +
    `⚡ Tekno FC — ¡Entrega ya!`;
  return { texto };
}

// ── TELEGRAM ─────────────────────────────────────────────────
function enviarTelegram(socio, ganancia) {
  try {
    const ss       = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const shC      = ss.getSheetByName(CONFIG.SHEET_CAJA);
    const mes      = getMesActual();
    const cajaRows = shC.getDataRange().getValues();
    let totalGan   = ganancia;
    for (let i = 1; i < cajaRows.length; i++) {
      if (cajaRows[i][0] === mes) { totalGan = cajaRows[i][3] || ganancia; break; }
    }
    const restante = Math.max(0, CONFIG.META_MENSUAL - totalGan);
    const msg =
      `💰 *¡BOOM! ¡OTRA VENTA CERRADA!*\n` +
      `${socio} acaba de meter *$${Number(ganancia).toLocaleString("es-AR")}* al bolsillo.\n` +
      `¡A este ritmo somos dueños de la ciudad en un mes!\n` +
      `Falta *$${Number(restante).toLocaleString("es-AR")}* para el botín. 🏆`;

    UrlFetchApp.fetch(
      `https://api.telegram.org/bot${CONFIG.TELEGRAM_TOKEN}/sendMessage`,
      {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify({
          chat_id: CONFIG.TELEGRAM_CHAT_ID,
          text: msg,
          parse_mode: "Markdown"
        })
      }
    );
  } catch(e) { Logger.log("Telegram error: " + e.message); }
}

// ── IMGBB UPLOAD ─────────────────────────────────────────────
function uploadImgBB({ base64 }) {
  const url = "https://api.imgbb.com/1/upload?key=" + CONFIG.IMGBB_API_KEY;
  const res = UrlFetchApp.fetch(url, {
    method: "post",
    payload: { image: base64 }
  });
  const json = JSON.parse(res.getContentText());
  if (json.success) {
    return { ok: true, url: json.data.url };
  }
  return { ok: false, error: "Error al subir imagen" };
}
