// index.js – EVENT FLOW backend (versión completa)
import http from "http";
import fetch from "node-fetch";
import { google } from "googleapis";

// =========================
// CONFIG BÁSICA
// =========================

const port = process.env.PORT || 3000;

// Clave que debe coincidir con BACKEND_API_KEY en n8n
const EXPECTED_API_KEY = process.env.API_KEY;

// Brevo
const BREVO_API_KEY = process.env.BREVO_API_KEY;
const BREVO_SENDER_EMAIL = process.env.BREVO_SENDER_EMAIL;
const BREVO_SENDER_NAME = process.env.BREVO_SENDER_NAME || "Invitaciones WMF";

// Google Sheets
const SHEET_SPREADSHEET_ID = process.env.SHEET_SPREADSHEET_ID; // ID del spreadsheet maestro
const SHEET_TEMPLATES_NAME = process.env.SHEET_TEMPLATES_NAME || "plantillas";
const SHEET_ESTADO_CONTACTOS_NAME =
  process.env.SHEET_ESTADO_CONTACTOS_NAME || "estado_contactos";
const SHEET_RSVP_LOG_NAME = process.env.SHEET_RSVP_LOG_NAME || "rsvp_log";

// =========================
// HELPERS GENERALES
// =========================

function sendJson(res, statusCode, payload) {
  res.statusCode = statusCode;
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.end(JSON.stringify(payload));
}

function notFound(res) {
  sendJson(res, 404, { ok: false, error: "Ruta no encontrada" });
}

function methodNotAllowed(res) {
  sendJson(res, 405, { ok: false, error: "Método no permitido" });
}

async function readRequestBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", (chunk) => {
      body += chunk.toString();
    });
    req.on("end", () => resolve(body));
    req.on("error", (err) => reject(err));
  });
}

function validateApiKey(headers) {
  const apiKeyHeader = headers["x-api-key"];
  if (!EXPECTED_API_KEY) {
    console.error("❌ Falta API_KEY en las variables de entorno del backend");
    return { ok: false, status: 500, error: "Backend mal configurado (API_KEY)" };
  }
  if (!apiKeyHeader || apiKeyHeader !== EXPECTED_API_KEY) {
    console.error("❌ API KEY inválida o ausente:", apiKeyHeader);
    return { ok: false, status: 401, error: "Invalid API KEY" };
  }
  const xrw = headers["x-requested-with"];
  if (xrw !== "XMLHttpRequest") {
    console.error("❌ Falta X-Requested-With o valor incorrecto:", xrw);
    return {
      ok: false,
      status: 403,
      error: "Expected X-Requested-With header",
      received: xrw,
    };
  }
  return { ok: true };
}

// Pequeño helper para parsear JSON con manejo de error
function safeJsonParse(body) {
  try {
    return { ok: true, data: JSON.parse(body || "{}") };
  } catch (err) {
    return { ok: false, error: "Body no es JSON válido" };
  }
}

// =========================
// GOOGLE SHEETS CLIENT
// =========================

let sheetsClient = null;

function getSheetsClient() {
  if (sheetsClient) return sheetsClient;

  const rawKey = process.env.GOOGLE_SERVICE_ACCOUNT_KEY;
  if (!rawKey) {
    throw new Error("Falta GOOGLE_SERVICE_ACCOUNT_KEY en variables de entorno");
  }

  const credentials = JSON.parse(rawKey);

  const auth = new google.auth.JWT(
    credentials.client_email,
    null,
    credentials.private_key,
    ["https://www.googleapis.com/auth/spreadsheets"]
  );

  sheetsClient = google.sheets({ version: "v4", auth });
  return sheetsClient;
}

async function readSheetValues(sheetName) {
  const sheets = getSheetsClient();
  const spreadsheetId = SHEET_SPREADSHEET_ID;

  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: sheetName,
  });

  return res.data.values || [];
}

async function appendRow(sheetName, rowValues) {
  const sheets = getSheetsClient();
  const spreadsheetId = SHEET_SPREADSHEET_ID;

  await sheets.spreadsheets.values.append({
    spreadsheetId,
    range: sheetName,
    valueInputOption: "USER_ENTERED",
    resource: { values: [rowValues] },
  });
}

// Convierte filas [ [h1,h2], [v1,v2]...] en objetos [{h1:v1,h2:v2}, ...]
function rowsToObjects(rows) {
  if (!rows || rows.length === 0) return [];
  const headers = rows[0];
  return rows.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, i) => {
      if (!h) return;
      obj[h] = row[i] ?? "";
    });
    return obj;
  });
}

// Helper para convertir índice de columna (0=A,1=B,...) a letra (por si lo necesitas después)
function columnIndexToLetter(index) {
  let letters = "";
  let temp = index + 1;
  while (temp > 0) {
    const remainder = (temp - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    temp = Math.floor((temp - 1) / 26);
  }
  return letters;
}

// Lee una hoja y devuelve array de objetos usando la primera fila como encabezados
async function readSheetAsObjects(sheetName) {
  const rows = await readSheetValues(sheetName);
  return rowsToObjects(rows);
}

// Upsert de plantilla por Slug en la hoja de plantillas
async function upsertTemplateBySlug(template) {
  const sheets = getSheetsClient();
  const spreadsheetId = SHEET_SPREADSHEET_ID;
  const sheetName = SHEET_TEMPLATES_NAME;

  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: sheetName,
  });

  const rows = res.data.values || [];
  const headers = rows[0] || [];

  const slugColIndex = headers.indexOf("Slug");
  if (slugColIndex === -1) {
    throw new Error("No se encontró columna 'Slug' en la hoja de plantillas");
  }

  // Construir fila alineada con los encabezados existentes
  const rowValues = headers.map((h) => {
    switch (h) {
      case "Slug":
        return template.slug;
      case "Label":
        return template.nombre || "";
      case "Tipo":
        return template.tipo || "";
      case "Order":
        return template.order !== undefined ? String(template.order) : "";
      case "Asunto":
        return template.subject || "";
      case "BodyHtml":
        return template.html || "";
      case "Variables":
        return template.variables || "";
      case "Activa":
        return template.activa ? "checked" : "";
      case "EventoNombre":
        return template.eventoNombre || "";
      default:
        return template[h] !== undefined ? template[h] : "";
    }
  });

  // Buscar si ya existe una fila con ese slug
  let rowIndexToUpdate = -1;
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const rowSlug = row[slugColIndex];
    if (rowSlug === template.slug) {
      rowIndexToUpdate = i;
      break;
    }
  }

  if (rowIndexToUpdate === -1) {
    // No existe → append
    await sheets.spreadsheets.values.append({
      spreadsheetId,
      range: sheetName,
      valueInputOption: "USER_ENTERED",
      resource: { values: [rowValues] },
    });
    return { action: "created" };
  } else {
    // Existe → update
    const range = `${sheetName}!A${rowIndexToUpdate + 1}`;
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range,
      valueInputOption: "USER_ENTERED",
      resource: { values: [rowValues] },
    });
    return { action: "updated", row: rowIndexToUpdate + 1 };
  }
}

// =========================
// HANDLERS DE ENDPOINTS
// =========================

// --- POST /api/send-email ---
async function handleSendEmail(req, res) {
  const auth = validateApiKey(req.headers);
  if (!auth.ok) return sendJson(res, auth.status, { ok: false, error: auth.error });

  const rawBody = await readRequestBody(req);
  console.log("📨 Body crudo recibido en /api/send-email:", rawBody);

  const parsed = safeJsonParse(rawBody);
  if (!parsed.ok) {
    return sendJson(res, 400, { ok: false, error: parsed.error });
  }

  const data = parsed.data;
  console.log("✅ Body parseado /api/send-email:", data);

  const { to, subject, html, slug, contact_key } = data;

  if (!to || !subject || !html) {
    return sendJson(res, 400, {
      ok: false,
      error: "Faltan campos requeridos (to, subject, html)",
    });
  }

  if (!BREVO_API_KEY || !BREVO_SENDER_EMAIL) {
    console.error(
      "❌ Faltan BREVO_API_KEY o BREVO_SENDER_EMAIL en las variables de entorno"
    );
    return sendJson(res, 500, {
      ok: false,
      error: "Backend mal configurado (BREVO_API_KEY / BREVO_SENDER_EMAIL)",
    });
  }

  try {
    const brevoRes = await fetch("https://api.brevo.com/v3/smtp/email", {
      method: "POST",
      headers: {
        accept: "application/json",
        "content-type": "application/json",
        "api-key": BREVO_API_KEY,
      },
      body: JSON.stringify({
        sender: {
          name: BREVO_SENDER_NAME,
          email: BREVO_SENDER_EMAIL,
        },
        to: [{ email: to }],
        subject,
        htmlContent: html,
      }),
    });

    const brevoText = await brevoRes.text();
    console.log("📬 Respuesta de Brevo:", brevoRes.status, brevoText);

    if (!brevoRes.ok) {
      return sendJson(res, 502, {
        ok: false,
        error: "Error enviando correo en Brevo",
        status: brevoRes.status,
        brevoText,
      });
    }

    return sendJson(res, 200, {
      ok: true,
      message: "Correo enviado correctamente desde backend",
      brevoResponse: brevoText,
      meta: { slug, contact_key },
    });
  } catch (err) {
    console.error("❌ Excepción llamando a Brevo:", err);
    return sendJson(res, 500, {
      ok: false,
      error: "Excepción al llamar a Brevo",
      detail: String(err),
    });
  }
}

// --- POST /api/plantillas/create-or-update ---
async function handleCreateOrUpdateTemplate(req, res) {
  const auth = validateApiKey(req.headers);
  if (!auth.ok) return sendJson(res, auth.status, { ok: false, error: auth.error });

  const rawBody = await readRequestBody(req);
  console.log("🧩 Body crudo /api/plantillas/create-or-update:", rawBody);

  const parsed = safeJsonParse(rawBody);
  if (!parsed.ok) {
    return sendJson(res, 400, { ok: false, error: parsed.error });
  }
  const tpl = parsed.data;

  // Campos que esperamos desde el frontend
  const {
    slug,
    categoria,
    nombre,
    subject,
    html,
    tipo,
    order,
    variables,
    activa,
    eventoNombre,
  } = tpl;

  if (!slug || !subject || !html) {
    return sendJson(res, 400, {
      ok: false,
      error: "Faltan campos requeridos (slug, subject, html)",
    });
  }

  if (!SHEET_SPREADSHEET_ID) {
    console.error("❌ Falta SHEET_SPREADSHEET_ID en env");
    return sendJson(res, 500, {
      ok: false,
      error: "Backend mal configurado (Sheets)",
    });
  }

  try {
    const result = await upsertTemplateBySlug({
      slug,
      categoria,
      nombre,
      subject,
      html,
      tipo,
      order,
      variables,
      activa: !!activa,
      eventoNombre,
    });

    const message =
      result.action === "created"
        ? "Plantilla creada correctamente"
        : "Plantilla actualizada correctamente";

    return sendJson(res, 200, {
      ok: true,
      message,
      action: result.action,
      plantilla: {
        slug,
        categoria: categoria || null,
        nombre: nombre || slug,
        subject,
        tipo: tipo || null,
        order: order !== undefined ? order : null,
        variables: variables || "",
        activa: !!activa,
        eventoNombre: eventoNombre || "",
      },
    });
  } catch (err) {
    console.error("❌ Error en /api/plantillas/create-or-update:", err);
    return sendJson(res, 500, {
      ok: false,
      error: "Error interno guardando plantilla",
      detail: String(err),
    });
  }
}

// --- GET /api/plantillas/list ---
async function handleListTemplates(req, res) {
  const auth = validateApiKey(req.headers);
  if (!auth.ok) return sendJson(res, auth.status, { ok: false, error: auth.error });

  if (!SHEET_SPREADSHEET_ID) {
    console.error("❌ Falta SHEET_SPREADSHEET_ID en env");
    return sendJson(res, 500, {
      ok: false,
      error: "Backend mal configurado (Sheets)",
    });
  }

  try {
    const plantillas = await readSheetAsObjects(SHEET_TEMPLATES_NAME);
    return sendJson(res, 200, {
      ok: true,
      plantillas,
    });
  } catch (err) {
    console.error("❌ Error en /api/plantillas/list:", err);
    return sendJson(res, 500, {
      ok: false,
      error: "Error interno leyendo plantillas",
      detail: String(err),
    });
  }
}

// --- POST /api/rsvp ---
async function handleRsvp(req, res) {
  const auth = validateApiKey(req.headers);
  if (!auth.ok) return sendJson(res, auth.status, { ok: false, error: auth.error });

  const rawBody = await readRequestBody(req);
  console.log("📩 Body crudo /api/rsvp:", rawBody);

  const parsed = safeJsonParse(rawBody);
  if (!parsed.ok) {
    return sendJson(res, 400, { ok: false, error: parsed.error });
  }

  const { token, action, eventSlug } = parsed.data;

  if (!token || !action) {
    return sendJson(res, 400, {
      ok: false,
      error: "Faltan campos requeridos (token, action)",
    });
  }

  if (!SHEET_SPREADSHEET_ID) {
    console.error("❌ Falta SHEET_SPREADSHEET_ID en env");
    return sendJson(res, 500, {
      ok: false,
      error: "Backend mal configurado (Sheets)",
    });
  }

  try {
    const nowIso = new Date().toISOString();

    // 1) Guardar en hoja rsvp_log
    await appendRow(SHEET_RSVP_LOG_NAME, [
      token,
      action,
      eventSlug || "",
      nowIso,
    ]);

    const humanAction =
      action === "yes"
        ? "Sí"
        : action === "no"
        ? "No"
        : action === "maybe"
        ? "Quizá"
        : action;

    return sendJson(res, 200, {
      ok: true,
      message: `¡Gracias! Registramos tu respuesta: ${humanAction}`,
    });
  } catch (err) {
    console.error("❌ Error en /api/rsvp:", err);
    return sendJson(res, 500, {
      ok: false,
      error: "Error interno procesando RSVP",
      detail: String(err),
    });
  }
}

// --- GET /api/metrics/summary (stub por ahora) ---
async function handleMetricsSummary(req, res) {
  const auth = validateApiKey(req.headers);
  if (!auth.ok) return sendJson(res, auth.status, { ok: false, error: auth.error });

  try {
    // TODO: implementar lectura real de métricas desde Sheets
    return sendJson(res, 200, {
      ok: true,
      message:
        "Resumen de métricas simulado. Luego lo conectamos a Google Sheets.",
      data: {
        enviados: 0,
        abiertos: 0,
        clics: 0,
        rsvp_si: 0,
        rsvp_no: 0,
        rsvp_quiza: 0,
      },
    });
  } catch (err) {
    console.error("❌ Error en /api/metrics/summary:", err);
    return sendJson(res, 500, {
      ok: false,
      error: "Error interno leyendo métricas",
      detail: String(err),
    });
  }
}

// --- GET /health ---
async function handleHealth(req, res) {
  // Este endpoint NO requiere API KEY para que UptimeRobot pueda llamarlo sencillo.
  try {
    const brevoOk = !!BREVO_API_KEY && !!BREVO_SENDER_EMAIL;
    const sheetsOk = !!SHEET_SPREADSHEET_ID;

    return sendJson(res, 200, {
      ok: true,
      status: "UP",
      checks: {
        brevoConfigured: brevoOk,
        sheetsConfigured: sheetsOk,
      },
    });
  } catch (err) {
    console.error("❌ Error en /health:", err);
    return sendJson(res, 500, {
      ok: false,
      status: "ERROR",
      detail: String(err),
    });
  }
}

// =========================
// SERVER & ROUTER
// =========================

const server = http.createServer(async (req, res) => {
  const { method, url } = req;
  const parsedUrl = new URL(url, "http://localhost");
  const pathname = parsedUrl.pathname;

  console.log(`➡️ ${method} ${pathname}`);

  try {
    if (pathname === "/api/send-email" && method === "POST") {
      return await handleSendEmail(req, res);
    }

    if (pathname === "/api/plantillas/create-or-update" && method === "POST") {
      return await handleCreateOrUpdateTemplate(req, res);
    }

    if (pathname === "/api/plantillas/list" && method === "GET") {
      return await handleListTemplates(req, res);
    }

    if (pathname === "/api/rsvp" && method === "POST") {
      return await handleRsvp(req, res);
    }

    if (pathname === "/api/metrics/summary" && method === "GET") {
      return await handleMetricsSummary(req, res);
    }

    if (pathname === "/health" && method === "GET") {
      return await handleHealth(req, res);
    }

    // Si la ruta existe pero el método no coincide: 405
    if (
      [
        "/api/send-email",
        "/api/plantillas/create-or-update",
        "/api/plantillas/list",
        "/api/rsvp",
        "/api/metrics/summary",
        "/health",
      ].includes(pathname)
    ) {
      return methodNotAllowed(res);
    }

    // Resto: 404
    return notFound(res);
  } catch (err) {
    console.error("❌ Excepción no controlada en router:", err);
    return sendJson(res, 500, {
      ok: false,
      error: "Error interno inesperado",
      detail: String(err),
    });
  }
});

server.listen(port, () => {
  console.log(`🚀 Backend escuchando en puerto ${port}`);
});
