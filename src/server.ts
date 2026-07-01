import express from "express";
import cors from "cors";
import { google } from "googleapis";
import OpenAI from "openai";
import dotenv from "dotenv";

dotenv.config();

const app = express();
app.use(cors());
app.use(express.json());

// ─── Google Sheets config ────────────────────────────────────────────────────
const SPREADSHEET_ID = process.env.SPREADSHEET_ID || "1iggBXU1Y9kPx3NppABQ2mRBdLR4fbAxMYOXp6JH-PQs";
const SHEET_RANGE = "Hoja1!A:F";

function getSheetsClient() {
  const credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON || "{}");
  const auth = new google.auth.GoogleAuth({
    credentials,
    scopes: ["https://www.googleapis.com/auth/spreadsheets"],
  });
  return google.sheets({ version: "v4", auth });
}

const openai = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });

// ─── Helpers ─────────────────────────────────────────────────────────────────
function getFechaArgentina(): string {
  return new Date().toLocaleString("es-AR", {
    timeZone: "America/Argentina/Buenos_Aires",
    day: "2-digit", month: "2-digit", year: "numeric",
    hour: "2-digit", minute: "2-digit",
  });
}

async function ensureHeaders(sheets: ReturnType<typeof google.sheets>) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: "Hoja1!A1:F1",
  });
  const firstRow = res.data.values?.[0];
  if (!firstRow || firstRow.length === 0) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SPREADSHEET_ID,
      range: "Hoja1!A1:F1",
      valueInputOption: "RAW",
      requestBody: { values: [["Fecha", "Herramienta", "Obra", "Responsable", "Acción", "Estado"]] },
    });
  }
}

// Trae todos los registros como objetos
async function getAllRows(sheets: ReturnType<typeof google.sheets>) {
  const result = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: SHEET_RANGE,
  });
  const rows = result.data.values || [];
  if (rows.length <= 1) return [];
  const [headers, ...data] = rows;
  return data.map((row) => {
    const obj: Record<string, string> = {};
    headers.forEach((h, i) => (obj[h] = row[i] || ""));
    return obj;
  });
}

// Devuelve el último estado de cada herramienta (por nombre)
// Los registros vienen en orden de la planilla (de arriba a abajo = más antiguo a más nuevo)
// Iteramos en orden, el último que pisamos para cada herramienta es el más reciente
function getEstadoActual(registros: Record<string, string>[]) {
  const mapa: Record<string, Record<string, string>> = {};
  for (const r of registros) {
    const key = r.Herramienta?.toLowerCase().trim();
    if (key) mapa[key] = r; // cada iteración pisa el anterior → el último gana
  }
  return Object.values(mapa);
}

// Busca el último registro activo de una herramienta por nombre aproximado
function buscarHerramienta(nombre: string, registros: Record<string, string>[]) {
  const q = nombre.toLowerCase().trim();
  // Invertimos para que .find() devuelva el MAS RECIENTE (ultimo en la planilla)
  const activos = [...registros].reverse().filter(r => r.Estado === "Activo");
  return (
    activos.find(r => r.Herramienta?.toLowerCase().trim() === q) ||
    activos.find(r => r.Herramienta?.toLowerCase().includes(q) || q.includes(r.Herramienta?.toLowerCase().trim()))
  );
}

// ─── Rutas ────────────────────────────────────────────────────────────────────

// GET /api/herramientas — trae el estado actual de cada herramienta (último registro)
app.get("/api/herramientas", async (_req, res) => {
  try {
    const sheets = getSheetsClient();
    await ensureHeaders(sheets);
    const registros = await getAllRows(sheets);
    const estadoActual = getEstadoActual(registros);
    res.json(estadoActual);
  } catch (err: any) {
    console.error("Error GET /api/herramientas:", err.message);
    res.status(500).json({ error: "No se pudo leer la planilla" });
  }
});

// GET /api/historial — trae TODOS los movimientos históricos
app.get("/api/historial", async (_req, res) => {
  try {
    const sheets = getSheetsClient();
    const registros = await getAllRows(sheets);
    res.json(registros);
  } catch (err: any) {
    console.error("Error GET /api/historial:", err.message);
    res.status(500).json({ error: "No se pudo leer el historial" });
  }
});

// POST /api/registrar — sale del depósito a una obra
app.post("/api/registrar", async (req, res) => {
  try {
    const { texto, herramienta, obra, responsable } = req.body;
    let h = herramienta, o = obra, r = responsable;

    if (texto && (!h || !o || !r)) {
      const completion = await openai.chat.completions.create({
        model: "gpt-4o-mini",
        response_format: { type: "json_object" },
        messages: [
          {
            role: "system",
            content: `Sos un asistente para una empresa de electricidad argentina. 
Extraé del texto: herramienta, obra, responsable.
Respondé SOLO con JSON: {"herramienta": "...", "obra": "...", "responsable": "..."}
Si no encontrás algún campo, dejá "".`,
          },
          { role: "user", content: texto },
        ],
      });
      const parsed = JSON.parse(completion.choices[0].message.content || "{}");
      h = h || parsed.herramienta || "";
      o = o || parsed.obra || "";
      r = r || parsed.responsable || "";
    }

    if (!h || !o || !r) {
      return res.status(400).json({ error: "Formato: /registrar herramienta | obra | responsable" });
    }

    const sheets = getSheetsClient();
    await ensureHeaders(sheets);
    const fecha = getFechaArgentina();
    await sheets.spreadsheets.values.append({
      spreadsheetId: SPREADSHEET_ID,
      range: SHEET_RANGE,
      valueInputOption: "USER_ENTERED",
      insertDataOption: "INSERT_ROWS",
      requestBody: { values: [[fecha, h, o, r, "Asignación", "Activo"]] },
    });

    res.json({
      ok: true,
      mensaje: `✅ *${h}* registrada en obra *${o}* a cargo de *${r}*`,
      datos: { fecha, herramienta: h, obra: o, responsable: r },
    });
  } catch (err: any) {
    console.error("Error POST /api/registrar:", err.message);
    res.status(500).json({ error: "No se pudo registrar" });
  }
});

// POST /api/devolver — vuelve al depósito
app.post("/api/devolver", async (req, res) => {
  try {
    const { texto, herramienta } = req.body;
    let h = herramienta;

    if (texto && !h) {
      const completion = await openai.chat.completions.create({
        model: "gpt-4o-mini",
        response_format: { type: "json_object" },
        messages: [
          {
            role: "system",
            content: `Extraé el nombre de la herramienta del texto.
Respondé SOLO con JSON: {"herramienta": "..."}`,
          },
          { role: "user", content: texto },
        ],
      });
      const parsed = JSON.parse(completion.choices[0].message.content || "{}");
      h = parsed.herramienta || "";
    }

    if (!h) {
      return res.status(400).json({ error: "Formato: /devolver nombre de la herramienta" });
    }

    // Verificar que existe y está activa
    const sheets = getSheetsClient();
    const registros = await getAllRows(sheets);
    const encontrada = buscarHerramienta(h, registros);

    if (!encontrada) {
      return res.status(404).json({
        error: `❌ No encontré ninguna herramienta activa que coincida con *${h}*. Verificá el nombre con /listar.`,
      });
    }

    const fecha = getFechaArgentina();
    await sheets.spreadsheets.values.append({
      spreadsheetId: SPREADSHEET_ID,
      range: SHEET_RANGE,
      valueInputOption: "USER_ENTERED",
      insertDataOption: "INSERT_ROWS",
      requestBody: {
        values: [[fecha, encontrada.Herramienta, "Depósito", encontrada.Responsable, "Devolución", "Inactivo"]],
      },
    });

    res.json({
      ok: true,
      mensaje: `📦 *${encontrada.Herramienta}* devuelta al depósito. Estaba en obra *${encontrada.Obra}* a cargo de *${encontrada.Responsable}*.`,
    });
  } catch (err: any) {
    console.error("Error POST /api/devolver:", err.message);
    res.status(500).json({ error: "No se pudo procesar la devolución" });
  }
});

// POST /api/cambiar — traslado de una obra a otra
app.post("/api/cambiar", async (req, res) => {
  try {
    const { texto, herramienta, obra_nueva, responsable } = req.body;
    let h = herramienta, o = obra_nueva, r = responsable;

    if (texto && (!h || !o)) {
      const completion = await openai.chat.completions.create({
        model: "gpt-4o-mini",
        response_format: { type: "json_object" },
        messages: [
          {
            role: "system",
            content: `Extraé del texto: herramienta, obra_nueva, responsable.
Respondé SOLO con JSON: {"herramienta": "...", "obra_nueva": "...", "responsable": "..."}
Si no encontrás responsable, dejá "".`,
          },
          { role: "user", content: texto },
        ],
      });
      const parsed = JSON.parse(completion.choices[0].message.content || "{}");
      h = h || parsed.herramienta || "";
      o = o || parsed.obra_nueva || "";
      r = r || parsed.responsable || "";
    }

    if (!h || !o) {
      return res.status(400).json({ error: "Formato: /cambiar herramienta | obra nueva | responsable" });
    }

    // Verificar que existe y está activa
    const sheets = getSheetsClient();
    const registros = await getAllRows(sheets);
    const encontrada = buscarHerramienta(h, registros);

    if (!encontrada) {
      return res.status(404).json({
        error: `❌ No encontré ninguna herramienta activa que coincida con *${h}*. Verificá el nombre con /listar.`,
      });
    }

    const responsableFinal = r || encontrada.Responsable;
    const fecha = getFechaArgentina();

    await sheets.spreadsheets.values.append({
      spreadsheetId: SPREADSHEET_ID,
      range: SHEET_RANGE,
      valueInputOption: "USER_ENTERED",
      insertDataOption: "INSERT_ROWS",
      requestBody: {
        values: [[fecha, encontrada.Herramienta, o, responsableFinal, "Traslado", "Activo"]],
      },
    });

    res.json({
      ok: true,
      mensaje: `🔄 *${encontrada.Herramienta}* trasladada de *${encontrada.Obra}* → *${o}* a cargo de *${responsableFinal}*`,
    });
  } catch (err: any) {
    console.error("Error POST /api/cambiar:", err.message);
    res.status(500).json({ error: "No se pudo procesar el traslado" });
  }
});

// POST /api/consultar — consulta en lenguaje natural
app.post("/api/consultar", async (req, res) => {
  try {
    const { query } = req.body;
    if (!query) return res.status(400).json({ error: "Falta el campo query" });

    const sheets = getSheetsClient();
    const registros = await getAllRows(sheets);
    const estadoActual = getEstadoActual(registros);

    const resumen = estadoActual.length === 0
      ? "No hay herramientas registradas."
      : estadoActual.map(r => `${r.Herramienta} | ${r.Obra} | ${r.Responsable} | ${r.Estado}`).join("\n");

    const completion = await openai.chat.completions.create({
      model: "gpt-4o-mini",
      messages: [
        {
          role: "system",
          content: `Sos el asistente de Lanzillotta Electricidad. Respondés en español argentino, con emojis y de forma concisa.
Estado actual de herramientas (Herramienta | Obra | Responsable | Estado):
${resumen}`,
        },
        { role: "user", content: query },
      ],
    });

    res.json({ respuesta: completion.choices[0].message.content });
  } catch (err: any) {
    console.error("Error POST /api/consultar:", err.message);
    res.status(500).json({ error: "No se pudo procesar la consulta" });
  }
});

// POST /api/chat — conversación general
app.post("/api/chat", async (req, res) => {
  try {
    const { mensaje } = req.body;
    if (!mensaje) return res.status(400).json({ error: "Falta el campo mensaje" });

    const completion = await openai.chat.completions.create({
      model: "gpt-4o-mini",
      messages: [
        {
          role: "system",
          content: `Sos el asistente de Lanzillotta Electricidad, empresa de instalaciones eléctricas.
Ayudás a Federico y su equipo a gestionar herramientas en obra.
Respondés en español argentino, de forma amigable y concisa. Usás emojis ocasionalmente.
Comandos disponibles:
- /registrar herramienta | obra | responsable
- /devolver herramienta
- /cambiar herramienta | obra nueva | responsable
- /consultar pregunta
- /listar`,
        },
        { role: "user", content: mensaje },
      ],
    });

    res.json({ respuesta: completion.choices[0].message.content });
  } catch (err: any) {
    console.error("Error POST /api/chat:", err.message);
    res.status(500).json({ error: "No se pudo procesar el mensaje" });
  }
});

// ─── Start ────────────────────────────────────────────────────────────────────
const PORT = process.env.PORT || 3001;
app.listen(PORT, () => {
  console.log(`✅ Lanzillotta.IA backend corriendo en puerto ${PORT}`);
});

export default app;
