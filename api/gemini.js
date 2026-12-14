import { GoogleGenAI } from "@google/genai";

function setCorsHeaders(res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, x-gemini-api-key, x-proxy-password");
}

function sendJson(res, status, data) {
  res.statusCode = status;
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.end(JSON.stringify(data));
}

async function readJsonBody(req) {
  if (req.body !== undefined) {
    if (typeof req.body === "string") return req.body ? JSON.parse(req.body) : {};
    return req.body && typeof req.body === "object" ? req.body : {};
  }
  const chunks = [];
  for await (const chunk of req) {
    chunks.push(typeof chunk === "string" ? Buffer.from(chunk) : chunk);
  }
  const raw = Buffer.concat(chunks).toString("utf8").trim();
  return raw ? JSON.parse(raw) : {};
}

export function extractTextFromSteps(steps) {
  if (!Array.isArray(steps)) return "";
  const parts = [];
  for (const step of steps) {
    if (step?.type === "model_output" && Array.isArray(step.content)) {
      for (const item of step.content) {
        if (item?.type === "text" && typeof item.text === "string") {
          parts.push(item.text);
        }
      }
    }
  }
  return parts.join("");
}

export function normalizeModelName(rawModel) {
  const m = String(rawModel || "").trim() || "gemini-3.8-flash";
  if (/^gemini-(1\.5|2\.0|2\.5)/i.test(m)) {
    return "gemini-3.8-flash";
  }
  return m;
}

export function createGeminiHandler({ ClientClass = GoogleGenAI } = {}) {
  return async function geminiHandler(req, res) {
    setCorsHeaders(res);

    if (req.method === "OPTIONS") {
      res.statusCode = 204;
      res.end();
      return;
    }

    if (req.method !== "POST") {
      sendJson(res, 405, { ok: false, error: "Method not allowed. Use POST." });
      return;
    }

    const expectedPass = String(process.env.PROXY_PASSWORD || "");
    if (expectedPass) {
      const gotPass = String(req.headers["x-proxy-password"] || "");
      if (gotPass !== expectedPass) {
        sendJson(res, 401, { ok: false, error: "Неверный пароль прокси (PROXY_PASSWORD)." });
        return;
      }
    }

    const apiKey = String(process.env.GEMINI_API_KEY || req.headers["x-gemini-api-key"] || "").trim();
    if (!apiKey) {
      sendJson(res, 400, {
        ok: false,
        error: "Не указан API-ключ Gemini (задайте GEMINI_API_KEY на сервере или в настройках вкладки)."
      });
      return;
    }

    let body;
    try {
      body = await readJsonBody(req);
    } catch {
      sendJson(res, 400, { ok: false, error: "Некорректный JSON в теле запроса." });
      return;
    }

    const { input, previous_interaction_id, system_instruction, store } = body || {};
    if (!input || (Array.isArray(input) && input.length === 0)) {
      sendJson(res, 400, { ok: false, error: "Пустой запрос (input)." });
      return;
    }

    const model = normalizeModelName(body?.model);

    try {
      const client = new ClientClass({ apiKey });
      const params = {
        model,
        input,
        ...(previous_interaction_id ? { previous_interaction_id: String(previous_interaction_id) } : {}),
        ...(system_instruction ? { system_instruction: String(system_instruction) } : {}),
        ...(typeof store === "boolean" ? { store } : {})
      };
      const interaction = await client.interactions.create(params);
      const text =
        typeof interaction?.output_text === "string" && interaction.output_text
          ? interaction.output_text
          : extractTextFromSteps(interaction?.steps);

      sendJson(res, 200, {
        ok: true,
        id: interaction?.id || "",
        model,
        text: text || "",
        usage: interaction?.usage || null
      });
    } catch (err) {
      const status =
        typeof err?.status === "number" && err.status >= 400 && err.status < 600 ? err.status : 502;
      sendJson(res, status, {
        ok: false,
        error: err?.message || "Ошибка при обращении к Gemini API."
      });
    }
  };
}

export default createGeminiHandler();
