// Browser client for Gemini Interactions API via proxy gateway or reverse-proxy Base URL.

export const GEMINI_MODELS = [
  { id: "gemini-3.8-flash", label: "Gemini 3.8 Flash (быстрый · мультимодальный)" },
  { id: "gemini-4-argon", label: "Gemini 4 Argon (максимум логики и кода)" },
  { id: "gemini-3.5-flash-lite", label: "Gemini 3.5 Flash-Lite (лёгкий · высокий лимит)" },
  { id: "gemma-4-31b-it", label: "Gemma 4 31B" }
];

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

export function buildInteractionsInput(text, imgDataUrl) {
  const cleanText = String(text || "").trim();
  if (!imgDataUrl) {
    return cleanText;
  }
  const match = String(imgDataUrl).match(/^data:([^;]+);base64,(.+)$/);
  if (!match) {
    return cleanText;
  }
  const mime_type = match[1];
  const data = match[2];
  return [
    { type: "text", text: cleanText || "Опиши изображение." },
    { type: "image", data, mime_type }
  ];
}

export function normalizeProxyUrl(rawUrl) {
  const trimmed = String(rawUrl || "").trim();
  if (!trimmed) {
    throw new Error("Укажите URL прокси в настройках вкладки Gemini.");
  }
  if (trimmed.startsWith("/")) {
    return trimmed;
  }
  let parsed;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error("Некорректный URL прокси (пример: https://ваш-проект.vercel.app/api/gemini).");
  }
  const isLocal = parsed.hostname === "localhost" || parsed.hostname === "127.0.0.1";
  if (parsed.protocol !== "https:" && !(isLocal && parsed.protocol === "http:")) {
    throw new Error("URL прокси должен использовать HTTPS (или http://localhost для локальной отладки).");
  }
  return trimmed;
}

export async function sendGeminiTurn({
  mode = "gateway",
  proxyUrl,
  apiKey = "",
  proxyPassword = "",
  model = "gemini-3.8-flash",
  text = "",
  imgDataUrl = "",
  previousInteractionId = "",
  systemInstruction = "",
  signal
}) {
  const cleanUrl = normalizeProxyUrl(proxyUrl);
  const input = buildInteractionsInput(text, imgDataUrl);
  if (!input || (Array.isArray(input) && input.length === 0)) {
    throw new Error("Введите текст сообщения или прикрепите изображение.");
  }

  const bodyPayload = {
    model,
    input,
    ...(previousInteractionId ? { previous_interaction_id: previousInteractionId } : {}),
    ...(systemInstruction ? { system_instruction: String(systemInstruction).trim() } : {})
  };

  if (mode === "rest_base") {
    const cleanKey = String(apiKey || "").trim();
    if (!cleanKey) {
      throw new Error("Для режима Reverse-Proxy Base URL требуется API-ключ Gemini.");
    }
    const base = cleanUrl.replace(/\/+$/, "").replace(/\/v1beta\/interactions$/i, "");
    const endpoint = `${base}/v1beta/interactions`;
    const res = await fetch(endpoint, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "Api-Revision": "2026-05-20",
        "x-goog-api-key": cleanKey
      },
      body: JSON.stringify(bodyPayload),
      signal
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      const msg = data?.error?.message || data?.error || `HTTP ${res.status}`;
      throw new Error(msg);
    }
    const replyText =
      typeof data?.output_text === "string" && data.output_text
        ? data.output_text
        : extractTextFromSteps(data?.steps);
    return {
      id: data?.id || "",
      model: data?.model || model,
      text: replyText || "(пустой ответ модели)",
      usage: data?.usage || null
    };
  }

  // Default: gateway mode (/api/gemini on Vercel or custom server)
  const headers = {
    "Content-Type": "application/json"
  };
  if (String(apiKey || "").trim()) {
    headers["x-gemini-api-key"] = String(apiKey).trim();
  }
  if (String(proxyPassword || "")) {
    headers["x-proxy-password"] = String(proxyPassword);
  }

  const res = await fetch(cleanUrl, {
    method: "POST",
    headers,
    body: JSON.stringify(bodyPayload),
    signal
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok || !data?.ok) {
    throw new Error(data?.error || `Ошибка прокси (HTTP ${res.status})`);
  }
  return {
    id: data.id || "",
    model: data.model || model,
    text: data.text || "(пустой ответ модели)",
    usage: data.usage || null
  };
}
