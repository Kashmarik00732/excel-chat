import {
  DEFAULT_NOSTR_RELAYS,
  DEFAULT_MQTT_BROKERS,
  deriveRoomSecrets,
  MultiRelayTransport,
  randomHex
} from "./crypto-transport.js";
import { GEMINI_MODELS, sendGeminiTurn } from "./gemini-client.js";

const IS_EXCEL_PANE = document.body.classList.contains("excel-pane");
const NORMAL_TITLE = IS_EXCEL_PANE ? "Примечания листа" : "Рабочие заметки — Синхронизация";
const PANIC_TITLE = IS_EXCEL_PANE ? "Инспектор листа — Регламент задач" : "Рабочие заметки — План задач";
const EXCEL_ADDIN_ID = "7d8c5a4e-3b2f-4e1a-9c8d-6f5e4d3c2b1a";
const LAUNCHER_XLSX_B64 =
  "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";
const NORMAL_FAVICON =
  "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23475569' stroke-width='2'%3E%3Cpath d='M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z'/%3E%3Cpolyline points='14 2 14 8 20 8'/%3E%3Cline x1='8' y1='13' x2='16' y2='13'/%3E%3Cline x1='8' y1='17' x2='13' y2='17'/%3E%3C/svg%3E";
const PANIC_FAVICON =
  "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%2394a3b8' stroke-width='2'%3E%3Crect x='4' y='3' width='16' height='18' rx='2'/%3E%3Cline x1='8' y1='8' x2='16' y2='8'/%3E%3Cline x1='8' y1='12' x2='16' y2='12'/%3E%3Cline x1='8' y1='16' x2='12' y2='16'/%3E%3C/svg%3E";

const RELAYS_STORAGE_KEY = "work_notes_custom_relays_v1";
const THEME_STORAGE_KEY = "work_notes_theme_v1";
const AI_PREFS_KEY = "work_notes_ai_prefs_v1";
const AI_SECRETS_KEY = "work_notes_ai_secrets_v1";

const $ = (id) => document.getElementById(id);

const els = {
  insecureBanner: $("insecure-banner"),
  faviconLink: $("favicon-link"),
  modeBar: $("mode-bar"),
  tabRoomBtn: $("tab-room-btn"),
  tabAiBtn: $("tab-ai-btn"),
  panicView: $("panic-view"),
  panicSearch: $("panic-search"),
  panicChecklist: $("panic-checklist"),
  panicVersionBadge: $("panic-version-badge"),

  authView: $("auth-view"),
  authForm: $("auth-form"),
  roomInput: $("room-input"),
  genRoomBtn: $("gen-room-btn"),
  passInput: $("pass-input"),
  togglePassBtn: $("toggle-pass-btn"),
  nickInput: $("nick-input"),
  nostrRelaysInput: $("nostr-relays-input"),
  mqttBrokersInput: $("mqtt-brokers-input"),
  resetRelaysBtn: $("reset-relays-btn"),
  authError: $("auth-error"),
  connectBtn: $("connect-btn"),
  authPanicBtn: $("auth-panic-btn"),

  chatView: $("chat-view"),
  activeRoomLabel: $("active-room-label"),
  netStatus: $("net-status"),
  presencePill: $("presence-pill"),
  copyLinkBtn: $("copy-link-btn"),
  ttlSelect: $("ttl-select"),
  themeToggleBtn: $("theme-toggle-btn"),
  burnBtn: $("burn-btn"),
  burnConfirmBar: $("burn-confirm-bar"),
  burnConfirmYes: $("burn-confirm-yes"),
  burnConfirmNo: $("burn-confirm-no"),
  panicBtn: $("panic-btn"),
  logoutBtn: $("logout-btn"),

  messagesList: $("messages-list"),
  emptyState: $("empty-state"),
  pendingImgBar: $("pending-img-bar"),
  pendingImgPreview: $("pending-img-preview"),
  pendingImgInfo: $("pending-img-info"),
  pendingImgClear: $("pending-img-clear"),
  composerForm: $("composer-form"),
  fileInput: $("file-input"),
  attachBtn: $("attach-btn"),
  msgInput: $("msg-input"),
  sendBtn: $("send-btn"),
  composerStatus: $("composer-status"),

  imgModal: $("img-modal"),
  modalImg: $("modal-img"),
  modalCloseBtn: $("modal-close-btn"),

  openExcelModalBtn: $("open-excel-modal-btn"),
  chatExcelModalBtn: $("chat-excel-modal-btn"),
  excelModal: $("excel-modal"),
  excelModalClose: $("excel-modal-close"),
  excelBaseUrl: $("excel-base-url"),
  excelUrlError: $("excel-url-error"),
  downloadManifestBtn: $("download-manifest-btn"),
  downloadInstallerBtn: $("download-installer-btn"),
  downloadXlsxBtn: $("download-xlsx-btn"),

  aiView: $("ai-view"),
  aiModelSelect: $("ai-model-select"),
  aiSettingsBtn: $("ai-settings-btn"),
  aiClearBtn: $("ai-clear-btn"),
  aiThemeBtn: $("ai-theme-btn"),
  aiPanicBtn: $("ai-panic-btn"),
  aiSettingsPanel: $("ai-settings-panel"),
  aiProxyMode: $("ai-proxy-mode"),
  aiProxyUrl: $("ai-proxy-url"),
  aiApiKey: $("ai-api-key"),
  aiProxyPass: $("ai-proxy-pass"),
  aiSysPrompt: $("ai-sys-prompt"),
  aiRememberSession: $("ai-remember-session"),
  aiSaveSettingsBtn: $("ai-save-settings-btn"),
  aiSettingsStatus: $("ai-settings-status"),
  aiMessagesList: $("ai-messages-list"),
  aiEmptyState: $("ai-empty-state"),
  aiPendingImgBar: $("ai-pending-img-bar"),
  aiPendingImgPreview: $("ai-pending-img-preview"),
  aiPendingImgInfo: $("ai-pending-img-info"),
  aiPendingImgClear: $("ai-pending-img-clear"),
  aiComposerForm: $("ai-composer-form"),
  aiFileInput: $("ai-file-input"),
  aiAttachBtn: $("ai-attach-btn"),
  aiInput: $("ai-input"),
  aiSendBtn: $("ai-send-btn"),
  aiStatus: $("ai-status")
};

const state = {
  activeMode: "room",
  isPanic: false,
  connected: false,
  roomSlug: "",
  nick: "",
  transport: null,
  messages: [],
  peers: new Map(),
  pendingImgDataUrl: "",
  unreadCount: 0,
  ttlTimer: null,
  presencePruneTimer: null,
  aiMessages: [],
  aiPreviousInteractionId: "",
  aiPendingImgDataUrl: "",
  aiAbortController: null,
  aiPrefs: {
    mode: "gateway",
    proxyUrl: "",
    model: GEMINI_MODELS[0].id,
    sysPrompt: "",
    rememberSession: true
  },
  aiSecrets: {
    apiKey: "",
    proxyPassword: ""
  }
};

function initSecureCheck() {
  if (!window.isSecureContext || !globalThis.crypto?.subtle) {
    els.insecureBanner.hidden = false;
  }
}

function loadTheme() {
  try {
    if (localStorage.getItem(THEME_STORAGE_KEY) === "dark") {
      document.body.classList.add("theme-dark");
    }
  } catch {}
}

function toggleTheme() {
  const isDark = document.body.classList.toggle("theme-dark");
  try {
    localStorage.setItem(THEME_STORAGE_KEY, isDark ? "dark" : "light");
  } catch {}
}

function loadRelayInputs() {
  let nostr = DEFAULT_NOSTR_RELAYS;
  let mqtt = DEFAULT_MQTT_BROKERS;
  try {
    const raw = localStorage.getItem(RELAYS_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed.nostr) && parsed.nostr.length) nostr = parsed.nostr;
      if (Array.isArray(parsed.mqtt) && parsed.mqtt.length) mqtt = parsed.mqtt;
    }
  } catch {}
  els.nostrRelaysInput.value = nostr.join("\n");
  els.mqttBrokersInput.value = mqtt.join("\n");
}

function parseRelayLines(text, fallback) {
  const lines = String(text || "")
    .split(/\r?\n/)
    .map((s) => s.trim())
    .filter((s) => s.startsWith("wss://") || s.startsWith("ws://"));
  return lines.length ? lines : fallback;
}

function saveRelayPrefsIfChanged(nostr, mqtt) {
  const sameNostr = JSON.stringify(nostr) === JSON.stringify(DEFAULT_NOSTR_RELAYS);
  const sameMqtt = JSON.stringify(mqtt) === JSON.stringify(DEFAULT_MQTT_BROKERS);
  try {
    if (sameNostr && sameMqtt) {
      localStorage.removeItem(RELAYS_STORAGE_KEY);
    } else {
      localStorage.setItem(RELAYS_STORAGE_KEY, JSON.stringify({ nostr, mqtt }));
    }
  } catch {}
}

function parseRoomFromHash() {
  const hash = window.location.hash || "";
  const m = hash.match(/(?:^|[#&])r=([^&]+)/);
  if (m && m[1]) {
    try {
      return decodeURIComponent(m[1]).trim();
    } catch {
      return m[1].trim();
    }
  }
  return "";
}

function syncRoomHash(roomSlug) {
  if (!roomSlug) return;
  const target = "#r=" + encodeURIComponent(roomSlug);
  if (window.location.hash !== target) {
    history.replaceState(null, "", target);
  }
}

function updateDocumentTitle() {
  if (state.isPanic) {
    document.title = PANIC_TITLE;
    els.faviconLink.href = PANIC_FAVICON;
    return;
  }
  els.faviconLink.href = NORMAL_FAVICON;
  if (document.hidden && state.connected && state.unreadCount > 0) {
    document.title = `(${state.unreadCount}) ${NORMAL_TITLE}`;
  } else {
    document.title = NORMAL_TITLE;
  }
}

function enterPanicMode() {
  closeImageModal();
  closeExcelModal();
  if (state.isPanic) return;
  state.isPanic = true;
  state.unreadCount = 0;
  if (els.modeBar) els.modeBar.hidden = true;
  els.authView.hidden = true;
  els.chatView.hidden = true;
  if (els.aiView) els.aiView.hidden = true;
  els.panicView.hidden = false;
  updateDocumentTitle();
}

function exitPanicMode() {
  if (!state.isPanic) return;
  state.isPanic = false;
  els.panicView.hidden = true;
  if (els.modeBar) els.modeBar.hidden = false;
  switchMode(state.activeMode);
  updateDocumentTitle();
}

function switchMode(mode) {
  state.activeMode = mode === "ai" ? "ai" : "room";
  if (els.tabRoomBtn) els.tabRoomBtn.classList.toggle("active", state.activeMode === "room");
  if (els.tabAiBtn) els.tabAiBtn.classList.toggle("active", state.activeMode === "ai");
  if (state.isPanic) return;

  if (state.activeMode === "ai") {
    els.authView.hidden = true;
    els.chatView.hidden = true;
    if (els.aiView) {
      els.aiView.hidden = false;
      if (!state.aiPrefs.proxyUrl && els.aiSettingsPanel) {
        els.aiSettingsPanel.hidden = false;
      }
      if (els.aiInput) els.aiInput.focus();
    }
  } else {
    if (els.aiView) els.aiView.hidden = true;
    if (state.connected) {
      els.authView.hidden = true;
      els.chatView.hidden = false;
      els.msgInput.focus();
    } else {
      els.chatView.hidden = true;
      els.authView.hidden = false;
    }
  }
}

function formatTime(ts) {
  const d = new Date(ts);
  return d.toLocaleTimeString("ru-RU", { hour: "2-digit", minute: "2-digit" });
}

function formatTtlBadge(msg) {
  if (!msg.ttlMs) return "";
  const leftMs = Math.max(0, msg.ts + Number(msg.ttlMs) - Date.now());
  const mins = Math.ceil(leftMs / 60000);
  if (mins >= 60) return `TTL ~${Math.ceil(mins / 60)}ч`;
  return `TTL ~${mins}м`;
}

function appendLinkifiedText(container, text) {
  const urlRe = /(https?:\/\/[^\s<>"']+)/g;
  let last = 0;
  let match;
  while ((match = urlRe.exec(text)) !== null) {
    if (match.index > last) {
      container.appendChild(document.createTextNode(text.slice(last, match.index)));
    }
    const a = document.createElement("a");
    a.href = match[1];
    a.target = "_blank";
    a.rel = "noopener noreferrer nofollow";
    a.textContent = match[1];
    container.appendChild(a);
    last = urlRe.lastIndex;
  }
  if (last < text.length) {
    container.appendChild(document.createTextNode(text.slice(last)));
  }
}

function renderFormattedBody(container, text) {
  const fenceRe = /```([a-zA-Z0-9_+-]*)\n?([\s\S]*?)```/g;
  let last = 0;
  let match;
  while ((match = fenceRe.exec(text)) !== null) {
    if (match.index > last) {
      const prose = document.createElement("div");
      prose.className = "msg-body";
      appendLinkifiedText(prose, text.slice(last, match.index));
      container.appendChild(prose);
    }
    const pre = document.createElement("pre");
    pre.className = "code-block";
    const code = document.createElement("code");
    code.textContent = match[2].replace(/\n$/, "");
    pre.appendChild(code);
    container.appendChild(pre);
    last = fenceRe.lastIndex;
  }
  if (last < text.length) {
    const prose = document.createElement("div");
    prose.className = "msg-body";
    appendLinkifiedText(prose, text.slice(last));
    container.appendChild(prose);
  }
}

function renderMessages() {
  const list = els.messagesList;
  const wasNearBottom = list.scrollHeight - list.scrollTop - list.clientHeight < 90;

  while (list.firstChild) list.removeChild(list.firstChild);

  if (state.messages.length === 0) {
    list.appendChild(els.emptyState);
    els.emptyState.hidden = false;
    return;
  }

  for (const msg of state.messages) {
    const row = document.createElement("article");
    if (msg.system) {
      row.className = "msg-row system";
      row.textContent = `${formatTime(msg.ts)} · ${msg.text}`;
      list.appendChild(row);
      continue;
    }

    row.className = "msg-row" + (msg.mine ? " mine" : "");

    const meta = document.createElement("div");
    meta.className = "msg-meta";

    const author = document.createElement("span");
    author.className = "msg-author";
    author.textContent = msg.nick + (msg.mine ? " (вы)" : "");

    const rightMeta = document.createElement("span");
    rightMeta.className = "msg-right-meta";
    const ttlLabel = formatTtlBadge(msg);
    rightMeta.textContent = (ttlLabel ? ttlLabel + " · " : "") + formatTime(msg.ts);

    meta.appendChild(author);
    meta.appendChild(rightMeta);
    row.appendChild(meta);

    if (msg.text) {
      const body = document.createElement("div");
      body.className = "msg-body";
      appendLinkifiedText(body, msg.text);
      row.appendChild(body);
    }

    if (msg.imgDataUrl && msg.imgDataUrl.startsWith("data:image/")) {
      const img = document.createElement("img");
      img.className = "msg-img";
      img.src = msg.imgDataUrl;
      img.alt = "Зашифрованное вложение";
      img.addEventListener("click", () => openImageModal(msg.imgDataUrl));
      row.appendChild(img);
    }

    list.appendChild(row);
  }

  if (wasNearBottom || state.messages.length <= 3) {
    list.scrollTop = list.scrollHeight;
  }
}

function insertMessageSorted(msg) {
  if (state.messages.some((m) => m.id === msg.id)) return false;
  state.messages.push(msg);
  state.messages.sort((a, b) => a.ts - b.ts || a.id.localeCompare(b.id));
  return true;
}

function renderStatus(status) {
  els.netStatus.textContent = `Сеть: ${status.connected}/${status.total} узлов`;
  els.netStatus.className =
    "status-pill " + (status.connected > 0 ? "online" : "offline");
  els.netStatus.title = status.relays
    .map((r) => `${r.connected ? "OK" : ".."} [${r.kind}] ${r.url}`)
    .join("\n");
}

function renderPresence() {
  const now = Date.now();
  const active = [];
  for (const [nick, ts] of state.peers.entries()) {
    if (now - ts <= 65000) {
      active.push(nick);
    } else {
      state.peers.delete(nick);
    }
  }
  const uniqueNames = new Set([state.nick, ...active]);
  els.presencePill.textContent = `В сети: ${uniqueNames.size}`;
  els.presencePill.title = "Активные участники: " + [...uniqueNames].join(", ");
}

function openImageModal(src) {
  els.modalImg.src = src;
  els.imgModal.hidden = false;
}

function closeImageModal() {
  els.imgModal.hidden = true;
  els.modalImg.removeAttribute("src");
}

function escapeXml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function bytesToBase64(bytes) {
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

function base64ToBytes(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function normalizeBaseHttpsUrl(raw) {
  const trimmed = String(raw || "").trim();
  if (!trimmed) {
    throw new Error("Укажите адрес сайта, например https://ваш-ник.github.io/work-notes/");
  }
  let parsed;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error("Некорректный URL. Нужен полный адрес вида https://ваш-ник.github.io/work-notes/");
  }
  if (parsed.protocol !== "https:") {
    throw new Error("Microsoft Excel требует адрес строго по HTTPS (https://...).");
  }
  let path = parsed.pathname.replace(/\/(index|taskpane)\.html$/i, "/");
  if (!path.endsWith("/")) path += "/";
  return {
    baseUrl: parsed.origin + path,
    origin: parsed.origin
  };
}

function buildExcelManifestXml(baseUrl, origin) {
  const b = escapeXml(baseUrl);
  const o = escapeXml(origin);
  return [
    '<?xml version="1.0" encoding="UTF-8"?>',
    "<OfficeApp",
    '  xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"',
    '  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"',
    '  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"',
    '  xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"',
    '  xsi:type="TaskPaneApp">',
    `  <Id>${EXCEL_ADDIN_ID}</Id>`,
    "  <Version>1.0.0.0</Version>",
    "  <ProviderName>Work Notes</ProviderName>",
    "  <DefaultLocale>ru-RU</DefaultLocale>",
    '  <DisplayName DefaultValue="Примечания листа"/>',
    '  <Description DefaultValue="Локально зашифрованные примечания и заметки к рабочей книге."/>',
    `  <IconUrl DefaultValue="${b}icon-32.png"/>`,
    `  <HighResolutionIconUrl DefaultValue="${b}icon-64.png"/>`,
    `  <SupportUrl DefaultValue="${b}"/>`,
    "  <AppDomains>",
    `    <AppDomain>${o}</AppDomain>`,
    "  </AppDomains>",
    "  <Hosts>",
    '    <Host Name="Workbook"/>',
    "  </Hosts>",
    "  <DefaultSettings>",
    `    <SourceLocation DefaultValue="${b}taskpane.html"/>`,
    "  </DefaultSettings>",
    "  <Permissions>ReadWriteDocument</Permissions>",
    '  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">',
    "    <Hosts>",
    '      <Host xsi:type="Workbook">',
    "        <DesktopFormFactor>",
    '          <FunctionFile resid="Commands.Url"/>',
    '          <ExtensionPoint xsi:type="PrimaryCommandSurface">',
    '            <OfficeTab id="TabHome">',
    '              <Group id="WorkNotes.Group">',
    '                <Label resid="Group.Label"/>',
    "                <Icon>",
    '                  <bt:Image size="16" resid="Icon.16x16"/>',
    '                  <bt:Image size="32" resid="Icon.32x32"/>',
    '                  <bt:Image size="80" resid="Icon.80x80"/>',
    "                </Icon>",
    '                <Control xsi:type="Button" id="WorkNotes.TaskpaneButton">',
    '                  <Label resid="Button.Label"/>',
    "                  <Supertip>",
    '                    <Title resid="Button.Label"/>',
    '                    <Description resid="Button.Tooltip"/>',
    "                  </Supertip>",
    "                  <Icon>",
    '                    <bt:Image size="16" resid="Icon.16x16"/>',
    '                    <bt:Image size="32" resid="Icon.32x32"/>',
    '                    <bt:Image size="80" resid="Icon.80x80"/>',
    "                  </Icon>",
    '                  <Action xsi:type="ShowTaskpane">',
    "                    <TaskpaneId>WorkNotesTaskpane1</TaskpaneId>",
    '                    <SourceLocation resid="Taskpane.Url"/>',
    "                  </Action>",
    "                </Control>",
    "              </Group>",
    "            </OfficeTab>",
    "          </ExtensionPoint>",
    "        </DesktopFormFactor>",
    "      </Host>",
    "    </Hosts>",
    "    <Resources>",
    "      <bt:Images>",
    `        <bt:Image id="Icon.16x16" DefaultValue="${b}icon-16.png"/>`,
    `        <bt:Image id="Icon.32x32" DefaultValue="${b}icon-32.png"/>`,
    `        <bt:Image id="Icon.80x80" DefaultValue="${b}icon-80.png"/>`,
    "      </bt:Images>",
    "      <bt:Urls>",
    `        <bt:Url id="Commands.Url" DefaultValue="${b}commands.html"/>`,
    `        <bt:Url id="Taskpane.Url" DefaultValue="${b}taskpane.html"/>`,
    "      </bt:Urls>",
    "      <bt:ShortStrings>",
    '        <bt:String id="Group.Label" DefaultValue="Примечания"/>',
    '        <bt:String id="Button.Label" DefaultValue="Заметки листа"/>',
    "      </bt:ShortStrings>",
    "      <bt:LongStrings>",
    '        <bt:String id="Button.Tooltip" DefaultValue="Открыть боковую панель зашифрованных заметок."/>',
    "      </bt:LongStrings>",
    "    </Resources>",
    "  </VersionOverrides>",
    "</OfficeApp>",
    ""
  ].join("\n");
}

function buildExcelInstallerBat(manifestXml) {
  const te = new TextEncoder();
  const xmlB64 = bytesToBase64(te.encode(manifestXml));
  const ruBanner = [
    "",
    "Готово! Надстройка «Примечания листа» установлена для текущего пользователя (без прав администратора).",
    "Книга WorkNotes-Excel.xlsx создана и сейчас откроется в Excel автоматически.",
    "В дальнейшем просто открывайте WorkNotes-Excel.xlsx — панель справа загрузится сразу (искать в «Мои надстройки» не нужно).",
    ""
  ].join("\r\n");
  const ruBannerB64 = bytesToBase64(te.encode(ruBanner));

  return [
    "@echo off",
    "setlocal",
    'set "DEST_DIR=C:\\Users\\Public\\Documents\\ExcelNotesAddin"',
    'if not exist "%DEST_DIR%" mkdir "%DEST_DIR%" >nul 2>&1',
    'set "DEST_XML=%DEST_DIR%\\excel-notes-addin.xml"',
    'powershell -NoProfile -ExecutionPolicy Bypass -Command "[IO.File]::WriteAllBytes($env:DEST_XML, [Convert]::FromBase64String(\'' + xmlB64 + '\'))"',
    "if errorlevel 1 (",
    '  set "DEST_DIR=%USERPROFILE%\\Documents\\ExcelNotesAddin"',
    '  if not exist "%DEST_DIR%" mkdir "%DEST_DIR%"',
    '  set "DEST_XML=%DEST_DIR%\\excel-notes-addin.xml"',
    '  powershell -NoProfile -ExecutionPolicy Bypass -Command "[IO.File]::WriteAllBytes($env:DEST_XML, [Convert]::FromBase64String(\'' + xmlB64 + '\'))"',
    ")",
    "if errorlevel 1 (",
    "  echo Failed to write manifest file.",
    "  pause",
    "  exit /b 1",
    ")",
    'set "LOCAL_XLSX=%~dp0WorkNotes-Excel.xlsx"',
    'set "BACKUP_XLSX=%DEST_DIR%\\WorkNotes-Excel.xlsx"',
    'powershell -NoProfile -ExecutionPolicy Bypass -Command "$b=[Convert]::FromBase64String(\'' + LAUNCHER_XLSX_B64 + '\'); [IO.File]::WriteAllBytes($env:LOCAL_XLSX,$b); [IO.File]::WriteAllBytes($env:BACKUP_XLSX,$b)"',
    `reg add "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer" /v "${EXCEL_ADDIN_ID}" /t REG_SZ /d "%DEST_XML%" /f >nul`,
    'reg add "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer" /v "RefreshAddins" /t REG_DWORD /d 1 /f >nul',
    `reg delete "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs\\{${EXCEL_ADDIN_ID}}" /f >nul 2>&1`,
    "chcp 65001 >nul",
    `powershell -NoProfile -ExecutionPolicy Bypass -Command "Write-Host ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('${ruBannerB64}')))"`,
    'if exist "%LOCAL_XLSX%" start "" "%LOCAL_XLSX%"',
    "pause",
    ""
  ].join("\r\n");
}

function triggerDownload(filename, content, mimeType) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function openExcelModal() {
  if (!els.excelModal) return;
  els.excelUrlError.hidden = true;
  if (!els.excelBaseUrl.value.trim()) {
    try {
      const dirUrl = new URL("./", window.location.href);
      if (dirUrl.protocol === "https:") {
        els.excelBaseUrl.value = dirUrl.origin + dirUrl.pathname;
      }
    } catch {}
  }
  els.excelModal.hidden = false;
  els.excelBaseUrl.focus();
}

function closeExcelModal() {
  if (els.excelModal) {
    els.excelModal.hidden = true;
  }
}

function copyTextFallback(text) {
  const ta = document.createElement("textarea");
  ta.value = text;
  ta.setAttribute("readonly", "");
  ta.style.position = "fixed";
  ta.style.left = "-9999px";
  document.body.appendChild(ta);
  ta.select();
  let ok = false;
  try {
    ok = document.execCommand("copy");
  } catch {
    ok = false;
  }
  ta.remove();
  return ok;
}

function setPendingImage(dataUrl) {
  state.pendingImgDataUrl = dataUrl;
  if (!dataUrl) {
    els.pendingImgBar.hidden = true;
    els.pendingImgPreview.removeAttribute("src");
    els.pendingImgInfo.textContent = "";
    return;
  }
  const kb = Math.max(1, Math.round((dataUrl.length * 3) / 4 / 1024));
  els.pendingImgPreview.src = dataUrl;
  els.pendingImgInfo.textContent = `Изображение готово к шифрованию (~${kb} КБ)`;
  els.pendingImgBar.hidden = false;
}

async function loadImageElement(file) {
  if (typeof createImageBitmap === "function") {
    try {
      const bmp = await createImageBitmap(file);
      return { width: bmp.width, height: bmp.height, draw: (ctx, w, h) => ctx.drawImage(bmp, 0, 0, w, h), close: () => bmp.close() };
    } catch {}
  }
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = reject;
      el.src = url;
    });
    return {
      width: img.naturalWidth,
      height: img.naturalHeight,
      draw: (ctx, w, h) => ctx.drawImage(img, 0, 0, w, h),
      close: () => URL.revokeObjectURL(url)
    };
  } catch (e) {
    URL.revokeObjectURL(url);
    throw e;
  }
}

function encodeCanvas(src, maxSide, quality) {
  const scale = Math.min(1, maxSide / Math.max(src.width, src.height));
  const w = Math.max(1, Math.round(src.width * scale));
  const h = Math.max(1, Math.round(src.height * scale));
  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext("2d");
  ctx.drawImage ? src.draw(ctx, w, h) : null;
  let out = canvas.toDataURL("image/webp", quality);
  if (!out.startsWith("data:image/webp")) {
    out = canvas.toDataURL("image/jpeg", quality);
  }
  return out;
}

async function compressImageFile(file) {
  const src = await loadImageElement(file);
  try {
    let dataUrl = encodeCanvas(src, 1200, 0.76);
    if (dataUrl.length > 140000) {
      dataUrl = encodeCanvas(src, 880, 0.65);
    }
    return dataUrl;
  } finally {
    src.close();
  }
}

async function handleImageFile(file) {
  if (!file || !file.type.startsWith("image/")) return;
  const targetAi = state.activeMode === "ai";
  const statusEl = targetAi ? els.aiStatus : els.composerStatus;
  try {
    if (statusEl) statusEl.textContent = "Сжатие изображения…";
    const dataUrl = await compressImageFile(file);
    if (targetAi) {
      setAiPendingImage(dataUrl);
      if (statusEl) statusEl.textContent = "Изображение готово к отправке в Gemini";
    } else {
      setPendingImage(dataUrl);
      if (statusEl) statusEl.textContent = "E2EE AES-256-GCM · изображение готово к отправке";
    }
  } catch {
    if (statusEl) statusEl.textContent = "Не удалось обработать изображение";
  }
}

function loadAiSettings() {
  if (!els.aiModelSelect) return;
  while (els.aiModelSelect.firstChild) els.aiModelSelect.removeChild(els.aiModelSelect.firstChild);
  for (const m of GEMINI_MODELS) {
    const opt = document.createElement("option");
    opt.value = m.id;
    opt.textContent = m.label;
    els.aiModelSelect.appendChild(opt);
  }

  try {
    const raw = localStorage.getItem(AI_PREFS_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === "object") {
        if (parsed.mode === "gateway" || parsed.mode === "rest_base") state.aiPrefs.mode = parsed.mode;
        if (typeof parsed.proxyUrl === "string") state.aiPrefs.proxyUrl = parsed.proxyUrl;
        if (typeof parsed.model === "string" && GEMINI_MODELS.some((m) => m.id === parsed.model)) {
          state.aiPrefs.model = parsed.model;
        }
        if (typeof parsed.sysPrompt === "string") state.aiPrefs.sysPrompt = parsed.sysPrompt;
        if (typeof parsed.rememberSession === "boolean") state.aiPrefs.rememberSession = parsed.rememberSession;
      }
    }
  } catch {}

  if (!state.aiPrefs.proxyUrl && window.location.hostname.endsWith(".vercel.app")) {
    state.aiPrefs.proxyUrl = "/api/gemini";
  }

  try {
    const secRaw = sessionStorage.getItem(AI_SECRETS_KEY);
    if (secRaw) {
      const sec = JSON.parse(secRaw);
      if (sec && typeof sec === "object") {
        if (typeof sec.apiKey === "string") state.aiSecrets.apiKey = sec.apiKey;
        if (typeof sec.proxyPassword === "string") state.aiSecrets.proxyPassword = sec.proxyPassword;
      }
    }
  } catch {}

  els.aiModelSelect.value = state.aiPrefs.model;
  els.aiProxyMode.value = state.aiPrefs.mode;
  els.aiProxyUrl.value = state.aiPrefs.proxyUrl;
  els.aiSysPrompt.value = state.aiPrefs.sysPrompt;
  els.aiRememberSession.checked = state.aiPrefs.rememberSession;
  els.aiApiKey.value = state.aiSecrets.apiKey;
  els.aiProxyPass.value = state.aiSecrets.proxyPassword;
}

function saveAiSettingsFromInputs() {
  state.aiPrefs.mode = els.aiProxyMode.value === "rest_base" ? "rest_base" : "gateway";
  state.aiPrefs.proxyUrl = els.aiProxyUrl.value.trim();
  state.aiPrefs.model = els.aiModelSelect.value;
  state.aiPrefs.sysPrompt = els.aiSysPrompt.value.trim();
  state.aiPrefs.rememberSession = !!els.aiRememberSession.checked;
  state.aiSecrets.apiKey = els.aiApiKey.value.trim();
  state.aiSecrets.proxyPassword = els.aiProxyPass.value;

  try {
    localStorage.setItem(AI_PREFS_KEY, JSON.stringify(state.aiPrefs));
  } catch {}
  try {
    if (state.aiPrefs.rememberSession) {
      sessionStorage.setItem(AI_SECRETS_KEY, JSON.stringify(state.aiSecrets));
    } else {
      sessionStorage.removeItem(AI_SECRETS_KEY);
    }
  } catch {}
}

function setAiPendingImage(dataUrl) {
  state.aiPendingImgDataUrl = dataUrl;
  if (!els.aiPendingImgBar) return;
  if (!dataUrl) {
    els.aiPendingImgBar.hidden = true;
    els.aiPendingImgPreview.removeAttribute("src");
    els.aiPendingImgInfo.textContent = "";
    return;
  }
  const kb = Math.max(1, Math.round((dataUrl.length * 3) / 4 / 1024));
  els.aiPendingImgPreview.src = dataUrl;
  els.aiPendingImgInfo.textContent = `Скриншот для Gemini (~${kb} КБ)`;
  els.aiPendingImgBar.hidden = false;
}

function renderAiMessages() {
  const list = els.aiMessagesList;
  if (!list) return;
  while (list.firstChild) list.removeChild(list.firstChild);

  if (state.aiMessages.length === 0) {
    list.appendChild(els.aiEmptyState);
    els.aiEmptyState.hidden = false;
    return;
  }

  for (const msg of state.aiMessages) {
    const row = document.createElement("article");
    row.className = "msg-row" + (msg.role === "user" ? " mine" : msg.role === "error" ? " system" : "");

    if (msg.role === "error") {
      row.textContent = `${formatTime(msg.ts)} · ${msg.text}`;
      list.appendChild(row);
      continue;
    }

    const meta = document.createElement("div");
    meta.className = "msg-meta";

    const author = document.createElement("span");
    author.className = "msg-author";
    author.textContent = msg.role === "user" ? "Вы" : `Gemini (${msg.model || state.aiPrefs.model})`;

    const rightMeta = document.createElement("span");
    rightMeta.className = "msg-right-meta";
    if (msg.role === "model" && msg.text) {
      const copyBtn = document.createElement("button");
      copyBtn.type = "button";
      copyBtn.className = "btn btn-ghost btn-sm msg-copy-btn";
      copyBtn.textContent = "Копировать";
      copyBtn.addEventListener("click", async () => {
        let ok = false;
        try {
          if (navigator.clipboard?.writeText) {
            await navigator.clipboard.writeText(msg.text);
            ok = true;
          }
        } catch {}
        if (!ok) ok = copyTextFallback(msg.text);
        copyBtn.textContent = ok ? "Скопировано" : "Ошибка";
        setTimeout(() => {
          copyBtn.textContent = "Копировать";
        }, 1200);
      });
      rightMeta.appendChild(copyBtn);
    }
    const timeSpan = document.createElement("span");
    timeSpan.textContent = formatTime(msg.ts);
    rightMeta.appendChild(timeSpan);

    meta.appendChild(author);
    meta.appendChild(rightMeta);
    row.appendChild(meta);

    if (msg.text) {
      renderFormattedBody(row, msg.text);
    }
    if (msg.imgDataUrl && msg.imgDataUrl.startsWith("data:image/")) {
      const img = document.createElement("img");
      img.className = "msg-img";
      img.src = msg.imgDataUrl;
      img.alt = "Вложение";
      img.addEventListener("click", () => openImageModal(msg.imgDataUrl));
      row.appendChild(img);
    }

    list.appendChild(row);
  }

  list.scrollTop = list.scrollHeight;
}

async function handleAiSend(e) {
  if (e) e.preventDefault();
  if (!els.aiInput) return;

  if (state.aiAbortController) {
    state.aiAbortController.abort();
    return;
  }

  const text = els.aiInput.value.trim();
  const imgDataUrl = state.aiPendingImgDataUrl;
  if (!text && !imgDataUrl) return;

  if (!state.aiPrefs.proxyUrl) {
    if (els.aiSettingsPanel) els.aiSettingsPanel.hidden = false;
    els.aiSettingsStatus.textContent = "Сначала укажите URL прокси и сохраните.";
    els.aiProxyUrl.focus();
    return;
  }

  els.aiInput.value = "";
  els.aiInput.style.height = "auto";
  setAiPendingImage("");

  state.aiMessages.push({
    id: randomHex(8),
    role: "user",
    ts: Date.now(),
    text,
    imgDataUrl
  });
  renderAiMessages();

  const controller = new AbortController();
  state.aiAbortController = controller;
  const origBtnLabel = els.aiSendBtn.textContent;
  els.aiSendBtn.textContent = "Стоп";
  els.aiStatus.textContent = `Запрос к ${state.aiPrefs.model} через прокси…`;

  try {
    const res = await sendGeminiTurn({
      mode: state.aiPrefs.mode,
      proxyUrl: state.aiPrefs.proxyUrl,
      apiKey: state.aiSecrets.apiKey,
      proxyPassword: state.aiSecrets.proxyPassword,
      model: state.aiPrefs.model,
      text,
      imgDataUrl,
      previousInteractionId: state.aiPreviousInteractionId,
      systemInstruction: state.aiPrefs.sysPrompt,
      signal: controller.signal
    });
    if (res.id) state.aiPreviousInteractionId = res.id;
    state.aiMessages.push({
      id: res.id || randomHex(8),
      role: "model",
      model: res.model,
      ts: Date.now(),
      text: res.text
    });
    els.aiStatus.textContent = `Готово (${res.model})`;
  } catch (err) {
    const msg =
      err?.name === "AbortError" ? "Запрос отменён." : err?.message || "Ошибка запроса к Gemini.";
    state.aiMessages.push({
      id: randomHex(8),
      role: "error",
      ts: Date.now(),
      text: msg
    });
    els.aiStatus.textContent = msg;
  } finally {
    state.aiAbortController = null;
    els.aiSendBtn.textContent = origBtnLabel;
    renderAiMessages();
    els.aiInput.focus();
  }
}

function disconnectSession() {
  if (state.transport) {
    state.transport.destroy();
    state.transport = null;
  }
  if (state.ttlTimer) {
    clearInterval(state.ttlTimer);
    state.ttlTimer = null;
  }
  if (state.presencePruneTimer) {
    clearInterval(state.presencePruneTimer);
    state.presencePruneTimer = null;
  }
  state.connected = false;
  state.roomSlug = "";
  state.messages = [];
  state.peers.clear();
  state.unreadCount = 0;
  setPendingImage("");
  els.burnConfirmBar.hidden = true;
  els.chatView.hidden = true;
  els.authView.hidden = false;
  els.passInput.value = "";
  updateDocumentTitle();
}

async function connectRoom(e) {
  e.preventDefault();
  els.authError.hidden = true;

  if (!window.isSecureContext || !globalThis.crypto?.subtle) {
    els.authError.textContent = "Web Crypto API недоступен (откройте сайт по HTTPS или localhost).";
    els.authError.hidden = false;
    return;
  }

  const roomSlug = els.roomInput.value.trim().toLowerCase();
  const password = els.passInput.value;
  const nick = els.nickInput.value.trim() || `Участник-${Math.floor(10 + Math.random() * 89)}`;

  if (roomSlug.length < 3) {
    els.authError.textContent = "Код раздела должен быть не короче 3 символов.";
    els.authError.hidden = false;
    return;
  }
  if (password.length < 4) {
    els.authError.textContent = "Пароль должен быть не короче 4 символов.";
    els.authError.hidden = false;
    return;
  }

  const nostrRelays = parseRelayLines(els.nostrRelaysInput.value, DEFAULT_NOSTR_RELAYS);
  const mqttBrokers = parseRelayLines(els.mqttBrokersInput.value, DEFAULT_MQTT_BROKERS);
  saveRelayPrefsIfChanged(nostrRelays, mqttBrokers);

  els.connectBtn.disabled = true;
  els.connectBtn.textContent = "Подключение…";

  try {
    const secrets = await deriveRoomSecrets(roomSlug, password);
    syncRoomHash(secrets.roomSlug);

    state.roomSlug = secrets.roomSlug;
    state.nick = nick;
    state.messages = [];
    state.peers.clear();
    state.connected = true;

    const transport = new MultiRelayTransport({
      secrets,
      nostrRelays,
      mqttBrokers,
      onMessage: (msg) => {
        const inserted = insertMessageSorted({ ...msg, mine: false });
        if (inserted) {
          state.peers.set(msg.nick, Math.max(state.peers.get(msg.nick) || 0, msg.ts));
          renderPresence();
          renderMessages();
          if (document.hidden && !state.isPanic) {
            state.unreadCount++;
            updateDocumentTitle();
          }
        }
      },
      onBurn: (burnObj) => {
        state.messages = state.messages.filter((m) => m.ts > burnObj.ts && !m.system);
        insertMessageSorted({
          id: "sys_" + burnObj.id,
          ts: burnObj.ts,
          system: true,
          text: `История очищена (${burnObj.nick})`
        });
        renderMessages();
      },
      onPresence: (p) => {
        if (p.nick) {
          state.peers.set(p.nick, Date.now());
          renderPresence();
        }
      },
      onStatus: renderStatus
    });

    state.transport = transport;
    transport.start();
    transport.startPresenceLoop(() => state.nick, 25000);

    state.ttlTimer = setInterval(() => {
      const now = Date.now();
      const before = state.messages.length;
      state.messages = state.messages.filter((m) => !m.ttlMs || now <= m.ts + Number(m.ttlMs));
      if (state.messages.length !== before) renderMessages();
    }, 15000);

    state.presencePruneTimer = setInterval(renderPresence, 15000);

    els.activeRoomLabel.textContent = "#" + secrets.roomSlug;
    els.authView.hidden = true;
    els.chatView.hidden = false;
    renderPresence();
    renderMessages();
    updateDocumentTitle();
    els.msgInput.focus();
  } catch (err) {
    els.authError.textContent = err?.message || "Ошибка инициализации шифрования.";
    els.authError.hidden = false;
  } finally {
    els.connectBtn.disabled = false;
    els.connectBtn.textContent = "Открыть раздел";
  }
}

async function handleSend(e) {
  if (e) e.preventDefault();
  if (!state.connected || !state.transport) return;

  const text = els.msgInput.value.trim();
  const imgDataUrl = state.pendingImgDataUrl;
  if (!text && !imgDataUrl) return;

  const ttlMs = Number(els.ttlSelect.value) || 0;

  els.sendBtn.disabled = true;
  els.msgInput.value = "";
  els.msgInput.style.height = "auto";
  setPendingImage("");

  try {
    const res = await state.transport.sendMessage(
      { nick: state.nick, text, imgDataUrl, ttlMs },
      (done, total) => {
        els.composerStatus.textContent = `Отправка зашифрованного вложения: ${done}/${total}…`;
      }
    );
    insertMessageSorted({ ...res.payload, mine: true });
    renderMessages();
    els.composerStatus.textContent = "E2EE AES-256-GCM · доставлено в релейную сеть";
  } catch {
    els.composerStatus.textContent = "Ошибка отправки (проверьте сеть)";
  } finally {
    els.sendBtn.disabled = false;
    els.msgInput.focus();
  }
}

function autoResizeComposer() {
  els.msgInput.style.height = "auto";
  els.msgInput.style.height = Math.min(150, els.msgInput.scrollHeight) + "px";
}

function wireEvents() {
  els.genRoomBtn.addEventListener("click", () => {
    els.roomInput.value = "note-" + randomHex(4);
  });

  els.togglePassBtn.addEventListener("click", () => {
    const show = els.passInput.type === "password";
    els.passInput.type = show ? "text" : "password";
    els.togglePassBtn.textContent = show ? "Скрыть" : "Показать";
  });

  els.resetRelaysBtn.addEventListener("click", () => {
    els.nostrRelaysInput.value = DEFAULT_NOSTR_RELAYS.join("\n");
    els.mqttBrokersInput.value = DEFAULT_MQTT_BROKERS.join("\n");
  });

  els.authForm.addEventListener("submit", connectRoom);
  els.authPanicBtn.addEventListener("click", enterPanicMode);
  els.panicBtn.addEventListener("click", enterPanicMode);
  els.panicVersionBadge.addEventListener("dblclick", exitPanicMode);

  els.panicSearch.addEventListener("input", () => {
    const q = els.panicSearch.value.trim().toLowerCase();
    for (const li of els.panicChecklist.querySelectorAll("li")) {
      const txt = li.textContent.toLowerCase();
      li.hidden = q ? !txt.includes(q) : false;
    }
  });

  els.copyLinkBtn.addEventListener("click", async () => {
    const cleanPath = window.location.pathname.replace(/\/taskpane\.html$/i, "/");
    const url = window.location.origin + cleanPath + "#r=" + encodeURIComponent(state.roomSlug);
    let copied = false;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(url);
        copied = true;
      }
    } catch {}
    if (!copied) {
      copied = copyTextFallback(url);
    }
    const prev = els.copyLinkBtn.textContent;
    els.copyLinkBtn.textContent = copied ? "Скопировано" : "Ошибка";
    if (!copied) {
      els.composerStatus.textContent = "Ссылка для друга: " + url;
    }
    setTimeout(() => {
      els.copyLinkBtn.textContent = prev;
    }, 1500);
  });

  if (els.openExcelModalBtn) {
    els.openExcelModalBtn.addEventListener("click", openExcelModal);
  }
  if (els.chatExcelModalBtn) {
    els.chatExcelModalBtn.addEventListener("click", openExcelModal);
  }
  if (els.excelModalClose) {
    els.excelModalClose.addEventListener("click", closeExcelModal);
  }
  if (els.excelModal) {
    els.excelModal.addEventListener("click", (e) => {
      if (e.target === els.excelModal) closeExcelModal();
    });
  }
  if (els.downloadManifestBtn) {
    els.downloadManifestBtn.addEventListener("click", () => {
      els.excelUrlError.hidden = true;
      try {
        const { baseUrl, origin } = normalizeBaseHttpsUrl(els.excelBaseUrl.value);
        els.excelBaseUrl.value = baseUrl;
        const xml = buildExcelManifestXml(baseUrl, origin);
        triggerDownload("excel-notes-addin.xml", xml, "application/xml;charset=utf-8");
      } catch (err) {
        els.excelUrlError.textContent = err?.message || "Не удалось сформировать manifest.";
        els.excelUrlError.hidden = false;
      }
    });
  }
  if (els.downloadInstallerBtn) {
    els.downloadInstallerBtn.addEventListener("click", () => {
      els.excelUrlError.hidden = true;
      try {
        const { baseUrl, origin } = normalizeBaseHttpsUrl(els.excelBaseUrl.value);
        els.excelBaseUrl.value = baseUrl;
        const xml = buildExcelManifestXml(baseUrl, origin);
        const bat = buildExcelInstallerBat(xml);
        triggerDownload("install-excel-addin.bat", bat, "application/octet-stream");
      } catch (err) {
        els.excelUrlError.textContent = err?.message || "Не удалось сформировать установщик.";
        els.excelUrlError.hidden = false;
      }
    });
  }
  if (els.downloadXlsxBtn) {
    els.downloadXlsxBtn.addEventListener("click", () => {
      triggerDownload(
        "WorkNotes-Excel.xlsx",
        base64ToBytes(LAUNCHER_XLSX_B64),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      );
    });
  }

  els.themeToggleBtn.addEventListener("click", toggleTheme);

  els.burnBtn.addEventListener("click", () => {
    els.burnConfirmBar.hidden = !els.burnConfirmBar.hidden;
  });

  els.burnConfirmNo.addEventListener("click", () => {
    els.burnConfirmBar.hidden = true;
  });

  els.burnConfirmYes.addEventListener("click", async () => {
    els.burnConfirmBar.hidden = true;
    if (!state.transport) return;
    const { payload } = await state.transport.sendBurn(state.nick);
    state.messages = [];
    insertMessageSorted({
      id: "sys_" + payload.id,
      ts: payload.ts,
      system: true,
      text: `История очищена (${state.nick})`
    });
    renderMessages();
  });

  els.logoutBtn.addEventListener("click", disconnectSession);

  els.composerForm.addEventListener("submit", handleSend);

  els.msgInput.addEventListener("input", autoResizeComposer);
  els.msgInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      handleSend();
    }
  });

  els.attachBtn.addEventListener("click", () => els.fileInput.click());
  els.fileInput.addEventListener("change", () => {
    if (els.fileInput.files?.[0]) handleImageFile(els.fileInput.files[0]);
    els.fileInput.value = "";
  });

  els.pendingImgClear.addEventListener("click", () => setPendingImage(""));

  // Ctrl+V screenshot paste in active tab (room or AI)
  document.addEventListener("paste", (e) => {
    if (state.isPanic) return;
    if (state.activeMode === "room" && !state.connected) return;
    const items = e.clipboardData?.items;
    if (!items) return;
    for (const item of items) {
      if (item.type.startsWith("image/")) {
        const file = item.getAsFile();
        if (file) {
          e.preventDefault();
          handleImageFile(file);
          return;
        }
      }
    }
  });

  if (els.tabRoomBtn) {
    els.tabRoomBtn.addEventListener("click", () => switchMode("room"));
  }
  if (els.tabAiBtn) {
    els.tabAiBtn.addEventListener("click", () => switchMode("ai"));
  }
  if (els.aiThemeBtn) {
    els.aiThemeBtn.addEventListener("click", toggleTheme);
  }
  if (els.aiPanicBtn) {
    els.aiPanicBtn.addEventListener("click", enterPanicMode);
  }
  if (els.aiModelSelect) {
    els.aiModelSelect.addEventListener("change", () => {
      state.aiPrefs.model = els.aiModelSelect.value;
      try {
        localStorage.setItem(AI_PREFS_KEY, JSON.stringify(state.aiPrefs));
      } catch {}
    });
  }
  if (els.aiSettingsBtn) {
    els.aiSettingsBtn.addEventListener("click", () => {
      els.aiSettingsPanel.hidden = !els.aiSettingsPanel.hidden;
    });
  }
  if (els.aiSaveSettingsBtn) {
    els.aiSaveSettingsBtn.addEventListener("click", () => {
      saveAiSettingsFromInputs();
      els.aiSettingsStatus.textContent = "Сохранено";
      if (state.aiPrefs.proxyUrl) {
        els.aiSettingsPanel.hidden = true;
      }
      setTimeout(() => {
        els.aiSettingsStatus.textContent = "";
      }, 1500);
    });
  }
  if (els.aiClearBtn) {
    els.aiClearBtn.addEventListener("click", () => {
      if (state.aiAbortController) state.aiAbortController.abort();
      state.aiMessages = [];
      state.aiPreviousInteractionId = "";
      setAiPendingImage("");
      renderAiMessages();
      els.aiStatus.textContent = "Начат новый диалог";
    });
  }
  if (els.aiComposerForm) {
    els.aiComposerForm.addEventListener("submit", handleAiSend);
  }
  if (els.aiInput) {
    els.aiInput.addEventListener("input", () => {
      els.aiInput.style.height = "auto";
      els.aiInput.style.height = Math.min(150, els.aiInput.scrollHeight) + "px";
    });
    els.aiInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        handleAiSend();
      }
    });
  }
  if (els.aiAttachBtn) {
    els.aiAttachBtn.addEventListener("click", () => els.aiFileInput.click());
  }
  if (els.aiFileInput) {
    els.aiFileInput.addEventListener("change", () => {
      if (els.aiFileInput.files?.[0]) handleImageFile(els.aiFileInput.files[0]);
      els.aiFileInput.value = "";
    });
  }
  if (els.aiPendingImgClear) {
    els.aiPendingImgClear.addEventListener("click", () => setAiPendingImage(""));
  }

  // Drag-and-drop image into message stream
  els.messagesList.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.messagesList.classList.add("drag-over");
  });
  els.messagesList.addEventListener("dragleave", () => {
    els.messagesList.classList.remove("drag-over");
  });
  els.messagesList.addEventListener("drop", (e) => {
    e.preventDefault();
    els.messagesList.classList.remove("drag-over");
    const file = e.dataTransfer?.files?.[0];
    if (file) handleImageFile(file);
  });

  els.modalCloseBtn.addEventListener("click", closeImageModal);
  els.imgModal.addEventListener("click", (e) => {
    if (e.target === els.imgModal) closeImageModal();
  });

  // Global hotkeys: Esc -> always enter/stay in Panic Mode; Alt+Q -> exit Panic Mode
  window.addEventListener(
    "keydown",
    (e) => {
      if (e.key === "Escape") {
        e.preventDefault();
        enterPanicMode();
        return;
      }
      if (e.altKey && (e.code === "KeyQ" || e.key.toLowerCase() === "q" || e.key.toLowerCase() === "й")) {
        e.preventDefault();
        exitPanicMode();
      }
    },
    true
  );

  document.addEventListener("visibilitychange", () => {
    if (!document.hidden) {
      state.unreadCount = 0;
    }
    updateDocumentTitle();
  });
}

function bootstrap() {
  initSecureCheck();
  loadTheme();
  loadRelayInputs();
  loadAiSettings();
  const initialRoom = parseRoomFromHash();
  if (initialRoom) {
    els.roomInput.value = initialRoom;
  }
  wireEvents();
  renderAiMessages();
  updateDocumentTitle();
}

bootstrap();
