const asOfInput = document.querySelector("#asOfInput");
const runButton = document.querySelector("#runButton");
const refreshButton = document.querySelector("#refreshButton");
const generateBriefButton = document.querySelector("#generateBriefButton");
const llmApiDetectInput = document.querySelector("#llmApiDetectInput");
const llmApiDetectResult = document.querySelector("#llmApiDetectResult");
const llmProviderSelect = document.querySelector("#llmProviderSelect");
const llmApiKeyInput = document.querySelector("#llmApiKeyInput");
const llmApiBaseSelect = document.querySelector("#llmApiBaseSelect");
const llmModelSelect = document.querySelector("#llmModelSelect");
const llmApiBaseCustomInput = document.querySelector("#llmApiBaseCustomInput");
const llmModelCustomInput = document.querySelector("#llmModelCustomInput");
const customApiBaseField = document.querySelector("#customApiBaseField");
const customModelField = document.querySelector("#customModelField");
const installButton = document.querySelector("#installButton");
const statusText = document.querySelector("#statusText");
const jobStatus = document.querySelector("#jobStatus");
const jobKind = document.querySelector("#jobKind");
const jobDate = document.querySelector("#jobDate");
const returnCode = document.querySelector("#returnCode");
const logBox = document.querySelector("#logBox");
const lastUpdated = document.querySelector("#lastUpdated");
const filesBox = document.querySelector("#filesBox");
const fileCount = document.querySelector("#fileCount");
const progressBox = document.querySelector("#progressBox");
const progressBar = document.querySelector("#progressBar");
const progressPercent = document.querySelector("#progressPercent");
const remainingTime = document.querySelector("#remainingTime");
const elapsedTime = document.querySelector("#elapsedTime");
const currentOutputDir = document.querySelector("#currentOutputDir");
const rawPolicyCount = document.querySelector("#rawPolicyCount");
const filteredPolicyCount = document.querySelector("#filteredPolicyCount");
const externalRecordCount = document.querySelector("#externalRecordCount");
const caseRecordCount = document.querySelector("#caseRecordCount");
const failureCount = document.querySelector("#failureCount");
const dataTabs = document.querySelector("#dataTabs");
const dataSearchInput = document.querySelector("#dataSearchInput");
const pageButtons = document.querySelector("#pageButtons");
const prevPageButton = document.querySelector("#prevPageButton");
const nextPageButton = document.querySelector("#nextPageButton");
const paginationInfo = document.querySelector("#paginationInfo");
const itemsBox = document.querySelector("#itemsBox");
const dataFreshness = document.querySelector("#dataFreshness");

let deferredInstallPrompt = null;
let activeDataSection = "policy_items";
let lastSections = [];
let latestDataAsOf = "";
let userEditedAsOf = false;
let logAutoFollow = true;
let currentDataPage = 1;
let latestDataPage = null;
let dataPageRequestId = 0;
let dataSearchTimer = null;
const DATA_PAGE_SIZE = 10;

const LLM_PRESETS = {
  deepseek: {
    label: "DeepSeek 官方",
    apiBase: "https://api.deepseek.com",
    model: "deepseek-v4-pro",
    hints: ["api.deepseek.com", "deepseek"],
  },
  openai: {
    label: "OpenAI 官方",
    apiBase: "https://api.openai.com/v1",
    model: "gpt-5.2",
    hints: ["api.openai.com", "gpt-"],
  },
  qwen: {
    label: "通义千问 / DashScope",
    apiBase: "https://dashscope.aliyuncs.com/compatible-mode/v1",
    model: "qwen-plus",
    hints: ["dashscope", "aliyuncs", "qwen"],
  },
  zhipu: {
    label: "智谱 AI",
    apiBase: "https://open.bigmodel.cn/api/paas/v4",
    model: "glm-4.5",
    hints: ["bigmodel", "zhipu", "glm-"],
  },
  moonshot: {
    label: "Moonshot / Kimi",
    apiBase: "https://api.moonshot.cn/v1",
    model: "moonshot-v1-32k",
    hints: ["moonshot", "kimi"],
  },
  volcengine: {
    label: "火山方舟",
    apiBase: "https://ark.cn-beijing.volces.com/api/v3",
    model: "doubao-seed-1-6",
    hints: ["volces", "volcengine", "ark.cn-", "doubao"],
  },
  siliconflow: {
    label: "SiliconFlow",
    apiBase: "https://api.siliconflow.cn/v1",
    model: "Qwen/Qwen3-235B-A22B-Instruct-2507",
    hints: ["siliconflow", "sf-"],
  },
  openrouter: {
    label: "OpenRouter",
    apiBase: "https://openrouter.ai/api/v1",
    model: "openai/gpt-4.1",
    hints: ["openrouter", "sk-or-"],
  },
  "openai-compatible": {
    label: "OpenAI 兼容接口",
    apiBase: "custom",
    model: "custom",
    hints: [],
  },
  custom: {
    label: "自定义",
    apiBase: "custom",
    model: "custom",
    hints: [],
  },
};

const PROVIDER_MODEL_HINTS = [
  { pattern: /^gpt-|^o\d|openai\//i, provider: "openai" },
  { pattern: /^deepseek-/i, provider: "deepseek" },
  { pattern: /^qwen/i, provider: "qwen" },
  { pattern: /^glm-/i, provider: "zhipu" },
  { pattern: /moonshot|kimi/i, provider: "moonshot" },
  { pattern: /doubao/i, provider: "volcengine" },
];

const LLM_PROVIDER_OPTIONS = {
  deepseek: {
    apiBases: [{ value: "https://api.deepseek.com", label: "https://api.deepseek.com" }],
    models: [
      { value: "deepseek-v4-pro", label: "deepseek-v4-pro" },
      { value: "deepseek-v4-flash", label: "deepseek-v4-flash" },
    ],
  },
  openai: {
    apiBases: [
      { value: "https://api.openai.com/v1", label: "https://api.openai.com/v1" },
      { value: "https://api.openai.com", label: "https://api.openai.com" },
    ],
    models: [
      { value: "gpt-5.2", label: "gpt-5.2" },
      { value: "gpt-5.1", label: "gpt-5.1" },
      { value: "gpt-4.1", label: "gpt-4.1" },
    ],
  },
  qwen: {
    apiBases: [{ value: "https://dashscope.aliyuncs.com/compatible-mode/v1", label: "https://dashscope.aliyuncs.com/compatible-mode/v1" }],
    models: [
      { value: "qwen-plus", label: "qwen-plus" },
      { value: "qwen-max", label: "qwen-max" },
    ],
  },
  zhipu: {
    apiBases: [{ value: "https://open.bigmodel.cn/api/paas/v4", label: "https://open.bigmodel.cn/api/paas/v4" }],
    models: [
      { value: "glm-4.5", label: "glm-4.5" },
      { value: "glm-4-plus", label: "glm-4-plus" },
    ],
  },
  moonshot: {
    apiBases: [{ value: "https://api.moonshot.cn/v1", label: "https://api.moonshot.cn/v1" }],
    models: [
      { value: "moonshot-v1-32k", label: "moonshot-v1-32k" },
      { value: "kimi-k2-0711-preview", label: "kimi-k2-0711-preview" },
    ],
  },
  volcengine: {
    apiBases: [{ value: "https://ark.cn-beijing.volces.com/api/v3", label: "https://ark.cn-beijing.volces.com/api/v3" }],
    models: [{ value: "doubao-seed-1-6", label: "doubao-seed-1-6" }],
  },
  siliconflow: {
    apiBases: [{ value: "https://api.siliconflow.cn/v1", label: "https://api.siliconflow.cn/v1" }],
    models: [{ value: "Qwen/Qwen3-235B-A22B-Instruct-2507", label: "Qwen/Qwen3-235B-A22B-Instruct-2507" }],
  },
  openrouter: {
    apiBases: [{ value: "https://openrouter.ai/api/v1", label: "https://openrouter.ai/api/v1" }],
    models: [{ value: "openai/gpt-4.1", label: "openai/gpt-4.1" }],
  },
};

function todayIso() {
  const now = new Date();
  const offset = now.getTimezoneOffset();
  const local = new Date(now.getTime() - offset * 60 * 1000);
  return local.toISOString().slice(0, 10);
}

function formatBytes(size) {
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
  return `${(size / 1024 / 1024).toFixed(1)} MB`;
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function safeUrl(value) {
  const text = String(value || "");
  return text.startsWith("http://") || text.startsWith("https://") ? text : "";
}

function setSelectValue(select, value) {
  const exists = Array.from(select.options).some((option) => option.value === value);
  select.value = exists ? value : "custom";
  return exists;
}

function replaceSelectOptions(select, options, customLabel) {
  select.replaceChildren();
  for (const item of options) {
    const option = document.createElement("option");
    option.value = item.value;
    option.textContent = item.label;
    select.appendChild(option);
  }
  const custom = document.createElement("option");
  custom.value = "custom";
  custom.textContent = customLabel;
  select.appendChild(custom);
}

function configureLlmProviderOptions(provider) {
  const options = LLM_PROVIDER_OPTIONS[provider] || { apiBases: [], models: [] };
  replaceSelectOptions(llmApiBaseSelect, options.apiBases, "自定义地址");
  replaceSelectOptions(llmModelSelect, options.models, "自定义模型");
}

function sanitizeApiBaseInput(value) {
  let text = String(value || "").trim().replace(/\/+$/, "");
  text = text.replace(/\/(?:v1\/)?(?:chat\/completions|responses)$/i, "");
  if (/^https:\/\/api\.deepseek\.com\/v1$/i.test(text)) return "https://api.deepseek.com";
  return text;
}

function syncLlmPreset() {
  const preset = LLM_PRESETS[llmProviderSelect.value] || LLM_PRESETS.openai;
  configureLlmProviderOptions(llmProviderSelect.value);
  const apiBaseExists = setSelectValue(llmApiBaseSelect, preset.apiBase);
  const modelExists = setSelectValue(llmModelSelect, preset.model);
  if (!apiBaseExists && preset.apiBase !== "custom") llmApiBaseCustomInput.value = preset.apiBase;
  if (!modelExists && preset.model !== "custom") llmModelCustomInput.value = preset.model;
  updateApiDetectResult(llmProviderSelect.value, apiBaseExists ? preset.apiBase : llmApiBaseCustomInput.value, modelExists ? preset.model : llmModelCustomInput.value);
  toggleCustomLlmFields();
}

function toggleCustomLlmFields() {
  customApiBaseField.hidden = llmApiBaseSelect.value !== "custom";
  customModelField.hidden = llmModelSelect.value !== "custom";
}

function selectedApiBase() {
  return llmApiBaseSelect.value === "custom" ? llmApiBaseCustomInput.value.trim() : llmApiBaseSelect.value;
}

function selectedModel() {
  return llmModelSelect.value === "custom" ? llmModelCustomInput.value.trim() : llmModelSelect.value;
}

function sanitizeApiKeyInput(value) {
  return String(value || "").trim().replace(/^Bearer\s+/i, "").replace(/\s+/g, "");
}

function inferProviderFromText(rawValue) {
  const text = String(rawValue || "").trim();
  const lower = text.toLowerCase();
  if (!text) return "";
  if (/^sk-[a-z0-9_-]{8,}$/i.test(sanitizeApiKeyInput(text))) return llmProviderSelect.value || "deepseek";
  for (const [provider, preset] of Object.entries(LLM_PRESETS)) {
    if (provider === "custom" || provider === "openai-compatible") continue;
    if (preset.hints.some((hint) => lower.includes(hint.toLowerCase()))) return provider;
  }
  const modelHint = PROVIDER_MODEL_HINTS.find((hint) => hint.pattern.test(text));
  if (modelHint) return modelHint.provider;
  if (lower.startsWith("http://") || lower.startsWith("https://")) return "openai-compatible";
  return "";
}

function updateApiDetectResult(provider, apiBase, model) {
  const preset = LLM_PRESETS[provider] || LLM_PRESETS.custom;
  llmApiDetectResult.textContent = `${preset.label} · ${apiBase || "自定义地址"} · ${model || "自定义模型"}`;
}

function applyApiDetection() {
  const rawValue = llmApiDetectInput.value.trim();
  const sanitizedKey = sanitizeApiKeyInput(rawValue);
  if (/^sk-[a-z0-9_-]{8,}$/i.test(sanitizedKey)) {
    llmApiKeyInput.value = sanitizedKey;
  }
  const provider = inferProviderFromText(rawValue);
  if (!provider) {
    updateApiDetectResult(llmProviderSelect.value, selectedApiBase(), selectedModel());
    return;
  }
  const preset = LLM_PRESETS[provider] || LLM_PRESETS.custom;
  llmProviderSelect.value = provider;
  configureLlmProviderOptions(provider);
  if (rawValue.startsWith("http://") || rawValue.startsWith("https://")) {
    const sanitizedApiBase = sanitizeApiBaseInput(rawValue);
    const apiBaseExists = setSelectValue(llmApiBaseSelect, sanitizedApiBase);
    if (!apiBaseExists) llmApiBaseCustomInput.value = sanitizedApiBase;
    setSelectValue(llmModelSelect, preset.model);
  } else {
    syncLlmPreset();
  }
  toggleCustomLlmFields();
  updateApiDetectResult(provider, selectedApiBase(), selectedModel());
}

function setBusy(isBusy) {
  runButton.disabled = isBusy;
  generateBriefButton.disabled = isBusy;
}

async function requestJson(url, options = {}) {
  const response = await fetch(url, options);
  if (!response.ok) {
    let message = `${response.status} ${response.statusText}`;
    try {
      const payload = await response.json();
      message = payload.error || message;
    } catch {
      // Keep the HTTP status text when the response is not JSON.
    }
    throw new Error(message);
  }
  return response.json();
}

function isLogNearBottom() {
  return logBox.scrollHeight - logBox.scrollTop - logBox.clientHeight < 24;
}

function updateLogBox(lines) {
  const text = (lines || []).join("\n");
  const shouldFollow = logAutoFollow && isLogNearBottom();
  if (logBox.textContent !== text) {
    logBox.textContent = text;
  }
  if (shouldFollow && text) {
    logBox.scrollTop = logBox.scrollHeight;
  }
}

function renderStatus(payload) {
  const job = payload.job || {};
  const outputs = payload.outputs || [];
  const status = job.status || "idle";
  const running = status === "running";
  const failed = status === "failed";

  jobStatus.textContent = status;
  jobStatus.classList.toggle("failed", failed);
  jobKind.textContent = job.kind || "-";
  jobDate.textContent = job.as_of || "-";
  returnCode.textContent = job.return_code === null || job.return_code === undefined ? "-" : String(job.return_code);
  statusText.textContent = payload.error || job.message || status;
  setBusy(running);

  renderMonitor(payload.monitor || {});

  updateLogBox(payload.log_tail || []);

  fileCount.textContent = String(outputs.length);
  if (outputs.length === 0) {
    filesBox.innerHTML = `<div class="empty">暂无输出文件</div>`;
  } else {
    filesBox.innerHTML = outputs
      .map(
        (file) => `
          <div class="file-row">
            <button class="file-open" type="button" data-open-url="${escapeHtml(file.open_url || "")}">${escapeHtml(file.name)}</button>
            <span class="file-meta">${formatBytes(file.size)}</span>
            <a class="file-download" href="${escapeHtml(file.download_url)}">下载</a>
          </div>
        `,
      )
      .join("");
  }
  lastUpdated.textContent = new Date().toLocaleTimeString();
}

function renderMonitor(monitor) {
  const latestData = monitor.latest_data || {};
  const counts = latestData.counts || {};
  const progress = monitor.progress || {};

  rawPolicyCount.textContent = String(counts.raw_policy_count || 0);
  filteredPolicyCount.textContent = String(counts.filtered_policy_count || 0);
  externalRecordCount.textContent = String(counts.external_record_count || 0);
  caseRecordCount.textContent = String(counts.case_record_count || 0);
  failureCount.textContent = String(counts.failure_count || 0);

  currentOutputDir.textContent = monitor.current_output_dir || "-";
  dataFreshness.textContent = buildFreshnessText(monitor, latestData);
  syncAsOfInputWithLatestData(latestData);
  renderProgressMeter(progress);

  const events = progress.recent_events || [];
  if (events.length === 0) {
    progressBox.innerHTML = `<div class="empty">暂无进度事件，启动后会实时显示抓取阶段。</div>`;
  } else {
    progressBox.innerHTML = events
      .slice(-12)
      .reverse()
      .map((event) => `<div class="progress-event">${escapeHtml(event)}</div>`)
      .join("");
  }

  lastSections = monitor.latest_data.sections || [];
  if (!lastSections.some((section) => section.key === activeDataSection)) {
    activeDataSection = lastSections[0]?.key || "policy_items";
    currentDataPage = 1;
  }
  renderDataTabs(lastSections);
  loadDataPage();
}

function syncAsOfInputWithLatestData(latestData) {
  const latestAsOf = latestData.as_of || latestData.report_date || "";
  if (!latestAsOf) return;
  latestDataAsOf = latestAsOf;
  if (!asOfInput.value) {
    asOfInput.value = latestAsOf;
  }
}

function selectedBriefAsOf() {
  if (!userEditedAsOf && latestDataAsOf) return latestDataAsOf;
  return asOfInput.value || latestDataAsOf || todayIso();
}

function renderProgressMeter(progress) {
  const percent = Math.max(0, Math.min(100, Number(progress.percent || 0)));
  progressBar.style.width = `${percent}%`;
  progressPercent.textContent = `${Math.round(percent)}%`;
  elapsedTime.textContent = `已运行：${formatDuration(progress.elapsed_seconds)}`;
  remainingTime.textContent = `剩余时间：${formatDuration(progress.remaining_seconds)}`;
  progressBar.classList.toggle("complete", percent >= 100);
}

function formatDuration(seconds) {
  if (seconds === null || seconds === undefined || Number.isNaN(Number(seconds))) return "-";
  const total = Math.max(0, Math.round(Number(seconds)));
  const hours = Math.floor(total / 3600);
  const minutes = Math.floor((total % 3600) / 60);
  const rest = total % 60;
  if (hours > 0) return `${hours}小时${String(minutes).padStart(2, "0")}分`;
  if (minutes > 0) return `${minutes}分${String(rest).padStart(2, "0")}秒`;
  return `${rest}秒`;
}

function buildFreshnessText(monitor, latestData) {
  if (!monitor.data_available) return "暂无数据";
  const asOf = latestData.as_of || "-";
  if (latestData.partial) {
    return `正在加载本轮数据：${asOf}`;
  }
  if (monitor.running && !monitor.data_is_current_run) {
    return `显示上一轮数据：${asOf}`;
  }
  return `数据日期：${asOf}`;
}

function renderDataTabs(sections) {
  if (!sections.length) {
    dataTabs.innerHTML = "";
    return;
  }
  dataTabs.innerHTML = sections
    .map((section) => {
      const active = section.key === activeDataSection ? " active" : "";
      return `<button class="data-tab${active}" data-section="${escapeHtml(section.key)}" type="button">${escapeHtml(section.label)} ${section.count}</button>`;
    })
    .join("");
}

function renderDataSection(section) {
  if (!section) {
    itemsBox.innerHTML = `<div class="empty">暂无已抓取数据</div>`;
    renderPagination({ page: 1, total_pages: 0, total_count: 0, page_size: DATA_PAGE_SIZE });
    return;
  }
  loadDataPage();
}

async function loadDataPage() {
  const section = lastSections.find((candidate) => candidate.key === activeDataSection);
  if (!section) {
    itemsBox.innerHTML = `<div class="empty">暂无已抓取数据</div>`;
    renderPagination({ page: 1, total_pages: 0, total_count: 0, page_size: DATA_PAGE_SIZE });
    return;
  }
  const requestId = ++dataPageRequestId;
  const params = new URLSearchParams({
    section: activeDataSection,
    page: String(currentDataPage),
    page_size: String(DATA_PAGE_SIZE),
  });
  const query = dataSearchInput.value.trim();
  if (query) params.set("q", query);
  itemsBox.classList.add("loading");
  try {
    const payload = await requestJson(`/api/items?${params.toString()}`);
    if (requestId !== dataPageRequestId) return;
    latestDataPage = payload;
    currentDataPage = payload.page || 1;
    renderDataPage(payload);
  } catch (error) {
    if (requestId !== dataPageRequestId) return;
    itemsBox.innerHTML = `<div class="empty">加载失败：${escapeHtml(error.message)}</div>`;
  } finally {
    if (requestId === dataPageRequestId) itemsBox.classList.remove("loading");
  }
}

function renderDataPage(pagePayload) {
  if (!pagePayload || !pagePayload.items || pagePayload.items.length === 0) {
    const label = pagePayload?.label || "当前栏目";
    const query = pagePayload?.query ? `，未找到“${pagePayload.query}”` : "";
    itemsBox.innerHTML = `<div class="empty">${escapeHtml(label)}暂无记录${escapeHtml(query)}</div>`;
    renderPagination(pagePayload || { page: 1, total_pages: 0, total_count: 0, page_size: DATA_PAGE_SIZE });
    return;
  }
  itemsBox.innerHTML = pagePayload.items.map((item) => renderItem(item, pagePayload.section)).join("");
  renderPagination(pagePayload);
}

function renderPagination(pagePayload) {
  const page = Number(pagePayload?.page || 1);
  const totalPages = Number(pagePayload?.total_pages || 0);
  const totalCount = Number(pagePayload?.total_count || 0);
  const pageSize = Number(pagePayload?.page_size || DATA_PAGE_SIZE);
  const start = totalCount ? (page - 1) * pageSize + 1 : 0;
  const end = totalCount ? Math.min(totalCount, page * pageSize) : 0;

  paginationInfo.textContent = totalCount
    ? `第 ${start}-${end} 条 / 共 ${totalCount} 条`
    : "共 0 条";
  prevPageButton.disabled = page <= 1 || totalPages <= 1;
  nextPageButton.disabled = page >= totalPages || totalPages <= 1;
  pageButtons.innerHTML = buildPageNumbers(page, totalPages)
    .map((pageNumber) => {
      if (pageNumber === "...") return `<span class="page-ellipsis">...</span>`;
      const active = pageNumber === page ? " active" : "";
      return `<button class="page-button${active}" type="button" data-page="${pageNumber}">${pageNumber}</button>`;
    })
    .join("");
}

function buildPageNumbers(page, totalPages) {
  if (!totalPages) return [];
  if (totalPages <= 7) {
    return Array.from({ length: totalPages }, (_, index) => index + 1);
  }
  const pages = new Set([1, totalPages, page, page - 1, page + 1]);
  if (page <= 3) {
    pages.add(2);
    pages.add(3);
    pages.add(4);
  }
  if (page >= totalPages - 2) {
    pages.add(totalPages - 1);
    pages.add(totalPages - 2);
    pages.add(totalPages - 3);
  }
  const sorted = [...pages].filter((value) => value >= 1 && value <= totalPages).sort((a, b) => a - b);
  const result = [];
  for (const value of sorted) {
    if (result.length && value - result[result.length - 1] > 1) result.push("...");
    result.push(value);
  }
  return result;
}

function goToDataPage(page) {
  const totalPages = Number(latestDataPage?.total_pages || 0);
  currentDataPage = totalPages ? Math.max(1, Math.min(totalPages, page)) : 1;
  loadDataPage();
}

function renderItem(item, sectionKey) {
  const url = safeUrl(item.url);
  const title = item.title || "(无标题)";
  const titleHtml = url
    ? `<a href="${escapeHtml(url)}" target="_blank" rel="noreferrer">${escapeHtml(title)}</a>`
    : escapeHtml(title);
  const meta = [item.source_name, item.publish_date, item.category, item.action]
    .filter(Boolean)
    .map(escapeHtml)
    .join(" · ");
  const topics = Array.isArray(item.topics) && item.topics.length
    ? `<div class="tags">${item.topics.map((topic) => `<span>${escapeHtml(topic)}</span>`).join("")}</div>`
    : "";
  const detail = sectionKey === "failures" ? item.error || item.failure_attribution || "" : item.summary || "";
  return `
    <article class="item-row">
      <h3>${titleHtml}</h3>
      ${meta ? `<div class="item-meta">${meta}</div>` : ""}
      ${topics}
      ${detail ? `<p>${escapeHtml(detail)}</p>` : ""}
    </article>
  `;
}

async function refreshStatus() {
  try {
    renderStatus(await requestJson("/api/status"));
  } catch (error) {
    statusText.textContent = `连接失败：${error.message}`;
  }
}

async function startRun() {
  try {
    const asOf = asOfInput.value || todayIso();
    renderStatus(await requestJson("/api/run", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ as_of: asOf }),
    }));
  } catch (error) {
    statusText.textContent = `启动失败：${error.message}`;
  }
}

async function generateBrief() {
  try {
    const apiKey = sanitizeApiKeyInput(llmApiKeyInput.value);
    llmApiKeyInput.value = apiKey;
    if (!apiKey) {
      statusText.textContent = "请输入大模型 API Key";
      llmApiKeyInput.focus();
      return;
    }
    const asOf = selectedBriefAsOf();
    renderStatus(await requestJson("/api/generate-brief", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        as_of: asOf,
        api_key: apiKey,
        api_base: selectedApiBase(),
        model: selectedModel(),
      }),
    }));
  } catch (error) {
    statusText.textContent = `生成失败：${error.message}`;
  }
}

async function openOutputFile(openUrl) {
  if (!openUrl) return;
  try {
    const payload = await requestJson(openUrl);
    statusText.textContent = payload.opened ? "已打开输出文件" : payload.error || "打开失败";
  } catch (error) {
    statusText.textContent = `打开失败：${error.message}`;
  }
}

runButton.addEventListener("click", startRun);
refreshButton.addEventListener("click", refreshStatus);
generateBriefButton.addEventListener("click", generateBrief);
logBox.addEventListener("scroll", () => {
  logAutoFollow = isLogNearBottom();
});
filesBox.addEventListener("click", (event) => {
  const button = event.target.closest("[data-open-url]");
  if (!button) return;
  openOutputFile(button.dataset.openUrl);
});
asOfInput.addEventListener("input", () => {
  userEditedAsOf = true;
});
llmApiDetectInput.addEventListener("input", applyApiDetection);
llmProviderSelect.addEventListener("change", syncLlmPreset);
llmApiBaseSelect.addEventListener("change", () => {
  toggleCustomLlmFields();
  updateApiDetectResult(llmProviderSelect.value, selectedApiBase(), selectedModel());
});
llmModelSelect.addEventListener("change", () => {
  toggleCustomLlmFields();
  updateApiDetectResult(llmProviderSelect.value, selectedApiBase(), selectedModel());
});
llmApiBaseCustomInput.addEventListener("input", () => updateApiDetectResult(llmProviderSelect.value, selectedApiBase(), selectedModel()));
llmModelCustomInput.addEventListener("input", () => updateApiDetectResult(llmProviderSelect.value, selectedApiBase(), selectedModel()));
dataTabs.addEventListener("click", (event) => {
  const button = event.target.closest("[data-section]");
  if (!button) return;
  activeDataSection = button.dataset.section;
  currentDataPage = 1;
  renderDataTabs(lastSections);
  loadDataPage();
});
dataSearchInput.addEventListener("input", () => {
  currentDataPage = 1;
  clearTimeout(dataSearchTimer);
  dataSearchTimer = setTimeout(loadDataPage, 250);
});
prevPageButton.addEventListener("click", () => {
  goToDataPage(currentDataPage - 1);
});
nextPageButton.addEventListener("click", () => {
  goToDataPage(currentDataPage + 1);
});
pageButtons.addEventListener("click", (event) => {
  const button = event.target.closest("[data-page]");
  if (!button) return;
  goToDataPage(Number(button.dataset.page));
});

window.addEventListener("beforeinstallprompt", (event) => {
  event.preventDefault();
  deferredInstallPrompt = event;
  installButton.hidden = false;
});

installButton.addEventListener("click", async () => {
  if (!deferredInstallPrompt) return;
  deferredInstallPrompt.prompt();
  await deferredInstallPrompt.userChoice;
  deferredInstallPrompt = null;
  installButton.hidden = true;
});

if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("/service-worker.js").catch(() => {});
}

asOfInput.value = todayIso();
syncLlmPreset();
refreshStatus();
setInterval(refreshStatus, 2500);
