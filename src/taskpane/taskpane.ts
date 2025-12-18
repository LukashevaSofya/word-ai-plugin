/* global document, Office, Word */
type ChatMessage = { role: "user" | "assistant"; content: string };
type TemplateBlock = {
  id: string;
  name: string;
  prompt: string;
  legalBasis?: string[];
};
type DocumentTemplate = {
  id: string;
  name: string;
  blocks: TemplateBlock[];
  createdAt: string;
};
type AIProvider = "openrouter" | "perplexity" | "perplexica";
type CheckResult = {
  blockId: string;
  blockName: string;
  status: "success" | "warning" | "error";
  analysis: string;
  risks?: string[];
  sources?: string[];
};

// Глобальные переменные
let chatHistory: ChatMessage[] = [];
let currentSelectionFull: string | null = null;
let lastImprovedText: string | null = null;
let selectionCheckInterval: number | null = null;
let currentTemplate: DocumentTemplate | null = null;
let templates: DocumentTemplate[] = [];
let currentProvider: AIProvider = "openrouter";

// Безопасная заглушка для Office: ничего не спрашивает, просто "Да".
function confirmAction(_message: string): boolean {
  return true;
}

/**
 * Функция для получения API ключа из настроек
 */
function getApiKey(provider: AIProvider): string | null {
  if (provider === "perplexica") return null; // Perplexica не требует ключа
  return localStorage.getItem(`api_key_${provider}`);
}

/**
 * Функция для сохранения API ключа
 */
function saveApiKey(provider: AIProvider, key: string) {
  if (provider !== "perplexica") {
    localStorage.setItem(`api_key_${provider}`, key);
  }
}

/**
 * Функция форматирования Markdown в HTML
 */
function formatMarkdown(text: string): string {
  let formatted = text
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    // Заголовки
    .replace(/^### (.*$)/gm, "<h3>$1</h3>")
    .replace(/^## (.*$)/gm, "<h2>$1</h2>")
    .replace(/^# (.*$)/gm, "<h1>$1</h1>")
    // Жирный
    .replace(/\*\*(.*?)\*\*/g, "<strong>$1</strong>")
    .replace(/__(.*?)__/g, "<strong>$1</strong>")
    // Курсив
    .replace(/\*(.*?)\*/g, "<em>$1</em>")
    .replace(/_(.*?)_/g, "<em>$1</em>")
    // Код inline
    .replace(/`(.*?)`/g, "<code>$1</code>")
    // Списки
    .replace(/^[\*\-\+] (.*)$/gm, "<li>$1</li>")
    .replace(/^(\d+)\. (.*)$/gm, "<li>$2</li>")
    // Переносы строк
    .replace(/\n/g, "<br>");
  // Оборачиваем подряд идущие li в ul (упрощённо)
  formatted = formatted.replace(/(<li>.*<\/li>)/g, "<ul>$1</ul>");
  return formatted;
}

/**
 * Запускается, когда Office готов.
 */
Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Word) return;
  const appBody = document.getElementById("app-body") as HTMLElement | null;
  if (appBody) appBody.style.display = "block";
  loadSettings();
  loadTemplates();
  updateTemplateSelects();
  setupEventListeners();
  setupTabSwitching();
  setTimeout(() => {
    setupSelectionTracking();
  }, 1000);
  setTimeout(() => {
    loadSelectionFromRoamingSettings();
  }, 2000);
});

/**
 * Настройка переключения вкладок
 */
function setupTabSwitching() {
  const tabButtons = document.querySelectorAll(".tab-button");
  const tabContents = document.querySelectorAll(".tab-content");
  tabButtons.forEach((button) => {
    button.addEventListener("click", () => {
      const tabId = button.getAttribute("data-tab");
      tabButtons.forEach((btn) => btn.classList.remove("active"));
      tabContents.forEach((content) => content.classList.remove("active"));
      button.classList.add("active");
      const targetContent = document.getElementById(`tab-${tabId}`);
      if (targetContent) targetContent.classList.add("active");
    });
  });
}

/**
 * Настройка всех обработчиков событий
 */
function setupEventListeners() {
  const sendChatBtn = document.getElementById("sendChat") as HTMLButtonElement | null;
  const improveBtnNew = document.getElementById("improveSelected") as HTMLButtonElement | null;
  const closeFragmentBtn = document.getElementById("closeFragment") as HTMLButtonElement | null;
  const replaceBtn = document.getElementById("replaceSelected") as HTMLButtonElement | null;
  const chatInput = document.getElementById("chatInput") as HTMLTextAreaElement | null;
  const createTemplateBtn = document.getElementById("createTemplate") as HTMLButtonElement | null;
  const loadTemplateBtn = document.getElementById("loadTemplate") as HTMLButtonElement | null;
  const deleteTemplateBtn = document.getElementById("deleteTemplate") as HTMLButtonElement | null;
  const addBlockBtn = document.getElementById("addBlock") as HTMLButtonElement | null;
  const startCheckBtn = document.getElementById("startDocumentCheck") as HTMLButtonElement | null;
  const saveSettingsBtn = document.getElementById("saveSettings") as HTMLButtonElement | null;
  const testConnectionBtn = document.getElementById("testConnection") as HTMLButtonElement | null;
  const aiProviderSelect = document.getElementById("aiProvider") as HTMLSelectElement | null;

  if (sendChatBtn) sendChatBtn.addEventListener("click", sendMessage);
  if (improveBtnNew) improveBtnNew.addEventListener("click", improveSelectedText);
  if (closeFragmentBtn) closeFragmentBtn.addEventListener("click", clearSelectedFragment);
  if (replaceBtn) replaceBtn.addEventListener("click", replaceTextInDocument);
  if (createTemplateBtn) createTemplateBtn.addEventListener("click", createNewTemplate);
  if (loadTemplateBtn) loadTemplateBtn.addEventListener("click", loadSelectedTemplate);
  if (deleteTemplateBtn) deleteTemplateBtn.addEventListener("click", deleteSelectedTemplate);
  if (addBlockBtn) addBlockBtn.addEventListener("click", addTemplateBlock);
  if (startCheckBtn) startCheckBtn.addEventListener("click", startDocumentCheck);
  if (saveSettingsBtn) saveSettingsBtn.addEventListener("click", saveSettings);
  if (testConnectionBtn) testConnectionBtn.addEventListener("click", testAPIConnection);
  if (aiProviderSelect) aiProviderSelect.addEventListener("change", onProviderChange);

  if (chatInput) {
    chatInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        sendMessage();
      }
    });
  }
}

/**
 * Настройка отслеживания выделения текста через интервал
 */
function setupSelectionTracking() {
  let lastSelectionText = "";
  selectionCheckInterval = window.setInterval(async () => {
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        await context.sync();
        const currentText = selection.text?.trim() || "";
        if (currentText !== lastSelectionText) {
          lastSelectionText = currentText;
          if (currentText.length > 0) {
            showSelectedFragment(currentText);
          } else {
            hideSelectedFragment();
          }
        }
      });
    } catch (error) {
      console.log("Проверка выделения:", error);
    }
  }, 500);
}

/**
 * Показать выделенный фрагмент в интерфейсе
 */
function showSelectedFragment(text: string) {
  currentSelectionFull = text;
  const selectedBlock = document.getElementById("selectedFragment") as HTMLDivElement | null;
  const selectedTextDiv = document.getElementById("selectedText") as HTMLDivElement | null;
  const improveBtnNew = document.getElementById("improveSelected") as HTMLButtonElement | null;
  if (selectedBlock && selectedTextDiv) {
    const preview = makePreviewLocal(text);
    selectedTextDiv.textContent = preview;
    selectedBlock.style.display = "block";
    if (improveBtnNew) improveBtnNew.style.display = "inline-block";
  }
}

/**
 * Скрыть плашку выделенного фрагмента
 */
function hideSelectedFragment() {
  const selectedBlock = document.getElementById("selectedFragment") as HTMLDivElement | null;
  const improveBtnNew = document.getElementById("improveSelected") as HTMLButtonElement | null;
  if (selectedBlock) selectedBlock.style.display = "none";
  if (improveBtnNew) improveBtnNew.style.display = "none";
}

/**
 * Функция улучшения выделенного текста
 */
async function improveSelectedText() {
  if (!currentSelectionFull) {
    alert("Нет выделенного текста для улучшения. Пожалуйста, выделите текст в документе.");
    return;
  }
  const prompt =
    "Ты — профессиональный редактор-юрист. " +
    "Перепиши и улучши следующий текст, сохраняя юридический смысл и стиль. " +
    "Не добавляй комментариев, верни только исправленный текст.\n\n" +
    `Исходный текст:\n"""${currentSelectionFull}"""`;
  const chatInput = document.getElementById("chatInput") as HTMLTextAreaElement | null;
  if (chatInput) {
    chatInput.value = prompt;
    await sendMessage();
  }
}

/**
 * Функция замены текста в документе
 */
async function replaceTextInDocument() {
  if (!lastImprovedText) {
    alert("Нет улучшенного текста для замены.");
    return;
  }
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();
      if (selection.text && selection.text.trim().length > 0) {
        selection.insertText(lastImprovedText!, Word.InsertLocation.replace);
        await context.sync();
        addChatMessage("assistant", "✅ Текст заменен!");
      } else {
        context.document.body.insertText(
          "\n=== УЛУЧШЕННЫЙ ТЕКСТ ===\n" + lastImprovedText + "\n",
          Word.InsertLocation.end
        );
        await context.sync();
        addChatMessage("assistant", "📝 Текст добавлен в конец документа.");
      }
      lastImprovedText = null;
      const replaceBtn = document.getElementById("replaceSelected") as HTMLButtonElement | null;
      if (replaceBtn) replaceBtn.style.display = "none";
    });
  } catch (error) {
    console.error("Ошибка:", error);
    addChatMessage("assistant", "❌ Ошибка при замене текста.");
  }
}

/**
 * ========== ФУНКЦИИ ШАБЛОНОВ ==========
 */
function createNewTemplate() {
  const nameInput = document.getElementById("templateName") as HTMLInputElement | null;
  if (!nameInput) return;
  const name = nameInput.value.trim();
  if (!name) {
    alert("Введите название шаблона");
    return;
  }
  const newTemplate: DocumentTemplate = {
    id: generateId(),
    name,
    blocks: [],
    createdAt: new Date().toISOString(),
  };
  templates.push(newTemplate);
  saveTemplates();
  updateTemplateSelects();
  nameInput.value = "";
  alert(`Шаблон "${name}" создан!`);
}

function loadSelectedTemplate() {
  const select = document.getElementById("templateSelect") as HTMLSelectElement | null;
  if (!select || !select.value) {
    alert("Выберите шаблон для загрузки");
    return;
  }
  const template = templates.find((t) => t.id === select.value);
  if (!template) {
    alert("Шаблон не найден");
    return;
  }
  currentTemplate = template;
  showTemplateEditor(template);
}

function showTemplateEditor(template: DocumentTemplate) {
  const editor = document.getElementById("templateEditor") as HTMLDivElement | null;
  const templateNameSpan = document.getElementById("currentTemplateName") as HTMLSpanElement | null;
  const blocksList = document.getElementById("blocksList") as HTMLDivElement | null;
  if (!editor || !templateNameSpan || !blocksList) return;
  templateNameSpan.textContent = template.name;
  editor.style.display = "block";
  blocksList.innerHTML = "";
  template.blocks.forEach((block) => {
    const blockDiv = document.createElement("div");
    blockDiv.className = "block-item";
    blockDiv.innerHTML = `
      <div class="block-name">📋 ${block.name}</div>
      <div class="block-prompt">${block.prompt}</div>
      <button onclick="deleteBlock('${block.id}')" class="danger" style="margin-top: 5px;">🗑️ Удалить</button>
    `;
    blocksList.appendChild(blockDiv);
  });
}

function addTemplateBlock() {
  if (!currentTemplate) {
    alert("Сначала выберите шаблон");
    return;
  }
  const nameInput = document.getElementById("blockName") as HTMLInputElement | null;
  const promptInput = document.getElementById("blockPrompt") as HTMLTextAreaElement | null;
  if (!nameInput || !promptInput) return;
  const name = nameInput.value.trim();
  const prompt = promptInput.value.trim();
  if (!name || !prompt) {
    alert("Заполните название и промпт блока");
    return;
  }
  const newBlock: TemplateBlock = {
    id: generateId(),
    name,
    prompt,
  };
  currentTemplate.blocks.push(newBlock);
  saveTemplates();
  showTemplateEditor(currentTemplate);
  nameInput.value = "";
  promptInput.value = "";
}

function deleteBlock(blockId: string) {
  if (!currentTemplate) {
    console.log("Нет активного шаблона");
    return;
  }
  if (confirmAction("Удалить этот блок?")) {
    currentTemplate.blocks = currentTemplate.blocks.filter((b) => b.id !== blockId);
    saveTemplates();
    if (currentTemplate.blocks.length > 0) {
      showTemplateEditor(currentTemplate);
    } else {
      const editor = document.getElementById("templateEditor") as HTMLDivElement | null;
      if (editor) editor.style.display = "none";
      currentTemplate = null;
    }
    updateTemplateSelects();
  }
}

function deleteSelectedTemplate() {
  const select = document.getElementById("templateSelect") as HTMLSelectElement | null;
  if (!select || !select.value) {
    alert("Выберите шаблон для удаления");
    return;
  }
  const template = templates.find((t) => t.id === select.value);
  if (!template) {
    alert("Шаблон не найден");
    return;
  }
  if (confirmAction(`Удалить шаблон "${template.name}"?`)) {
    templates = templates.filter((t) => t.id !== select.value);
    saveTemplates();
    updateTemplateSelects();
    const editor = document.getElementById("templateEditor") as HTMLDivElement | null;
    if (editor) editor.style.display = "none";
    currentTemplate = null;
    alert(`Шаблон "${template.name}" удален!`);
  }
}

/**
 * ========== ФУНКЦИИ ПРОВЕРКИ ДОКУМЕНТОВ ==========
 */
async function startDocumentCheck() {
  const select = document.getElementById("checkTemplateSelect") as HTMLSelectElement | null;
  if (!select || !select.value) {
    alert("Выберите шаблон для проверки");
    return;
  }
  const template = templates.find((t) => t.id === select.value);
  if (!template || template.blocks.length === 0) {
    alert("Шаблон пуст или не найден");
    return;
  }
  const progressDiv = document.getElementById("checkProgress") as HTMLDivElement | null;
  const resultsDiv = document.getElementById("checkResults") as HTMLDivElement | null;
  if (progressDiv) progressDiv.style.display = "block";
  if (resultsDiv) resultsDiv.innerHTML = "";
  try {
    const documentText = await getDocumentText();
    const results: CheckResult[] = [];
    for (let i = 0; i < template.blocks.length; i++) {
      const block = template.blocks[i];
      updateProgress(i + 1, template.blocks.length, `Проверяем: ${block.name}`);
      const result = await checkDocumentBlock(documentText, block);
      results.push(result);
      showCheckResult(result);
      await new Promise((resolve) => setTimeout(resolve, 1000));
    }
    if (progressDiv) progressDiv.style.display = "none";
    showFinalResults(results);
  } catch (error) {
    console.error("Ошибка при проверке документа:", error);
    alert("Ошибка при проверке документа: " + error);
    if (progressDiv) progressDiv.style.display = "none";
  }
}

async function checkDocumentBlock(documentText: string, block: TemplateBlock): Promise<CheckResult> {
  const providerRequiresSources = currentProvider === "perplexity" || currentProvider === "perplexica";
  const prompt = `
Ты — эксперт-юрист. Проверь документ согласно требованиям блока "${block.name}".
ЗАДАЧА: ${block.prompt}
ДОКУМЕНТ ДЛЯ ПРОВЕРКИ:
"""
${documentText}
"""
ИНСТРУКЦИЯ:
1. Внимательно проанализируй документ на соответствие требованиям
2. Укажи конкретные риски для заказчика если требования не выполнены
3. Дай практические рекомендации
4. ${providerRequiresSources ? "Приведи ссылки на актуальные законы и судебную практику" : "Ссылайся на соответствующие статьи законов"}
ФОРМАТ ОТВЕТА:
СТАТУС: [СООТВЕТСТВУЕТ/ЧАСТИЧНО/НЕ_СООТВЕТСТВУЕТ]
АНАЛИЗ: [подробный анализ]
РИСКИ: [конкретные риски для заказчика]
РЕКОМЕНДАЦИИ: [что нужно исправить]
${providerRequiresSources ? "ИСТОЧНИКИ: [ссылки на законы и практику]" : ""}
`;
  try {
    const response = await callAIProvider(prompt);
    const status: "success" | "warning" | "error" =
      response.includes("СООТВЕТСТВУЕТ") && !response.includes("НЕ_СООТВЕТСТВУЕТ")
        ? "success"
        : response.includes("ЧАСТИЧНО")
        ? "warning"
        : "error";
    const risks = extractSection(response, "РИСКИ:");
    const sources = providerRequiresSources ? extractSection(response, "ИСТОЧНИКИ:") : null;
    return {
      blockId: block.id,
      blockName: block.name,
      status,
      analysis: response,
      risks: risks ? [risks] : [],
      sources: sources ? [sources] : [],
    };
  } catch (error) {
    return {
      blockId: block.id,
      blockName: block.name,
      status: "error",
      analysis: `Ошибка при проверке: ${error}`,
      risks: ["Невозможно выполнить проверку"],
      sources: [],
    };
  }
}

async function getDocumentText(): Promise<string> {
  return new Promise(async (resolve, reject) => {
    try {
      await Word.run(async (context) => {
        const body = context.document.body;
        body.load("text");
        await context.sync();
        resolve(body.text || "");
      });
    } catch (error) {
      reject(error);
    }
  });
}

function updateProgress(current: number, total: number, message: string) {
  const progressFill = document.getElementById("progressFill") as HTMLDivElement | null;
  const currentBlock = document.getElementById("currentBlock") as HTMLDivElement | null;
  if (progressFill) {
    const percentage = (current / total) * 100;
    progressFill.style.width = `${percentage}%`;
  }
  if (currentBlock) {
    currentBlock.textContent = `${current}/${total}: ${message}`;
  }
}

function showCheckResult(result: CheckResult) {
  const resultsDiv = document.getElementById("checkResults") as HTMLDivElement | null;
  if (!resultsDiv) return;
  const resultDiv = document.createElement("div");
  resultDiv.className = `check-result ${result.status}`;
  const statusIcon = result.status === "success" ? "✅" : result.status === "warning" ? "⚠️" : "❌";
  const statusText =
    result.status === "success" ? "Соответствует" : result.status === "warning" ? "Частично соответствует" : "Не соответствует";
  const formattedAnalysis = formatMarkdown(result.analysis);
  resultDiv.innerHTML = `
    <div class="check-result-header" onclick="toggleResult('${result.blockId}')">
      ${statusIcon} ${result.blockName} - ${statusText}
    </div>
    <div class="check-result-body" id="result-${result.blockId}">
      <div>${formattedAnalysis}</div>
      ${
        result.risks && result.risks.length > 0
          ? `<div style="margin-top: 10px;"><strong>⚠️ Риски:</strong><br>${result.risks.join("<br>")}</div>`
          : ""
      }
      ${
        result.sources && result.sources.length > 0
          ? `<div style="margin-top: 10px;"><strong>📚 Источники:</strong><br>${result.sources.join("<br>")}</div>`
          : ""
      }
    </div>
  `;
  resultsDiv.appendChild(resultDiv);
}

function toggleResult(blockId: string) {
  const resultBody = document.getElementById(`result-${blockId}`) as HTMLDivElement | null;
  if (resultBody) resultBody.classList.toggle("expanded");
}

function showFinalResults(results: CheckResult[]) {
  const successCount = results.filter((r) => r.status === "success").length;
  const warningCount = results.filter((r) => r.status === "warning").length;
  const errorCount = results.filter((r) => r.status === "error").length;
  const summary = `
📊 ИТОГИ ПРОВЕРКИ:
✅ Соответствует: ${successCount}
⚠️ Частично: ${warningCount}  
❌ Не соответствует: ${errorCount}
Общая оценка: ${
    errorCount === 0 ? (warningCount === 0 ? "ОТЛИЧНО" : "ХОРОШО") : "ТРЕБУЮТСЯ ДОРАБОТКИ"
  }
`;
  addChatMessage("assistant", summary);
}

/**
 * ========== ФУНКЦИИ API ==========
 */
async function callAIProvider(prompt: string): Promise<string> {
  switch (currentProvider) {
    case "openrouter":
      return await callOpenRouterAPI(prompt);
    case "perplexity":
      return await callPerplexityAPI(prompt);
    case "perplexica":
      return await callPerplexicaAPI(prompt);
    default:
      return await callOpenRouterAPI(prompt);
  }
}

async function callOpenRouterAPI(prompt: string): Promise<string> {
  const apiKey = getApiKey("openrouter");
  if (!apiKey) {
    return "Ошибка: Введите API-ключ OpenRouter в настройках.";
  }
  const model = "tngtech/deepseek-r1t2-chimera:free";
  const apiUrl = "https://openrouter.ai/api/v1/chat/completions";
  try {
    const requestBody = {
      model,
      messages: [{ role: "user", content: prompt }],
    };
    console.log("Отправка на OpenRouter:", JSON.stringify(requestBody, null, 2));
    const response = await fetch(apiUrl, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${apiKey}`,
        "Content-Type": "application/json",
        "HTTP-Referer": "http://localhost",
        "X-Title": "Word AI Plugin",
      },
      body: JSON.stringify(requestBody),
    });
    if (!response.ok) {
      const errorBody = await response.text();
      console.error("Ошибка OpenRouter API:", response.status, errorBody);
      return `Ошибка OpenRouter API: ${response.status} ${errorBody}`;
    }
    const data = await response.json();
    const content: string | undefined = data?.choices?.[0]?.message?.content;
    return content || "Пустой ответ от модели.";
  } catch (e: any) {
    console.error("Сетевая ошибка при вызове OpenRouter API:", e);
    return `Сетевая ошибка: ${e?.message || String(e)}`;
  }
}

async function callPerplexityAPI(prompt: string): Promise<string> {
  const apiKey = getApiKey("perplexity");
  if (!apiKey) {
    return "Ошибка: Введите API-ключ Perplexity в настройках.";
  }
  try {
    const requestBody = {
      model: "sonar",
      messages: [{ role: "user", content: prompt }],
    };
    console.log("Отправка на Perplexity:", JSON.stringify(requestBody, null, 2));
    const response = await fetch("https://api.perplexity.ai/chat/completions", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${apiKey}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(requestBody),
    });
    if (!response.ok) {
      const errorBody = await response.text();
      console.error("Ошибка Perplexity API:", response.status, errorBody);
      return `Ошибка Perplexity API: ${response.status} ${errorBody}`;
    }
    const data = await response.json();
    return data?.choices?.[0]?.message?.content || "Пустой ответ от Perplexity.";
  } catch (e: any) {
    console.error("Сетевая ошибка при вызове Perplexity API:", e);
    return `Ошибка Perplexity: ${e?.message || String(e)}`;
  }
}

async function callPerplexicaAPI(prompt: string): Promise<string> {
  const perplexicaUrl = localStorage.getItem("perplexicaUrl") || "http://msa-aiar01-ap02.office.finam.ru:3001/";
  try {
    const requestBody = {
      chatModel: {
        provider: "custom_openai",
        name: "gpt-4.1",
      },
      embeddingModel: {
        provider: "transformers",
        name: "xenova-bge-small-en-v1.5",
      },
      optimizationMode: "balanced",
      focusMode: "webSearch",
      query: prompt,
      history: [],
    };
    console.log("[ДЕБАГ] ----- Начинаем вызов Perplexica -----");
    console.log("[ДЕБАГ] URL:", perplexicaUrl);
    console.log("[ДЕБАГ] Тело запроса:", JSON.stringify(requestBody, null, 2));
    const response = await fetch(perplexicaUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(requestBody),
    });
    console.log(`[ДЕБАГ] Ответ от Perplexica получен. Статус: ${response.status}`);
    if (!response.ok) {
      const errorBody = await response.text();
      console.error(`[ДЕБАГ] Ошибка от сервера Perplexica (${response.status}):`, errorBody);
      return `Ошибка Perplexica: ${response.status} ${errorBody}`;
    }
    const data = await response.json();
    return data?.message || data?.response || "Пустой ответ от Perplexica.";
  } catch (e: any) {
    console.error("[ДЕБАГ] ----- СЕТЕВАЯ ОШИБКА ПРИ ВЫЗОВЕ Perplexica -----");
    console.error("[ДЕБАГ] Имя ошибки:", e.name);
    console.error("[ДЕБАГ] Сообщение:", e.message);
    console.error("[ДЕБАГ] Полный объект ошибки:", e);
    return `Ошибка соединения с Perplexica: ${e.message}`;
  }
}

async function callOpenRouterChat(messages: ChatMessage[]): Promise<string> {
  if (messages.length === 0) return "";
  const lastMessage = messages[messages.length - 1];
  return await callAIProvider(lastMessage.content);
}

/**
 * ========== ФУНКЦИИ НАСТРОЕК ==========
 */
function loadSettings() {
  const savedProvider = localStorage.getItem("ai_provider") as AIProvider | null;
  if (savedProvider) {
    currentProvider = savedProvider;
    const providerSelect = document.getElementById("aiProvider") as HTMLSelectElement | null;
    if (providerSelect) providerSelect.value = savedProvider;
  }
  onProviderChange();
}

function saveSettings() {
  const providerSelect = document.getElementById("aiProvider") as HTMLSelectElement | null;
  const apiKeyInput = document.getElementById("apiKey") as HTMLInputElement | null;
  const perplexicaUrlInput = document.getElementById("perplexicaUrl") as HTMLInputElement | null;
  
  if (!providerSelect) return;
  
  const provider = providerSelect.value as AIProvider;
  currentProvider = provider;
  localStorage.setItem("ai_provider", provider);
  
  // Сохраняем API ключ если он введен
  if (apiKeyInput && apiKeyInput.value.trim() && provider !== "perplexica") {
    saveApiKey(provider, apiKeyInput.value.trim());
  }
  
  // Сохраняем URL Perplexica
  if (perplexicaUrlInput) {
    const perplexicaUrl = perplexicaUrlInput.value.trim();
    if (perplexicaUrl) {
      localStorage.setItem("perplexicaUrl", perplexicaUrl);
    } else {
      localStorage.removeItem("perplexicaUrl");
    }
  }
  
  alert("Настройки сохранены!");
  updateAPIStatus();
}

function onProviderChange() {
  const providerSelect = document.getElementById("aiProvider") as HTMLSelectElement | null;
  const perplexicaSettings = document.getElementById("perplexicaSettings") as HTMLDivElement | null;
  const apiKeyContainer = document.getElementById("apiKeyContainer") as HTMLDivElement | null;
  const apiKeyInput = document.getElementById("apiKey") as HTMLInputElement | null;
  const perplexicaUrlInput = document.getElementById("perplexicaUrl") as HTMLInputElement | null;
  
  if (!providerSelect || !apiKeyInput || !perplexicaSettings || !apiKeyContainer || !perplexicaUrlInput) return;
  
  const provider = providerSelect.value as AIProvider;
  currentProvider = provider;
  
  if (provider === "perplexica") {
    perplexicaSettings.style.display = "block";
    apiKeyContainer.style.display = "none";
  } else {
    perplexicaSettings.style.display = "none";
    apiKeyContainer.style.display = "block";
    
    // Загружаем сохраненный ключ
    const savedKey = getApiKey(provider);
    apiKeyInput.value = savedKey || "";
    
    if (provider === "openrouter") {
      apiKeyInput.placeholder = "Введите ваш API-ключ OpenRouter (sk-or-...)";
    } else if (provider === "perplexity") {
      apiKeyInput.placeholder = "Введите ваш API-ключ Perplexity (pplx-...)";
    }
  }
  
  apiKeyInput.readOnly = false;
  perplexicaUrlInput.value = localStorage.getItem("perplexicaUrl") || "";
  perplexicaUrlInput.placeholder = "http://msa-aiar01-ap02.office.finam.ru:3001";
}

async function testAPIConnection() {
  const testPrompt = "Тест соединения";
  try {
    const response = await callAIProvider(testPrompt);
    if (response.toLowerCase().includes("ошибка")) {
      alert("❌ Ошибка соединения: " + response);
      updateAPIStatus(false);
    } else {
      alert("✅ Соединение работает!");
      updateAPIStatus(true);
    }
  } catch (error) {
    alert("❌ Ошибка тестирования: " + error);
    updateAPIStatus(false);
  }
}

function updateAPIStatus(isConnected: boolean | null = null) {
  const statusSpan = document.getElementById("apiStatus") as HTMLSpanElement | null;
  if (!statusSpan) return;
  if (isConnected === true) {
    statusSpan.textContent = "✅ Подключен";
    statusSpan.style.color = "#28a745";
  } else if (isConnected === false) {
    statusSpan.textContent = "❌ Ошибка подключения";
    statusSpan.style.color = "#dc3545";
  } else {
    statusSpan.textContent = "Не подключен";
    statusSpan.style.color = "#6c757d";
  }
  const activeTemplateSpan = document.getElementById("activeTemplate") as HTMLSpanElement | null;
  if (activeTemplateSpan) {
    activeTemplateSpan.textContent = currentTemplate ? currentTemplate.name : "Не выбран";
  }
}

/**
 * ========== ФУНКЦИИ УТИЛИТЫ ==========
 */
function generateId(): string {
  return Date.now().toString(36) + Math.random().toString(36).substr(2);
}

function extractSection(text: string, sectionName: string): string | null {
  const regex = new RegExp(`${sectionName}\\s*([\\s\\S]*?)(?=\\n[А-ЯЁA-Z]+:|$)`, "i");
  const match = text.match(regex);
  return match ? match[1].trim() : null;
}

function saveTemplates() {
  localStorage.setItem("document_templates", JSON.stringify(templates));
}

function loadTemplates() {
  const saved = localStorage.getItem("document_templates");
  if (saved) {
    try {
      templates = JSON.parse(saved);
    } catch (error) {
      console.error("Ошибка загрузки шаблонов:", error);
      templates = [];
    }
  }
  if (templates.length === 0) {
    createDefaultTemplates();
  }
}

function createDefaultTemplates() {
  const contractTemplate: DocumentTemplate = {
    id: "contract-repair",
    name: "Договор подряда (ремонтные работы)",
    createdAt: new Date().toISOString(),
    blocks: [
      {
        id: "responsibility",
        name: "Ответственность Заказчика",
        prompt:
          "Проверь что договор не содержит ответственность Заказчика за нарушение сроков внесения предоплаты. Если содержит - укажи конкретные риски для заказчика.",
        legalBasis: ["ГК РФ ст. 328", "ГК РФ ст. 406"],
      },
      {
        id: "selfemployed",
        name: "Статус подрядчика – самозанятый",
        prompt:
          "Если подрядчик самозанятый, проверь наличие обязательных условий: уведомление об утрате статуса в течение 24 часов, обязанность передать чек из 'мой налог', штраф 50000 рублей за непередачу чека, подсудность Тверскому районному суду Москвы.",
        legalBasis: ["НК РФ ст. 422.2"],
      },
      {
        id: "termination",
        name: "Односторонний отказ заказчика",
        prompt:
          "Проверь право Заказчика на односторонний отказ от исполнения договора без применения санкций. Допустима только компенсация фактически понесенных и документально подтвержденных расходов.",
        legalBasis: ["ГК РФ ст. 782"],
      },
    ],
  };
  templates.push(contractTemplate);
  saveTemplates();
}

function updateTemplateSelects() {
  const templateSelect = document.getElementById("templateSelect") as HTMLSelectElement | null;
  const checkTemplateSelect = document.getElementById("checkTemplateSelect") as HTMLSelectElement | null;
  const optionsHTML = templates
    .map((t) => `<option value="${t.id}">${t.name} (${t.blocks.length} блоков)</option>`)
    .join("");
  const placeholder = `<option value="">-- Выберите шаблон --</option>`;
  if (templateSelect) {
    templateSelect.innerHTML = placeholder + optionsHTML;
  }
  const checkPlaceholder = `<option value="">-- Выберите шаблон для проверки --</option>`;
  if (checkTemplateSelect) {
    checkTemplateSelect.innerHTML = checkPlaceholder + optionsHTML;
  }
}

/**
 * Читает из roamingSettings выделенный текст
 */
function loadSelectionFromRoamingSettings() {
  if (!Office || !Office.context || !Office.context.roamingSettings) return;
  try {
    const settings = Office.context.roamingSettings;
    const full = settings.get("lastSelectionFull") as string | undefined;
    const preview = settings.get("lastSelectionPreview") as string | undefined;
    const action = settings.get("pendingAction") as string | undefined;
    if (!full || !full.trim()) return;
    settings.remove("lastSelectionFull");
    settings.remove("lastSelectionPreview");
    settings.remove("pendingAction");
    settings.saveAsync();
    const chatInput = document.getElementById("chatInput") as HTMLTextAreaElement | null;
    if (!chatInput) return;
    currentSelectionFull = full;
    showSelectedFragment(full);
    const textPreview = preview || makePreviewLocal(full);
    addChatMessage("user", `Выделенный текст: ${textPreview}`);
    let prompt = "";
    if (action === "improve") {
      prompt =
        "Ты — профессиональный редактор-юрист. " +
        "Перепиши и улучши следующий текст, сохраняя юридический смысл и стиль. " +
        "Не добавляй комментариев, верни только исправленный текст.\n\n" +
        `Исходный текст:\n"""${full}"""`;
    } else {
      prompt = `Работай с этим текстом:\n"""${full}"""`;
    }
    chatInput.value = prompt;
    chatInput.focus();
  } catch (error) {
    console.error("Ошибка при загрузке:", error);
  }
}

function makePreviewLocal(text: string): string {
  const words = text.trim().split(/\s+/);
  const maxWords = 10;
  if (words.length <= maxWords) return text.trim();
  return words.slice(0, maxWords).join(" ") + " …";
}

function clearSelectedFragment() {
  currentSelectionFull = null;
  lastImprovedText = null;
  const selectedBlock = document.getElementById("selectedFragment") as HTMLDivElement | null;
  const selectedTextDiv = document.getElementById("selectedText") as HTMLDivElement | null;
  const improveBtnNew = document.getElementById("improveSelected") as HTMLButtonElement | null;
  const replaceBtn = document.getElementById("replaceSelected") as HTMLButtonElement | null;
  if (selectedTextDiv) selectedTextDiv.textContent = "";
  if (selectedBlock) selectedBlock.style.display = "none";
  if (improveBtnNew) improveBtnNew.style.display = "none";
  if (replaceBtn) replaceBtn.style.display = "none";
}

/**
 * Отправка сообщения из поля ввода в чат
 */
async function sendMessage() {
  const chatInput = document.getElementById("chatInput") as HTMLTextAreaElement | null;
  if (!chatInput) return;
  let text = chatInput.value.trim();
  if (!text) return;
  const originalText = text;
  if (currentSelectionFull && !text.includes(currentSelectionFull)) {
    text = `Работай с этим фрагментом текста:\n"""${currentSelectionFull}"""\n\nЗадание:\n${text}`;
  }
  addChatMessage("user", originalText);
  chatInput.value = "";
  chatHistory.push({ role: "user", content: text });
  addChatMessage("assistant", "Думаю...", true);
  const reply = await callOpenRouterChat(chatHistory);
  removeTempMessage();
  chatHistory.push({ role: "assistant", content: reply });
  addChatMessage("assistant", reply);
  const isImproveRequest =
    originalText.includes("редактор-юрист") ||
    originalText.includes("улучши") ||
    originalText.includes("Улучши");
  if (isImproveRequest && currentSelectionFull) {
    lastImprovedText = reply;
    const replaceBtn = document.getElementById("replaceSelected") as HTMLButtonElement | null;
    if (replaceBtn) replaceBtn.style.display = "inline-block";
    addChatMessage("assistant", "💡 Нажмите 'Заменить в документе' для замены текста");
  }
}

/**
 * Добавить сообщение в чат
 */
function addChatMessage(role: "user" | "assistant", content: string, isTemp: boolean = false) {
  const chatDiv = document.getElementById("chatHistory") as HTMLDivElement | null;
  if (!chatDiv) return;
  const timestamp = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
  const messageDiv = document.createElement("div");
  messageDiv.className = `message ${role}-message${isTemp ? " temp-message" : ""}`;
  const formattedContent =
    role === "assistant" && !isTemp
      ? formatMarkdown(content)
      : content.replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\n/g, "<br>");
  messageDiv.innerHTML = `
    <div class="message-header">${role === "user" ? "Вы" : "ИИ"} (${timestamp})</div>
    <div class="message-body">${formattedContent}</div>
  `;
  chatDiv.appendChild(messageDiv);
  chatDiv.scrollTop = chatDiv.scrollHeight;
}

/**
 * Удалить временное сообщение
 */
function removeTempMessage() {
  const chatDiv = document.getElementById("chatHistory") as HTMLDivElement | null;
  if (!chatDiv) return;
  const tempMessage = chatDiv.querySelector(".temp-message");
  if (tempMessage) tempMessage.remove();
}

// Инициализация при выгрузке
window.addEventListener("beforeunload", () => {
  if (selectionCheckInterval) clearInterval(selectionCheckInterval);
});

// Глобальные функции для HTML
(window as any).deleteBlock = deleteBlock;
(window as any).toggleResult = toggleResult;