/* global document, Office, Word */

let suggestedTextCache = "";

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    const appBody = document.getElementById("app-body");
    if (appBody) {
      (appBody as HTMLElement).style.display = "flex";
    }

    const savedKey = localStorage.getItem("openrouter_api_key");
    const apiKeyInput = document.getElementById("apiKey") as HTMLInputElement | null;
    if (savedKey && apiKeyInput) {
      apiKeyInput.value = savedKey;
    }

    const saveKeyBtn = document.getElementById("saveKey");
    const askBtn = document.getElementById("askButton");
    const improveBtn = document.getElementById("improveButton");
    const applyBtn = document.getElementById("applyButton");
    const cancelBtn = document.getElementById("cancelButton");

    if (saveKeyBtn) saveKeyBtn.onclick = saveApiKey;
    if (askBtn) askBtn.onclick = askQuestion;
    if (improveBtn) improveBtn.onclick = improveText;
    if (applyBtn) applyBtn.onclick = applySuggestion;
    if (cancelBtn) cancelBtn.onclick = cancelSuggestion;
  }
});

function saveApiKey() {
  const apiKeyInput = document.getElementById("apiKey") as HTMLInputElement | null;
  if (!apiKeyInput) return;

  const apiKey = apiKeyInput.value.trim();
  if (apiKey) {
    localStorage.setItem("openrouter_api_key", apiKey);
    alert("Ключ сохранён!");
  } else {
    alert("Поле ключа не может быть пустым.");
  }
}

async function callOpenRouter(prompt: string): Promise<string> {
  const apiKey = localStorage.getItem("openrouter_api_key");
  if (!apiKey) {
    return "Ошибка: API ключ не указан. Пожалуйста, введите и сохраните его.";
  }

  // здесь можно зафиксировать нужную модель, например grok из OpenRouter
  const model = "tngtech/deepseek-r1t2-chimera:free"; // потом подправим на точное имя нужной модели
  const apiUrl = "https://openrouter.ai/api/v1/chat/completions";

  try {
    const response = await fetch(apiUrl, {
      method: "POST",
      headers: {
        "Authorization": `Bearer ${apiKey}`,
        "Content-Type": "application/json",
        "HTTP-Referer": "http://localhost",
        "X-Title": "Word AI Plugin"
      },
      body: JSON.stringify({
        model,
        messages: [
          {
            role: "user",
            content: prompt
          }
        ]
      }),
    });

    if (!response.ok) {
      let msg = `Ошибка API: ${response.status} ${response.statusText}`;
      try {
        const errData = await response.json();
        if (errData?.error?.message) {
          msg += ` - ${errData.error.message}`;
        }
      } catch (e) {
        // ignore
      }
      return msg;
    }

    const data = await response.json();
    const content = data?.choices?.[0]?.message?.content;
    return content || "Пустой ответ от модели.";
  } catch (error: any) {
    console.error("Ошибка при вызове API:", error);
    return `Сетевая ошибка: ${error.message || error}`;
  }
}

async function askQuestion() {
  const questionInput = document.getElementById("question") as HTMLTextAreaElement | null;
  const answerDiv = document.getElementById("answer");

  if (!questionInput || !answerDiv) return;

  const questionText = questionInput.value.trim();
  if (!questionText) {
    answerDiv.textContent = "Пожалуйста, введите вопрос.";
    return;
  }

  answerDiv.textContent = "Думаю...";
  const response = await callOpenRouter(questionText);
  answerDiv.textContent = response;
}

async function improveText() {
  const suggestionDiv = document.getElementById("suggestion");
  const suggestionBox = document.getElementById("suggestion-box");

  if (!suggestionDiv || !suggestionBox) return;

  await Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.load("text");
    await context.sync();

    const selectedText = selection.text;
    if (!selectedText || !selectedText.trim()) {
      alert("Сначала выделите текст в документе.");
      return;
    }

    suggestionDiv.textContent = "Улучшаю текст...";
    suggestionBox.style.display = "block";

    const prompt = `Ты — профессиональный редактор-юрист. Перепиши и улучшить следующий текст, сохраняя юридический смысл и стиль. Не добавляй комментариев, верни только исправленный текст.\n\nИсходный текст:\n"""${selectedText}"""`;

    const improvedText = await callOpenRouter(prompt);
    suggestedTextCache = improvedText;
    suggestionDiv.textContent = improvedText;
  });
}

async function applySuggestion() {
  if (!suggestedTextCache) return;

  await Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(suggestedTextCache, Word.InsertLocation.replace);
    await context.sync();
  });

  cancelSuggestion();
}

function cancelSuggestion() {
  const suggestionDiv = document.getElementById("suggestion");
  const suggestionBox = document.getElementById("suggestion-box");

  if (suggestionDiv) suggestionDiv.textContent = "";
  if (suggestionBox) suggestionBox.style.display = "none";
  suggestedTextCache = "";
}// trigger 
// trigger5 
