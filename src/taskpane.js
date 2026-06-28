import { loadConfig, saveConfig, callLLM, fallbackRuleBased } from "./llm-provider.js";

// DOM elements
const statusEl = document.getElementById("status");
const analyzeBtn = document.getElementById("analyzeBtn");
const overlayEl = document.getElementById("overlay");
const closeBtn = document.getElementById("closeBtn");
const suggestionsEl = document.getElementById("suggestions");
const loadingIndicator = document.getElementById("loadingIndicator");

// Settings elements
const settingsToggleBtn = document.getElementById("settingsToggleBtn");
const settingsPanel = document.getElementById("settingsPanel");
const providerSelect = document.getElementById("providerSelect");
const azureFields = document.getElementById("azureFields");
const openaiFields = document.getElementById("openaiFields");
const azureEndpointInput = document.getElementById("azureEndpoint");
const azureDeploymentInput = document.getElementById("azureDeployment");
const azureApiVersionInput = document.getElementById("azureApiVersion");
const openaiCompatibleUrlInput = document.getElementById("openaiCompatibleUrl");
const modelSelect = document.getElementById("modelSelect");
const modelCustomInput = document.getElementById("modelCustom");
const apiKeyInput = document.getElementById("apiKeyInput");
const saveConfigBtn = document.getElementById("saveConfigBtn");
const resetConfigBtn = document.getElementById("resetConfigBtn");
const providerBadge = document.getElementById("providerBadge");

let currentConfig = loadConfig();

// Initialize UI
function initUI() {
  // Load config into form fields
  providerSelect.value = currentConfig.provider;
  azureEndpointInput.value = currentConfig.azureEndpoint || "";
  azureDeploymentInput.value = currentConfig.azureDeployment || "";
  azureApiVersionInput.value = currentConfig.azureApiVersion || "";
  openaiCompatibleUrlInput.value = currentConfig.openaiCompatibleUrl || "";
  modelSelect.value = currentConfig.model || "llama3.2";
  apiKeyInput.value = currentConfig.apiKey || "";

  updateProviderFields();
  updateProviderBadge();
}

function updateProviderFields() {
  const isAzure = providerSelect.value === "azure-openai";
  azureFields.classList.toggle("hidden", !isAzure);
  openaiFields.classList.toggle("hidden", isAzure);
}

function updateProviderBadge() {
  if (!currentConfig.apiKey && currentConfig.provider === "azure-openai") return;
  if (providerSelect.value === "azure-openai") {
    providerBadge.textContent = `🔗 Azure OpenAI: ${currentConfig.azureDeployment || "?"}`;
  } else {
    const model = modelCustomInput.classList.contains("hidden")
      ? modelSelect.value
      : modelCustomInput.value;
    providerBadge.textContent = `🔗 OpenAI互換: ${model || "?"}`;
  }
  providerBadge.classList.remove("hidden");
}

// Event listeners
settingsToggleBtn.addEventListener("click", () => {
  settingsPanel.classList.toggle("hidden");
});

providerSelect.addEventListener("change", () => {
  currentConfig.provider = providerSelect.value;
  updateProviderFields();
  updateProviderBadge();
});

modelSelect.addEventListener("change", () => {
  if (modelSelect.value === "custom") {
    modelCustomInput.classList.remove("hidden");
    modelCustomInput.focus();
  } else {
    modelCustomInput.classList.add("hidden");
  }
});

saveConfigBtn.addEventListener("click", () => {
  currentConfig.provider = providerSelect.value;
  currentConfig.azureEndpoint = azureEndpointInput.value.trim();
  currentConfig.azureDeployment = azureDeploymentInput.value.trim();
  currentConfig.azureApiVersion = azureApiVersionInput.value.trim() || "2024-10-21";
  currentConfig.openaiCompatibleUrl = openaiCompatibleUrlInput.value.trim();
  currentConfig.model = modelCustomInput.classList.contains("hidden")
    ? modelSelect.value
    : modelCustomInput.value.trim();
  currentConfig.apiKey = apiKeyInput.value;

  saveConfig(currentConfig);
  updateProviderBadge();
  setStatus("設定を保存しました。");
});

resetConfigBtn.addEventListener("click", () => {
  localStorage.removeItem("intent-overlay-config");
  currentConfig = loadConfig();
  initUI();
  updateProviderBadge();
  setStatus("設定をリセットしました。");
});

closeBtn.addEventListener("click", () => overlayEl.classList.add("hidden"));

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) {
    setStatus("Outlook上で実行してください。");
    analyzeBtn.disabled = true;
    return;
  }

  initUI();
  setStatus("準備完了。本文を解析できます。");
  analyzeBtn.addEventListener("click", analyzeCurrentMessage);
});

function setStatus(message) {
  statusEl.textContent = message;
}

function getBodyText() {
  return new Promise((resolve, reject) => {
    const item = Office.context.mailbox.item;
    if (!item || !item.body) {
      reject(new Error("メール本文を取得できません。"));
      return;
    }

    item.body.getAsync(Office.CoercionType.Text, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(String(result.value || ""));
      } else {
        reject(new Error(result.error?.message || "本文取得に失敗しました。"));
      }
    });
  });
}

async function analyzeCurrentMessage() {
  analyzeBtn.disabled = true;
  setStatus("本文を取得して解析中...");
  overlayEl.classList.remove("hidden");
  loadingIndicator.classList.remove("hidden");
  suggestionsEl.innerHTML = "";

  try {
    const bodyText = await getBodyText();

    // Try LLM first, fallback to rule-based on error
    let candidates;
    try {
      candidates = await callLLM(bodyText);
      setStatus("LLM推論完了。");
    } catch (llmError) {
      console.warn("LLM failed, falling back to rule-based:", llmError.message);
      setStatus(`LLMエラー（${llmError.message}）。ルールベースで代替します。`);
      candidates = fallbackRuleBased(bodyText);
    }

    renderSuggestions(candidates);
  } catch (error) {
    setStatus(`エラー: ${error.message}`);
  } finally {
    loadingIndicator.classList.add("hidden");
    analyzeBtn.disabled = false;
  }
}

function renderSuggestions(items) {
  suggestionsEl.innerHTML = "";
  items.forEach((item) => {
    const li = document.createElement("li");
    // Add icon based on type
    const prefix = item.type === "hint" ? "💡 " : "🎯 ";
    li.textContent = `${prefix}${item.text}`;
    suggestionsEl.appendChild(li);
  });
}
