/**
 * LLM Provider abstraction layer.
 * Supports Azure OpenAI and any OpenAI-compatible endpoint (Ollama, vLLM, etc.).
 */

const DEFAULT_CONFIG = {
  provider: "azure-openai", // "azure-openai" | "openai-compatible"
  azureEndpoint: "",         // e.g. https://YOUR_RESOURCE.openai.azure.com/
  azureDeployment: "",       // e.g. gpt-4o-mini
  azureApiVersion: "2024-10-21",
  openaiCompatibleUrl: "",   // e.g. http://localhost:11434/v1/chat/completions
  apiKey: "",
  model: "gpt-4o-mini",      // fallback model name for non-Azure providers
};

function loadConfig() {
  try {
    const raw = localStorage.getItem("intent-overlay-config");
    if (raw) return JSON.parse(raw);
  } catch {}
  return { ...DEFAULT_CONFIG };
}

function saveConfig(cfg) {
  localStorage.setItem("intent-overlay-config", JSON.stringify(cfg));
}

/**
 * Build the request payload based on provider type.
 */
function buildRequest(bodyText, cfg) {
  const systemPrompt = `あなたはビジネスメールの意図を分析するアシスタントです。
以下のルールで回答してください：
1. 相手の「本当の意図」を3つまでリスト形式で出力（各項目は1文以内）
2. 最後に「返信のヒント」を1行で出力
3. 出力はJSON配列で返す。例: [{"type":"intent","text":"..."},{"type":"hint","text":"..."}]`;

  const userPrompt = `以下のメール本文から、相手の意図を推定してください。\n\n---\n${bodyText}`;

  if (cfg.provider === "azure-openai") {
    return {
      url: `${cfg.azureEndpoint}/openai/deployments/${cfg.azureDeployment}/chat/completions?api-version=${cfg.azureApiVersion}`,
      headers: {
        "Content-Type": "application/json",
        "api-key": cfg.apiKey,
      },
      body: JSON.stringify({
        model: cfg.azureDeployment,
        messages: [
          { role: "system", content: systemPrompt },
          { role: "user", content: userPrompt },
        ],
        max_tokens: 512,
        temperature: 0.7,
      }),
    };
  }

  // OpenAI-compatible (Ollama, vLLM, etc.)
  return {
    url: cfg.openaiCompatibleUrl || `http://localhost:11434/v1/chat/completions`,
    headers: {
      "Content-Type": "application/json",
      ...(cfg.apiKey ? { Authorization: `Bearer ${cfg.apiKey}` } : {}),
    },
    body: JSON.stringify({
      model: cfg.model || "llama3.2",
      messages: [
        { role: "system", content: systemPrompt },
        { role: "user", content: userPrompt },
      ],
      max_tokens: 512,
      temperature: 0.7,
    }),
  };
}

/**
 * Call the LLM and parse JSON response into intent candidates.
 */
async function callLLM(bodyText) {
  const cfg = loadConfig();

  if (!cfg.apiKey && cfg.provider === "azure-openai") {
    throw new Error("Azure OpenAIのAPIキーが設定されていません。");
  }
  if (cfg.provider === "openai-compatible" && !cfg.openaiCompatibleUrl) {
    throw new Error("OpenAI互換エンドポイントが設定されていません。");
  }

  const req = buildRequest(bodyText, cfg);

  const response = await fetch(req.url, {
    method: "POST",
    headers: req.headers,
    body: req.body,
  });

  if (!response.ok) {
    const errBody = await response.text().catch(() => "");
    throw new Error(`APIエラー (${response.status}): ${errBody.slice(0, 200)}`);
  }

  const json = await response.json();

  // Extract text from the assistant message
  let rawText = "";
  if (json.choices && json.choices[0]) {
    rawText = json.choices[0].message?.content || "";
  } else if (json.message) {
    rawText = json.message.content || "";
  }

  // Try to parse JSON array from the response
  const parsed = parseLLMResponse(rawText);
  return parsed;
}

/**
 * Parse LLM output into structured candidates.
 */
function parseLLMResponse(text) {
  try {
    // Try extracting a JSON block if present
    const jsonMatch = text.match(/\[[\s\S]*\]/);
    if (jsonMatch) {
      const arr = JSON.parse(jsonMatch[0]);
      return arr.map((item) => ({
        type: item.type || "intent",
        text: item.text,
      }));
    }
  } catch {}

  // Fallback: split by lines and filter empty
  const lines = text
    .split(/\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  if (lines.length === 0) {
    return [{ type: "intent", text: "推論結果が空です。" }];
  }

  return lines.map((line, i) => ({
    type: i < 3 ? "intent" : "hint",
    text: line.replace(/^[\d・\-\*]+\s*/, ""),
  }));
}

/**
 * Fallback to rule-based inference when LLM is unavailable.
 */
function fallbackRuleBased(bodyText) {
  const text = bodyText.trim();
  if (!text) return [{ type: "intent", text: "本文が空のため、意図推定ができません。" }];

  const candidates = [];
  const hasDeadline = /期限|至急|急ぎ|本日中|明日まで|いつまで/.test(text);
  const hasDecision = /承認|判断|決裁|可否|方針/.test(text);
  const hasSchedule = /日程|調整|会議|打ち合わせ|候補日/.test(text);
  const hasActionRequest = /お願いします|ご対応|ご確認|ご連絡|ご返信/.test(text);
  const hasProblem = /不具合|エラー|障害|問題|困って/.test(text);

  if (hasDeadline) candidates.push({ type: "intent", text: "期限に間に合わせるため、優先度を上げた対応を求めている可能性があります。" });
  if (hasDecision) candidates.push({ type: "intent", text: "意思決定者としての判断または承認を期待している可能性があります。" });
  if (hasSchedule) candidates.push({ type: "intent", text: "具体的な日時を早めに確定したい意図がある可能性があります。" });
  if (hasActionRequest) candidates.push({ type: "intent", text: "次のアクションを明確化した返答を期待している可能性があります。" });
  if (hasProblem) candidates.push({ type: "intent", text: "課題の一次切り分けと、暫定対応の提示を求めている可能性があります。" });

  if (candidates.length === 0) {
    candidates.push({ type: "hint", text: "背景説明が中心のため、まず相手のゴールと期待するアクションを確認すると良さそうです。" });
    candidates.push({ type: "hint", text: "返信では『理解した要点 + 次アクション + 期限』の3点を示すと認識ズレを防げます。" });
  }

  const preview = text.slice(0, 140);
  candidates.push({ type: "intent", text: `本文要約（先頭抜粋）: ${preview}${text.length > 140 ? "..." : ""}` });

  return candidates.slice(0, 5);
}

export { loadConfig, saveConfig, callLLM, fallbackRuleBased };
