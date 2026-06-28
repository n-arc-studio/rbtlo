const statusEl = document.getElementById("status");
const analyzeBtn = document.getElementById("analyzeBtn");
const overlayEl = document.getElementById("overlay");
const closeBtn = document.getElementById("closeBtn");
const suggestionsEl = document.getElementById("suggestions");

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) {
    setStatus("Outlook上で実行してください。");
    analyzeBtn.disabled = true;
    return;
  }

  setStatus("準備完了。本文を解析できます。");
  analyzeBtn.addEventListener("click", analyzeCurrentMessage);
  closeBtn.addEventListener("click", () => overlayEl.classList.add("hidden"));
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

function inferIntentCandidates(bodyText) {
  const text = bodyText.trim();
  if (!text) {
    return ["本文が空のため、意図推定ができません。"];
  }

  const candidates = [];
  const hasDeadline = /期限|至急|急ぎ|本日中|明日まで|いつまで/.test(text);
  const hasDecision = /承認|判断|決裁|可否|方針/.test(text);
  const hasSchedule = /日程|調整|会議|打ち合わせ|候補日/.test(text);
  const hasActionRequest = /お願いします|ご対応|ご確認|ご連絡|ご返信/.test(text);
  const hasProblem = /不具合|エラー|障害|問題|困って/.test(text);

  if (hasDeadline) {
    candidates.push("期限に間に合わせるため、優先度を上げた対応を求めている可能性があります。");
  }
  if (hasDecision) {
    candidates.push("意思決定者としての判断または承認を期待している可能性があります。");
  }
  if (hasSchedule) {
    candidates.push("具体的な日時を早めに確定したい意図がある可能性があります。");
  }
  if (hasActionRequest) {
    candidates.push("次のアクションを明確化した返答を期待している可能性があります。");
  }
  if (hasProblem) {
    candidates.push("課題の一次切り分けと、暫定対応の提示を求めている可能性があります。");
  }

  if (candidates.length === 0) {
    candidates.push("背景説明が中心のため、まず相手のゴールと期待するアクションを確認すると良さそうです。");
    candidates.push("返信では『理解した要点 + 次アクション + 期限』の3点を示すと認識ズレを防げます。");
  }

  const preview = text.slice(0, 140);
  candidates.push(`本文要約（先頭抜粋）: ${preview}${text.length > 140 ? "..." : ""}`);

  return candidates.slice(0, 5);
}

async function analyzeCurrentMessage() {
  analyzeBtn.disabled = true;
  setStatus("本文を取得して解析中...");

  try {
    const bodyText = await getBodyText();
    const suggestions = inferIntentCandidates(bodyText);
    renderSuggestions(suggestions);
    overlayEl.classList.remove("hidden");
    setStatus("解析が完了しました。");
  } catch (error) {
    setStatus(`エラー: ${error.message}`);
  } finally {
    analyzeBtn.disabled = false;
  }
}

function renderSuggestions(items) {
  suggestionsEl.innerHTML = "";
  items.forEach((item) => {
    const li = document.createElement("li");
    li.textContent = item;
    suggestionsEl.appendChild(li);
  });
}
