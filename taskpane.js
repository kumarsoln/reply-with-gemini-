/* global Office */

const STORAGE_KEY = "gemini_outlook_api_key";
const STORAGE_MODEL = "gemini_outlook_model";

let selectedIntent = "Reply professionally and concisely, addressing all key points.";
let currentEmail = { subject: "", from: "", body: "", isCompose: false, isMobile: false };

const els = {
  modeBadge: document.getElementById("modeBadge"),
  toggleSettingsBtn: document.getElementById("toggleSettingsBtn"),
  settingsPanel: document.getElementById("settingsPanel"),
  apiKeyInput: document.getElementById("apiKeyInput"),
  modelSelect: document.getElementById("modelSelect"),
  saveSettingsBtn: document.getElementById("saveSettingsBtn"),
  refreshEmailBtn: document.getElementById("refreshEmailBtn"),
  emailSubject: document.getElementById("emailSubject"),
  emailFrom: document.getElementById("emailFrom"),
  intentChips: document.getElementById("intentChips"),
  customPrompt: document.getElementById("customPrompt"),
  generateBtn: document.getElementById("generateBtn"),
  statusBanner: document.getElementById("statusBanner"),
  draftSection: document.getElementById("draftSection"),
  draftOutput: document.getElementById("draftOutput"),
  copyBtn: document.getElementById("copyBtn"),
  replyModeRow: document.getElementById("replyModeRow"),
  replyAllCheckbox: document.getElementById("replyAllCheckbox"),
  insertBtn: document.getElementById("insertBtn")
};

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    currentEmail.isMobile =
      info.platform === Office.PlatformType.iOS ||
      info.platform === Office.PlatformType.Android ||
      /iPhone|iPad|iPod|Android/i.test(navigator.userAgent);

    loadSettings();
    bindEvents();
    readCurrentItem();

    if (Office.context.mailbox.addHandlerAsync) {
      Office.context.mailbox.addHandlerAsync(
        Office.EventType.ItemChanged,
        () => readCurrentItem()
      );
    }
  } else {
    showStatus("Open this page inside Microsoft Outlook.", "error");
  }
});

function loadSettings() {
  const savedKey = localStorage.getItem(STORAGE_KEY) || "";
  const savedModel = localStorage.getItem(STORAGE_MODEL) || "gemini-3.5-flash-lite";
  els.apiKeyInput.value = savedKey;
  els.modelSelect.value = savedModel;
  if (!savedKey) {
    els.settingsPanel.classList.remove("hidden");
  }
}

function bindEvents() {
  els.toggleSettingsBtn.addEventListener("click", () => {
    els.settingsPanel.classList.toggle("hidden");
  });

  els.saveSettingsBtn.addEventListener("click", () => {
    const key = els.apiKeyInput.value.trim();
    const model = els.modelSelect.value;
    localStorage.setItem(STORAGE_KEY, key);
    localStorage.setItem(STORAGE_MODEL, model);
    els.settingsPanel.classList.add("hidden");
    showStatus("Settings saved.", "info");
  });

  els.refreshEmailBtn.addEventListener("click", readCurrentItem);

  els.intentChips.addEventListener("click", (e) => {
    const btn = e.target.closest(".chip");
    if (!btn) return;
    document.querySelectorAll(".chip").forEach((c) => c.classList.remove("active"));
    btn.classList.add("active");
    selectedIntent = btn.dataset.intent;
  });

  els.generateBtn.addEventListener("click", generateReply);
  els.insertBtn.addEventListener("click", insertReply);

  els.copyBtn.addEventListener("click", async () => {
    const copied = await copyToClipboard(els.draftOutput.value);
    showStatus(copied ? "Copied to clipboard." : "Copy failed. Select the draft and copy it manually.", copied ? "info" : "error");
  });
}

function readCurrentItem() {
  const item = Office.context.mailbox.item;
  if (!item) {
    els.emailSubject.textContent = "No email selected";
    els.emailFrom.textContent = "";
    return;
  }

  const isCompose = typeof item.subject?.getAsync === "function";
  currentEmail.isCompose = isCompose;
  els.modeBadge.textContent = isCompose ? "Compose Mode" : "Read Mode";

  if (currentEmail.isMobile) {
    els.replyModeRow.classList.add("hidden");
    els.insertBtn.textContent = "Copy Draft & Close";
  } else {
    els.replyModeRow.classList.toggle("hidden", isCompose);
    els.insertBtn.textContent = isCompose
      ? "Insert into Email Body"
      : "Open Reply with Draft";
  }

  if (isCompose) {
    item.subject.getAsync((res) => {
      currentEmail.subject =
        res.status === Office.AsyncResultStatus.Succeeded ? res.value : "(No subject)";
      els.emailSubject.textContent = currentEmail.subject || "(No subject)";
    });
    els.emailFrom.textContent = "Drafting in compose window";
  } else {
    currentEmail.subject = item.subject || "(No subject)";
    const fromName = item.from ? item.from.displayName || item.from.emailAddress || "" : "";
    currentEmail.from = fromName;
    els.emailSubject.textContent = currentEmail.subject;
    els.emailFrom.textContent = fromName ? `From: ${fromName}` : "";
  }

  item.body.getAsync(Office.CoercionType.Text, (result) => {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
      currentEmail.body = (result.value || "").trim().slice(0, 12000);
    } else {
      currentEmail.body = "";
    }
  });
}

async function callGemini(apiKey, model, systemPrompt, userPrompt) {
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;
  const response = await fetch(endpoint, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-goog-api-key": apiKey
    },
    body: JSON.stringify({
      system_instruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: "user", parts: [{ text: userPrompt }] }]
    })
  });
  const data = await response.json();
  if (!response.ok) {
    const err = new Error(data?.error?.message || `HTTP ${response.status}`);
    err.status = response.status;
    throw err;
  }
  return (
    data?.candidates?.[0]?.content?.parts
      ?.map((p) => p.text || "")
      .join("")
      .trim() || ""
  );
}

async function generateReply() {
  const apiKey = (localStorage.getItem(STORAGE_KEY) || "").trim();
  const primaryModel = localStorage.getItem(STORAGE_MODEL) || "gemini-3.5-flash-lite";

  if (!apiKey) {
    els.settingsPanel.classList.remove("hidden");
    showStatus("Please enter and save your Gemini API key first.", "error");
    return;
  }

  els.generateBtn.disabled = true;
  els.generateBtn.textContent = "Generating...";
  hideStatus();

  const extra = els.customPrompt.value.trim();
  const systemPrompt = [
    "You are an expert VFX production and email assistant inside Microsoft Outlook.",
    "Write only the email reply body (no subject line, no markdown code fences, no commentary).",
    "Preserve all shot codes, package names, and version numbers verbatim.",
    "Do NOT include any closing, sign-off, or signature (such as Best regards, Thanks, name, title, or phone number) because Outlook already adds the user signature automatically."
  ].join(" ");

  const userPrompt = [
    `Intent: ${selectedIntent}`,
    extra ? `Additional instructions: ${extra}` : "",
    `Subject: ${currentEmail.subject}`,
    currentEmail.from ? `Sender: ${currentEmail.from}` : "",
    `Email content:\n${currentEmail.body || "(Empty body)"}`
  ]
    .filter(Boolean)
    .join("\n\n");

  try {
    let replyText;
    try {
      replyText = await callGemini(apiKey, primaryModel, systemPrompt, userPrompt);
    } catch (err) {
      if ((err.status === 503 || err.status === 429) && primaryModel !== "gemini-3.5-flash-lite") {
        replyText = await callGemini(apiKey, "gemini-3.5-flash-lite", systemPrompt, userPrompt);
      } else {
        throw err;
      }
    }

    if (!replyText) {
      throw new Error("Gemini returned an empty response.");
    }

    els.draftOutput.value = replyText;
    els.draftSection.classList.remove("hidden");
  } catch (err) {
    showStatus(`Error: ${err.message}`, "error");
  } finally {
    els.generateBtn.disabled = false;
    els.generateBtn.textContent = "Generate Reply";
  }
}

async function copyToClipboard(text) {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // Fall back to execCommand for iOS WKWebView
  }
  try {
    els.draftOutput.focus();
    els.draftOutput.select();
    els.draftOutput.setSelectionRange(0, text.length);
    return document.execCommand("copy");
  } catch {
    return false;
  }
}

function escapeHtml(text) {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\n/g, "<br/>");
}

async function insertReply() {
  const item = Office.context.mailbox.item;
  const draft = els.draftOutput.value.trim();
  if (!item || !draft) return;

  if (currentEmail.isMobile) {
    if (!await copyToClipboard(draft)) {
      showStatus("Copy failed. Select the draft and copy it manually.", "error");
      return;
    }
    showStatus("Copied! Closing...", "info");
    setTimeout(() => {
      if (Office.context.ui && typeof Office.context.ui.closeContainer === "function") {
        Office.context.ui.closeContainer();
      }
    }, 250);
    return;
  }

  const htmlBody = `<div style="font-family: Calibri, Arial, sans-serif; font-size: 11pt;">${escapeHtml(draft)}</div>`;

  if (currentEmail.isCompose) {
    item.body.setSelectedDataAsync(
      htmlBody,
      { coercionType: Office.CoercionType.Html },
      (res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          showStatus("Inserted into your draft.", "info");
        } else {
          showStatus(`Could not insert: ${res.error.message}`, "error");
        }
      }
    );
  } else {
    if (els.replyAllCheckbox.checked && typeof item.displayReplyAllForm === "function") {
      item.displayReplyAllForm({ htmlBody });
    } else {
      item.displayReplyForm({ htmlBody });
    }
  }
}

function showStatus(msg, type = "info") {
  els.statusBanner.textContent = msg;
  els.statusBanner.className = `status-banner ${type}`;
  els.statusBanner.classList.remove("hidden");
}

function hideStatus() {
  els.statusBanner.classList.add("hidden");
}
