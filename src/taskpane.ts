import "./styles.css";
import { loadConfig, PROVIDER_PRESETS, saveConfig } from "./services/config";
import { fetchAvailableModels } from "./services/translator";
import { isWordHost, WordLiveSyncEngine } from "./services/wordSync";
import { SyncPair, SyncPairStatus, TranslatorConfig } from "./types";

let config: TranslatorConfig = loadConfig();
let toastTimer: ReturnType<typeof setTimeout> | null = null;

const engine = new WordLiveSyncEngine(
  () => config,
  (pairs) => renderPairs(pairs)
);

function $(id: string): HTMLElement {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing element #${id}`);
  return el;
}

function showToast(message: string, isError = false): void {
  const toast = $("toast");
  toast.textContent = message;
  toast.classList.remove("hidden", "error");
  if (isError) toast.classList.add("error");

  if (toastTimer) clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    toast.classList.add("hidden");
  }, isError ? 5000 : 2800);
}

function statusMeta(status: SyncPairStatus): { label: string; cls: string } {
  switch (status) {
    case "synced":
      return { label: "已同步", cls: "badge-ok" };
    case "typing":
      return { label: "编辑中...", cls: "badge-warn" };
    case "translating":
      return { label: "同步翻译中...", cls: "badge-info" };
    case "error":
      return { label: "同步失败", cls: "badge-err" };
  }
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderPairs(pairs: SyncPair[]): void {
  $("pair-count").textContent = String(pairs.length);
  const container = $("pair-list");

  if (pairs.length === 0) {
    container.innerHTML =
      '<div class="empty-state">暂无已绑定段落。<br />选中一段中文并点击上方按钮开始。</div>';
    return;
  }

  container.innerHTML = pairs
    .map((pair) => {
      const { label, cls } = statusMeta(pair.status);
      const snippet = escapeHtml(pair.currentZh || "(空段落)");
      const errorHtml = pair.error
        ? `<div class="pair-error">${escapeHtml(pair.error)}</div>`
        : "";
      return `
        <div class="pair-item" data-id="${escapeHtml(pair.id)}">
          <div class="pair-top">
            <span class="pair-index">段落 #${pair.order}</span>
            <span class="badge ${cls}">${label}</span>
          </div>
          <div class="pair-snippet">${snippet}</div>
          ${errorHtml}
          <div class="pair-actions">
            <button type="button" data-action="focus" data-id="${escapeHtml(pair.id)}">定位</button>
            <button type="button" data-action="sync" data-id="${escapeHtml(pair.id)}">立即同步</button>
            <button type="button" class="danger" data-action="unbind" data-id="${escapeHtml(pair.id)}">解绑</button>
          </div>
        </div>
      `;
    })
    .join("");
}

function initSettingsForm(): void {
  const providerSelect = $("input-provider") as HTMLSelectElement;
  const baseUrlInput = $("input-baseurl") as HTMLInputElement;
  const apiKeyInput = $("input-apikey") as HTMLInputElement;
  const modelInput = $("input-model") as HTMLInputElement;
  const debounceInput = $("input-debounce") as HTMLInputElement;
  const promptInput = $("input-prompt") as HTMLTextAreaElement;
  const autoSyncToggle = $("toggle-autosync") as HTMLInputElement;
  const debounceLabel = $("debounce-label");

  providerSelect.innerHTML = PROVIDER_PRESETS.map(
    (p) => `<option value="${p.id}">${p.label}</option>`
  ).join("");

  providerSelect.value = config.provider;
  baseUrlInput.value = config.baseUrl;
  apiKeyInput.value = config.apiKey;
  modelInput.value = config.model;
  debounceInput.value = String(config.debounceMs);
  promptInput.value = config.customPrompt;
  autoSyncToggle.checked = config.autoSync;
  debounceLabel.textContent = `停顿 ${(config.debounceMs / 1000).toFixed(1)} 秒后触发增量更新`;

  // Auto-open settings panel on first launch if API Key is empty
  if (!config.apiKey && config.provider !== "ollama") {
    ($("settings-details") as HTMLDetailsElement).open = true;
  }

  providerSelect.addEventListener("change", () => {
    const preset = PROVIDER_PRESETS.find((p) => p.id === providerSelect.value);
    if (preset && preset.id !== "custom") {
      baseUrlInput.value = preset.baseUrl;
      modelInput.value = preset.defaultModel;
    }
  });

  const fetchModelsBtn = $("btn-fetch-models") as HTMLButtonElement;
  const fetchedModelsSelect = $("select-fetched-models") as HTMLSelectElement;

  fetchModelsBtn.addEventListener("click", async () => {
    fetchModelsBtn.disabled = true;
    fetchModelsBtn.textContent = "拉取中...";
    try {
      const models = await fetchAvailableModels(
        baseUrlInput.value.trim(),
        apiKeyInput.value.trim()
      );
      if (models.length === 0) {
        showToast("接口未返回可用模型列表，请手动填写模型名", true);
        return;
      }
      fetchedModelsSelect.innerHTML =
        `<option value="">— 选择一个可用模型 (${models.length}个) —</option>` +
        models
          .map((m) => `<option value="${escapeHtml(m)}">${escapeHtml(m)}</option>`)
          .join("");
      fetchedModelsSelect.classList.remove("hidden");
      showToast(`已拉取到 ${models.length} 个可用模型，请从下拉框选择`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    } finally {
      fetchModelsBtn.disabled = false;
      fetchModelsBtn.textContent = "拉取可用模型";
    }
  });

  fetchedModelsSelect.addEventListener("change", () => {
    if (fetchedModelsSelect.value) {
      modelInput.value = fetchedModelsSelect.value;
    }
  });

  autoSyncToggle.addEventListener("change", () => {
    config = { ...config, autoSync: autoSyncToggle.checked };
    saveConfig(config);
    showToast(config.autoSync ? "已开启自动实时同步" : "已暂停自动实时同步");
  });

  $("settings-form").addEventListener("submit", (e) => {
    e.preventDefault();
    const debounceMs = Math.min(5000, Math.max(400, Number(debounceInput.value) || 1200));
    config = {
      ...config,
      provider: providerSelect.value,
      baseUrl: baseUrlInput.value.trim(),
      apiKey: apiKeyInput.value.trim(),
      model: modelInput.value.trim(),
      debounceMs,
      customPrompt: promptInput.value.trim(),
    };
    saveConfig(config);
    debounceLabel.textContent = `停顿 ${(debounceMs / 1000).toFixed(1)} 秒后触发增量更新`;
    showToast("设置已保存");
  });
}

function bindActions(): void {
  const translateBtn = $("btn-translate") as HTMLButtonElement;
  translateBtn.addEventListener("click", async () => {
    translateBtn.disabled = true;
    const originalLabel = translateBtn.textContent;
    translateBtn.textContent = "正在翻译并绑定...";
    try {
      await engine.translateAndBindCurrentParagraph();
      showToast("翻译完成并已建立实时绑定");
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      showToast(msg, true);
    } finally {
      translateBtn.disabled = false;
      translateBtn.textContent = originalLabel;
    }
  });

  $("btn-scan").addEventListener("click", async () => {
    try {
      const pairs = await engine.scanDocument();
      showToast(`扫描完成，发现 ${pairs.length} 组已绑定段落`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  });

  $("pair-list").addEventListener("click", async (e) => {
    const target = (e.target as HTMLElement).closest("button[data-action]") as HTMLButtonElement | null;
    if (!target) return;
    const action = target.dataset.action;
    const id = target.dataset.id;
    if (!id) return;

    try {
      if (action === "focus") {
        await engine.focusPair(id);
      } else if (action === "sync") {
        await engine.syncPairNow(id);
        showToast("已重新同步英文译文");
      } else if (action === "unbind") {
        await engine.unbindPair(id);
        showToast("已解除绑定（保留文本内容）");
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  });
}

function bootstrap(): void {
  initSettingsForm();
  bindActions();

  const hostBadge = $("host-badge");
  if (isWordHost()) {
    hostBadge.textContent = "已连接 Word";
    hostBadge.className = "badge badge-ok";
    void engine.scanDocument().then(() => {
      engine.startWatching();
    });
  } else {
    hostBadge.textContent = "浏览器预览模式";
    hostBadge.className = "badge badge-muted";
  }
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  Office.onReady(() => {
    bootstrap();
  });
} else {
  window.addEventListener("DOMContentLoaded", bootstrap);
}
