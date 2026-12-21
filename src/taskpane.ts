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

function statusMeta(pair: SyncPair): { label: string; cls: string } {
  const dirLabel =
    pair.activeSource === "en"
      ? "英→中"
      : pair.activeSource === "zh"
      ? "中→英"
      : "";

  const status: SyncPairStatus = pair.status;
  switch (status) {
    case "synced":
      return { label: "双向已同步", cls: "badge-ok" };
    case "typing":
      return { label: dirLabel ? `${dirLabel} 编辑中...` : "编辑中...", cls: "badge-warn" };
    case "translating":
      return {
        label: dirLabel ? `${dirLabel} 同步中...` : "同步翻译中...",
        cls: "badge-info",
      };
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
  const batchBar = $("batch-bar");
  batchBar.classList.toggle("hidden", pairs.length === 0);
  const container = $("pair-list");

  if (pairs.length === 0) {
    container.innerHTML =
      '<div class="empty-state">暂无已绑定段落。<br />直接输入新段落，或选中已有段落点击上方按钮即可开始。</div>';
    return;
  }

  container.innerHTML = pairs
    .map((pair) => {
      const { label, cls } = statusMeta(pair);
      const topText =
        pair.originLang === "zh"
          ? pair.currentZh || pair.currentEn || "(空段落)"
          : pair.currentEn || pair.currentZh || "(空段落)";
      const dirTag = pair.originLang === "zh" ? "中⇄英" : "英⇄中";
      const snippet = escapeHtml(topText);
      const errorHtml = pair.error
        ? `<div class="pair-error">${escapeHtml(pair.error)}</div>`
        : "";
      return `
        <div class="pair-item" data-id="${escapeHtml(pair.id)}">
          <div class="pair-top">
            <span class="pair-index">段落 #${pair.order} · ${dirTag}</span>
            <span class="badge ${cls}">${label}</span>
          </div>
          <div class="pair-snippet">${snippet}</div>
          ${errorHtml}
          <div class="pair-actions">
            <button type="button" data-action="focus" data-id="${escapeHtml(pair.id)}">定位</button>
            <button type="button" data-action="sync-zh" data-id="${escapeHtml(pair.id)}">中→英</button>
            <button type="button" data-action="sync-en" data-id="${escapeHtml(pair.id)}">英→中</button>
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
  const autoNewToggle = $("toggle-autonew") as HTMLInputElement;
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
  autoNewToggle.checked = config.autoTranslateNew;
  debounceLabel.textContent = `停顿 ${(config.debounceMs / 1000).toFixed(1)} 秒后自动增量更新对应段落`;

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
    showToast(config.autoSync ? "已开启中英双向实时同步" : "已暂停双向实时同步");
  });

  autoNewToggle.addEventListener("change", () => {
    config = { ...config, autoTranslateNew: autoNewToggle.checked };
    saveConfig(config);
    showToast(config.autoTranslateNew ? "已开启新增段落自动翻译" : "已关闭新增段落自动翻译");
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
    debounceLabel.textContent = `停顿 ${(debounceMs / 1000).toFixed(1)} 秒后自动增量更新对应段落`;
    showToast("设置已保存");
  });
}

function bindActions(): void {
  const translateBtn = $("btn-translate") as HTMLButtonElement;
  translateBtn.addEventListener("click", async () => {
    translateBtn.disabled = true;
    const originalLabel = translateBtn.textContent;
    translateBtn.textContent = "正在识别并翻译...";
    try {
      await engine.translateAndBindCurrentParagraph();
      showToast("翻译完成并已建立双向实时绑定");
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      showToast(msg, true);
    } finally {
      translateBtn.disabled = false;
      translateBtn.textContent = originalLabel;
    }
  });

  const translateAllBtn = $("btn-translate-all") as HTMLButtonElement;
  translateAllBtn.addEventListener("click", async () => {
    translateAllBtn.disabled = true;
    const originalLabel = translateAllBtn.textContent;
    translateAllBtn.textContent = "正在逐段翻译全文...";
    try {
      const count = await engine.translateAllUnboundParagraphs();
      showToast(
        count > 0
          ? `已完成 ${count} 个未绑定段落的自动互译`
          : "文档中没有需要翻译的未绑定段落"
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      showToast(msg, true);
    } finally {
      translateAllBtn.disabled = false;
      translateAllBtn.textContent = originalLabel;
    }
  });

  $("btn-scan").addEventListener("click", async () => {
    try {
      const pairs = await engine.scanDocument(true);
      showToast(`扫描完成，发现 ${pairs.length} 组已绑定段落`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  });

  const bindTwoStepButton = (
    buttonId: string,
    defaultLabel: string,
    confirmLabel: string,
    action: () => Promise<void>
  ) => {
    const btn = $(buttonId) as HTMLButtonElement;
    let resetTimer: ReturnType<typeof setTimeout> | null = null;
    let armed = false;

    const reset = () => {
      armed = false;
      btn.classList.remove("confirming");
      btn.textContent = defaultLabel;
      if (resetTimer) {
        clearTimeout(resetTimer);
        resetTimer = null;
      }
    };

    btn.addEventListener("click", async () => {
      if (!armed) {
        armed = true;
        btn.classList.add("confirming");
        btn.textContent = confirmLabel;
        resetTimer = setTimeout(reset, 4000);
        return;
      }
      reset();
      btn.disabled = true;
      try {
        await action();
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true);
      } finally {
        btn.disabled = false;
      }
    });
  };

  bindTwoStepButton("btn-unbind-all", "全部解绑", "确认全部解绑?", async () => {
    const count = await engine.unbindAllPairs();
    showToast(`已解除全部 ${count} 组绑定（中英文内容均保留）`);
  });

  bindTwoStepButton("btn-delete-all-zh", "删全部中文", "确认删中文?", async () => {
    const count = await engine.deleteAllByLanguage("zh");
    showToast(`已删除全部 ${count} 段中文（已保留所有英文并解绑）`);
  });

  bindTwoStepButton("btn-delete-all-en", "删全部英文", "确认删英文?", async () => {
    const count = await engine.deleteAllByLanguage("en");
    showToast(`已删除全部 ${count} 段英文（已保留所有中文并解绑）`);
  });

  $("pair-list").addEventListener("click", async (e) => {
    const target = (e.target as HTMLElement).closest(
      "button[data-action]"
    ) as HTMLButtonElement | null;
    if (!target) return;
    const action = target.dataset.action;
    const id = target.dataset.id;
    if (!id) return;

    try {
      if (action === "focus") {
        await engine.focusPair(id);
      } else if (action === "sync-zh") {
        await engine.syncPairNow(id, "zh");
        showToast("已根据中文同步更新英文");
      } else if (action === "sync-en") {
        await engine.syncPairNow(id, "en");
        showToast("已根据英文同步更新中文");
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
    void engine.scanDocument(true).then(() => {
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
