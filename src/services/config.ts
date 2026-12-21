import { ProviderPreset, TranslatorConfig } from "../types";

const STORAGE_KEY = "wlt_translator_config_v1";

export const PROVIDER_PRESETS: ProviderPreset[] = [
  {
    id: "deepseek",
    label: "DeepSeek",
    baseUrl: "https://api.deepseek.com/v1",
    defaultModel: "deepseek-chat",
    needsApiKey: true,
  },
  {
    id: "openai",
    label: "OpenAI",
    baseUrl: "https://api.openai.com/v1",
    defaultModel: "gpt-4o-mini",
    needsApiKey: true,
  },
  {
    id: "gemini",
    label: "Gemini (OpenAI 兼容)",
    baseUrl: "https://generativelanguage.googleapis.com/v1beta/openai",
    defaultModel: "gemini-2.5-flash",
    needsApiKey: true,
  },
  {
    id: "dashscope",
    label: "通义千问 (DashScope)",
    baseUrl: "https://dashscope.aliyuncs.com/compatible-mode/v1",
    defaultModel: "qwen-plus",
    needsApiKey: true,
  },
  {
    id: "ollama",
    label: "Ollama (本地模型)",
    baseUrl: "http://localhost:11434/v1",
    defaultModel: "qwen2.5:7b",
    needsApiKey: false,
  },
  {
    id: "custom",
    label: "自定义 OpenAI 兼容接口",
    baseUrl: "https://api.openai.com/v1",
    defaultModel: "gpt-4o-mini",
    needsApiKey: true,
  },
];

export const DEFAULT_CONFIG: TranslatorConfig = {
  provider: "deepseek",
  baseUrl: "https://api.deepseek.com/v1",
  apiKey: "",
  model: "deepseek-chat",
  debounceMs: 1200,
  autoSync: true,
  autoTranslateNew: true,
  customPrompt: "",
};

export function loadConfig(): TranslatorConfig {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return { ...DEFAULT_CONFIG };
    const parsed = JSON.parse(raw) as Partial<TranslatorConfig>;
    return { ...DEFAULT_CONFIG, ...parsed };
  } catch {
    return { ...DEFAULT_CONFIG };
  }
}

export function saveConfig(config: TranslatorConfig): void {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(config));
}
