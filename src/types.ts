export type LangCode = "zh" | "en";

export type SyncPairStatus = "synced" | "typing" | "translating" | "error";

export interface TranslatorConfig {
  provider: string;
  baseUrl: string;
  apiKey: string;
  model: string;
  debounceMs: number;
  autoSync: boolean;
  /** Automatically detect and translate newly added unbound paragraphs */
  autoTranslateNew: boolean;
  customPrompt: string;
}

export interface SyncPair {
  id: string;
  /** 1-based display order in document */
  order: number;
  /** Which language was the original paragraph on top */
  originLang: LangCode;
  /** Last synced Chinese text */
  lastZh: string;
  /** Latest Chinese text observed in Word */
  currentZh: string;
  /** Last synced English text */
  lastEn: string;
  /** Latest English text observed in Word */
  currentEn: string;
  /** Which side was most recently edited by the user */
  activeSource?: LangCode;
  status: SyncPairStatus;
  error?: string;
  updatedAt: number;
}

export interface ProviderPreset {
  id: string;
  label: string;
  baseUrl: string;
  defaultModel: string;
  needsApiKey: boolean;
}
