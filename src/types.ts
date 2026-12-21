export type SyncPairStatus = "synced" | "typing" | "translating" | "error";

export interface TranslatorConfig {
  provider: string;
  baseUrl: string;
  apiKey: string;
  model: string;
  debounceMs: number;
  autoSync: boolean;
  customPrompt: string;
}

export interface SyncPair {
  id: string;
  /** 1-based display order in document */
  order: number;
  /** Last Chinese text that was successfully translated */
  lastZh: string;
  /** Latest Chinese text observed in the Word document */
  currentZh: string;
  /** Latest English text in the paired content control */
  lastEn: string;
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
