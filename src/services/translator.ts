import { LangCode, TranslatorConfig } from "../types";

interface ChatMessage {
  role: "system" | "user";
  content: string;
}

/**
 * Detects whether a paragraph is primarily Chinese ("zh") or English ("en").
 * Returns null if the text has too little meaningful language content (e.g., pure numbers/symbols).
 */
export function detectLanguage(text: string): LangCode | null {
  const trimmed = text.trim();
  if (!trimmed) return null;

  const zhMatches = trimmed.match(/[\u4e00-\u9fff]/g) ?? [];
  const enMatches = trimmed.match(/[A-Za-z]/g) ?? [];

  const zhCount = zhMatches.length;
  const enCount = enMatches.length;

  if (zhCount === 0 && enCount === 0) return null;

  // Chinese characters carry more information per character than Latin letters.
  if (zhCount >= 2 && zhCount * 2 >= enCount) return "zh";
  if (enCount >= 3 && enCount > zhCount * 2) return "en";
  if (zhCount > 0 && enCount === 0) return "zh";
  if (enCount > 0 && zhCount === 0) return "en";

  return zhCount * 2 >= enCount ? "zh" : "en";
}

export function oppositeLang(lang: LangCode): LangCode {
  return lang === "zh" ? "en" : "zh";
}

async function callChatCompletion(
  messages: ChatMessage[],
  config: TranslatorConfig,
  signal?: AbortSignal
): Promise<string> {
  const baseUrl = config.baseUrl.replace(/\/+$/, "");
  if (!baseUrl) {
    throw new Error("请先在设置中填写 API Base URL。");
  }
  if (!config.apiKey && config.provider !== "ollama") {
    throw new Error("请先在设置中填写 API Key。");
  }

  const headers: Record<string, string> = {
    "Content-Type": "application/json",
  };
  if (config.apiKey) {
    headers["Authorization"] = `Bearer ${config.apiKey}`;
  }

  const response = await fetch(`${baseUrl}/chat/completions`, {
    method: "POST",
    headers,
    signal,
    body: JSON.stringify({
      model: config.model,
      temperature: 0.2,
      messages,
    }),
  });

  if (!response.ok) {
    const detail = await response.text().catch(() => "");
    throw new Error(
      `翻译接口报错 (${response.status}): ${detail.slice(0, 180) || response.statusText}`
    );
  }

  const data = (await response.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };

  const result = data.choices?.[0]?.message?.content?.trim();
  if (!result) {
    throw new Error("模型返回内容为空，请检查模型名称或接口配置。");
  }
  return result;
}

/**
 * Full bidirectional translation (zh -> en or en -> zh).
 */
export async function translateFull(
  sourceText: string,
  sourceLang: LangCode,
  config: TranslatorConfig,
  signal?: AbortSignal
): Promise<string> {
  const extra = config.customPrompt.trim()
    ? `\n额外翻译要求：${config.customPrompt.trim()}`
    : "";

  const targetDesc = sourceLang === "zh" ? "自然、地道的英文" : "自然、流畅的简体中文";
  const sourceDesc = sourceLang === "zh" ? "中文" : "英文";

  const systemPrompt =
    `你是一名专业的中英双语翻译专家。请将用户提供的${sourceDesc}段落准确翻译为${targetDesc}。` +
    "只输出译文本身，不要包含任何解释、引号、前缀或 Markdown 标记。" +
    extra;

  return callChatCompletion(
    [
      { role: "system", content: systemPrompt },
      { role: "user", content: sourceText },
    ],
    config,
    signal
  );
}

/**
 * Diff-aware bidirectional incremental translation:
 * preserves unchanged phrasing in the existing target paragraph and only adjusts
 * what changed between oldSource and newSource.
 */
export async function translateIncremental(
  oldSource: string,
  newSource: string,
  oldTarget: string,
  sourceLang: LangCode,
  config: TranslatorConfig,
  signal?: AbortSignal
): Promise<string> {
  const extra = config.customPrompt.trim()
    ? `\n额外翻译要求：${config.customPrompt.trim()}`
    : "";

  const srcName = sourceLang === "zh" ? "中文" : "英文";
  const tgtName = sourceLang === "zh" ? "英文" : "中文";

  const systemPrompt =
    `你是一名专业的中英双语编辑。用户修改了${srcName}段落，请你根据${srcName}的变化，对原有的${tgtName}段落进行**最小化同步修改**。\n` +
    "规则：\n" +
    `1. 仔细比对「原${srcName}」和「新${srcName}」的差异。\n` +
    `2. 尽量保留「原${tgtName}」中未变动部分的措辞、术语和风格，只修改、增补或删减与变动对应的${tgtName}部分。\n` +
    `3. 确保最终${tgtName}语句通顺、语法自然。\n` +
    `4. 只输出更新后的完整${tgtName}段落，不要输出解释、对比说明、引号或 Markdown 标记。` +
    extra;

  const userPrompt = [
    `【原${srcName}】`,
    oldSource,
    "",
    `【新${srcName}】`,
    newSource,
    "",
    `【原${tgtName}】`,
    oldTarget,
  ].join("\n");

  return callChatCompletion(
    [
      { role: "system", content: systemPrompt },
      { role: "user", content: userPrompt },
    ],
    config,
    signal
  );
}

/**
 * Fetches available model IDs from the configured OpenAI-compatible `/models` endpoint.
 */
export async function fetchAvailableModels(
  baseUrlRaw: string,
  apiKey: string
): Promise<string[]> {
  const baseUrl = baseUrlRaw.replace(/\/+$/, "");
  if (!baseUrl) {
    throw new Error("请先填写 API Base URL。");
  }

  const headers: Record<string, string> = {};
  if (apiKey) {
    headers["Authorization"] = `Bearer ${apiKey}`;
  }

  const response = await fetch(`${baseUrl}/models`, {
    method: "GET",
    headers,
  });

  if (!response.ok) {
    const detail = await response.text().catch(() => "");
    throw new Error(
      `获取模型列表失败 (${response.status}): ${detail.slice(0, 120) || response.statusText}`
    );
  }

  const payload = (await response.json()) as {
    data?: Array<{ id?: string }>;
  };

  const ids = (payload.data ?? [])
    .map((item) => item.id?.trim())
    .filter((id): id is string => Boolean(id));

  return Array.from(new Set(ids)).sort((a, b) => a.localeCompare(b));
}
