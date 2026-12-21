import { TranslatorConfig } from "../types";

interface ChatMessage {
  role: "system" | "user";
  content: string;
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
    throw new Error(`翻译接口报错 (${response.status}): ${detail.slice(0, 180) || response.statusText}`);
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
 * Full translation for a newly bound Chinese paragraph.
 */
export async function translateFull(
  zhText: string,
  config: TranslatorConfig,
  signal?: AbortSignal
): Promise<string> {
  const extra = config.customPrompt.trim()
    ? `\n额外翻译要求：${config.customPrompt.trim()}`
    : "";

  const systemPrompt =
    "你是一名专业的中英双语翻译专家。请将用户提供的中文段落准确、自然、地道地翻译为英文。" +
    "只输出英文译文本身，不要包含任何解释、引号、前缀或 Markdown 标记。" +
    extra;

  return callChatCompletion(
    [
      { role: "system", content: systemPrompt },
      { role: "user", content: zhText },
    ],
    config,
    signal
  );
}

/**
 * Diff-aware incremental translation: preserves unchanged parts of the existing English
 * translation (including any manual edits) and only adjusts what changed in the Chinese text.
 */
export async function translateIncremental(
  oldZh: string,
  newZh: string,
  oldEn: string,
  config: TranslatorConfig,
  signal?: AbortSignal
): Promise<string> {
  const extra = config.customPrompt.trim()
    ? `\n额外翻译要求：${config.customPrompt.trim()}`
    : "";

  const systemPrompt =
    "你是一名专业的中英双语编辑。用户修改了中文原文，请你根据中文的变化，对原有的英文译文进行**最小化同步修改**。\n" +
    "规则：\n" +
    "1. 仔细比对「原中文」和「新中文」的差异。\n" +
    "2. 尽量保留「原英文」中未变动部分的措辞、术语和风格，只修改、增补或删减与中文变动对应的英文部分。\n" +
    "3. 确保最终英文语句通顺、语法正确。\n" +
    "4. 只输出更新后的完整英文段落，不要输出解释、对比说明、引号或 Markdown 标记。" +
    extra;

  const userPrompt = [
    "【原中文】",
    oldZh,
    "",
    "【新中文】",
    newZh,
    "",
    "【原英文】",
    oldEn,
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
    throw new Error(`获取模型列表失败 (${response.status}): ${detail.slice(0, 120) || response.statusText}`);
  }

  const payload = (await response.json()) as {
    data?: Array<{ id?: string }>;
  };

  const ids = (payload.data ?? [])
    .map((item) => item.id?.trim())
    .filter((id): id is string => Boolean(id));

  return Array.from(new Set(ids)).sort((a, b) => a.localeCompare(b));
}
