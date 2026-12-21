import { LangCode, SyncPair, TranslatorConfig } from "../types";
import {
  detectLanguage,
  oppositeLang,
  translateFull,
  translateIncremental,
} from "./translator";

const ZH_TAG_PREFIX = "wlt:zh:";
const EN_TAG_PREFIX = "wlt:en:";
const POLL_INTERVAL_MS = 700;
const ECHO_SUPPRESS_MS = 1800;

function generatePairId(): string {
  return `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
}

function tagFor(lang: LangCode, id: string): string {
  return `${lang === "zh" ? ZH_TAG_PREFIX : EN_TAG_PREFIX}${id}`;
}

function metaFor(lang: LangCode): { title: string; color: string } {
  return lang === "zh"
    ? { title: "中文", color: "#0f6cbd" }
    : { title: "English", color: "#107c10" };
}

/**
 * Avoids triggering auto-translation on single stray characters or punctuation.
 */
function isReadyForAutoTranslate(text: string): LangCode | null {
  const trimmed = text.trim();
  if (!trimmed) return null;
  if (trimmed.startsWith("⏳") || trimmed.startsWith("[翻译失败")) return null;

  const lang = detectLanguage(trimmed);
  if (!lang) return null;

  if (lang === "zh") {
    const zhChars = trimmed.match(/[\u4e00-\u9fff]/g)?.length ?? 0;
    return zhChars >= 2 ? "zh" : null;
  } else {
    const enChars = trimmed.match(/[A-Za-z]/g)?.length ?? 0;
    return enChars >= 4 ? "en" : null;
  }
}

export function isWordHost(): boolean {
  return (
    typeof Office !== "undefined" &&
    typeof Word !== "undefined" &&
    Office.context?.host === Office.HostType.Word
  );
}

interface UnboundCandidate {
  text: string;
  lastChangedAt: number;
}

/**
 * Bidirectional Word live-translation sync engine:
 * - Auto-detects Chinese or English and inserts translation in the next paragraph.
 * - Watches both sides of every bound pair so editing Chinese updates English and vice versa.
 * - Optionally watches newly added unbound paragraphs and auto-translates them after a pause.
 */
export class WordLiveSyncEngine {
  private pairs = new Map<string, SyncPair>();
  private debounceTimers = new Map<string, ReturnType<typeof setTimeout>>();
  private abortControllers = new Map<string, AbortController>();
  private suppressUntil = new Map<string, number>();

  /** Tracks unbound paragraphs by index to detect newly typed/pasted paragraphs */
  private unboundTracker = new Map<number, UnboundCandidate>();
  /** Unbound texts that already existed on startup or were manually unbound */
  private ignoredUnboundTexts = new Set<string>();
  /** Prevents concurrent auto-translation of the same text */
  private activeAutoTranslates = new Set<string>();

  private pollTimer: ReturnType<typeof setInterval> | null = null;
  private isPolling = false;
  private getConfig: () => TranslatorConfig;
  private onChange: (pairs: SyncPair[]) => void;

  constructor(
    getConfig: () => TranslatorConfig,
    onChange: (pairs: SyncPair[]) => void
  ) {
    this.getConfig = getConfig;
    this.onChange = onChange;
  }

  private emit(): void {
    const list = Array.from(this.pairs.values()).sort((a, b) => a.order - b.order);
    this.onChange(list);
  }

  private isSuppressed(id: string, lang: LangCode): boolean {
    const until = this.suppressUntil.get(`${id}:${lang}`) ?? 0;
    return Date.now() < until;
  }

  private suppress(id: string, lang: LangCode): void {
    this.suppressUntil.set(`${id}:${lang}`, Date.now() + ECHO_SUPPRESS_MS);
  }

  private hasCredentials(): boolean {
    const cfg = this.getConfig();
    return Boolean(cfg.baseUrl.trim()) && (Boolean(cfg.apiKey.trim()) || cfg.provider === "ollama");
  }

  public startWatching(): void {
    if (this.pollTimer || !isWordHost()) return;
    this.pollTimer = setInterval(() => {
      void this.pollTick();
    }, POLL_INTERVAL_MS);
  }

  public stopWatching(): void {
    if (this.pollTimer) {
      clearInterval(this.pollTimer);
      this.pollTimer = null;
    }
    for (const timer of this.debounceTimers.values()) {
      clearTimeout(timer);
    }
    this.debounceTimers.clear();
  }

  /**
   * Scans the current document for existing `wlt:zh:*` / `wlt:en:*` pairs and snapshots
   * pre-existing unbound paragraphs so opening an existing document does not spam API calls.
   */
  public async scanDocument(recordUnboundBaseline = true): Promise<SyncPair[]> {
    if (!isWordHost()) return [];

    const found = await Word.run(async (context) => {
      const allCCs = context.document.contentControls;
      allCCs.load("items/tag, items/text");

      const bodyParas = context.document.body.paragraphs;
      if (recordUnboundBaseline) {
        bodyParas.load("items/text, items/parentContentControlOrNullObject/isNullObject");
      }

      await context.sync();

      const zhMap = new Map<string, { text: string; seq: number }>();
      const enMap = new Map<string, { text: string; seq: number }>();
      let seq = 0;

      for (const cc of allCCs.items) {
        seq += 1;
        if (cc.tag.startsWith(ZH_TAG_PREFIX)) {
          const id = cc.tag.slice(ZH_TAG_PREFIX.length);
          zhMap.set(id, { text: cc.text.trim(), seq });
        } else if (cc.tag.startsWith(EN_TAG_PREFIX)) {
          const id = cc.tag.slice(EN_TAG_PREFIX.length);
          enMap.set(id, { text: cc.text.trim(), seq });
        }
      }

      const unboundTexts: string[] = [];
      if (recordUnboundBaseline) {
        for (const p of bodyParas.items) {
          if (p.parentContentControlOrNullObject.isNullObject) {
            const t = p.text.trim();
            if (t) unboundTexts.push(t);
          }
        }
      }

      return { zhMap, enMap, unboundTexts };
    });

    if (recordUnboundBaseline) {
      this.ignoredUnboundTexts.clear();
      this.unboundTracker.clear();
      for (const t of found.unboundTexts) {
        this.ignoredUnboundTexts.add(t);
      }
    }

    const nextMap = new Map<string, SyncPair>();
    const ids = Array.from(found.zhMap.keys()).filter((id) => found.enMap.has(id));
    ids.sort((a, b) => {
      const aMin = Math.min(found.zhMap.get(a)!.seq, found.enMap.get(a)!.seq);
      const bMin = Math.min(found.zhMap.get(b)!.seq, found.enMap.get(b)!.seq);
      return aMin - bMin;
    });

    ids.forEach((id, idx) => {
      const zhEntry = found.zhMap.get(id)!;
      const enEntry = found.enMap.get(id)!;
      const originLang: LangCode = zhEntry.seq < enEntry.seq ? "zh" : "en";
      const existing = this.pairs.get(id);

      if (existing) {
        nextMap.set(id, {
          ...existing,
          order: idx + 1,
          originLang,
          currentZh: zhEntry.text,
          currentEn: enEntry.text,
        });
      } else {
        nextMap.set(id, {
          id,
          order: idx + 1,
          originLang,
          lastZh: zhEntry.text,
          currentZh: zhEntry.text,
          lastEn: enEntry.text,
          currentEn: enEntry.text,
          status: "synced",
          updatedAt: Date.now(),
        });
      }
    });

    for (const oldId of this.pairs.keys()) {
      if (!nextMap.has(oldId)) {
        const timer = this.debounceTimers.get(oldId);
        if (timer) clearTimeout(timer);
        this.debounceTimers.delete(oldId);
        this.abortControllers.get(oldId)?.abort();
        this.abortControllers.delete(oldId);
      }
    }

    this.pairs = nextMap;
    this.emit();
    return Array.from(this.pairs.values()).sort((a, b) => a.order - b.order);
  }

  /**
   * Translates the paragraph at the user's cursor (auto-detecting Chinese or English),
   * inserts the translation in the next paragraph, and binds both for bidirectional live sync.
   */
  public async translateAndBindCurrentParagraph(): Promise<void> {
    if (!isWordHost()) {
      throw new Error("当前未运行在 Microsoft Word 环境中。");
    }

    const prep = await Word.run(async (context) => {
      const selection = context.document.getSelection();
      const parentCC = selection.parentContentControlOrNullObject;
      parentCC.load("isNullObject, tag, text");
      const paragraphs = selection.paragraphs;
      paragraphs.load("items/text");
      await context.sync();

      // If cursor is already inside a bound zh or en control, sync from that side immediately
      if (!parentCC.isNullObject && parentCC.tag.startsWith(ZH_TAG_PREFIX)) {
        return {
          mode: "resync" as const,
          id: parentCC.tag.slice(ZH_TAG_PREFIX.length),
          sourceLang: "zh" as LangCode,
        };
      }
      if (!parentCC.isNullObject && parentCC.tag.startsWith(EN_TAG_PREFIX)) {
        return {
          mode: "resync" as const,
          id: parentCC.tag.slice(EN_TAG_PREFIX.length),
          sourceLang: "en" as LangCode,
        };
      }

      const paragraph = paragraphs.items[0];
      if (!paragraph) {
        throw new Error("未检测到段落，请将光标放在一段中文或英文中。");
      }

      const sourceText = paragraph.text.trim();
      if (!sourceText) {
        throw new Error("当前段落为空，请输入中文或英文后再翻译。");
      }

      const sourceLang = detectLanguage(sourceText);
      if (!sourceLang) {
        throw new Error("未能识别当前段落的语言（需要包含中文或英文）。");
      }

      const targetLang = oppositeLang(sourceLang);
      const id = generatePairId();

      const srcMeta = metaFor(sourceLang);
      const tgtMeta = metaFor(targetLang);

      const srcCC = paragraph.insertContentControl();
      srcCC.tag = tagFor(sourceLang, id);
      srcCC.title = srcMeta.title;
      srcCC.appearance = Word.ContentControlAppearance.boundingBox;
      srcCC.color = srcMeta.color;

      const tgtParagraph = srcCC.insertParagraph("⏳ 正在翻译...", Word.InsertLocation.after);
      const tgtCC = tgtParagraph.insertContentControl();
      tgtCC.tag = tagFor(targetLang, id);
      tgtCC.title = tgtMeta.title;
      tgtCC.appearance = Word.ContentControlAppearance.boundingBox;
      tgtCC.color = tgtMeta.color;

      await context.sync();

      return {
        mode: "created" as const,
        id,
        sourceLang,
        sourceText,
      };
    });

    if (prep.mode === "resync") {
      await this.syncPairNow(prep.id, prep.sourceLang);
      return;
    }

    this.ignoredUnboundTexts.delete(prep.sourceText);
    await this.finishInitialTranslation(prep.id, prep.sourceLang, prep.sourceText);
  }

  /**
   * Translates all currently unbound paragraphs in the document from top to bottom.
   */
  public async translateAllUnboundParagraphs(): Promise<number> {
    if (!isWordHost()) {
      throw new Error("当前未运行在 Microsoft Word 环境中。");
    }

    const targets = await Word.run(async (context) => {
      const bodyParas = context.document.body.paragraphs;
      bodyParas.load("items/text, items/parentContentControlOrNullObject/isNullObject");
      await context.sync();

      const list: Array<{ text: string; lang: LangCode }> = [];
      for (const p of bodyParas.items) {
        if (!p.parentContentControlOrNullObject.isNullObject) continue;
        const text = p.text.trim();
        const lang = isReadyForAutoTranslate(text);
        if (lang) {
          list.push({ text, lang });
        }
      }
      return list;
    });

    let count = 0;
    for (const item of targets) {
      const created = await this.bindUnboundParagraphByText(item.text, item.lang);
      if (created) {
        count += 1;
        await this.finishInitialTranslation(created.id, created.sourceLang, created.sourceText);
      }
    }

    await this.scanDocument(false);
    return count;
  }

  /**
   * Immediately syncs a bound pair from `sourceLang` to its opposite language.
   */
  public async syncPairNow(id: string, sourceLang?: LangCode): Promise<void> {
    if (!isWordHost()) return;

    const existingTimer = this.debounceTimers.get(id);
    if (existingTimer) {
      clearTimeout(existingTimer);
      this.debounceTimers.delete(id);
    }

    this.abortControllers.get(id)?.abort();
    const controller = new AbortController();
    this.abortControllers.set(id, controller);

    const liveData = await this.readPairText(id);
    if (!liveData) {
      this.pairs.delete(id);
      this.emit();
      return;
    }

    const pair = this.pairs.get(id);
    const resolvedSource: LangCode =
      sourceLang ?? pair?.activeSource ?? pair?.originLang ?? "zh";
    const targetLang = oppositeLang(resolvedSource);

    const newSource = resolvedSource === "zh" ? liveData.zhText : liveData.enText;
    const oldSource =
      resolvedSource === "zh" ? (pair?.lastZh ?? "") : (pair?.lastEn ?? "");
    const oldTarget = targetLang === "zh" ? liveData.zhText : liveData.enText;

    if (!newSource) {
      this.suppress(id, targetLang);
      await this.writeSideText(id, targetLang, "");
      if (pair) {
        pair.lastZh = "";
        pair.currentZh = "";
        pair.lastEn = "";
        pair.currentEn = "";
        pair.status = "synced";
        pair.error = undefined;
        pair.updatedAt = Date.now();
        this.emit();
      }
      return;
    }

    if (pair) {
      pair.currentZh = liveData.zhText;
      pair.currentEn = liveData.enText;
      pair.activeSource = resolvedSource;
      pair.status = "translating";
      pair.error = undefined;
      this.emit();
    }

    const config = this.getConfig();

    try {
      const useIncremental =
        Boolean(oldSource) &&
        Boolean(oldTarget) &&
        !oldTarget.startsWith("⏳") &&
        !oldTarget.startsWith("[翻译失败");

      const newTarget = useIncremental
        ? await translateIncremental(
            oldSource,
            newSource,
            oldTarget,
            resolvedSource,
            config,
            controller.signal
          )
        : await translateFull(newSource, resolvedSource, config, controller.signal);

      // Re-verify source side didn't change while API request was in flight
      const latest = await this.readPairText(id);
      if (!latest) return;
      const latestSource = resolvedSource === "zh" ? latest.zhText : latest.enText;
      if (latestSource !== newSource) {
        this.scheduleDebouncedSync(id, resolvedSource);
        return;
      }

      // Suppress echo detection on target side before writing
      this.suppress(id, targetLang);
      await this.writeSideText(id, targetLang, newTarget);

      const updatedPair = this.pairs.get(id);
      if (updatedPair) {
        const finalZh = resolvedSource === "zh" ? newSource : newTarget.trim();
        const finalEn = resolvedSource === "en" ? newSource : newTarget.trim();
        updatedPair.lastZh = finalZh;
        updatedPair.currentZh = finalZh;
        updatedPair.lastEn = finalEn;
        updatedPair.currentEn = finalEn;
        updatedPair.status = "synced";
        updatedPair.error = undefined;
        updatedPair.updatedAt = Date.now();
        this.emit();
      }
    } catch (err) {
      if (err instanceof DOMException && err.name === "AbortError") {
        return;
      }
      const message = err instanceof Error ? err.message : String(err);
      const updatedPair = this.pairs.get(id);
      if (updatedPair) {
        updatedPair.status = "error";
        updatedPair.error = message;
        this.emit();
      }
    } finally {
      if (this.abortControllers.get(id) === controller) {
        this.abortControllers.delete(id);
      }
    }
  }

  public async focusPair(id: string): Promise<void> {
    if (!isWordHost()) return;
    const pair = this.pairs.get(id);
    const focusLang: LangCode = pair?.originLang ?? "zh";

    await Word.run(async (context) => {
      const controls = context.document.contentControls.getByTag(tagFor(focusLang, id));
      controls.load("items");
      await context.sync();
      if (controls.items[0]) {
        controls.items[0].select(Word.SelectionMode.select);
        await context.sync();
      }
    });
  }

  public async unbindPair(id: string): Promise<void> {
    if (!isWordHost()) return;

    const timer = this.debounceTimers.get(id);
    if (timer) clearTimeout(timer);
    this.debounceTimers.delete(id);
    this.abortControllers.get(id)?.abort();
    this.abortControllers.delete(id);

    const texts = await Word.run(async (context) => {
      const zhControls = context.document.contentControls.getByTag(`${ZH_TAG_PREFIX}${id}`);
      const enControls = context.document.contentControls.getByTag(`${EN_TAG_PREFIX}${id}`);
      zhControls.load("items/text");
      enControls.load("items/text");
      await context.sync();

      const kept: string[] = [];
      for (const cc of zhControls.items) {
        if (cc.text.trim()) kept.push(cc.text.trim());
        cc.delete(true);
      }
      for (const cc of enControls.items) {
        if (cc.text.trim()) kept.push(cc.text.trim());
        cc.delete(true);
      }
      await context.sync();
      return kept;
    });

    // Prevent autoTranslateNew from immediately re-binding paragraphs the user just unbound
    for (const t of texts) {
      this.ignoredUnboundTexts.add(t);
    }

    this.pairs.delete(id);
    this.emit();
  }

  /**
   * Unbinds all paired Content Controls in the document while keeping all Chinese and English text.
   */
  public async unbindAllPairs(): Promise<number> {
    if (!isWordHost()) return 0;

    for (const timer of this.debounceTimers.values()) {
      clearTimeout(timer);
    }
    this.debounceTimers.clear();
    for (const ctrl of this.abortControllers.values()) {
      ctrl.abort();
    }
    this.abortControllers.clear();

    const result = await Word.run(async (context) => {
      const allCCs = context.document.contentControls;
      allCCs.load("items/tag, items/text");
      await context.sync();

      const keptTexts: string[] = [];
      let removedControls = 0;

      for (const cc of allCCs.items) {
        if (cc.tag.startsWith(ZH_TAG_PREFIX) || cc.tag.startsWith(EN_TAG_PREFIX)) {
          const t = cc.text.trim();
          if (t) keptTexts.push(t);
          cc.delete(true);
          removedControls += 1;
        }
      }
      await context.sync();
      return { keptTexts, removedControls };
    });

    for (const t of result.keptTexts) {
      this.ignoredUnboundTexts.add(t);
    }

    const pairCount = this.pairs.size || Math.ceil(result.removedControls / 2);
    this.pairs.clear();
    this.emit();
    return pairCount;
  }

  /**
   * Deletes all bound paragraphs of the specified language ("zh" or "en") and unwraps
   * the remaining opposite-language Content Controls while keeping their text intact.
   */
  public async deleteAllByLanguage(langToDelete: LangCode): Promise<number> {
    if (!isWordHost()) return 0;

    for (const timer of this.debounceTimers.values()) {
      clearTimeout(timer);
    }
    this.debounceTimers.clear();
    for (const ctrl of this.abortControllers.values()) {
      ctrl.abort();
    }
    this.abortControllers.clear();

    const deletePrefix = langToDelete === "zh" ? ZH_TAG_PREFIX : EN_TAG_PREFIX;
    const keepPrefix = langToDelete === "zh" ? EN_TAG_PREFIX : ZH_TAG_PREFIX;

    const result = await Word.run(async (context) => {
      const allCCs = context.document.contentControls;
      allCCs.load("items/tag, items/text");
      const bodyParas = context.document.body.paragraphs;
      bodyParas.load(
        "items/parentContentControlOrNullObject/isNullObject, items/parentContentControlOrNullObject/tag"
      );
      await context.sync();

      const keptTexts: string[] = [];
      let deletedCount = 0;

      // 1. Unwrap the kept language controls so their text remains clean
      for (const cc of allCCs.items) {
        if (cc.tag.startsWith(keepPrefix)) {
          const t = cc.text.trim();
          if (t) keptTexts.push(t);
          cc.delete(true);
        } else if (cc.tag.startsWith(deletePrefix)) {
          deletedCount += 1;
        }
      }

      // 2. Delete paragraphs belonging to the target language (in reverse order)
      //    leaving no blank lines; for the very last paragraph in the document, clear via cc.delete(false).
      const totalParas = bodyParas.items.length;
      for (let i = totalParas - 1; i >= 0; i -= 1) {
        const p = bodyParas.items[i];
        const parent = p.parentContentControlOrNullObject;
        if (!parent.isNullObject && parent.tag.startsWith(deletePrefix)) {
          if (i < totalParas - 1) {
            p.delete();
          } else {
            parent.delete(false);
          }
        }
      }
      await context.sync();

      // 3. Fallback cleanup for any remaining inline controls with deletePrefix
      const remainingCCs = context.document.contentControls;
      remainingCCs.load("items/tag");
      await context.sync();
      for (const cc of remainingCCs.items) {
        if (cc.tag.startsWith(deletePrefix)) {
          cc.delete(false);
        }
      }
      await context.sync();

      return { deletedCount, keptTexts };
    });

    for (const t of result.keptTexts) {
      this.ignoredUnboundTexts.add(t);
    }

    this.pairs.clear();
    this.emit();
    return result.deletedCount;
  }

  private async finishInitialTranslation(
    id: string,
    sourceLang: LangCode,
    sourceText: string
  ): Promise<void> {
    const targetLang = oppositeLang(sourceLang);
    const order = this.pairs.size + 1;

    this.pairs.set(id, {
      id,
      order,
      originLang: sourceLang,
      lastZh: sourceLang === "zh" ? sourceText : "",
      currentZh: sourceLang === "zh" ? sourceText : "",
      lastEn: sourceLang === "en" ? sourceText : "",
      currentEn: sourceLang === "en" ? sourceText : "",
      activeSource: sourceLang,
      status: "translating",
      updatedAt: Date.now(),
    });
    this.emit();

    const config = this.getConfig();

    try {
      const translated = await translateFull(sourceText, sourceLang, config);
      this.suppress(id, targetLang);
      await this.writeSideText(id, targetLang, translated);

      const pair = this.pairs.get(id);
      if (pair) {
        const finalZh = sourceLang === "zh" ? sourceText : translated.trim();
        const finalEn = sourceLang === "en" ? sourceText : translated.trim();
        pair.lastZh = finalZh;
        pair.currentZh = finalZh;
        pair.lastEn = finalEn;
        pair.currentEn = finalEn;
        pair.status = "synced";
        pair.error = undefined;
        pair.updatedAt = Date.now();
        this.emit();
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.suppress(id, targetLang);
      await this.writeSideText(id, targetLang, `[翻译失败: ${message}]`).catch(() => {});
      const pair = this.pairs.get(id);
      if (pair) {
        pair.status = "error";
        pair.error = message;
        this.emit();
      }
      throw err;
    }
  }

  private async bindUnboundParagraphByText(
    expectedText: string,
    sourceLang: LangCode
  ): Promise<{ id: string; sourceLang: LangCode; sourceText: string } | null> {
    return Word.run(async (context) => {
      const bodyParas = context.document.body.paragraphs;
      bodyParas.load("items/text, items/parentContentControlOrNullObject/isNullObject");
      await context.sync();

      const targetPara = bodyParas.items.find(
        (p) =>
          p.parentContentControlOrNullObject.isNullObject &&
          p.text.trim() === expectedText
      );
      if (!targetPara) return null;

      const targetLang = oppositeLang(sourceLang);
      const id = generatePairId();
      const srcMeta = metaFor(sourceLang);
      const tgtMeta = metaFor(targetLang);

      const srcCC = targetPara.insertContentControl();
      srcCC.tag = tagFor(sourceLang, id);
      srcCC.title = srcMeta.title;
      srcCC.appearance = Word.ContentControlAppearance.boundingBox;
      srcCC.color = srcMeta.color;

      const tgtParagraph = srcCC.insertParagraph("⏳ 正在翻译...", Word.InsertLocation.after);
      const tgtCC = tgtParagraph.insertContentControl();
      tgtCC.tag = tagFor(targetLang, id);
      tgtCC.title = tgtMeta.title;
      tgtCC.appearance = Word.ContentControlAppearance.boundingBox;
      tgtCC.color = tgtMeta.color;

      await context.sync();

      return { id, sourceLang, sourceText: expectedText };
    });
  }

  private async pollTick(): Promise<void> {
    const cfg = this.getConfig();
    if (this.isPolling || (!cfg.autoSync && !cfg.autoTranslateNew)) {
      return;
    }

    this.isPolling = true;
    try {
      const checkUnbound = cfg.autoTranslateNew && this.hasCredentials();

      const snapshot = await Word.run(async (context) => {
        const allCCs = context.document.contentControls;
        allCCs.load("items/tag, items/text");

        const bodyParas = context.document.body.paragraphs;
        if (checkUnbound) {
          bodyParas.load("items/text, items/parentContentControlOrNullObject/isNullObject");
        }

        await context.sync();

        const zhTexts = new Map<string, string>();
        const enTexts = new Map<string, string>();
        for (const cc of allCCs.items) {
          if (cc.tag.startsWith(ZH_TAG_PREFIX)) {
            zhTexts.set(cc.tag.slice(ZH_TAG_PREFIX.length), cc.text.trim());
          } else if (cc.tag.startsWith(EN_TAG_PREFIX)) {
            enTexts.set(cc.tag.slice(EN_TAG_PREFIX.length), cc.text.trim());
          }
        }

        const unboundParas: Array<{ index: number; text: string }> = [];
        if (checkUnbound) {
          bodyParas.items.forEach((p, index) => {
            if (p.parentContentControlOrNullObject.isNullObject) {
              const t = p.text.trim();
              if (t) unboundParas.push({ index, text: t });
            }
          });
        }

        return { zhTexts, enTexts, unboundParas };
      });

      let uiDirty = false;

      // 1. Bidirectional watch on all bound pairs
      if (cfg.autoSync) {
        for (const [id, pair] of this.pairs.entries()) {
          const liveZh = snapshot.zhTexts.get(id);
          const liveEn = snapshot.enTexts.get(id);

          if (liveZh === undefined || liveEn === undefined) {
            this.pairs.delete(id);
            uiDirty = true;
            continue;
          }

          const zhChanged = !this.isSuppressed(id, "zh") && liveZh !== pair.currentZh;
          const enChanged = !this.isSuppressed(id, "en") && liveEn !== pair.currentEn;

          if (zhChanged) {
            pair.currentZh = liveZh;
            if (liveZh !== pair.lastZh) {
              pair.activeSource = "zh";
              pair.status = "typing";
              pair.error = undefined;
              this.scheduleDebouncedSync(id, "zh");
            } else {
              this.clearPendingIfReverted(id, pair);
            }
            uiDirty = true;
          } else if (enChanged) {
            pair.currentEn = liveEn;
            if (liveEn !== pair.lastEn) {
              pair.activeSource = "en";
              pair.status = "typing";
              pair.error = undefined;
              this.scheduleDebouncedSync(id, "en");
            } else {
              this.clearPendingIfReverted(id, pair);
            }
            uiDirty = true;
          }
        }
      }

      if (uiDirty) {
        this.emit();
      }

      // 2. Auto-detect and translate newly added unbound paragraphs
      if (checkUnbound) {
        const now = Date.now();
        const newParaDelay = Math.max(cfg.debounceMs || 1200, 1500);
        const activeIndices = new Set<number>();

        for (const { index, text } of snapshot.unboundParas) {
          activeIndices.add(index);
          if (this.ignoredUnboundTexts.has(text) || this.activeAutoTranslates.has(text)) {
            continue;
          }

          const lang = isReadyForAutoTranslate(text);
          if (!lang) continue;

          const prev = this.unboundTracker.get(index);
          if (!prev || prev.text !== text) {
            this.unboundTracker.set(index, { text, lastChangedAt: now });
          } else if (now - prev.lastChangedAt >= newParaDelay) {
            this.unboundTracker.delete(index);
            this.activeAutoTranslates.add(text);
            void this.autoTranslateNewParagraph(text, lang);
          }
        }

        for (const idx of this.unboundTracker.keys()) {
          if (!activeIndices.has(idx)) {
            this.unboundTracker.delete(idx);
          }
        }
      }
    } catch {
      // Ignore transient Word busy errors (e.g., modal dialogs)
    } finally {
      this.isPolling = false;
    }
  }

  private async autoTranslateNewParagraph(text: string, lang: LangCode): Promise<void> {
    try {
      const created = await this.bindUnboundParagraphByText(text, lang);
      if (created) {
        await this.finishInitialTranslation(created.id, created.sourceLang, created.sourceText);
      }
    } catch {
      // Error state is already shown in the bound pair card
    } finally {
      this.activeAutoTranslates.delete(text);
    }
  }

  private clearPendingIfReverted(id: string, pair: SyncPair): void {
    if (pair.currentZh === pair.lastZh && pair.currentEn === pair.lastEn) {
      const timer = this.debounceTimers.get(id);
      if (timer) {
        clearTimeout(timer);
        this.debounceTimers.delete(id);
      }
      pair.status = "synced";
    }
  }

  private scheduleDebouncedSync(id: string, sourceLang: LangCode): void {
    const existing = this.debounceTimers.get(id);
    if (existing) clearTimeout(existing);

    const delay = Math.max(400, this.getConfig().debounceMs || 1200);
    const timer = setTimeout(() => {
      this.debounceTimers.delete(id);
      void this.syncPairNow(id, sourceLang);
    }, delay);

    this.debounceTimers.set(id, timer);
  }

  private async readPairText(
    id: string
  ): Promise<{ zhText: string; enText: string } | null> {
    return Word.run(async (context) => {
      const zhControls = context.document.contentControls.getByTag(`${ZH_TAG_PREFIX}${id}`);
      const enControls = context.document.contentControls.getByTag(`${EN_TAG_PREFIX}${id}`);
      zhControls.load("items/text");
      enControls.load("items/text");
      await context.sync();

      const zhCC = zhControls.items[0];
      const enCC = enControls.items[0];
      if (!zhCC || !enCC) return null;

      return {
        zhText: zhCC.text.trim(),
        enText: enCC.text.trim(),
      };
    });
  }

  private async writeSideText(
    id: string,
    lang: LangCode,
    text: string
  ): Promise<void> {
    await Word.run(async (context) => {
      const controls = context.document.contentControls.getByTag(tagFor(lang, id));
      controls.load("items");
      await context.sync();

      const cc = controls.items[0];
      if (!cc) return;

      // Replace text in-place without moving the user's cursor
      cc.insertText(text, Word.InsertLocation.replace);
      await context.sync();
    });
  }
}
