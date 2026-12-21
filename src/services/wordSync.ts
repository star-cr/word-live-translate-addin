import { SyncPair, TranslatorConfig } from "../types";
import { translateFull, translateIncremental } from "./translator";

const ZH_TAG_PREFIX = "wlt:zh:";
const EN_TAG_PREFIX = "wlt:en:";
const POLL_INTERVAL_MS = 700;

function generatePairId(): string {
  return `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
}

export function isWordHost(): boolean {
  return (
    typeof Office !== "undefined" &&
    typeof Word !== "undefined" &&
    Office.context?.host === Office.HostType.Word
  );
}

/**
 * Manages paired Chinese/English Content Controls in Word and automatically
 * syncs English translations with debounce whenever a bound Chinese paragraph changes.
 */
export class WordLiveSyncEngine {
  private pairs = new Map<string, SyncPair>();
  private debounceTimers = new Map<string, ReturnType<typeof setTimeout>>();
  private abortControllers = new Map<string, AbortController>();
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

  /**
   * Starts the background watcher that checks bound Chinese paragraphs for edits.
   */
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
   * Scans the current Word document for all existing `wlt:zh:*` / `wlt:en:*` pairs.
   * Useful on startup or when reopening a previously saved document.
   */
  public async scanDocument(): Promise<SyncPair[]> {
    if (!isWordHost()) return [];

    const found = await Word.run(async (context) => {
      const allCCs = context.document.contentControls;
      allCCs.load("items/tag, items/text");
      await context.sync();

      const zhMap = new Map<string, { text: string; order: number }>();
      const enMap = new Map<string, string>();
      let orderCounter = 0;

      for (const cc of allCCs.items) {
        if (cc.tag.startsWith(ZH_TAG_PREFIX)) {
          const id = cc.tag.slice(ZH_TAG_PREFIX.length);
          orderCounter += 1;
          zhMap.set(id, { text: cc.text.trim(), order: orderCounter });
        } else if (cc.tag.startsWith(EN_TAG_PREFIX)) {
          const id = cc.tag.slice(EN_TAG_PREFIX.length);
          enMap.set(id, cc.text.trim());
        }
      }

      return { zhMap, enMap };
    });

    const nextMap = new Map<string, SyncPair>();
    for (const [id, { text: zhText, order }] of found.zhMap.entries()) {
      if (!found.enMap.has(id)) continue;
      const enText = found.enMap.get(id) ?? "";
      const existing = this.pairs.get(id);

      if (existing) {
        nextMap.set(id, {
          ...existing,
          order,
          currentZh: zhText,
          lastEn: enText,
        });
      } else {
        nextMap.set(id, {
          id,
          order,
          lastZh: zhText,
          currentZh: zhText,
          lastEn: enText,
          status: "synced",
          updatedAt: Date.now(),
        });
      }
    }

    // Clear timers for pairs that were deleted from the document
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
   * Translates the Chinese paragraph at the user's cursor, inserts the English
   * translation in the next paragraph, and binds both via paired Content Controls.
   */
  public async translateAndBindCurrentParagraph(): Promise<void> {
    if (!isWordHost()) {
      throw new Error("当前未运行在 Microsoft Word 环境中。");
    }

    const config = this.getConfig();

    // Step 1: Inspect selection and wrap Chinese paragraph + create English placeholder
    const prep = await Word.run(async (context) => {
      const selection = context.document.getSelection();
      const parentCC = selection.parentContentControlOrNullObject;
      parentCC.load("isNullObject, tag, text");
      const paragraphs = selection.paragraphs;
      paragraphs.load("items/text");
      await context.sync();

      // If cursor is already inside a bound Chinese control, just re-sync it
      if (!parentCC.isNullObject && parentCC.tag.startsWith(ZH_TAG_PREFIX)) {
        return {
          mode: "resync" as const,
          id: parentCC.tag.slice(ZH_TAG_PREFIX.length),
          zhText: parentCC.text.trim(),
        };
      }

      if (!parentCC.isNullObject && parentCC.tag.startsWith(EN_TAG_PREFIX)) {
        throw new Error("光标当前位于英文译文区域，请先将光标移回中文原文段落。");
      }

      const paragraph = paragraphs.items[0];
      if (!paragraph) {
        throw new Error("未检测到段落，请将光标放在一段中文中。");
      }

      const zhText = paragraph.text.trim();
      if (!zhText) {
        throw new Error("当前段落为空，请输入中文内容后再翻译。");
      }

      const id = generatePairId();

      // Wrap source Chinese paragraph
      const zhCC = paragraph.insertContentControl();
      zhCC.tag = `${ZH_TAG_PREFIX}${id}`;
      zhCC.title = "中文原文";
      zhCC.appearance = Word.ContentControlAppearance.boundingBox;
      zhCC.color = "#0f6cbd";

      // Insert English translation paragraph right after Chinese paragraph
      const enParagraph = zhCC.insertParagraph("⏳ 正在翻译...", Word.InsertLocation.after);
      const enCC = enParagraph.insertContentControl();
      enCC.tag = `${EN_TAG_PREFIX}${id}`;
      enCC.title = "英文译文";
      enCC.appearance = Word.ContentControlAppearance.boundingBox;
      enCC.color = "#107c10";

      await context.sync();

      return {
        mode: "created" as const,
        id,
        zhText,
      };
    });

    if (prep.mode === "resync") {
      await this.syncPairNow(prep.id);
      return;
    }

    const order = this.pairs.size + 1;
    this.pairs.set(prep.id, {
      id: prep.id,
      order,
      lastZh: "",
      currentZh: prep.zhText,
      lastEn: "",
      status: "translating",
      updatedAt: Date.now(),
    });
    this.emit();

    try {
      const enText = await translateFull(prep.zhText, config);
      await this.writeEnglishTranslation(prep.id, enText);

      const pair = this.pairs.get(prep.id);
      if (pair) {
        pair.lastZh = prep.zhText;
        pair.currentZh = prep.zhText;
        pair.lastEn = enText;
        pair.status = "synced";
        pair.error = undefined;
        pair.updatedAt = Date.now();
        this.emit();
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      await this.writeEnglishTranslation(prep.id, `[翻译失败: ${message}]`).catch(() => {});
      const pair = this.pairs.get(prep.id);
      if (pair) {
        pair.status = "error";
        pair.error = message;
        this.emit();
      }
      throw err;
    }
  }

  /**
   * Immediately translates/updates a specific pair by ID using incremental diff prompt.
   */
  public async syncPairNow(id: string): Promise<void> {
    if (!isWordHost()) return;

    const existingTimer = this.debounceTimers.get(id);
    if (existingTimer) {
      clearTimeout(existingTimer);
      this.debounceTimers.delete(id);
    }

    // Abort any in-flight request for this same pair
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
    const oldZh = pair?.lastZh ?? "";
    const oldEn = liveData.enText;
    const newZh = liveData.zhText;

    if (!newZh) {
      await this.writeEnglishTranslation(id, "");
      if (pair) {
        pair.lastZh = "";
        pair.currentZh = "";
        pair.lastEn = "";
        pair.status = "synced";
        pair.error = undefined;
        pair.updatedAt = Date.now();
        this.emit();
      }
      return;
    }

    if (pair) {
      pair.currentZh = newZh;
      pair.status = "translating";
      pair.error = undefined;
      this.emit();
    }

    const config = this.getConfig();

    try {
      const useIncremental =
        Boolean(oldZh) &&
        Boolean(oldEn) &&
        !oldEn.startsWith("⏳") &&
        !oldEn.startsWith("[翻译失败");

      const newEn = useIncremental
        ? await translateIncremental(oldZh, newZh, oldEn, config, controller.signal)
        : await translateFull(newZh, config, controller.signal);

      // Re-verify Chinese text hasn't changed while the API request was in flight
      const latest = await this.readPairText(id);
      if (!latest) return;
      if (latest.zhText !== newZh) {
        // User kept typing during translation; skip stale write and re-schedule
        this.scheduleDebouncedSync(id);
        return;
      }

      await this.writeEnglishTranslation(id, newEn);

      const updatedPair = this.pairs.get(id);
      if (updatedPair) {
        updatedPair.lastZh = newZh;
        updatedPair.currentZh = newZh;
        updatedPair.lastEn = newEn;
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

  /**
   * Jumps the Word cursor to the Chinese paragraph of a bound pair.
   */
  public async focusPair(id: string): Promise<void> {
    if (!isWordHost()) return;
    await Word.run(async (context) => {
      const controls = context.document.contentControls.getByTag(`${ZH_TAG_PREFIX}${id}`);
      controls.load("items");
      await context.sync();
      if (controls.items[0]) {
        controls.items[0].select(Word.SelectionMode.select);
        await context.sync();
      }
    });
  }

  /**
   * Unbinds a pair by removing the Content Control wrappers while keeping both texts intact.
   */
  public async unbindPair(id: string): Promise<void> {
    if (!isWordHost()) return;

    const timer = this.debounceTimers.get(id);
    if (timer) clearTimeout(timer);
    this.debounceTimers.delete(id);
    this.abortControllers.get(id)?.abort();
    this.abortControllers.delete(id);

    await Word.run(async (context) => {
      const zhControls = context.document.contentControls.getByTag(`${ZH_TAG_PREFIX}${id}`);
      const enControls = context.document.contentControls.getByTag(`${EN_TAG_PREFIX}${id}`);
      zhControls.load("items");
      enControls.load("items");
      await context.sync();

      for (const cc of zhControls.items) {
        cc.delete(true);
      }
      for (const cc of enControls.items) {
        cc.delete(true);
      }
      await context.sync();
    });

    this.pairs.delete(id);
    this.emit();
  }

  private async pollTick(): Promise<void> {
    if (this.isPolling || !this.getConfig().autoSync || this.pairs.size === 0) {
      return;
    }

    this.isPolling = true;
    try {
      const snapshot = await Word.run(async (context) => {
        const allCCs = context.document.contentControls;
        allCCs.load("items/tag, items/text");
        await context.sync();

        const zhTexts = new Map<string, string>();
        for (const cc of allCCs.items) {
          if (cc.tag.startsWith(ZH_TAG_PREFIX)) {
            zhTexts.set(cc.tag.slice(ZH_TAG_PREFIX.length), cc.text.trim());
          }
        }
        return zhTexts;
      });

      let uiDirty = false;

      for (const [id, pair] of this.pairs.entries()) {
        const liveZh = snapshot.get(id);
        if (liveZh === undefined) {
          this.pairs.delete(id);
          uiDirty = true;
          continue;
        }

        // Detected a change compared to what we last saw
        if (liveZh !== pair.currentZh) {
          pair.currentZh = liveZh;
          if (liveZh !== pair.lastZh) {
            pair.status = "typing";
            pair.error = undefined;
            this.scheduleDebouncedSync(id);
          } else {
            // User reverted their edit back to lastZh
            const timer = this.debounceTimers.get(id);
            if (timer) {
              clearTimeout(timer);
              this.debounceTimers.delete(id);
            }
            pair.status = "synced";
          }
          uiDirty = true;
        }
      }

      if (uiDirty) {
        this.emit();
      }
    } catch {
      // Silently ignore transient Word busy errors (e.g. while user has a modal dialog open)
    } finally {
      this.isPolling = false;
    }
  }

  private scheduleDebouncedSync(id: string): void {
    const existing = this.debounceTimers.get(id);
    if (existing) clearTimeout(existing);

    const delay = Math.max(400, this.getConfig().debounceMs || 1200);
    const timer = setTimeout(() => {
      this.debounceTimers.delete(id);
      void this.syncPairNow(id);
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

  private async writeEnglishTranslation(id: string, enText: string): Promise<void> {
    await Word.run(async (context) => {
      const enControls = context.document.contentControls.getByTag(`${EN_TAG_PREFIX}${id}`);
      enControls.load("items");
      await context.sync();

      const enCC = enControls.items[0];
      if (!enCC) return;

      // Replace text in-place without moving the user's cursor
      enCC.insertText(enText, Word.InsertLocation.replace);
      await context.sync();
    });
  }
}
