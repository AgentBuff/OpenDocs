import { authFetch } from "../auth/index.js";

export type TranslateTargetLang =
  | "zh-CN"
  | "zh-TW"
  | "en"
  | "ja"
  | "ko"
  | "fr"
  | "de"
  | "es"
  | "ru"
  | "pt"
  | "it"
  | "ar";

export type TranslateSourceLang = "auto" | TranslateTargetLang;

export interface TranslateLanguageOption<T extends string = string> {
  code: T;
  label: string;
}

export const TRANSLATE_TARGET_LANGUAGES: readonly TranslateLanguageOption<TranslateTargetLang>[] = [
  { code: "en", label: "英语" },
  { code: "zh-CN", label: "简体中文" },
  { code: "zh-TW", label: "繁体中文" },
  { code: "ja", label: "日语" },
  { code: "ko", label: "韩语" },
  { code: "fr", label: "法语" },
  { code: "de", label: "德语" },
  { code: "es", label: "西班牙语" },
  { code: "ru", label: "俄语" },
  { code: "pt", label: "葡萄牙语" },
  { code: "it", label: "意大利语" },
  { code: "ar", label: "阿拉伯语" },
];

export const TRANSLATE_SOURCE_LANGUAGES: readonly TranslateLanguageOption<TranslateSourceLang>[] = [
  { code: "auto", label: "自动检测" },
  ...TRANSLATE_TARGET_LANGUAGES,
];

export interface TranslateRequestInput {
  text: string;
  sourceLang: TranslateSourceLang;
  targetLang: TranslateTargetLang;
  signal?: AbortSignal;
}

export interface TranslateResult {
  translatedText: string;
  detectedSourceLang: string | null;
  sourceLang: TranslateSourceLang;
  targetLang: TranslateTargetLang;
  provider: string;
}

const LANGUAGE_LABEL_MAP = new Map<string, string>(
  TRANSLATE_SOURCE_LANGUAGES.map((item) => [item.code.toLowerCase(), item.label]),
);

const MAX_CACHE_ENTRIES = 128;
const translationCache = new Map<string, TranslateResult>();

export function clearTranslationCache(): void {
  translationCache.clear();
}

export function formatLanguageLabel(code: string | null | undefined): string {
  if (!code) return "";
  const normalized = normalizeClientLang(code);
  return LANGUAGE_LABEL_MAP.get(normalized.toLowerCase()) ?? code;
}

export function normalizeClientLang(code: string): string {
  const lower = code.trim().toLowerCase();
  if (lower === "zh" || lower === "zh-cn" || lower === "zh-hans" || lower === "zh_cn") return "zh-CN";
  if (lower === "zh-tw" || lower === "zh-hant" || lower === "zh-hk" || lower === "zh_tw") return "zh-TW";
  if (lower === "en" || lower === "en-us" || lower === "en-gb") return "en";
  if (lower === "ja" || lower === "jp" || lower === "ja-jp") return "ja";
  if (lower === "ko" || lower === "kr" || lower === "ko-kr") return "ko";
  return code;
}

export function isSupportedTargetLang(code: string | null | undefined): code is TranslateTargetLang {
  if (!code) return false;
  const normalized = normalizeClientLang(code);
  return TRANSLATE_TARGET_LANGUAGES.some((item) => item.code === normalized);
}

/** Pick sensible default target language from source sample (English -> 简体中文, otherwise -> 英语). */
export function inferDefaultTargetLang(text: string): TranslateTargetLang {
  const trimmed = text.trim();
  if (!trimmed) return "en";
  let cjk = 0;
  let latin = 0;
  for (const ch of trimmed) {
    const code = ch.codePointAt(0) ?? 0;
    if ((code >= 0x4e00 && code <= 0x9fff) || (code >= 0x3400 && code <= 0x4dbf)) {
      cjk += 1;
    } else if ((code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a)) {
      latin += 1;
    }
  }
  if (latin > 0 && cjk === 0) return "zh-CN";
  if (latin > cjk * 3) return "zh-CN";
  return "en";
}

function cacheKey(sourceLang: TranslateSourceLang, targetLang: TranslateTargetLang, text: string): string {
  return `${sourceLang}|${targetLang}|${text}`;
}

function writeCache(key: string, value: TranslateResult): void {
  if (translationCache.has(key)) translationCache.delete(key);
  translationCache.set(key, value);
  if (translationCache.size > MAX_CACHE_ENTRIES) {
    const oldest = translationCache.keys().next().value;
    if (oldest !== undefined) translationCache.delete(oldest);
  }
}

export async function translateText({
  text,
  sourceLang,
  targetLang,
  signal,
}: TranslateRequestInput): Promise<TranslateResult> {
  if (!text.trim()) {
    return {
      translatedText: "",
      detectedSourceLang: null,
      sourceLang,
      targetLang,
      provider: "passthrough",
    };
  }

  if (sourceLang !== "auto" && sourceLang === targetLang) {
    return {
      translatedText: text,
      detectedSourceLang: sourceLang,
      sourceLang,
      targetLang,
      provider: "passthrough",
    };
  }

  signal?.throwIfAborted();
  const key = cacheKey(sourceLang, targetLang, text);
  const cached = translationCache.get(key);
  if (cached) return cached;

  // Keep the authenticated service as the sole network boundary. A denial,
  // timeout or offline response must not trigger a second provider request.
  const response = await authFetch("/api/translate", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ text, sourceLang, targetLang }),
    signal,
  });
  signal?.throwIfAborted();
  if (!response.ok) {
    const details = await response.json().catch(() => null) as { error?: string } | null;
    throw new Error(details?.error || `翻译服务不可用（HTTP ${response.status}）`);
  }
  const payload = await response.json() as Partial<TranslateResult>;
  signal?.throwIfAborted();
  if (typeof payload?.translatedText !== "string" || !payload.translatedText.trim()) {
    throw new Error("翻译结果不完整，请重试。");
  }
  const result: TranslateResult = {
    translatedText: payload.translatedText,
    detectedSourceLang: payload.detectedSourceLang ? normalizeClientLang(payload.detectedSourceLang) : null,
    sourceLang, targetLang, provider: payload.provider ?? "server",
  };
  writeCache(key, result);
  return result;
}

/**
 * Translate a list of paragraphs cleanly, preserving exact 1-to-1 paragraph mapping.
 * Translates paragraphs concurrently with bounded concurrency so full-document translation stays fast.
 */
export async function translateParagraphBatch(
  paragraphs: readonly string[],
  sourceLang: TranslateSourceLang,
  targetLang: TranslateTargetLang,
  signal?: AbortSignal,
): Promise<string[]> {
  const results = new Array<string>(paragraphs.length).fill("");
  const batch = new AbortController();
  const stop = () => batch.abort();
  signal?.throwIfAborted();
  signal?.addEventListener("abort", stop, { once: true });
  const concurrency = 4;
  let cursor = 0;

  async function worker(): Promise<void> {
    while (cursor < paragraphs.length) {
      batch.signal.throwIfAborted();
      const index = cursor++;
      const text = paragraphs[index] ?? "";
      if (!text.trim()) {
        results[index] = "";
        continue;
      }
      const res = await translateText({ text, sourceLang, targetLang, signal: batch.signal });
      results[index] = res.translatedText;
    }
  }

  try {
    await Promise.all(Array.from({ length: Math.min(concurrency, paragraphs.length) }, () => worker()));
    batch.signal.throwIfAborted();
    return results;
  } finally {
    batch.abort();
    signal?.removeEventListener("abort", stop);
  }
}
