export function validLinkTooltip(value: unknown): value is string {
  return typeof value === "string" && value.length <= 255 && /\P{White_Space}/u.test(value)
    && !/[\p{Cc}\u2028\u2029\ufffe\uffff]|[\ud800-\udfff]/u.test(value);
}

export function webLink(value: string): URL | null {
  if (new TextEncoder().encode(value).length > 8192 || !/^https?:\/\/[^/]/i.test(value) || /[\\\s\p{Cc}]/u.test(value)) return null;
  try {
    const url = new URL(value);
    return url.host && !url.username && !url.password ? url : null;
  } catch { return null; }
}
