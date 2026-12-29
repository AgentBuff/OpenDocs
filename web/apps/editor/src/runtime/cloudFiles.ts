/** Accept a public Weiyun share address, never a login URL, cookie or access code. */
export function weiyunShare(value: string): string | null {
  const raw = value.trim();
  if (!/^https:\/\/share\.weiyun\.com\/[a-z0-9_-]+\/?$/i.test(raw)) return null;
  return new URL(raw).href;
}
