/** Mentions address existing users, never grant access. Do not match email domains or truncated IDs. */
export function extractMentions(value: string): string[] {
  const ids = new Set<string>();
  for (const match of value.matchAll(/(?:^|[^A-Za-z0-9_.@-])@([A-Za-z0-9_.-]{1,128})(?![A-Za-z0-9_.-])/g)) {
    ids.add(match[1]!);
    if (ids.size === 32) break;
  }
  return [...ids];
}
