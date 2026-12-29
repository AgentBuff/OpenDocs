export type ConflictVersion = "local" | "remote";
export type ConflictChoice = ConflictVersion | ReadonlyMap<string, ConflictVersion>;

/** Missing, foreign or malformed choices must never discard a pending edit. */
export function completeSelection(targets: readonly string[], choices: ReadonlyMap<string, ConflictVersion>) {
  return targets.length === choices.size && targets.every(key => {
    const choice = choices.get(key);
    return choice === "local" || choice === "remote";
  });
}
