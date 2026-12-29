// Absolute CSS lengths have a fixed ratio to the typographic point.
// Never interpret a percentage, a keyword or a CSS expression as a point size.
const pointsPerUnit = new Map([
  ["pt", 1],
  ["px", 72 / 96],
  ["in", 72],
  ["pc", 12],
  ["cm", 72 / 2.54],
  ["mm", 72 / 25.4],
  ["q", 72 / 101.6],
]);

export function fontPoints(
  css: string,
  inherited?: number | null,
): number | null {
  const m = /^([\d.]+(?:e[+-]?\d+)?)([a-z]+|%)$/i.exec(css.trim());
  if (!m) return null;
  const unit = m[2].toLowerCase();
  const factor =
    unit === "em"
      ? inherited
      : unit === "%" && inherited
        ? inherited / 100
        : pointsPerUnit.get(unit);
  if (!factor) return null;
  const points = Number(m[1]) * factor;
  return points > 0 && points <= 512 ? points : null;
}

// CSSOM may round the computed pixel size of a fractional point value.
// Prefer the original declaration, including for nested text decorations.
export function selectedFontPoints(
  element: HTMLElement,
  computed: CSSStyleDeclaration,
) {
  const run = element.closest<HTMLElement>("[data-run-start]");
  const declared = run?.style.fontSize;
  if (declared?.endsWith("pt")) return fontPoints(declared);
  const pt = fontPoints(computed.fontSize);
  return pt === null ? null : Number(pt.toFixed(3));
}

// Clipboard parsers split paragraphs and cells before visiting inline runs.
// Resolve only sizes explicitly present in the pasted HTML, never the editor's
// computed root size. Named styles are restored separately as block properties.
export function clipboardFontPoints(container: HTMLElement): number | null {
  const values: string[] = [];
  for (
    let node: HTMLElement | null = container;
    node;
    node = node.parentElement
  ) {
    if (node.dataset.agentbuffStyle) break;
    if (node.style.fontSize) values.push(node.style.fontSize);
  }
  let pt: number | null = null;
  for (let i = values.length - 1; i >= 0; i--)
    pt = fontPoints(values[i], pt) ?? pt;
  return pt;
}
