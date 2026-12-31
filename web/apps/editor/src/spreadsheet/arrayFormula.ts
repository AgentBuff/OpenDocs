// Hint for requesting authorized projections and visiting spill edges.
// Formula evaluation and the actual output extent belong to Rust.
export function maySpill(formula: string | undefined | null) {
  return !!formula && (/\b(?:XLOOKUP|FILTER|UNIQUE|SORT|SORTBY|SEQUENCE|TRANSPOSE)\s*\(/i.test(formula) || /#\s*\)*\s*(?:,|$)/.test(formula));
}
export function mayExpandGrid(formula: string | undefined | null) {
  return maySpill(formula) || /\bIMPORTRANGE\s*\(/i.test(formula ?? "");
}
