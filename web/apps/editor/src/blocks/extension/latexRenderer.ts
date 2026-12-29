/**
 * Zero-network, deterministic LaTeX math parser & renderer for `oo.formula`
 * blocks. Produces structured AST nodes and safe escaped HTML without relying
 * on external CDN scripts or unsafe HTML injection.
 */

export interface FormulaPreset {
  id: string;
  label: string;
  latex: string;
}

export interface FormulaSymbolItem {
  label: string;
  snippet: string;
  title: string;
}

export const FORMULA_PRESETS: readonly FormulaPreset[] = [
  { id: "quadratic", label: "二次方程求根", latex: "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}" },
  { id: "pythagoras", label: "勾股定理", latex: "a^2 + b^2 = c^2" },
  { id: "circle", label: "圆面积", latex: "S = \\pi r^2" },
  { id: "taylor", label: "泰勒展开", latex: "f(x) = \\sum_{n=0}^{\\infty} \\frac{f^{(n)}(a)}{n!}(x-a)^n" },
  { id: "fourier", label: "傅里叶变换", latex: "\\hat{f}(\\xi) = \\int_{-\\infty}^{\\infty} f(x) e^{-2\\pi i x \\xi} \\, dx" },
  { id: "binomial", label: "二项式定理", latex: "(a+b)^n = \\sum_{k=0}^{n} \\binom{n}{k} a^{n-k} b^k" },
  { id: "euler", label: "欧拉公式", latex: "e^{i\\pi} + 1 = 0" },
  { id: "normal", label: "正态分布", latex: "f(x) = \\frac{1}{\\sigma\\sqrt{2\\pi}} e^{-\\frac{(x-\\mu)^2}{2\\sigma^2}}" },
  { id: "matrix", label: "矩阵方程", latex: "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix} \\begin{pmatrix} x \\\\ y \\end{pmatrix} = \\begin{pmatrix} u \\\\ v \\end{pmatrix}" },
];

export const FORMULA_SYMBOLS: readonly FormulaSymbolItem[] = [
  { label: "a/b", snippet: "\\frac{a}{b}", title: "分数" },
  { label: "√x", snippet: "\\sqrt{x}", title: "平方根" },
  { label: "xⁿ", snippet: "^{n}", title: "上标" },
  { label: "xᵢ", snippet: "_{i}", title: "下标" },
  { label: "∑", snippet: "\\sum_{i=1}^{n} ", title: "求和" },
  { label: "∫", snippet: "\\int_{a}^{b} ", title: "积分" },
  { label: "∏", snippet: "\\prod_{i=1}^{n} ", title: "连乘" },
  { label: "lim", snippet: "\\lim_{x \\to \\infty} ", title: "极限" },
  { label: "±", snippet: "\\pm ", title: "正负号" },
  { label: "×", snippet: "\\times ", title: "乘号" },
  { label: "÷", snippet: "\\div ", title: "除号" },
  { label: "≤", snippet: "\\le ", title: "小于等于" },
  { label: "≥", snippet: "\\ge ", title: "大于等于" },
  { label: "≠", snippet: "\\neq ", title: "不等于" },
  { label: "≈", snippet: "\\approx ", title: "约等于" },
  { label: "∞", snippet: "\\infty ", title: "无穷" },
  { label: "α", snippet: "\\alpha ", title: "alpha" },
  { label: "β", snippet: "\\beta ", title: "beta" },
  { label: "θ", snippet: "\\theta ", title: "theta" },
  { label: "λ", snippet: "\\lambda ", title: "lambda" },
  { label: "μ", snippet: "\\mu ", title: "mu" },
  { label: "π", snippet: "\\pi ", title: "pi" },
  { label: "σ", snippet: "\\sigma ", title: "sigma" },
  { label: "Δ", snippet: "\\Delta ", title: "Delta" },
  { label: "→", snippet: "\\rightarrow ", title: "右箭头" },
  { label: "矩阵", snippet: "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", title: "2x2 矩阵" },
];

export type MathNode =
  | { type: "text"; value: string; italic?: boolean; upright?: boolean; bold?: boolean }
  | { type: "op"; symbol: string; sub?: MathNode[]; sup?: MathNode[] }
  | { type: "frac"; num: MathNode[]; den: MathNode[] }
  | { type: "binom"; top: MathNode[]; bottom: MathNode[] }
  | { type: "sqrt"; index?: MathNode[]; body: MathNode[] }
  | { type: "script"; base: MathNode; sub?: MathNode[]; sup?: MathNode[] }
  | { type: "accent"; kind: "hat" | "bar" | "vec" | "tilde"; body: MathNode[] }
  | { type: "matrix"; delim: "(" | "[" | "|" | ""; rows: MathNode[][][] }
  | { type: "space"; size: "thin" | "med" | "quad" };

const SYMBOL_MAP: Record<string, string> = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ϵ", varepsilon: "ε",
  zeta: "ζ", eta: "η", theta: "θ", vartheta: "ϑ", iota: "ι", kappa: "κ",
  lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", pi: "π", varpi: "ϖ",
  rho: "ρ", sigma: "σ", varsigma: "ς", tau: "τ", upsilon: "υ", phi: "ϕ",
  varphi: "φ", chi: "χ", psi: "ψ", omega: "ω",
  Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π",
  Sigma: "Σ", Upsilon: "Υ", Phi: "Φ", Psi: "Ψ", Omega: "Ω",
  pm: "±", mp: "∓", times: "×", div: "÷", cdot: "·", ast: "∗", star: "⋆",
  circ: "∘", bullet: "•", oplus: "⊕", otimes: "⊗",
  le: "≤", leq: "≤", ge: "≥", geq: "≥", ne: "≠", neq: "≠", approx: "≈",
  equiv: "≡", sim: "∼", simeq: "≃", cong: "≅", propto: "∝",
  ll: "≪", gg: "≫", subset: "⊂", supset: "⊃", subseteq: "⊆", supseteq: "⊇",
  in: "∈", notin: "∉", ni: "∋", cup: "∪", cap: "∩", emptyset: "∅", varnothing: "∅",
  forall: "∀", exists: "∃", neg: "¬", lnot: "¬", land: "∧", lor: "∨",
  to: "→", rightarrow: "→", leftarrow: "←", leftrightarrow: "↔",
  Rightarrow: "⇒", Leftarrow: "⇐", Leftrightarrow: "⇔", mapsto: "↦",
  infty: "∞", partial: "∂", nabla: "∇", prime: "′", hbar: "ℏ",
  ell: "ℓ", Re: "ℜ", Im: "ℑ", aleph: "ℵ", angle: "∠", perp: "⊥",
  parallel: "∥", dots: "…", ldots: "…", cdots: "⋯", vdots: "⋮", ddots: "⋱",
  degree: "°", therefore: "∴", because: "∵",
};

const BIG_OPS: Record<string, string> = {
  sum: "∑",
  prod: "∏",
  coprod: "∐",
  int: "∫",
  iint: "∬",
  iiint: "∭",
  oint: "∮",
  bigcup: "⋃",
  bigcap: "⋂",
  lim: "lim",
  max: "max",
  min: "min",
  sup: "sup",
  inf: "inf",
};

const FUNCTIONS = new Set([
  "sin", "cos", "tan", "cot", "sec", "csc",
  "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
  "log", "ln", "exp", "det", "dim", "gcd", "ker", "Pr", "arg", "deg", "mod",
]);

const BLACKBOARD: Record<string, string> = {
  R: "ℝ", N: "ℕ", Z: "ℤ", Q: "ℚ", C: "ℂ", P: "ℙ", E: "𝔼", F: "𝔽",
};

class LatexParser {
  private pos = 0;

  constructor(private readonly src: string) {}

  parse(stopTokens: readonly string[] = []): MathNode[] {
    const nodes: MathNode[] = [];
    while (this.pos < this.src.length) {
      if (stopTokens.some((tok) => this.src.startsWith(tok, this.pos))) break;
      const ch = this.src[this.pos];
      if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
        this.pos += 1;
        continue;
      }
      if (ch === "}") break;
      const atom = this.parseAtom();
      if (!atom) continue;
      // Attach trailing subscripts / superscripts
      let sub: MathNode[] | undefined;
      let sup: MathNode[] | undefined;
      while (this.pos < this.src.length) {
        this.skipWhitespace();
        if (this.src[this.pos] === "_" && !sub) {
          this.pos += 1;
          sub = this.parseGroupOrSingle();
        } else if (this.src[this.pos] === "^" && !sup) {
          this.pos += 1;
          sup = this.parseGroupOrSingle();
        } else {
          break;
        }
      }
      if (atom.type === "op" && (sub || sup)) {
        nodes.push({ ...atom, sub: sub ?? atom.sub, sup: sup ?? atom.sup });
      } else if (sub || sup) {
        nodes.push({ type: "script", base: atom, sub, sup });
      } else {
        nodes.push(atom);
      }
    }
    return nodes;
  }

  private skipWhitespace() {
    while (this.pos < this.src.length && /\s/.test(this.src[this.pos])) {
      this.pos += 1;
    }
  }

  private parseGroupOrSingle(): MathNode[] {
    this.skipWhitespace();
    if (this.src[this.pos] === "{") {
      this.pos += 1;
      const inner = this.parse(["}"]);
      if (this.src[this.pos] === "}") this.pos += 1;
      return inner;
    }
    const single = this.parseAtom();
    return single ? [single] : [];
  }

  private parseBracketOptional(): MathNode[] | undefined {
    this.skipWhitespace();
    if (this.src[this.pos] !== "[") return undefined;
    this.pos += 1;
    const inner = this.parse(["]"]);
    if (this.src[this.pos] === "]") this.pos += 1;
    return inner;
  }

  private readRawBraceGroup(): string {
    this.skipWhitespace();
    if (this.src[this.pos] !== "{") return "";
    this.pos += 1;
    let depth = 1;
    let out = "";
    while (this.pos < this.src.length && depth > 0) {
      const ch = this.src[this.pos++];
      if (ch === "{") depth += 1;
      else if (ch === "}") {
        depth -= 1;
        if (depth === 0) break;
      }
      out += ch;
    }
    return out;
  }

  private parseAtom(): MathNode | null {
    if (this.pos >= this.src.length) return null;
    const ch = this.src[this.pos];

    if (ch === "{") {
      this.pos += 1;
      const inner = this.parse(["}"]);
      if (this.src[this.pos] === "}") this.pos += 1;
      if (inner.length === 1) return inner[0];
      return { type: "text", value: inner.map(mathNodeToPlain).join(""), upright: true };
    }

    if (ch === "\\") {
      this.pos += 1;
      if (this.pos >= this.src.length) return null;
      const next = this.src[this.pos];
      if (!/[a-zA-Z]/.test(next)) {
        this.pos += 1;
        if (next === "," || next === ";" || next === ":") return { type: "space", size: "thin" };
        if (next === " ") return { type: "space", size: "med" };
        if (next === "!") return null;
        if (next === "\\" ) return { type: "space", size: "med" };
        return { type: "text", value: next, upright: true };
      }
      let cmd = "";
      while (this.pos < this.src.length && /[a-zA-Z]/.test(this.src[this.pos])) {
        cmd += this.src[this.pos++];
      }
      return this.handleCommand(cmd);
    }

    this.pos += 1;
    if (/[a-zA-Z]/.test(ch)) {
      return { type: "text", value: ch, italic: true };
    }
    if (ch === "-") return { type: "text", value: "−", upright: true };
    if (ch === "+" || ch === "=" || ch === "<" || ch === ">") {
      return { type: "text", value: ` ${ch} `, upright: true };
    }
    return { type: "text", value: ch, upright: true };
  }

  private handleCommand(cmd: string): MathNode | null {
    if (cmd === "left" || cmd === "right") {
      this.skipWhitespace();
      const delim = this.src[this.pos];
      if (!delim) return null;
      if (delim === "\\") {
        this.pos += 1;
        const escaped = this.src[this.pos++] ?? "";
        return escaped === "." ? null : { type: "text", value: escaped, upright: true };
      }
      this.pos += 1;
      return delim === "." ? null : { type: "text", value: delim, upright: true };
    }
    if (cmd === "frac" || cmd === "dfrac" || cmd === "tfrac") {
      const num = this.parseGroupOrSingle();
      const den = this.parseGroupOrSingle();
      return { type: "frac", num, den };
    }
    if (cmd === "binom" || cmd === "dbinom") {
      const top = this.parseGroupOrSingle();
      const bottom = this.parseGroupOrSingle();
      return { type: "binom", top, bottom };
    }
    if (cmd === "sqrt") {
      const index = this.parseBracketOptional();
      const body = this.parseGroupOrSingle();
      return { type: "sqrt", index, body };
    }
    if (cmd === "hat" || cmd === "bar" || cmd === "vec" || cmd === "tilde") {
      return { type: "accent", kind: cmd, body: this.parseGroupOrSingle() };
    }
    if (cmd === "text" || cmd === "mathrm" || cmd === "operatorname") {
      return { type: "text", value: this.readRawBraceGroup(), upright: true };
    }
    if (cmd === "mathbf" || cmd === "boldsymbol") {
      return { type: "text", value: this.readRawBraceGroup(), bold: true, upright: true };
    }
    if (cmd === "mathbb") {
      const raw = this.readRawBraceGroup();
      const mapped = Array.from(raw).map((c) => BLACKBOARD[c] ?? c).join("");
      return { type: "text", value: mapped, upright: true };
    }
    if (cmd === "quad" || cmd === "qquad") {
      return { type: "space", size: "quad" };
    }
    if (cmd === "begin") {
      const env = this.readRawBraceGroup().trim();
      const endToken = `\\end{${env}}`;
      const endIndex = this.src.indexOf(endToken, this.pos);
      const body = endIndex >= 0 ? this.src.slice(this.pos, endIndex) : this.src.slice(this.pos);
      this.pos = endIndex >= 0 ? endIndex + endToken.length : this.src.length;
      const delim: "(" | "[" | "|" | "" =
        env === "pmatrix" ? "(" : env === "bmatrix" ? "[" : env === "vmatrix" ? "|" : "";
      const rows = body
        .split("\\\\")
        .map((row) => row.trim())
        .filter((row) => row.length > 0)
        .map((row) => row.split("&").map((cell) => parseLatex(cell.trim())));
      return { type: "matrix", delim, rows };
    }
    if (cmd in BIG_OPS) {
      return { type: "op", symbol: BIG_OPS[cmd] };
    }
    if (FUNCTIONS.has(cmd)) {
      return { type: "text", value: cmd, upright: true };
    }
    if (cmd in SYMBOL_MAP) {
      return { type: "text", value: SYMBOL_MAP[cmd], upright: true };
    }
    return { type: "text", value: `\\${cmd}`, upright: true };
  }
}

export function parseLatex(input: string): MathNode[] {
  const trimmed = input.trim();
  if (!trimmed) return [];
  return new LatexParser(trimmed).parse();
}

function mathNodeToPlain(node: MathNode): string {
  switch (node.type) {
    case "text":
      return node.value;
    case "space":
      return " ";
    case "op":
      return node.symbol;
    case "frac":
      return `(${node.num.map(mathNodeToPlain).join("")})/(${node.den.map(mathNodeToPlain).join("")})`;
    case "binom":
      return `C(${node.top.map(mathNodeToPlain).join("")},${node.bottom.map(mathNodeToPlain).join("")})`;
    case "sqrt":
      return `√(${node.body.map(mathNodeToPlain).join("")})`;
    case "script":
      return `${mathNodeToPlain(node.base)}${node.sub ? `_${node.sub.map(mathNodeToPlain).join("")}` : ""}${node.sup ? `^${node.sup.map(mathNodeToPlain).join("")}` : ""}`;
    case "accent":
      return node.body.map(mathNodeToPlain).join("");
    case "matrix":
      return node.rows.map((r) => r.map((c) => c.map(mathNodeToPlain).join("")).join(", ")).join("; ");
  }
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderNodes(nodes: readonly MathNode[]): string {
  return nodes.map(renderNode).join("");
}

function renderNode(node: MathNode): string {
  switch (node.type) {
    case "text": {
      const cls = node.bold
        ? "oo-math__bold"
        : node.italic
          ? "oo-math__var"
          : "oo-math__sym";
      return `<span class="${cls}">${escapeHtml(node.value)}</span>`;
    }
    case "space": {
      const cls = node.size === "quad" ? "oo-math__space--quad" : node.size === "med" ? "oo-math__space--med" : "oo-math__space--thin";
      return `<span class="oo-math__space ${cls}"></span>`;
    }
    case "op": {
      const isWord = /^[a-z]+$/.test(node.symbol);
      const symHtml = `<span class="oo-math__op-sym${isWord ? " is-word" : ""}">${escapeHtml(node.symbol)}</span>`;
      if (!node.sub && !node.sup) return `<span class="oo-math__op">${symHtml}</span>`;
      return `<span class="oo-math__op-stack">${node.sup ? `<span class="oo-math__op-sup">${renderNodes(node.sup)}</span>` : ""}${symHtml}${node.sub ? `<span class="oo-math__op-sub">${renderNodes(node.sub)}</span>` : ""}</span>`;
    }
    case "frac":
      return `<span class="oo-math__frac"><span class="oo-math__frac-num">${renderNodes(node.num)}</span><span class="oo-math__frac-den">${renderNodes(node.den)}</span></span>`;
    case "binom":
      return `<span class="oo-math__binom"><span class="oo-math__delim">(</span><span class="oo-math__binom-inner"><span>${renderNodes(node.top)}</span><span>${renderNodes(node.bottom)}</span></span><span class="oo-math__delim">)</span></span>`;
    case "sqrt": {
      const idx = node.index ? `<sup class="oo-math__sqrt-index">${renderNodes(node.index)}</sup>` : "";
      return `<span class="oo-math__sqrt">${idx}<span class="oo-math__sqrt-sign">√</span><span class="oo-math__sqrt-body">${renderNodes(node.body)}</span></span>`;
    }
    case "script": {
      const base = renderNode(node.base);
      if (node.sub && node.sup) {
        return `<span class="oo-math__script">${base}<span class="oo-math__subsup"><span class="oo-math__sup">${renderNodes(node.sup)}</span><span class="oo-math__sub">${renderNodes(node.sub)}</span></span></span>`;
      }
      if (node.sup) return `<span class="oo-math__script">${base}<sup class="oo-math__sup">${renderNodes(node.sup)}</sup></span>`;
      if (node.sub) return `<span class="oo-math__script">${base}<sub class="oo-math__sub">${renderNodes(node.sub)}</sub></span>`;
      return base;
    }
    case "accent": {
      const mark = node.kind === "hat" ? "̂" : node.kind === "bar" ? "̄" : node.kind === "vec" ? "⃗" : "̃";
      return `<span class="oo-math__accent oo-math__accent--${node.kind}" data-accent="${mark}">${renderNodes(node.body)}</span>`;
    }
    case "matrix": {
      const left = node.delim === "(" ? "(" : node.delim === "[" ? "[" : node.delim === "|" ? "|" : "";
      const right = node.delim === "(" ? ")" : node.delim === "[" ? "]" : node.delim === "|" ? "|" : "";
      const rowsHtml = node.rows
        .map((row) => `<span class="oo-math__matrix-row">${row.map((cell) => `<span class="oo-math__matrix-cell">${renderNodes(cell)}</span>`).join("")}</span>`)
        .join("");
      return `<span class="oo-math__matrix">${left ? `<span class="oo-math__matrix-delim">${left}</span>` : ""}<span class="oo-math__matrix-grid">${rowsHtml}</span>${right ? `<span class="oo-math__matrix-delim">${right}</span>` : ""}</span>`;
    }
  }
}

export function renderLatexToHtml(latex: string): string {
  const nodes = parseLatex(latex);
  if (nodes.length === 0) return "";
  return renderNodes(nodes);
}
