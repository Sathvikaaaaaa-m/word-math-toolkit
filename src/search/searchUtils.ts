/*
 * Pure text-matching helpers for Equation Search (no Office.js here, so this
 * file can be unit-tested in plain Node).
 *
 * The text we extract from an equation is flat: x^2 becomes "x2", a/b becomes
 * "ab", and symbols like the integral sign or square-root sign are NOT in the
 * text at all (Word stores those as attributes, not text runs). So matching
 * works by normalizing BOTH the equation text and what the user types, then
 * doing a substring check.
 */

// LaTeX command -> the character Word stores in the equation text.
// Commands NOT listed here (\frac, \sqrt, \int, \sum, ...) are dropped from the
// query, because those structures leave no characters in the extracted text.
const LATEX_SYMBOLS: Record<string, string> = {
  pi: "π", infty: "∞", pm: "±", mp: "∓", times: "×", cdot: "⋅",
  leq: "≤", geq: "≥", neq: "≠", approx: "≈",
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", theta: "θ",
  lambda: "λ", mu: "μ", sigma: "σ", phi: "φ", omega: "ω",
  Delta: "Δ", Omega: "Ω", Sigma: "Σ", Pi: "Π",
};

/** Folds both sides of a comparison into one comparable form. */
export function normalizeText(input: string): string {
  return input
    .normalize("NFKC") // folds fancy math letters (like 𝑥) and superscripts into plain ones
    .toLowerCase()
    .replace(/[\u2212\u2012\u2013\u2014]/g, "-") // Word turns "-" into a real minus sign
    .replace(/[\s^_{}()[\]\\/*]/g, ""); // spacing and structure characters carry no text
}

/** Turns what the user typed (plain or LaTeX-ish) into a search string. */
export function normalizeQuery(query: string): string {
  const withSymbols = query.replace(/\\([a-zA-Z]+)/g, (_m, name: string) => LATEX_SYMBOLS[name] ?? "");
  return normalizeText(withSymbols);
}

/** Returns the items whose equation text contains the query. Empty query returns everything. */
export function matchEquations<T extends { approximateText: string }>(items: T[], query: string): T[] {
  const q = normalizeQuery(query);
  if (q === "") return items;
  return items.filter((item) => normalizeText(item.approximateText).includes(q));
}
