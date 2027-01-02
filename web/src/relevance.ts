/**
 * Cheap check before spending an extraction: does this look like a position list or a cargo order?
 * No imports, so the Worker uses this same file for forwarded emails (proxy/forward.js).
 */
const SIGNALS = [
  /\bM\.?\s?V\b/,
  /\bDWT\b/i,
  /\bO\s*\/\s*A\b/i,
  /\bopen(ing)?\b/i,
  /\b(tonnage|positions?|open list)\b/i,
  /\b(bulk carrier|handy(size)?|supramax|ultramax|panamax|kamsarmax|capesize)\b/i,
  /\b\d{2,3}\s?K\b/,
  // cargo orders
  /\b(pls|please|kindly|kly)\s+(offer|propose|ppse|pps|ppose)\b/i,
  /\b(laycan|l\/c|a\/c|acct?|redel(y|ivery)?|dely|tct)\b/i,
  /\b(pwwd|shinc|s?shex|fhex|eiu|moloo|addcom|adcom)\b/i,
];

export function looksRelevant(subject: string, body: string): boolean {
  const head = subject + "\n" + body.split(/\r?\n/, 100).join("\n");
  return SIGNALS.some((re) => re.test(head));
}

