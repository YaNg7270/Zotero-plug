const BRACKETED_NUMBERS = /[\[\(（【]([0-9,\s;\-–—]+)[\]\)）】]/;
const SUPERSCRIPT_DIGITS: Record<string, string> = {
  "⁰": "0",
  "¹": "1",
  "²": "2",
  "³": "3",
  "⁴": "4",
  "⁵": "5",
  "⁶": "6",
  "⁷": "7",
  "⁸": "8",
  "⁹": "9"
};

export function extractCitationNumbers(formattedCitation: string): string[] {
  const normalized = formattedCitation.trim();
  const bracketed = normalized.match(BRACKETED_NUMBERS);

  if (bracketed) {
    return expandNumberExpression(bracketed[1]);
  }

  const superscript = Array.from(normalized)
    .map((char) => SUPERSCRIPT_DIGITS[char] ?? "")
    .join("");

  if (superscript.length > 0) {
    return [superscript];
  }

  const plainNumber = normalized.match(/^\d+$/);
  return plainNumber ? [plainNumber[0]] : [];
}

export function expandNumberExpression(expression: string): string[] {
  const results: string[] = [];
  const pieces = expression
    .replace(/[;，]/g, ",")
    .split(",")
    .map((piece) => piece.trim())
    .filter(Boolean);

  for (const piece of pieces) {
    const range = piece.match(/^(\d+)\s*[-–—]\s*(\d+)$/);

    if (range) {
      const start = Number(range[1]);
      const end = Number(range[2]);
      const step = start <= end ? 1 : -1;

      for (let current = start; current !== end + step; current += step) {
        results.push(String(current));
      }
      continue;
    }

    if (/^\d+$/.test(piece)) {
      results.push(piece);
    }
  }

  return results;
}

export function hasPlainNumericCitation(text: string): boolean {
  return /(?:^|[\s.;,，。；])[\[\(（【][0-9,\s;\-–—]+[\]\)）】]/.test(text);
}
