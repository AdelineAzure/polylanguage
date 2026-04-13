import { resolveTermTarget } from './glossary';
import { TermItem, TermMatch, TranslationRow } from '../types';

function normalize(input: string) {
  return input
    .toLowerCase()
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function splitTokens(input: string) {
  const normalized = normalize(input);
  if (!normalized) {
    return [];
  }
  return normalized.split(' ');
}

function tokenOverlapScore(a: string, b: string) {
  const aTokens = new Set(splitTokens(a));
  const bTokens = new Set(splitTokens(b));

  if (aTokens.size === 0 || bTokens.size === 0) {
    return 0;
  }

  let overlap = 0;
  aTokens.forEach((token) => {
    if (bTokens.has(token)) {
      overlap += 1;
    }
  });

  return overlap / Math.max(aTokens.size, bTokens.size);
}

function substringScore(a: string, b: string) {
  const normalizedA = normalize(a);
  const normalizedB = normalize(b);
  if (!normalizedA || !normalizedB) {
    return 0;
  }
  if (normalizedA.includes(normalizedB) || normalizedB.includes(normalizedA)) {
    return 1;
  }
  return 0;
}

export function recommendTerms(
  row: TranslationRow | null,
  terms: TermItem[],
  locale: string,
  limit = 6,
): TermMatch[] {
  if (!row) {
    return [];
  }

  const query = `${row.key} ${row.source}`.trim();

  return terms
    .map((term) => {
      const score =
        tokenOverlapScore(query, term.source) * 0.75 +
        substringScore(query, term.source) * 0.25;
      return { ...term, target: resolveTermTarget(term, locale), score };
    })
    .filter((term) => term.score > 0 && term.target.trim().length > 0)
    .sort((a, b) => b.score - a.score || b.usageCount - a.usageCount)
    .slice(0, limit);
}

export function createPromptFromRow(options: {
  row: TranslationRow;
  sourceLocale: string;
  targetLocale: string;
  matchedTerms: TermMatch[];
}) {
  const { row, sourceLocale, targetLocale, matchedTerms } = options;
  const glossaryBlock =
    matchedTerms.length === 0
      ? 'No matching glossary entries.'
      : matchedTerms
          .map(
            (term, index) =>
              `${index + 1}. ${term.source} => ${term.target}${
                term.note ? ` (${term.note})` : ''
              }`,
          )
          .join('\n');

  const systemPrompt =
    'You are a senior localization specialist. Translate carefully and keep product terminology consistent. Return JSON only, in the form {"translation":"...","notes":"...","usedTerms":["..."]}.';

  const userPrompt = [
    `Translate from ${sourceLocale} to ${targetLocale}.`,
    `Key: ${row.key}`,
    `Source text: ${row.source || '(empty)'}`,
    `Existing translation: ${row.target || '(empty)'}`,
    'Matched glossary entries:',
    glossaryBlock,
    'Rules:',
    '- Prefer glossary terminology when relevant.',
    '- Keep placeholders, punctuation, line breaks, and product names intact.',
    '- If the source is already in the target language, keep it concise and polished.',
  ].join('\n');

  return {
    key: row.key,
    source: row.source,
    systemPrompt,
    userPrompt,
    matchedTerms,
  };
}
