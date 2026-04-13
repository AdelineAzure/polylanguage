import { read, utils, writeFileXLSX } from 'xlsx';
import { mergeLanguageOptions, SUPPORTED_LANGUAGES } from './glossary';
import { TermItem } from '../types';

type GlossaryRow = {
  source: string;
  targets: Record<string, string>;
};

function normalizeHeader(value: string) {
  return value.trim().toLowerCase().replace(/\s+/g, '');
}

function resolveLocaleFromHeader(header: string, localeOptions = SUPPORTED_LANGUAGES) {
  const normalized = normalizeHeader(header);

  if (normalized === 'source' || normalized === '原文') {
    return 'source';
  }

  const language = localeOptions.find((item) => {
    const compactLabel = normalizeHeader(item.label.replace(/\(.*?\)/g, ''));
    return (
      normalized === item.code ||
      normalized === compactLabel ||
      normalized === normalizeHeader(item.label)
    );
  });

  return language?.code || null;
}

export async function importGlossaryWorkbook(file: File) {
  const buffer = await file.arrayBuffer();
  const workbook = read(buffer);
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = utils.sheet_to_json<Record<string, unknown>>(firstSheet, {
    defval: '',
  });

  return rows.reduce<GlossaryRow[]>((result, row) => {
    const nextRow: GlossaryRow = {
      source: '',
      targets: {},
    };

    Object.entries(row).forEach(([header, value]) => {
      const resolvedHeader = resolveLocaleFromHeader(header);
      if (!resolvedHeader) {
        return;
      }

      const text = String(value ?? '').trim();
      if (resolvedHeader === 'source') {
        nextRow.source = text;
        return;
      }

      nextRow.targets[resolvedHeader] = text;
    });

    if (nextRow.source) {
      result.push(nextRow);
    }

    return result;
  }, []);
}

export function exportGlossaryWorkbook(
  terms: TermItem[],
  visibleLocaleCodes: string[],
  localeOptions = SUPPORTED_LANGUAGES,
  fileName = 'polylanguage-glossary.xlsx',
) {
  const languages = mergeLanguageOptions(SUPPORTED_LANGUAGES, localeOptions);
  const localeCodes = visibleLocaleCodes.length
    ? visibleLocaleCodes
    : languages.map((language) => language.code);

  const rows = terms.map((term) =>
    localeCodes.reduce<Record<string, string>>(
      (result, localeCode) => {
        result[localeCode] = term.targets[localeCode] || '';
        return result;
      },
      { Source: term.source },
    ),
  );

  const worksheet = utils.json_to_sheet(rows);
  const workbook = utils.book_new();
  utils.book_append_sheet(workbook, worksheet, 'Glossary');
  writeFileXLSX(workbook, fileName);
}
