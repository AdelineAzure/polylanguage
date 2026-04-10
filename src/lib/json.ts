import { TranslationRow } from '../types';

export type JsonValue =
  | string
  | number
  | boolean
  | null
  | JsonValue[]
  | { [key: string]: JsonValue };

export function flattenJson(
  value: JsonValue,
  prefix = '',
  output: Record<string, string> = {},
): Record<string, string> {
  if (
    value === null ||
    typeof value === 'string' ||
    typeof value === 'number' ||
    typeof value === 'boolean'
  ) {
    output[prefix] = String(value ?? '');
    return output;
  }

  if (Array.isArray(value)) {
    if (value.length === 0 && prefix) {
      output[prefix] = '';
      return output;
    }

    value.forEach((item, index) => {
      const nextPrefix = prefix ? `${prefix}.${index}` : `${index}`;
      flattenJson(item, nextPrefix, output);
    });
    return output;
  }

  const entries = Object.entries(value);
  if (entries.length === 0 && prefix) {
    output[prefix] = '';
    return output;
  }

  entries.forEach(([key, nested]) => {
    const nextPrefix = prefix ? `${prefix}.${key}` : key;
    flattenJson(nested, nextPrefix, output);
  });

  return output;
}

function ensureContainer(
  parent: Record<string, unknown> | unknown[],
  key: string,
  nextKey: string | undefined,
) {
  const shouldBeArray = nextKey !== undefined && /^\d+$/.test(nextKey);
  if (Array.isArray(parent)) {
    const index = Number(key);
    if (parent[index] === undefined) {
      parent[index] = shouldBeArray ? [] : {};
    }
    return parent[index] as Record<string, unknown> | unknown[];
  }

  if (parent[key] === undefined) {
    parent[key] = shouldBeArray ? [] : {};
  }
  return parent[key] as Record<string, unknown> | unknown[];
}

export function unflattenJson(flat: Record<string, string>) {
  const root: Record<string, unknown> = {};

  Object.entries(flat).forEach(([compoundKey, value]) => {
    const parts = compoundKey.split('.');
    let current: Record<string, unknown> | unknown[] = root;

    parts.forEach((part, index) => {
      const isLast = index === parts.length - 1;
      if (isLast) {
        if (Array.isArray(current)) {
          current[Number(part)] = value;
        } else {
          current[part] = value;
        }
        return;
      }
      current = ensureContainer(current, part, parts[index + 1]);
    });
  });

  return root;
}

export function mergeRows(
  sourceMap: Record<string, string>,
  targetMap: Record<string, string>,
  previousRows: TranslationRow[],
): TranslationRow[] {
  const previousIndex = new Map(previousRows.map((row) => [row.key, row]));
  const orderedKeys = [
    ...Object.keys(sourceMap),
    ...Object.keys(targetMap).filter((key) => !(key in sourceMap)),
  ];

  return orderedKeys.map((key) => {
    const previous = previousIndex.get(key);
    const source = sourceMap[key] ?? previous?.source ?? '';
    const target = targetMap[key] ?? previous?.target ?? '';
    const status =
      target.trim().length === 0
        ? 'empty'
        : previous?.status === 'ai'
          ? 'ai'
          : previous?.status === 'edited'
            ? 'edited'
            : 'imported';

    return {
      id: previous?.id || crypto.randomUUID(),
      filePath: previous?.filePath || 'messages.json',
      sourceFilePath: previous?.sourceFilePath || previous?.filePath || 'messages.json',
      key,
      source,
      target,
      status,
      updatedAt: previous?.updatedAt ?? null,
    };
  });
}

export function rowsToMaps(rows: TranslationRow[]) {
  const sourceMap: Record<string, string> = {};
  const targetMap: Record<string, string> = {};

  rows.forEach((row) => {
    sourceMap[row.key] = row.source;
    targetMap[row.key] = row.target;
  });

  return { sourceMap, targetMap };
}

export function guessLocaleFromFileName(fileName: string, fallback: string) {
  const match = fileName.match(/([a-z]{2}(?:-[A-Z]{2})?)\.json$/);
  return match?.[1] ?? fallback;
}
