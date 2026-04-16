import { LanguageOption, TermItem } from '../types';

export const SUPPORTED_LANGUAGES: LanguageOption[] = [
  { label: '英文', code: 'en' },
  { label: '中文', code: 'zh' },
  { label: '西班牙语', code: 'es' },
  { label: '法语', code: 'fr' },
  { label: '德语', code: 'de' },
  { label: '日语', code: 'ja' },
  { label: '韩语', code: 'ko' },
  { label: '葡萄牙语', code: 'pt' },
  { label: '俄语', code: 'ru' },
  { label: '土耳其语', code: 'tr' },
  { label: '印度语（孟加拉）', code: 'bn' },
];

export const DEFAULT_TERMS: TermItem[] = [
  {
    id: 'term-smart-topology-mesh',
    source: 'Smart Topology Mesh',
    targets: {
      en: 'Smart Topology Mesh',
      zh: '智能拓扑网格',
      es: 'Malla de topologia inteligente',
      ja: 'スマートトポロジーメッシュ',
      ko: '스마트 토폴로지 메시',
      pt: 'Malha de topologia inteligente',
      ru: 'Умная топологическая сетка',
    },
    note: '产品标准术语',
    updatedAt: '2026-04-01T00:00:00.000Z',
    usageCount: 0,
  },
  {
    id: 'term-smart-mesh',
    source: 'Smart Mesh',
    targets: {
      en: 'Smart Mesh',
      zh: '智能网格',
      es: 'Malla Smart',
      ja: 'スマメッシュ',
      ko: '스마트 메시',
      pt: 'Malha Smart',
      ru: 'Умная сетка',
    },
    note: '产品标准术语',
    updatedAt: '2026-04-01T00:00:00.000Z',
    usageCount: 0,
  },
  {
    id: 'term-hd-model',
    source: 'HD Model',
    targets: {
      en: 'HD Model',
      zh: '高精模型',
      es: 'Modelo HD',
      ja: '高精細モデル',
      ko: '고정밀 모델',
      pt: 'Modelo HD',
      ru: 'HD модель',
    },
    note: '产品标准术语',
    updatedAt: '2026-04-01T00:00:00.000Z',
    usageCount: 0,
  },
  {
    id: 'term-high-detail-model',
    source: 'High Detail Model',
    targets: {
      en: 'High Detail Model',
      zh: '高精度模型',
      es: 'Modelo de alto detalle',
      ja: '高精細モデル',
      ko: '고정밀 모델',
      pt: 'Modelo de alto detalhe',
      ru: 'Модель высокой детализации',
    },
    note: '产品标准术语',
    updatedAt: '2026-04-01T00:00:00.000Z',
    usageCount: 0,
  },
  {
    id: 'term-credits',
    source: 'Credits',
    targets: {
      en: 'Credits',
      zh: '积分',
      es: 'creditos',
      ja: 'クレジット',
      ko: '크레딧',
      pt: 'Creditos',
      ru: 'кредиты',
    },
    note: '产品标准术语',
    updatedAt: '2026-04-01T00:00:00.000Z',
    usageCount: 0,
  },
];

export function normalizeSupportedLocale(
  value: string,
  fallback = 'en',
  languages: LanguageOption[] = SUPPORTED_LANGUAGES,
) {
  const normalized = value.trim();
  if (languages.some((language) => language.code === normalized)) {
    return normalized;
  }
  return fallback;
}

export function getLanguageLabel(
  code: string,
  languages: LanguageOption[] = SUPPORTED_LANGUAGES,
) {
  return languages.find((language) => language.code === code)?.label || code;
}

export function mergeLanguageOptions(...collections: LanguageOption[][]) {
  const next = new Map<string, LanguageOption>();

  collections.flat().forEach((language) => {
    const code = language.code.trim().toLowerCase();
    const label = language.label.trim();
    if (!code || !label) {
      return;
    }
    if (!next.has(code)) {
      next.set(code, { code, label });
    }
  });

  return [...next.values()];
}

export function resolveTermTarget(term: TermItem, locale: string) {
  return term.targets[locale] ?? '';
}

export function mergeDefaultTerms(terms: TermItem[]) {
  const merged = new Map<string, TermItem>();

  terms.forEach((term) => {
    merged.set(term.id, {
      ...term,
      targets: term.targets || {},
    });
  });

  DEFAULT_TERMS.forEach((term) => {
    const existing = [...merged.values()].find(
      (item) => item.source.trim().toLowerCase() === term.source.trim().toLowerCase(),
    );
    if (!existing) {
      merged.set(term.id, term);
    }
  });

  return [...merged.values()];
}
